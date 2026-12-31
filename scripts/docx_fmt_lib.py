# -*- coding: utf-8 -*-
"""Shared library for template-anydocx(-pro).

* Safe package access (no XXE / network, zip-bomb + encryption + legacy/Strict detection)
* Effective formatting resolution in Word's order:
    docDefaults -> table style (+ conditional firstRow) -> paragraph style chain
    -> numbering level -> direct pPr ; run: ... -> character style chain -> direct rPr
* Chinese descriptions of formatting, normalized "signatures" used for grouping and
  for verifying that rendered documents match the original.

Only depends on lxml. Python 3.6+.
"""
import copy
import json
import os
import posixpath
import re
import zipfile

from lxml import etree

LIB_VERSION = "2.0.0"

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
STRICT_W_NS = "http://purl.oclc.org/ooxml/wordprocessingml/main"
NS = {"w": W_NS, "a": A_NS, "r": R_NS}

# limits that keep a hostile or broken upload from exhausting memory/CPU
MAX_FILE_BYTES = 200 * 1024 * 1024
MAX_XML_PART_BYTES = 150 * 1024 * 1024
MAX_TOTAL_UNCOMPRESSED = 1024 * 1024 * 1024
MAX_ENTRIES = 20000
MAX_RATIO = 200

SAFE_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False,
                              huge_tree=False, remove_blank_text=False)


class DocxError(Exception):
    """User-facing error with a stable code (scripts print `错误[CODE]: message`)."""

    def __init__(self, code, message):
        Exception.__init__(self, message)
        self.code = code
        self.message = message


def safe_xml(data):
    try:
        return etree.fromstring(data, SAFE_PARSER)
    except etree.XMLSyntaxError as e:
        raise DocxError("CORRUPT_XML", "文档内部 XML 已损坏（%s）。请在 Word 中打开并另存为 .docx 后重试。" % e)


def w(tag):
    return "{%s}%s" % (W_NS, tag)


def wget(el, name, default=None):
    if el is None:
        return default
    return el.get(w(name), default)


# ---------------------------------------------------------------- units ----
CN_SIZES = [(42, "初号"), (36, "小初"), (26, "一号"), (24, "小一"), (22, "二号"),
            (18, "小二"), (16, "三号"), (15, "小三"), (14, "四号"), (12, "小四"),
            (10.5, "五号"), (9, "小五"), (7.5, "六号"), (6.5, "小六"), (5.5, "七号"),
            (5, "八号")]


def size_label(pt):
    if pt is None:
        return "未指定"
    for v, name in CN_SIZES:
        if abs(v - pt) < 0.01:
            return "%s（%gpt）" % (name, pt)
    return "%gpt" % pt


def num(v):
    if v is None:
        return None
    try:
        return int(v)
    except (TypeError, ValueError):
        try:
            return int(round(float(v)))
        except (TypeError, ValueError):
            m = re.match(r"^(-?[\d.]+)(pt|mm|cm|in)$", str(v))  # transitional allows units
            if m:
                f = float(m.group(1))
                return int(round(f * {"pt": 20, "mm": 56.7, "cm": 567, "in": 1440}[m.group(2)]))
            return None


def tw_pt(v):
    return round(num(v) / 20.0, 2)


def tw_cm(v):
    return round(num(v) / 567.0, 2)


def toggle(el):
    return wget(el, "val", "true") not in ("0", "false", "off")


# ------------------------------------------------------------ package ------
def check_input_file(path):
    if not os.path.isfile(path):
        raise DocxError("NOT_FOUND", "找不到文件：%s" % path)
    size = os.path.getsize(path)
    if size == 0:
        raise DocxError("EMPTY_FILE", "文件是空的（0 字节）：%s" % path)
    if size > MAX_FILE_BYTES:
        raise DocxError("TOO_LARGE", "文件过大（%.0f MB，上限 %d MB）。可删除大图片后重试。" % (size / 1048576.0, MAX_FILE_BYTES // 1048576))
    with open(path, "rb") as f:
        head = f.read(8)
    if head.startswith(b"\xd0\xcf\x11\xe0"):
        raise DocxError("ENCRYPTED_OR_LEGACY",
                        "该文件是加密(设置了打开密码)的 Word 文档或旧版 .doc 格式。请在 Word/WPS 中取消密码，并“另存为 .docx”后重试。")
    if head.startswith(b"{\\rtf"):
        raise DocxError("RTF", "该文件实际是 RTF 格式，请在 Word/WPS 中另存为 .docx 后重试。")
    if head.startswith(b"%PDF"):
        raise DocxError("PDF", "该文件是 PDF，不是 Word 文档。PDF 无法可靠还原排版，请提供原始 .docx 文件。")
    if not head.startswith(b"PK"):
        raise DocxError("NOT_DOCX", "无法识别的文件格式（不是 .docx）。请在 Word/WPS 中另存为 .docx 后重试。")


class DocxPackage(object):
    """Read-only, size-limited access to the parts of a .docx package."""

    def __init__(self, path):
        check_input_file(path)
        self.path = path
        try:
            self.zip = zipfile.ZipFile(path)
            infos = self.zip.infolist()
        except (zipfile.BadZipfile, zipfile.LargeZipFile, OSError) as e:
            raise DocxError("CORRUPT_ZIP", "文件已损坏，无法作为 .docx 打开（%s）。" % e)
        if len(infos) > MAX_ENTRIES:
            raise DocxError("TOO_MANY_PARTS", "文件内部条目过多，疑似异常文件。")
        total = 0
        for i in infos:
            total += i.file_size
            if i.flag_bits & 0x1:
                raise DocxError("ENCRYPTED_OR_LEGACY", "文件内部被加密，无法读取。")
            if i.file_size > 50 * 1024 * 1024 and i.compress_size and i.file_size / float(i.compress_size) > MAX_RATIO:
                raise DocxError("ZIP_BOMB", "文件压缩比异常，已拒绝处理。")
        if total > MAX_TOTAL_UNCOMPRESSED:
            raise DocxError("TOO_LARGE", "文件解压后体积过大，已拒绝处理。")
        self.infos = {i.filename: i for i in infos}
        self.names = set(self.infos)
        if "[Content_Types].xml" not in self.names:
            raise DocxError("NOT_DOCX", "这不是 Word 文档（缺少 [Content_Types].xml）。如果是 .xlsx/.pptx 等文件，请提供 Word 文档。")
        self.doc_part = self._main_part()
        self.doc = self.xml(self.doc_part)
        if self.doc is None:
            raise DocxError("NOT_DOCX", "这不是 Word 文档（找不到正文部分）。")
        if self.doc.tag == "{%s}document" % STRICT_W_NS:
            raise DocxError("STRICT_OOXML", "该文件是“Strict Open XML”格式。请在 Word 中“另存为 → Word 文档(*.docx)”后重试。")
        if self.doc.tag != w("document") or self.doc.find(w("body")) is None:
            raise DocxError("NOT_DOCX", "无法识别的 Word 正文结构。")
        self.rels = self.read_rels(self.doc_part)

    def _main_part(self):
        root = self.xml("_rels/.rels")
        if root is not None:
            for rel in root:
                if rel.get("Type", "").endswith("/officeDocument"):
                    return rel.get("Target").lstrip("/")
        return "word/document.xml"

    def raw(self, name):
        info = self.infos.get(name)
        if info is None:
            return None
        if info.file_size > MAX_XML_PART_BYTES and name.endswith(".xml"):
            raise DocxError("TOO_LARGE", "文档部件 %s 过大，已拒绝处理。" % name)
        return self.zip.read(name)

    def xml(self, name):
        data = self.raw(name)
        return safe_xml(data) if data is not None else None

    def read_rels(self, part):
        d, b = posixpath.split(part)
        root = self.xml(posixpath.join(d, "_rels", b + ".rels"))
        out = {}
        if root is None:
            return out
        for rel in root:
            target = rel.get("Target") or ""
            if rel.get("TargetMode") != "External":
                target = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(d, target))
            out[rel.get("Id")] = (rel.get("Type", "").rsplit("/", 1)[-1], target)
        return out

    def part_by_type(self, rtype):
        for _, (t, target) in self.rels.items():
            if t == rtype:
                return self.xml(target)
        return None


# ------------------------------------------------------------ context ------
class FormatContext(object):
    def __init__(self, pkg):
        self.pkg = pkg
        self.styles_xml = pkg.part_by_type("styles")
        self.numbering_xml = pkg.part_by_type("numbering")
        self.settings_xml = pkg.part_by_type("settings")
        self.theme_xml = pkg.part_by_type("theme")
        self.styles = {}
        self.default_pstyle = None
        self.default_tstyle = None
        self.def_ppr = None
        self.def_rpr = None
        self.ea_script = "Hans"
        if self.settings_xml is not None:
            tfl = self.settings_xml.find(w("themeFontLang"))
            ea = (wget(tfl, "eastAsia", "") or "").lower()
            self.ea_script = {"ja-jp": "Jpan", "zh-tw": "Hant", "zh-hk": "Hant", "zh-mo": "Hant",
                              "ko-kr": "Hang"}.get(ea, "Hans")
        if self.styles_xml is not None:
            dd = self.styles_xml.find(w("docDefaults"))
            if dd is not None:
                self.def_rpr = dd.find("w:rPrDefault/w:rPr", NS)
                self.def_ppr = dd.find("w:pPrDefault/w:pPr", NS)
            for st in self.styles_xml.findall(w("style")):
                sid = wget(st, "styleId")
                self.styles[sid] = st
                if wget(st, "default") in ("1", "true", "on"):
                    if wget(st, "type") == "paragraph":
                        self.default_pstyle = sid
                    elif wget(st, "type") == "table":
                        self.default_tstyle = sid
        self._num_cache = {}
        self._style_cache = {}

    def theme_font(self, name):
        if self.theme_xml is None or not name:
            return None
        fs = self.theme_xml.find(".//a:fontScheme/a:%s" % ("majorFont" if name.startswith("major") else "minorFont"), NS)
        if fs is None:
            return None
        kind = name[5:]
        if kind in ("HAnsi", "Ascii"):
            el = fs.find("a:latin", NS)
            return el.get("typeface") if el is not None else None
        if kind == "EastAsia":
            el = fs.find("a:ea", NS)
            if el is not None and el.get("typeface"):
                return el.get("typeface")
            for f in fs.findall("a:font", NS):
                if f.get("script") == self.ea_script:
                    return f.get("typeface")
            return None
        if kind == "Bidi":
            el = fs.find("a:cs", NS)
            return el.get("typeface") if el is not None else None
        return None

    def style_name(self, sid):
        st = self.styles.get(sid)
        if st is None:
            return sid
        return wget(st.find(w("name")), "val", sid)

    def style_chain(self, sid):
        chain, seen = [], set()
        while sid and sid in self.styles and sid not in seen:
            seen.add(sid)
            st = self.styles[sid]
            chain.insert(0, st)
            sid = wget(st.find(w("basedOn")), "val")
        return chain

    def style_props(self, sid, cond=None):
        key = (sid, cond)
        if key not in self._style_cache:
            pp, rp = {}, {}
            for st in self.style_chain(sid):
                if cond:
                    for tsp in st.findall(w("tblStylePr")):
                        if wget(tsp, "type") == cond:
                            pp = merge_ppr(pp, parse_ppr(tsp.find(w("pPr"))))
                            rp = merge_rpr(rp, parse_rpr(tsp.find(w("rPr")), self))
                else:
                    pp = merge_ppr(pp, parse_ppr(st.find(w("pPr"))))
                    rp = merge_rpr(rp, parse_rpr(st.find(w("rPr")), self))
            self._style_cache[key] = (pp, rp)
        pp, rp = self._style_cache[key]
        return dict(pp), dict(rp)

    def find_num(self, num_id):
        if self.numbering_xml is None:
            return None, None
        for n in self.numbering_xml.findall(w("num")):
            if wget(n, "numId") == str(num_id):
                aid = wget(n.find(w("abstractNumId")), "val")
                for an in self.numbering_xml.findall(w("abstractNum")):
                    if wget(an, "abstractNumId") == aid:
                        return n, an
                return n, None
        return None, None

    def num_level(self, num_id, ilvl):
        key = (num_id, ilvl)
        if key in self._num_cache:
            return self._num_cache[key]
        res = None
        if num_id not in (None, "0"):
            numel, an = self.find_num(num_id)
            lvl = None
            if numel is not None:
                for ov in numel.findall(w("lvlOverride")):
                    if wget(ov, "ilvl") == str(ilvl) and ov.find(w("lvl")) is not None:
                        lvl = ov.find(w("lvl"))
            if lvl is None and an is not None:
                # numStyleLink: the real definition lives in a numbering style
                link = wget(an.find(w("numStyleLink")), "val")
                if link and link in self.styles:
                    nid = wget(self.styles[link].find("w:pPr/w:numPr/w:numId", NS), "val")
                    if nid and nid != num_id:
                        _, an2 = self.find_num(nid)
                        an = an2 if an2 is not None else an
                for l in (an.findall(w("lvl")) if an is not None else []):
                    if wget(l, "ilvl") == str(ilvl):
                        lvl = l
            if lvl is not None:
                res = {"numFmt": wget(lvl.find(w("numFmt")), "val", "decimal"),
                       "lvlText": wget(lvl.find(w("lvlText")), "val", ""),
                       "start": wget(lvl.find(w("start")), "val", "1"),
                       "ppr": lvl.find(w("pPr")), "rpr": lvl.find(w("rPr"))}
        self._num_cache[key] = res
        return res


# ------------------------------------------------------- property parse ----
def parse_rpr(rpr, ctx):
    d = {}
    if rpr is None:
        return d
    f = rpr.find(w("rFonts"))
    if f is not None:
        for slot, attr, tattr in (("ascii", "ascii", "asciiTheme"), ("hAnsi", "hAnsi", "hAnsiTheme"),
                                  ("eastAsia", "eastAsia", "eastAsiaTheme"), ("cs", "cs", "cstheme")):
            t, v = f.get(w(tattr)), f.get(w(attr))
            if t:
                d["font_" + slot] = ctx.theme_font(t) or v or ("(主题:%s)" % t)
            elif v:
                d["font_" + slot] = v
    for tag, key in (("b", "bold"), ("i", "italic"), ("strike", "strike"), ("dstrike", "dstrike"),
                     ("caps", "caps"), ("smallCaps", "small_caps"), ("vanish", "hidden"),
                     ("emboss", "emboss"), ("imprint", "imprint"), ("outline", "outline_fx"),
                     ("shadow", "shadow")):
        e = rpr.find(w(tag))
        if e is not None:
            d[key] = toggle(e)
    e = rpr.find(w("sz"))
    if e is not None and num(wget(e, "val")) is not None:
        d["size_pt"] = num(wget(e, "val")) / 2.0
    e = rpr.find(w("u"))
    if e is not None:
        d["underline"] = wget(e, "val", "single")
    e = rpr.find(w("color"))
    if e is not None:
        d["color"] = (wget(e, "val") or "auto").upper() if wget(e, "val") != "auto" else "auto"
    e = rpr.find(w("highlight"))
    if e is not None:
        d["highlight"] = wget(e, "val")
    e = rpr.find(w("spacing"))
    if e is not None and num(wget(e, "val")) is not None:
        d["char_spacing_pt"] = num(wget(e, "val")) / 20.0
    e = rpr.find(w("w"))
    if e is not None and num(wget(e, "val")) is not None:
        d["scale_pct"] = num(wget(e, "val"))
    e = rpr.find(w("kern"))
    if e is not None and num(wget(e, "val")) is not None:
        d["kern_pt"] = num(wget(e, "val")) / 2.0
    e = rpr.find(w("position"))
    if e is not None and num(wget(e, "val")) is not None:
        d["position_pt"] = num(wget(e, "val")) / 2.0
    e = rpr.find(w("vertAlign"))
    if e is not None:
        d["vert_align"] = wget(e, "val")
    e = rpr.find(w("shd"))
    if e is not None and wget(e, "fill") not in (None, "auto"):
        d["shading"] = wget(e, "fill").upper()
    e = rpr.find(w("em"))
    if e is not None:
        d["emphasis_mark"] = wget(e, "val")
    return d


_PPR_GROUPS = [
    ("ind_firstLine", "ind_hanging", "ind_firstLineChars", "ind_hangingChars"),
    ("ind_left", "ind_leftChars"),
    ("ind_right", "ind_rightChars"),
    ("spacing_before", "spacing_beforeLines", "spacing_beforeAutospacing"),
    ("spacing_after", "spacing_afterLines", "spacing_afterAutospacing"),
    ("spacing_line", "spacing_lineRule"),
]


def parse_ppr(ppr):
    d = {}
    if ppr is None:
        return d
    e = ppr.find(w("jc"))
    if e is not None:
        d["align"] = {"start": "left", "end": "right"}.get(wget(e, "val"), wget(e, "val"))
    e = ppr.find(w("ind"))
    if e is not None:
        for key, names in (("ind_left", ("left", "start")), ("ind_right", ("right", "end")),
                           ("ind_leftChars", ("leftChars", "startChars")),
                           ("ind_rightChars", ("rightChars", "endChars")),
                           ("ind_firstLine", ("firstLine",)), ("ind_hanging", ("hanging",)),
                           ("ind_firstLineChars", ("firstLineChars",)),
                           ("ind_hangingChars", ("hangingChars",))):
            for n in names:
                v = num(wget(e, n))
                if v is not None:
                    d[key] = v
                    break
    e = ppr.find(w("spacing"))
    if e is not None:
        for n in ("before", "after", "beforeLines", "afterLines", "line"):
            v = num(wget(e, n))
            if v is not None:
                d["spacing_" + n] = v
        for n in ("beforeAutospacing", "afterAutospacing"):
            if wget(e, n) is not None:
                d["spacing_" + n] = wget(e, n) in ("1", "true", "on")
        if wget(e, "lineRule"):
            d["spacing_lineRule"] = wget(e, "lineRule")
        elif "spacing_line" in d:
            d["spacing_lineRule"] = "auto"
    e = ppr.find(w("outlineLvl"))
    if e is not None:
        d["outline_lvl"] = num(wget(e, "val"))
    for tag in ("keepNext", "keepLines", "pageBreakBefore", "widowControl", "snapToGrid",
                "contextualSpacing", "wordWrap", "autoSpaceDE", "autoSpaceDN",
                "adjustRightInd", "kinsoku", "overflowPunct", "topLinePunct", "suppressAutoHyphens"):
        e = ppr.find(w(tag))
        if e is not None:
            d[tag] = toggle(e)
    e = ppr.find(w("numPr"))
    if e is not None:
        nid = wget(e.find(w("numId")), "val")
        if nid is not None:
            d["num_id"] = nid
        il = wget(e.find(w("ilvl")), "val")
        if il is not None:
            d["num_ilvl"] = num(il)
    e = ppr.find(w("shd"))
    if e is not None and wget(e, "fill") not in (None, "auto"):
        d["shading"] = wget(e, "fill").upper()
    e = ppr.find(w("pBdr"))
    if e is not None:
        sides = []
        for b in e:
            if wget(b, "val") not in (None, "nil", "none"):
                sides.append("%s:%s/%s" % (etree.QName(b).localname, wget(b, "val"), wget(b, "sz")))
        if sides:
            d["borders"] = ",".join(sides)
    e = ppr.find(w("tabs"))
    if e is not None:
        d["tabs"] = ";".join("%s@%s" % (wget(t, "val"), wget(t, "pos")) for t in e.findall(w("tab")))
    e = ppr.find(w("textAlignment"))
    if e is not None:
        d["text_alignment"] = wget(e, "val")
    return d


def merge_ppr(base, over):
    out = dict(base)
    for grp in _PPR_GROUPS:
        if any(k in over for k in grp):
            for k in grp:
                out.pop(k, None)
    out.update(over)
    return out


def merge_rpr(base, over):
    out = dict(base)
    out.update(over)
    return out


# ---------------------------------------------------- effective formats ----
def table_first_row_on(tbl):
    look = tbl.find("w:tblPr/w:tblLook", NS) if tbl is not None else None
    if look is None:
        return True  # Word's default tblLook enables header-row formatting
    fr = wget(look, "firstRow")
    if fr is not None:
        return fr in ("1", "true", "on")
    try:
        return bool(int(wget(look, "val", "04A0"), 16) & 0x0020)
    except ValueError:
        return True


def effective_paragraph(p, ctx, tbl_style=None, run=None, cond=None):
    """Return (style_id, effective pPr dict, effective rPr dict for `run`).

    If run is None the paragraph-mark run properties are used (blank paragraphs).
    cond='firstRow' applies the table style's header-row conditional formatting.
    """
    ppr = p.find(w("pPr"))
    sid = wget(ppr.find(w("pStyle")) if ppr is not None else None, "val") or ctx.default_pstyle
    if sid not in ctx.styles:
        sid = ctx.default_pstyle
    pp = parse_ppr(ctx.def_ppr)
    rp = parse_rpr(ctx.def_rpr, ctx)
    if tbl_style:
        tpp, trp = ctx.style_props(tbl_style)
        pp, rp = merge_ppr(pp, tpp), merge_rpr(rp, trp)
        if cond:
            cpp, crp = ctx.style_props(tbl_style, cond)
            pp, rp = merge_ppr(pp, cpp), merge_rpr(rp, crp)
    spp, srp = ctx.style_props(sid)
    pp, rp = merge_ppr(pp, spp), merge_rpr(rp, srp)
    direct = parse_ppr(ppr)
    numinfo = None
    nid = direct.get("num_id", pp.get("num_id"))
    if nid not in (None, "0"):
        numinfo = ctx.num_level(nid, direct.get("num_ilvl", pp.get("num_ilvl", 0)) or 0)
        if numinfo and numinfo.get("ppr") is not None:
            pp = merge_ppr(pp, parse_ppr(numinfo["ppr"]))
    pp = merge_ppr(pp, direct)
    rpr = run.find(w("rPr")) if run is not None else (ppr.find(w("rPr")) if ppr is not None else None)
    if rpr is not None:
        rs = wget(rpr.find(w("rStyle")), "val")
        if rs:
            for st in ctx.style_chain(rs):
                rp = merge_rpr(rp, parse_rpr(st.find(w("rPr")), ctx))
        rp = merge_rpr(rp, parse_rpr(rpr, ctx))
    if pp.get("num_id") in (None, "0"):
        for k in [k for k in pp if k.startswith("num_")]:
            pp.pop(k, None)
    elif numinfo:
        pp["num_format"] = "%s %s" % (numinfo.get("numFmt"), numinfo.get("lvlText"))
    else:
        for k in [k for k in pp if k.startswith("num_")]:
            pp.pop(k, None)
    return sid, pp, rp


# ------------------------------------------------------------- walking -----
def owner_paragraph(el):
    p = el.getparent()
    while p is not None and p.tag != w("p"):
        p = p.getparent()
    return p


def runs_of(p):
    return [r for r in p.iter(w("r")) if owner_paragraph(r) is p]


def run_hidden(r):
    rpr = r.find(w("rPr"))
    if rpr is None:
        return False
    v = rpr.find(w("vanish"))
    return v is not None and toggle(v)


def run_text(r):
    if run_hidden(r):
        return ""
    parts = []
    for c in r:
        if c.tag == w("t"):
            parts.append(c.text or "")
        elif c.tag == w("tab"):
            parts.append("\t")
        elif c.tag in (w("br"), w("cr")):
            parts.append("\n")
        elif c.tag == w("noBreakHyphen"):
            parts.append("-")
        elif c.tag == w("sym"):
            parts.append("?")
    return "".join(parts)


def para_text(p):
    return "".join(run_text(r) for r in runs_of(p))


def dominant_run(p):
    best, blen = None, -1
    for r in runs_of(p):
        n = len(run_text(r).strip())
        if n > blen:
            best, blen = r, n
    return best


def has_drawing(p):
    return p.find(".//" + w("drawing")) is not None or p.find(".//" + w("pict")) is not None or \
        p.find(".//" + w("object")) is not None


def iter_blocks(container):
    """Yield top-level ('p', el) / ('tbl', el) / ('sdt_toc', el), unwrapping content controls."""
    for c in container:
        if c.tag == w("p"):
            yield "p", c
        elif c.tag == w("tbl"):
            yield "tbl", c
        elif c.tag == w("sdt"):
            gal = c.find("w:sdtPr/w:docPartObj/w:docPartGallery", NS)
            sc = c.find(w("sdtContent"))
            if gal is not None and "Table of Contents" in (wget(gal, "val") or ""):
                yield "toc", c
                continue
            if sc is not None:
                for x in iter_blocks(sc):
                    yield x
        elif c.tag in (w("customXml"), w("ins"), w("smartTag"), w("moveTo")):
            for x in iter_blocks(c):
                yield x


def table_style_id(tbl, ctx=None):
    sid = wget(tbl.find("w:tblPr/w:tblStyle", NS), "val")
    if sid is None and ctx is not None:
        sid = ctx.default_tstyle
    return sid


# --------------------------------------------------------- signatures ------
SIG_PPR_KEYS = ["align", "ind_left", "ind_leftChars", "ind_right", "ind_rightChars", "ind_firstLine",
                "ind_hanging", "ind_firstLineChars", "ind_hangingChars", "spacing_before",
                "spacing_beforeLines", "spacing_after", "spacing_afterLines", "spacing_line",
                "spacing_lineRule", "outline_lvl", "pageBreakBefore", "snapToGrid", "num_format",
                "shading", "borders"]
SIG_RPR_KEYS = ["font_ascii", "font_hAnsi", "font_eastAsia", "size_pt", "bold", "italic", "underline",
                "color", "char_spacing_pt", "scale_pct", "position_pt", "caps", "small_caps", "highlight",
                "shading", "strike", "emphasis_mark"]
# keys whose differences are "layout" rather than "typeface" (used for variant detection)
MINOR_KEYS = {"p.spacing_before", "p.spacing_beforeLines", "p.spacing_after", "p.spacing_afterLines",
              "p.ind_right", "p.ind_rightChars", "r.char_spacing_pt", "r.scale_pct", "p.snapToGrid",
              "r.position_pt", "p.ind_left", "p.ind_leftChars"}


def _norm(k, v):
    if k in ("bold", "italic", "caps", "small_caps", "strike", "snapToGrid", "pageBreakBefore"):
        return bool(v)
    if k == "underline" and v == "none":
        return None
    if k == "color" and v in ("auto", "000000"):
        return None
    if k == "highlight" and v == "none":
        return None
    if k == "emphasis_mark" and v == "none":
        return None
    if k in ("char_spacing_pt", "position_pt") and v == 0:
        return None
    if k == "scale_pct" and v == 100:
        return None
    if k == "align" and v == "left":
        return None
    if k in ("spacing_before", "spacing_after", "ind_left", "ind_right", "ind_firstLine", "ind_hanging",
             "spacing_beforeLines", "spacing_afterLines", "ind_leftChars", "ind_rightChars",
             "ind_firstLineChars", "ind_hangingChars") and v == 0:
        return None
    if k == "outline_lvl" and (v is None or v >= 9):
        return None
    return v


def sig_dict(pp, rp):
    sig = {}
    for k in SIG_PPR_KEYS:
        if k in pp:
            v = _norm(k, pp[k])
            if v not in (None, False):
                sig["p." + k] = v
    if pp.get("snapToGrid") is False:
        sig["p.snapToGrid"] = False
    if "p.spacing_line" not in sig:
        sig.pop("p.spacing_lineRule", None)
    for k in SIG_RPR_KEYS:
        if k in rp:
            v = _norm(k, rp[k])
            if v not in (None, False):
                sig["r." + k] = v
    return sig


def signature(pp, rp):
    return json.dumps(sig_dict(pp, rp), sort_keys=True, ensure_ascii=False)


def sig_diff(a, b):
    """a, b: signature strings (optionally 'prefix|json'). Return {key: (a, b)}."""
    da = json.loads(a.rsplit("|", 1)[-1]) if a else {}
    db = json.loads(b.rsplit("|", 1)[-1]) if b else {}
    return {k: (da.get(k), db.get(k)) for k in sorted(set(da) | set(db)) if da.get(k) != db.get(k)}


# ---------------------------------------------------------- describing ------
ALIGN_CN = {"left": "左对齐", "start": "左对齐", "center": "居中", "right": "右对齐", "end": "右对齐",
            "both": "两端对齐", "distribute": "分散对齐", "justify": "两端对齐",
            "thaiDistribute": "分散对齐", "lowKashida": "两端对齐", "mediumKashida": "两端对齐",
            "highKashida": "两端对齐"}


def describe_fonts(rp):
    ea = rp.get("font_eastAsia")
    asc = rp.get("font_ascii") or rp.get("font_hAnsi")
    if ea and asc and ea != asc:
        return "中文 %s / 西文 %s" % (ea, asc)
    return ea or asc or "（继承默认字体）"


def describe_run(rp):
    parts = [describe_fonts(rp), size_label(rp.get("size_pt"))]
    if rp.get("bold"):
        parts.append("加粗")
    if rp.get("italic"):
        parts.append("倾斜")
    if rp.get("underline") not in (None, "none"):
        parts.append("下划线(%s)" % rp["underline"])
    if rp.get("strike"):
        parts.append("删除线")
    if rp.get("color") not in (None, "auto", "000000"):
        parts.append("颜色 #%s" % rp["color"])
    if rp.get("highlight") not in (None, "none"):
        parts.append("突出显示 %s" % rp["highlight"])
    if rp.get("shading"):
        parts.append("底纹 #%s" % rp["shading"])
    cs = rp.get("char_spacing_pt")
    parts.append(("字间距%s %g磅" % ("加宽" if cs > 0 else "紧缩", abs(cs))) if cs else "字间距 标准")
    if rp.get("scale_pct") not in (None, 100):
        parts.append("字符缩放 %d%%" % rp["scale_pct"])
    if rp.get("position_pt"):
        parts.append("位置%s %g磅" % ("提升" if rp["position_pt"] > 0 else "降低", abs(rp["position_pt"])))
    if rp.get("kern_pt"):
        parts.append("字距调整(≥%g磅)" % rp["kern_pt"])
    if rp.get("caps"):
        parts.append("全部大写")
    if rp.get("small_caps"):
        parts.append("小型大写")
    if rp.get("vert_align") in ("superscript", "subscript"):
        parts.append("上标" if rp["vert_align"] == "superscript" else "下标")
    if rp.get("emphasis_mark") not in (None, "none"):
        parts.append("着重号")
    return "，".join(parts)


def describe_line_spacing(pp):
    line, rule = pp.get("spacing_line"), pp.get("spacing_lineRule", "auto")
    if line is None:
        return "单倍行距"
    if rule == "exact":
        return "固定值 %g 磅" % tw_pt(line)
    if rule == "atLeast":
        return "最小值 %g 磅" % tw_pt(line)
    m = round(line / 240.0, 2)
    return {1.0: "单倍行距", 1.5: "1.5 倍行距", 2.0: "2 倍行距"}.get(m, "多倍行距 %g 倍" % m)


def _space(pp, which):
    lines = pp.get("spacing_%sLines" % which)
    if lines:
        return "%g 行" % (lines / 100.0)
    if pp.get("spacing_%sAutospacing" % which):
        return "自动"
    v = pp.get("spacing_" + which)
    return "%g 磅" % tw_pt(v) if v else "0"


def _ind(pp, chars_key, tw_key, label, base_pt):
    c = pp.get(chars_key)
    if c:
        return "%s %g 字符" % (label, c / 100.0)
    v = pp.get(tw_key)
    if v:
        s = "%s %g 磅（%g 厘米" % (label, tw_pt(v), tw_cm(v))
        if base_pt:
            s += "，约 %g 字符" % round(tw_pt(v) / base_pt, 1)
        return s + "）"
    return None


def describe_paragraph(pp, base_pt=None):
    a = pp.get("align")
    parts = [ALIGN_CN.get(a, a) if a else "左对齐"]
    fl = _ind(pp, "ind_firstLineChars", "ind_firstLine", "首行缩进", base_pt)
    hg = _ind(pp, "ind_hangingChars", "ind_hanging", "悬挂缩进", base_pt)
    parts.append(hg or fl or "无首行缩进")
    for ck, tk, lb in (("ind_leftChars", "ind_left", "左缩进"), ("ind_rightChars", "ind_right", "右缩进")):
        s = _ind(pp, ck, tk, lb, base_pt)
        if s:
            parts.append(s)
    parts.append("段前 %s" % _space(pp, "before"))
    parts.append("段后 %s" % _space(pp, "after"))
    parts.append(describe_line_spacing(pp))
    if pp.get("snapToGrid") is False:
        parts.append("不对齐网格")
    if pp.get("outline_lvl") is not None and pp["outline_lvl"] < 9:
        parts.append("大纲级别 %d" % (pp["outline_lvl"] + 1))
    if pp.get("num_format"):
        parts.append("自动编号 %s" % pp["num_format"])
    if pp.get("pageBreakBefore"):
        parts.append("段前分页")
    if pp.get("keepNext"):
        parts.append("与下段同页")
    if pp.get("shading"):
        parts.append("段落底纹 #%s" % pp["shading"])
    if pp.get("borders"):
        parts.append("段落边框 %s" % pp["borders"])
    return "，".join(parts)


# ------------------------------------------------------------ cleaning -----
_STRIP_TAGS = ("rPrChange", "pPrChange", "sectPr", "ins", "del", "moveFrom", "moveTo",
               "tblPrChange", "tcPrChange", "trPrChange", "cnfStyle", "numberingChange")


def clean_xml(el, drop=()):
    """Deep-copy a property element, strip revision marks / rsids, return XML string or None."""
    if el is None:
        return None
    el = copy.deepcopy(el)
    for tag in list(_STRIP_TAGS) + list(drop):
        for x in el.findall(".//" + w(tag)):
            x.getparent().remove(x)
    for x in el.iter():
        for a in list(x.attrib):
            if etree.QName(a).localname.startswith("rsid"):
                del x.attrib[a]
    if len(el) == 0 and not el.attrib:
        return None
    return etree.tostring(el, encoding="unicode")


def one_line(s, n=None):
    """Make a sample safe for Markdown tables / YAML: single line, no control chars."""
    s = re.sub(r"[\x00-\x1f\x7f]+", " ", s or "")
    s = re.sub(r"\s+", " ", s).strip()
    if n and len(s) > n:
        s = s[:n] + "…"
    return s


def write_json_atomic(path, data):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)


def run_cli(main):
    """Run a script main() turning DocxError / unexpected errors into stable exit codes."""
    import sys
    try:
        main()
    except DocxError as e:
        sys.stderr.write("错误[%s]: %s\n" % (e.code, e.message))
        sys.exit(2)
    except KeyboardInterrupt:
        sys.exit(130)
    except Exception as e:  # noqa
        import traceback
        traceback.print_exc()
        sys.stderr.write("错误[INTERNAL]: 处理时发生意外错误（%s: %s）。请保留原文件以便排查。\n" % (type(e).__name__, e))
        sys.exit(3)
