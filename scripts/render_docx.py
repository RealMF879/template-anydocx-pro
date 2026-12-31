# -*- coding: utf-8 -*-
"""Render a Markdown-like content file into a .docx that reproduces the captured template
(page setup, styles, header/footer, numbering and per-role formatting), then verify it.

Usage:
    python3 render_docx.py content.md -o output.docx [--header 文字] [--footer 文字]
                           [--no-auto-blank] [--strict] [--list-roles]

Content syntax (one non-empty line = one paragraph):
    [[role]] text          explicit role (see --list-roles)
    # / ## / ### ...       heading roles that have a Markdown shortcut
    - text                 list role (if the template has one)
    plain text             body
    **text**               in-paragraph emphasis (original emphasis format, else bold)
    <br>                   line break inside a paragraph
    [[blank]]              empty paragraph            [[pagebreak]]   page break
    [[header]] text        replace header text        [[footer]] text replace footer text
    ![caption](img.png)    picture (fit to text width); optional {width=8cm} after it
    | a | b |              table (first row = header; |---| separator row optional)
    \\* \\# \\[ \\| \\-     literal characters;  lines starting with <!-- are ignored
Exit codes: 0 ok (warnings on stderr), 1 warnings with --strict / verification failed, 2 input error.
"""
import argparse
import json
import os
import re
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

try:
    from lxml import etree
    import docx  # noqa: F401  python-docx
except ImportError as _e:  # pragma: no cover
    sys.stderr.write("错误[MISSING_DEPENDENCY]: 缺少 Python 依赖（%s）。请先运行：pip install python-docx lxml\n" % _e)
    sys.exit(2)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
RENDERER_VERSION = "2.0.0"
ILLEGAL_XML = re.compile(u"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
ESCAPES = {"\\\\": u"\ue000", "\\*": u"\ue001", "\\#": u"\ue002", "\\[": u"\ue003", "\\|": u"\ue004",
           "\\-": u"\ue005", "\\]": u"\ue006", "\\!": u"\ue007", "\\<": u"\ue008"}
UNESCAPE = {v: k[1] for k, v in ESCAPES.items()}
NUM_PREFIX = re.compile(r"^\s*(第[一二三四五六七八九十百零〇\d]+[章节条部分篇编]\s*|[一二三四五六七八九十百]+[、.．]\s*|"
                        r"[（(][一二三四五六七八九十百\d]+[）)]\s*|\d+(\.\d+)+[、.．]?\s*|\d+[、.．)）]\s*|"
                        r"[①-⑳]\s*|[•·●○■□◆◇▪\-–]\s+)")
# CT_PPr child order: numPr must come before these elements
AFTER_NUMPR = {"suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
               "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
               "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
               "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
               "sectPr", "pPrChange"}
PARSER = etree.XMLParser(resolve_entities=False, no_network=True)


class RenderError(Exception):
    pass


def w(tag):
    return "{%s}%s" % (W_NS, tag)


def from_xml(s):
    return etree.fromstring(s, PARSER) if s else None


def escape_line(s):
    for k, v in ESCAPES.items():
        s = s.replace(k, v)
    return s


def unescape(s):
    for k, v in UNESCAPE.items():
        s = s.replace(k, v)
    return s


def clean_text(s):
    return ILLEGAL_XML.sub("", s)


def disp_width(s):
    return sum(2 if ord(c) > 0x2E80 else 1 for c in s)


def read_text(path):
    with open(path, "rb") as f:
        data = f.read()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return data.decode(enc).replace("\r\n", "\n").replace("\r", "\n")
        except UnicodeDecodeError:
            continue
    raise RenderError("内容文件编码无法识别，请保存为 UTF-8：%s" % path)


class Renderer(object):
    def __init__(self, template, roles_path, auto_blank=True, base_dir="."):
        from docx import Document
        for pth, what in ((template, "模板文件"), (roles_path, "角色配置")):
            if not os.path.isfile(pth):
                raise RenderError("找不到%s：%s（模板 skill 可能不完整，请重新生成）" % (what, pth))
        self.doc = Document(template)
        with open(roles_path, encoding="utf-8") as f:
            self.cfg = json.load(f)
        self.all_roles = {r["name"]: r for r in self.cfg["roles"]}
        self.roles = {n: r for n, r in self.all_roles.items() if not r.get("exclude") and not r.get("is_figure")}
        if not self.roles:
            raise RenderError("模板中没有可用的段落角色。")
        self.alias = {}
        for r in self.roles.values():
            for al in r.get("aliases") or []:
                self.alias[al] = r["name"]
        self.md = {}
        for r in self.cfg["roles"]:
            if r["name"] in self.roles and r.get("md") and r["md"] != "none":
                self.md.setdefault(r["md"], r["name"])
        self.auto_blank = auto_blank
        self.base_dir = base_dir
        self.body = self.doc.element.body
        self.sectPr = self.body.find(w("sectPr"))
        self.default_role = "body" if "body" in self.roles else next(
            r["name"] for r in self.cfg["roles"] if r["name"] in self.roles)
        self.warnings = []
        self.written = []  # (paragraph element, role name, plain run element or None)
        self.last_role = None
        self.list_started = set()
        self.cur_num = {}
        self.title_text = None

    def warn(self, msg):
        if msg not in self.warnings:
            self.warnings.append(msg)

    # ---------------------------------------------------------- low level --
    def _insert(self, el):
        if self.sectPr is not None:
            self.sectPr.addprevious(el)
        else:
            self.body.append(el)
        return el

    def _run(self, text, rpr_xml):
        r = etree.Element(w("r"))
        rpr = from_xml(rpr_xml)
        if rpr is not None:
            r.append(rpr)
        for part in re.split(r"(<br\s*/?>|\t)", text):
            if re.match(r"^<br\s*/?>$", part):
                etree.SubElement(r, w("br"))
            elif part == "\t":
                etree.SubElement(r, w("tab"))
            elif part:
                t = etree.SubElement(r, w("t"))
                t.text = clean_text(unescape(part))
                t.set("{%s}space" % XML_NS, "preserve")
        return r

    def _emph_rpr(self, role):
        if role.get("emph_rpr_xml"):
            return role["emph_rpr_xml"]
        rpr = from_xml(role.get("rpr_xml")) if role.get("rpr_xml") else etree.Element(w("rPr"))
        if rpr.find(w("b")) is None:
            b = etree.Element(w("b"))
            anchor = None
            for tag in ("rStyle", "rFonts"):  # CT_RPr order: rStyle, rFonts, b, ...
                if rpr.find(w(tag)) is not None:
                    anchor = rpr.find(w(tag))
            if anchor is not None:
                anchor.addnext(b)
            else:
                rpr.insert(0, b)
        return etree.tostring(rpr, encoding="unicode")

    def make_paragraph(self, role, text, ppr_xml=None):
        p = etree.Element(w("p"))
        ppr = from_xml(ppr_xml if ppr_xml is not None else role.get("ppr_xml"))
        if ppr is not None:
            p.append(ppr)
        plain = None
        segs = re.split(r"\*\*(.+?)\*\*", text)
        for i, seg in enumerate(segs):
            if not seg:
                continue
            r = self._run(seg, self._emph_rpr(role) if i % 2 else role.get("rpr_xml"))
            p.append(r)
            if not i % 2 and plain is None and seg.strip():
                plain = r
        if "**" in re.sub(r"\*\*(.+?)\*\*", "", text):
            self.warn("有未配对的 ** 标记，已按普通文字输出（如需输出星号请写 \\*）")
        return p, plain

    # ---------------------------------------------------------- numbering --
    def _restart_numbering(self, role, ppr, reuse_id=None):
        """Give a new, separate list its own numbering instance starting again at 1
        (or attach `reuse_id` — the instance of the list currently being continued)."""
        num_id, ilvl = role.get("num_id"), role.get("num_ilvl") or 0
        if reuse_id is not None:
            self._apply_num(ppr, ilvl, reuse_id)
            return reuse_id
        try:
            numbering = self.doc.part.numbering_part.element
        except Exception:
            return None
        src = None
        for n in numbering.findall(w("num")):
            if n.get(w("numId")) == str(num_id):
                src = n
        if src is None or src.find(w("abstractNumId")) is None:
            return None
        abs_id = src.find(w("abstractNumId")).get(w("val"))
        start = "1"
        for an in numbering.findall(w("abstractNum")):
            if an.get(w("abstractNumId")) == abs_id:
                for lvl in an.findall(w("lvl")):
                    if lvl.get(w("ilvl")) == str(ilvl) and lvl.find(w("start")) is not None:
                        start = lvl.find(w("start")).get(w("val"))
        ids = [int(n.get(w("numId"))) for n in numbering.findall(w("num")) if (n.get(w("numId")) or "").isdigit()]
        new_id = str(max(ids + [0]) + 1)
        new = etree.Element(w("num"))
        new.set(w("numId"), new_id)
        etree.SubElement(new, w("abstractNumId")).set(w("val"), abs_id)
        ov = etree.SubElement(new, w("lvlOverride"))
        ov.set(w("ilvl"), str(ilvl))
        etree.SubElement(ov, w("startOverride")).set(w("val"), start)
        cleanup = numbering.find(w("numIdMacAtCleanup"))
        (cleanup.addprevious(new) if cleanup is not None else numbering.append(new))
        self._apply_num(ppr, ilvl, new_id)
        return new_id

    @staticmethod
    def _apply_num(ppr, ilvl, num_id):
        numpr = ppr.find(w("numPr"))
        if numpr is None:
            numpr = etree.Element(w("numPr"))
            etree.SubElement(numpr, w("ilvl")).set(w("val"), str(ilvl))
            etree.SubElement(numpr, w("numId"))
            nxt = next((c for c in ppr if etree.QName(c).localname in AFTER_NUMPR), None)
            (nxt.addprevious(numpr) if nxt is not None else ppr.append(numpr))
        nid = numpr.find(w("numId"))
        if nid is None:
            nid = etree.SubElement(numpr, w("numId"))
        nid.set(w("val"), str(num_id))

    # --------------------------------------------------------- blocks ------
    def resolve(self, name):
        if name in self.roles:
            return self.roles[name]
        if name in self.alias:
            return self.roles[self.alias[name]]
        base = re.sub(r"_\d+$", "", name)
        if base in self.roles:
            return self.roles[base]
        if name in self.all_roles:
            self.warn("角色 [[%s]] 在此模板中不可直接书写（如目录条目），已按 %s 处理" % (name, self.default_role))
        else:
            self.warn("未知角色 [[%s]]，已按 %s 处理。可用角色：%s" % (name, self.default_role, "、".join(sorted(self.roles))))
        return self.roles[self.default_role]

    def paragraph(self, role_name, text):
        role = self.resolve(role_name)
        numbered = role.get("auto_number") and (role.get("num_fmt") or "") != "none"
        if numbered:
            stripped = NUM_PREFIX.sub("", text, count=1)
            if stripped != text and stripped.strip():
                text = stripped
        p, plain = self.make_paragraph(role, text)
        is_list = numbered and not re.match(r"^heading\d", role["name"]) and role.get("num_fmt") not in (None, "bullet", "none")
        if is_list:
            restart = role["name"] in self.list_started and self.last_role != role["name"]
            reuse = self.cur_num.get(role["name"]) if not restart else None
            if restart or reuse is not None:
                ppr = p.find(w("pPr"))
                if ppr is None:
                    ppr = etree.Element(w("pPr"))
                    p.insert(0, ppr)
                nid = self._restart_numbering(role, ppr, reuse_id=reuse)
                if nid is not None:
                    self.cur_num[role["name"]] = nid
            self.list_started.add(role["name"])
        self._insert(p)
        self.written.append((p, role["name"], plain))
        if role["name"] == "title" and self.title_text is None:
            self.title_text = unescape(re.sub(r"\*\*|<br\s*/?>", "", text))
        self.last_role = role["name"]
        if self.auto_blank:
            for _ in range(int(role.get("blank_after") or 0)):
                self.blank(role, reset=False)

    def blank(self, role=None, reset=True):
        p = etree.Element(w("p"))
        src = role.get("blank_ppr_xml") if role is not None else None
        if src is None:
            src = next((r["blank_ppr_xml"] for r in self.cfg["roles"] if r.get("blank_ppr_xml")), None)
        if src is None:
            src = self.roles[self.default_role].get("ppr_xml")
        ppr = from_xml(src)
        if ppr is not None:
            for tag in ("numPr", "pageBreakBefore", "outlineLvl"):
                x = ppr.find(w(tag))
                if x is not None:
                    ppr.remove(x)
            p.append(ppr)
        self._insert(p)
        if reset:
            self.last_role = None

    def pagebreak(self):
        p = etree.Element(w("p"))
        etree.SubElement(etree.SubElement(p, w("r")), w("br")).set(w("type"), "page")
        self._insert(p)
        self.last_role = None

    def image(self, path, caption, width_cm=None):
        from docx.shared import Cm, Emu
        if re.match(r"^(https?|ftp)://", path, re.I):
            self.warn("不支持网络图片，请先下载到本地：%s" % path)
            self.paragraph(self.default_role, "[图片：%s]" % path)
            return
        full = path if os.path.isabs(path) else os.path.join(self.base_dir, path)
        if not os.path.isfile(full):
            self.warn("找不到图片文件：%s（已插入占位文字）" % path)
            self.paragraph(self.default_role, "[图片缺失：%s]" % path)
            return
        role = self.all_roles.get("figure")
        ppr_xml = role.get("ppr_xml") if role else '<w:pPr xmlns:w="%s"><w:jc w:val="center"/></w:pPr>' % W_NS
        para = self.doc.add_paragraph()  # python-docx places it before the final sectPr
        ppr = from_xml(ppr_xml)
        if ppr is not None:
            for tag in ("numPr", "outlineLvl"):
                x = ppr.find(w(tag))
                if x is not None:
                    ppr.remove(x)
            ind = ppr.find(w("ind"))
            if ind is not None:
                ppr.remove(ind)  # a first-line indent would push the picture off-centre
            para._p.insert(0, ppr)
        try:
            pic = para.add_run().add_picture(full)
        except Exception as e:
            para._p.getparent().remove(para._p)
            self.warn("无法插入图片 %s（%s）。支持 PNG/JPG/GIF/BMP/TIFF。" % (path, type(e).__name__))
            self.paragraph(self.default_role, "[图片无法插入：%s]" % path)
            return
        sec = self.doc.sections[-1]
        max_w = sec.page_width - sec.left_margin - sec.right_margin
        target = Cm(width_cm) if width_cm else None
        if target is None or target > max_w:
            target = min(pic.width, max_w)
        ratio = target / float(pic.width)
        pic.width, pic.height = Emu(int(target)), Emu(int(pic.height * ratio))
        self.last_role = None
        if caption:
            self.paragraph("caption" if "caption" in self.roles else self.default_role, caption)

    def table(self, rows):
        tcfg = (self.cfg.get("tables") or [None])[0] or {}
        ncols = max(len(r) for r in rows)
        rows = [r + [""] * (ncols - len(r)) for r in rows]
        tbl = etree.Element(w("tbl"))
        if tcfg.get("tblPr_xml"):
            tblpr = from_xml(tcfg["tblPr_xml"])
            for tag in ("tblW", "tblLayout"):
                x = tblpr.find(w(tag))
                if x is not None:
                    tblpr.remove(x)
        else:
            tblpr = from_xml('<w:tblPr xmlns:w="%s"><w:jc w:val="center"/><w:tblBorders>%s</w:tblBorders></w:tblPr>' % (
                W_NS, "".join('<w:%s w:val="single" w:sz="4" w:space="0" w:color="000000"/>' % s
                              for s in ("top", "left", "bottom", "right", "insideH", "insideV"))))
        sec = self.doc.sections[-1]
        text_w = int((sec.page_width - sec.left_margin - sec.right_margin) / 635)
        total = min(tcfg.get("total_width_twips") or text_w, text_w)
        orig = tcfg.get("col_widths_twips") or []
        if len(orig) == ncols and sum(orig) > 0:
            widths = [int(total * c / float(sum(orig))) for c in orig]
        else:
            need = [max(4, max(disp_width(r[i]) for r in rows)) for i in range(ncols)]
            need = [min(n, 40) for n in need]
            widths = [int(total * n / float(sum(need))) for n in need]
        tw = etree.Element(w("tblW"))
        tw.set(w("w"), str(sum(widths)))
        tw.set(w("type"), "dxa")
        anchor = tblpr.find(w("tblpPr")) if tblpr.find(w("tblpPr")) is not None else tblpr.find(w("tblStyle"))
        if tblpr.find(w("tblOverlap")) is not None:
            anchor = tblpr.find(w("tblOverlap"))
        if tblpr.find(w("bidiVisual")) is not None:
            anchor = tblpr.find(w("bidiVisual"))
        if tblpr.find(w("tblStyleRowBandSize")) is not None:
            anchor = tblpr.find(w("tblStyleRowBandSize"))
        if tblpr.find(w("tblStyleColBandSize")) is not None:
            anchor = tblpr.find(w("tblStyleColBandSize"))
        (anchor.addnext(tw) if anchor is not None else tblpr.insert(0, tw))
        tbl.append(tblpr)
        grid = etree.SubElement(tbl, w("tblGrid"))
        for cw in widths:
            etree.SubElement(grid, w("gridCol")).set(w("w"), str(cw))
        body_role = self.roles[self.default_role]
        for ri, row in enumerate(rows):
            spec = tcfg.get("header" if ri == 0 else "body") or {}
            tr = etree.SubElement(tbl, w("tr"))
            trpr = from_xml(spec.get("trPr_xml"))
            if trpr is not None:
                tr.append(trpr)
            for ci in range(ncols):
                tc = etree.SubElement(tr, w("tc"))
                tcpr = from_xml(spec.get("tcPr_xml")) if spec.get("tcPr_xml") else etree.Element(w("tcPr"))
                tcw = etree.Element(w("tcW"))
                tcw.set(w("w"), str(widths[ci]))
                tcw.set(w("type"), "dxa")
                tcpr.insert(0, tcw)
                tc.append(tcpr)
                cell_role = {"ppr_xml": spec.get("ppr_xml"), "rpr_xml": spec.get("rpr_xml")} if spec else \
                    {"ppr_xml": None, "rpr_xml": body_role.get("rpr_xml"),
                     "emph_rpr_xml": None}
                p, _ = self.make_paragraph(cell_role, row[ci].strip())
                tc.append(p)
        self._insert(tbl)
        self.last_role = None

    # -------------------------------------------------------- header/footer -
    def replace_hf(self, kind, text):
        sec = self.doc.sections[-1]
        parts = [sec.header, sec.first_page_header, sec.even_page_header] if kind == "header" else \
            [sec.footer, sec.first_page_footer, sec.even_page_footer]
        done = False
        for hf in parts:
            if hf.is_linked_to_previous:
                continue
            for p in hf._element.iter(w("p")):
                if p.find(".//" + w("fldChar")) is not None or p.find(".//" + w("fldSimple")) is not None:
                    continue
                truns = [r for r in p.iter(w("r")) if r.find(w("t")) is not None]
                if not truns or not "".join(t.text or "" for r in truns for t in r.findall(w("t"))).strip():
                    continue
                first = True
                for r in truns:
                    for t in r.findall(w("t")):
                        t.text = clean_text(unescape(text)) if first else ""
                        t.set("{%s}space" % XML_NS, "preserve")
                        first = False
                done = True
                break
        if not done:
            self.warn("模板%s中没有可替换的文字，[[%s]] 已忽略" % ("页眉" if kind == "header" else "页脚", kind))

    # ------------------------------------------------------------ parse ----
    def render(self, content):
        lines = content.split("\n")
        i = 0
        while i < len(lines):
            raw = lines[i].rstrip()
            i += 1
            s = escape_line(raw.strip())
            if not s or s.startswith("<!--"):
                continue
            if s.startswith("|"):
                block = [s]
                while i < len(lines) and lines[i].strip().startswith("|"):
                    block.append(escape_line(lines[i].strip()))
                    i += 1
                cells = []
                for r in block:
                    parts = [c.strip() for c in r.strip().strip("|").split("|")]
                    if all(re.match(r"^:?-{2,}:?$", c) for c in parts if c) and any(parts):
                        continue
                    cells.append(parts)
                if cells:
                    self.table(cells)
                continue
            m = re.match(r"^!\[(.*?)\]\((.+?)\)(\{width=([\d.]+)cm\})?$", s)
            if m:
                self.image(unescape(m.group(2)).strip(), m.group(1).strip(), float(m.group(4)) if m.group(4) else None)
                continue
            m = re.match(r"^\[\[([A-Za-z][\w-]*)\]\]\s?(.*)$", s)
            if m:
                name, text = m.group(1).lower(), m.group(2)
                if name == "blank":
                    self.blank()
                elif name == "pagebreak":
                    self.pagebreak()
                elif name in ("header", "footer"):
                    self.replace_hf(name, text)
                elif not text.strip():
                    self.warn("[[%s]] 后面没有文字，已跳过（空行请用 [[blank]]）" % name)
                else:
                    self.paragraph(name, text)
                continue
            m = re.match(r"^(#{1,9})\s+(.*)$", s)
            if m:
                if m.group(1) in self.md:
                    self.paragraph(self.md[m.group(1)], m.group(2))
                else:
                    self.warn("模板没有与 %s 对应的标题角色，相关行已按正文输出" % m.group(1))
                    self.paragraph(self.default_role, m.group(2))
                continue
            m = re.match(r"^[-*+]\s+(.*)$", s)
            if m and "-" in self.md:
                self.paragraph(self.md["-"], m.group(1))
                continue
            self.paragraph(self.default_role, s)
        if not self.written and self.body.find(w("tbl")) is None:
            raise RenderError("内容为空：没有任何可输出的段落。")

    # ----------------------------------------------------------- verify ----
    def verify(self, path):
        """Re-open the saved file and confirm each paragraph carries its role's exact formatting."""
        try:
            from docx_fmt_lib import DocxPackage, FormatContext, effective_paragraph, signature, sig_diff
        except ImportError:
            return []
        pkg = DocxPackage(path)
        ctx = FormatContext(pkg)
        problems = []
        paras = [p for p in pkg.doc.find(w("body")) if p.tag == w("p")]
        # map written paragraphs (by position among top-level paragraphs)
        top = [p for p in self.body if p.tag == w("p")]
        pos = {id(p): k for k, p in enumerate(top)}
        for p_el, rname, plain in self.written:
            k = pos.get(id(p_el))
            if k is None or k >= len(paras) or plain is None:
                continue
            sp = paras[k]
            pr = top[k]
            run_idx = list(pr.iter(w("r"))).index(plain)
            runs = list(sp.iter(w("r")))
            _, pp, rp = effective_paragraph(sp, ctx, run=runs[run_idx] if run_idx < len(runs) else None)
            exp = self.roles[rname].get("signature")
            if exp is None:
                continue
            got = signature(pp, rp)
            if got != exp.rsplit("|", 1)[-1]:
                d = sig_diff(exp, got)
                problems.append("第 %d 段（%s）与模板格式不一致：%s" % (k + 1, rname, "；".join(
                    "%s 期望 %s 实际 %s" % (key, a, b) for key, (a, b) in d.items())))
        return problems

    def save(self, out):
        cp = self.doc.core_properties
        cp.title = (self.title_text or "")[:200]
        cp.author = ""
        cp.last_modified_by = ""
        cp.comments = ""
        cp.revision = 1
        import datetime
        now = datetime.datetime.now().replace(microsecond=0)
        cp.created = now
        cp.modified = now
        d = os.path.dirname(os.path.abspath(out))
        os.makedirs(d, exist_ok=True)
        fd, tmp = tempfile.mkstemp(suffix=".docx", dir=d)
        os.close(fd)
        try:
            self.doc.save(tmp)
            from docx import Document
            Document(tmp)  # must re-open cleanly
            os.replace(tmp, out)
        except PermissionError:
            raise RenderError("无法写入 %s：文件可能正在 Word/WPS 中打开，请关闭后重试或换一个文件名。" % out)
        finally:
            if os.path.exists(tmp):
                os.remove(tmp)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("content", nargs="?", help="Markdown-like content file (UTF-8)")
    ap.add_argument("-o", "--output")
    ap.add_argument("--template", default=os.path.join(HERE, "..", "assets", "template.docx"))
    ap.add_argument("--roles", default=os.path.join(HERE, "..", "assets", "roles.json"))
    ap.add_argument("--header", help="replace the header text")
    ap.add_argument("--footer", help="replace the footer text (fields such as page numbers are kept)")
    ap.add_argument("--no-auto-blank", action="store_true",
                    help="do not insert the blank lines the original used after some roles")
    ap.add_argument("--strict", action="store_true", help="exit 1 if there are any warnings")
    ap.add_argument("--no-verify", action="store_true")
    ap.add_argument("--list-roles", action="store_true", help="print the writable roles and exit")
    ap.add_argument("--allow-placeholders", action="store_true", help="(pro) accept 【待补充】 placeholders")
    ap.add_argument("--skip-style-check", action="store_true", help="(pro) do not run style_lint before rendering")
    a = ap.parse_args()

    if a.list_roles:
        with open(a.roles, encoding="utf-8") as f:
            cfg = json.load(f)
        for r in cfg["roles"]:
            if r.get("exclude") or r.get("is_figure"):
                continue
            print("[[%s]]%s  %s：%s；%s" % (r["name"], ("  或 %s" % r["md"]) if r.get("md") else "", r.get("label", ""),
                                         r.get("font_summary", ""), r.get("paragraph_summary", "")))
        return 0
    if not a.content or not a.output:
        ap.error("需要内容文件和 -o 输出路径")
    if not os.path.isfile(a.content):
        raise RenderError("找不到内容文件：%s" % a.content)
    out = a.output if a.output.lower().endswith(".docx") else a.output + ".docx"
    profile_path = os.path.join(os.path.dirname(os.path.abspath(a.roles)), "style_profile.json")
    if not a.skip_style_check and os.path.isfile(profile_path) and os.path.isfile(os.path.join(HERE, "style_lint.py")):
        from style_lint import lint
        with open(profile_path, encoding="utf-8") as f:
            profile = json.load(f)
        with open(a.roles, encoding="utf-8") as f:
            roles_cfg = json.load(f)
        errs = [x for x in lint(a.content, profile, roles_cfg, a.allow_placeholders) if x["level"] == "ERROR"]
        if errs:
            for x in errs:
                sys.stderr.write("风格错误：第%s行 %s\n" % (x["line"] or "-", x["message"]))
            raise RenderError("内容未通过风格检查（%d 个错误），未生成文档。请修改后重试；"
                              "用户同意保留占位符时可加 --allow-placeholders。" % len(errs))
    r = Renderer(a.template, a.roles, auto_blank=not a.no_auto_blank,
                 base_dir=os.path.dirname(os.path.abspath(a.content)))
    r.render(read_text(a.content))
    if a.header is not None:
        r.replace_hf("header", a.header)
    if a.footer is not None:
        r.replace_hf("footer", a.footer)
    r.save(out)
    problems = [] if a.no_verify else r.verify(out)
    for msg in r.warnings:
        sys.stderr.write("警告：%s\n" % msg)
    for msg in problems:
        sys.stderr.write("校验失败：%s\n" % msg)
    print("已生成：%s（%d 个段落%s）" % (os.path.abspath(out), len(r.written),
                                    "，格式校验通过" if not problems and not a.no_verify else ""))
    if problems or (a.strict and r.warnings):
        return 1
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main() or 0)
    except RenderError as e:
        sys.stderr.write("错误[RENDER]: %s\n" % e)
        sys.exit(2)
    except Exception as e:  # noqa
        try:
            from docx_fmt_lib import DocxError
            if isinstance(e, DocxError):
                sys.stderr.write("错误[%s]: %s\n" % (e.code, e.message))
                sys.exit(2)
        except ImportError:
            pass
        import traceback
        traceback.print_exc()
        sys.stderr.write("错误[INTERNAL]: 生成文档时发生意外错误（%s: %s）\n" % (type(e).__name__, e))
        sys.exit(3)
