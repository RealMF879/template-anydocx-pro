# -*- coding: utf-8 -*-
"""Parse a Word document and extract every layout detail into spec.json + report.md.

Usage:
    python3 extract_format.py <input.docx|.dotx|.docm|.doc|.wps|.rtf|.odt> -o <work_dir> [--json]

Outputs in <work_dir>:
    source.docx   copy of the analysed document (converted if needed)
    spec.json     machine-readable spec (page/sections, header/footer, roles with raw
                  pPr/rPr XML exemplars, tables, warnings). Change roles with edit_roles.py.
    report.md     human-readable Chinese format report
Exit codes: 0 ok, 2 user-facing input problem (message on stderr), 3 internal error.
"""
import argparse
import collections
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_fmt_lib import (ALIGN_CN, LIB_VERSION, MINOR_KEYS, NS, DocxError, DocxPackage,  # noqa: E402
                          FormatContext, check_input_file, clean_xml, describe_paragraph, describe_run,
                          dominant_run, effective_paragraph, has_drawing, iter_blocks, merge_rpr, num,
                          one_line, para_text, parse_rpr, run_cli, run_text, runs_of, sig_dict, signature,
                          size_label, table_first_row_on, table_style_id, tw_cm, tw_pt, w, wget,
                          write_json_atomic)
from lxml import etree  # noqa: E402

CN_NUM = "一二三四五六七八九十百零〇"
HEADING_PATTERNS = [
    (re.compile(r"^第[%s\d]+[章篇部编]" % CN_NUM), 1),
    (re.compile(r"^[%s]+[、．.]" % CN_NUM), 1),
    (re.compile(r"^[（(][%s]+[）)]" % CN_NUM), 2),
    (re.compile(r"^第[%s\d]+节" % CN_NUM), 2),
    (re.compile(r"^\d+\.\d+\.\d+(?![\.\d])\s*\S"), 3),
    (re.compile(r"^\d+\.\d+(?![\.\d])\s*\S"), 2),
    (re.compile(r"^\d+[、．.](?!\d)"), 3),
    (re.compile(r"^[（(]\d+[）)]"), 4),
]
STYLE_HEADING = re.compile(r"^(heading|标题)\s*(\d)$", re.I)
STYLE_TOC = re.compile(r"^(toc|目录)\s*\d*$", re.I)
DOC_NUMBER = re.compile(r"[〔\[［(（]\s*\d{4}\s*[〕\]］)）]\s*\d+\s*号")
ROLE_LABELS = {"title": "文档标题", "subtitle": "副标题/作者信息", "body": "正文", "caption": "图表题注",
               "list_item": "列表项", "signature": "落款/右对齐段", "figure": "图片段落",
               "red_header": "红头（发文机关标志）", "doc_number": "发文字号", "toc": "目录条目"}
for _i in range(1, 10):
    ROLE_LABELS["heading%d" % _i] = "%s级标题" % "一二三四五六七八九"[_i - 1]
COMMON_FONTS = {
    "宋体", "新宋体", "黑体", "仿宋", "楷体", "微软雅黑", "等线", "等线 Light", "幼圆", "隶书", "华文宋体", "华文仿宋",
    "华文楷体", "华文黑体", "华文中宋", "SimSun", "NSimSun", "SimHei", "FangSong", "KaiTi", "Microsoft YaHei",
    "DengXian", "DengXian Light", "Times New Roman", "Arial", "Calibri", "Calibri Light", "Cambria", "Cambria Math",
    "Georgia", "Verdana", "Tahoma", "Courier New", "Segoe UI", "Helvetica", "PingFang SC", "Songti SC", "Heiti SC",
    "STSong", "STKaiti", "STFangsong", "STHeiti", "Aptos", "Aptos Display", "Symbol", "Wingdings"}


# ------------------------------------------------------------ input -------
def ensure_docx(path, work):
    """Copy/convert the input to <work>/source.docx. Returns (path, note)."""
    os.makedirs(work, exist_ok=True)
    dst = os.path.join(work, "source.docx")
    ext = os.path.splitext(path)[1].lower()
    if not os.path.isfile(path):
        raise DocxError("NOT_FOUND", "找不到文件：%s" % path)
    with open(path, "rb") as f:
        head = f.read(8)
    if ext in (".docx", ".docm", ".dotx", ".dotm") or head.startswith(b"PK"):
        check_input_file(path)
        if os.path.abspath(path) != os.path.abspath(dst):
            shutil.copyfile(path, dst)
        return dst, None
    if ext in (".doc", ".dot", ".rtf", ".wps", ".odt", ".wpt") or head.startswith(b"\xd0\xcf\x11\xe0") or head.startswith(b"{\\rtf"):
        tmpdir = tempfile.mkdtemp(prefix="docxconv_")
        try:
            cands = []
            for exe in ("soffice", "libreoffice"):
                if shutil.which(exe):
                    cands.append([exe, "--headless", "--norestore", "--convert-to", "docx", "--outdir", tmpdir, path])
            if shutil.which("textutil") and ext in (".doc", ".rtf"):
                cands.append(["textutil", "-convert", "docx", "-output", os.path.join(tmpdir, "out.docx"), path])
            for cmd in cands:
                try:
                    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=120)
                except (subprocess.SubprocessError, OSError):
                    continue
                outs = [f for f in os.listdir(tmpdir) if f.lower().endswith(".docx")]
                if outs:
                    shutil.move(os.path.join(tmpdir, outs[0]), dst)
                    check_input_file(dst)
                    return dst, ("输入是 %s 格式，已用 %s 自动转换为 .docx。转换可能丢失部分格式（尤其是 textutil），"
                                 "最可靠的做法是在 Word/WPS 中“另存为 .docx”后重新解析。" % (ext or "旧版", cmd[0]))
        finally:
            shutil.rmtree(tmpdir, ignore_errors=True)
        if head.startswith(b"\xd0\xcf\x11\xe0"):
            raise DocxError("ENCRYPTED_OR_LEGACY", "这是旧版 .doc（或加了打开密码的文档），本机没有可用的转换工具。"
                                                   "请在 Word/WPS 中取消密码并“另存为 .docx”后重试。")
        raise DocxError("CONVERT_FAILED", "无法转换 %s 文件，请在 Word/WPS 中另存为 .docx 后重试。" % ext)
    if ext == ".pdf" or head.startswith(b"%PDF"):
        raise DocxError("PDF", "PDF 无法可靠还原 Word 排版，请提供原始 .docx 文件。")
    raise DocxError("UNSUPPORTED", "不支持的文件类型：%s。请提供 Word 文档（.docx）。" % (ext or "无扩展名"))


# ----------------------------------------------------------- sections ------
PAPERS = {(11906, 16838): "A4", (11907, 16839): "A4", (10319, 14571): "B5(JIS)", (9978, 14173): "B5(ISO)",
          (16838, 23811): "A3", (16839, 23814): "A3", (12240, 15840): "Letter", (12240, 20160): "Legal",
          (8391, 11906): "A5", (10433, 14742): "16开", (11622, 16443): "大16开", (14742, 20809): "8开"}


def paper_name(wd, ht):
    a, b = sorted((wd, ht))
    for (x, y), n in PAPERS.items():
        if abs(a - x) <= 30 and abs(b - y) <= 30:
            return n
    return "自定义"


def parse_section(sp, pkg, ctx):
    d = {}
    pg = sp.find(w("pgSz"))
    wd = num(wget(pg, "w")) or 11906
    ht = num(wget(pg, "h")) or 16838
    d["page_width_cm"], d["page_height_cm"] = tw_cm(wd), tw_cm(ht)
    d["orientation"] = "横向" if (wget(pg, "orient") == "landscape" or wd > ht) else "纵向"
    d["paper"] = paper_name(wd, ht)
    mg = sp.find(w("pgMar"))
    m = {}
    for k in ("top", "bottom", "left", "right", "header", "footer", "gutter"):
        v = num(wget(mg, k))
        m[k] = abs(v) if v is not None else 0
        d["margin_%s_cm" % k] = tw_cm(m[k])
    cols = sp.find(w("cols"))
    if cols is not None and (num(wget(cols, "num")) or 1) > 1:
        d["columns"] = num(wget(cols, "num"))
        d["column_space_cm"] = tw_cm(num(wget(cols, "space")) or 0)
    grid = sp.find(w("docGrid"))
    gtype = wget(grid, "type", "default") if grid is not None else "default"
    d["doc_grid_type"] = {"default": "无网格", "lines": "只指定行网格", "linesAndChars": "指定行和字符网格",
                          "snapToChars": "文字对齐字符网格"}.get(gtype, gtype)
    lp = num(wget(grid, "linePitch"))
    if lp and gtype != "default":
        d["grid_line_pitch_pt"] = tw_pt(lp)
        d["lines_per_page"] = int((ht - m["top"] - m["bottom"]) // lp)
    cs = num(wget(grid, "charSpace"))
    if gtype in ("linesAndChars", "snapToChars") and cs is not None:
        base = parse_rpr(ctx.def_rpr, ctx).get("size_pt", 10.5)
        for st in ctx.style_chain(ctx.default_pstyle):  # Word bases the grid on the Normal style size
            base = parse_rpr(st.find(w("rPr")), ctx).get("size_pt", base)
        pitch = base + cs / 4096.0
        usable_pt = (wd - m["left"] - m["right"] - m["gutter"]) / 20.0
        if pitch > 0:
            d["chars_per_line"] = int(usable_pt // pitch + 0.0001)
            d["grid_char_pitch_pt"] = round(pitch, 2)
    tp = sp.find(w("titlePg"))
    if tp is not None and wget(tp, "val", "true") not in ("0", "false", "off"):
        d["different_first_page"] = True
    pn = sp.find(w("pgNumType"))
    if pn is not None:
        d["page_number_format"] = wget(pn, "fmt", "decimal")
        if wget(pn, "start"):
            d["page_number_start"] = wget(pn, "start")
    va = sp.find(w("vAlign"))
    if va is not None:
        d["vertical_align"] = wget(va, "val")
    d["section_break"] = wget(sp.find(w("type")), "val", "nextPage")
    if sp.find(w("lnNumType")) is not None:
        d["line_numbers"] = True
    hf = []
    for tag in ("headerReference", "footerReference"):
        for ref in sp.findall(w(tag)):
            rid = ref.get("{%s}id" % NS["r"])
            if rid in pkg.rels:
                hf.append(describe_header_footer(pkg, ctx, pkg.rels[rid][1],
                                                 "页眉" if tag.startswith("header") else "页脚",
                                                 wget(ref, "type", "default")))
    d["headers_footers"] = hf
    return d


def describe_header_footer(pkg, ctx, part, kind, htype):
    root = pkg.xml(part)
    out = {"kind": kind, "type": {"default": "默认/奇数页", "first": "首页", "even": "偶数页"}.get(htype, htype),
           "part": part, "paragraphs": []}
    if root is None:
        return out
    for p in root.iter(w("p")):
        instr = " ".join((t.text or "") for t in p.iter(w("instrText")))
        instr += " " + " ".join(wget(f, "instr", "") for f in p.iter(w("fldSimple")))
        fields = [f for f in ("PAGE", "NUMPAGES", "SECTIONPAGES", "DATE", "STYLEREF", "TIME", "FILENAME")
                  if re.search(r"\b%s\b" % f, instr)]
        txt = one_line(para_text(p), 60)
        _, pp, rp = effective_paragraph(p, ctx, run=dominant_run(p))
        if not txt and not fields and not has_drawing(p) and not pp.get("borders"):
            continue
        out["paragraphs"].append({"text": txt, "fields": fields, "has_image": has_drawing(p),
                                  "format": describe_run(rp), "paragraph": describe_paragraph(pp, rp.get("size_pt")),
                                  "border": pp.get("borders")})
    return out


# -------------------------------------------------------------- tables -----
def table_exemplar(tbl, ctx):
    tsid = table_style_id(tbl, ctx)
    rows = [r for r in tbl.findall(w("tr"))]
    tblpr = tbl.find(w("tblPr"))
    grid = [num(wget(g, "w")) or 0 for g in tbl.findall("w:tblGrid/w:gridCol", NS)]
    header_cond = "firstRow" if table_first_row_on(tbl) else None

    def cell_info(tr, cond):
        if tr is None:
            return None
        tc = tr.find(w("tc"))
        if tc is None:
            return None
        p = tc.find(w("p"))
        if p is None:
            return None
        r = dominant_run(p)
        _, pp, rp = effective_paragraph(p, ctx, tbl_style=tsid, run=r, cond=cond)
        return {"trPr_xml": clean_xml(tr.find(w("trPr"))),
                "tcPr_xml": clean_xml(tc.find(w("tcPr")), drop=("tcW", "gridSpan", "vMerge", "hMerge")),
                "ppr_xml": clean_xml(p.find(w("pPr"))),
                "rpr_xml": clean_xml(r.find(w("rPr"))) if r is not None else None,
                "summary": "%s；%s" % (describe_run(rp), describe_paragraph(pp, rp.get("size_pt"))),
                "sample": one_line(para_text(p), 30), "sig": signature(pp, rp), "cond": cond}

    def border_list(el):
        if el is None:
            return []
        return ["%s:%s/%s" % (etree.QName(b).localname, wget(b, "val"), wget(b, "sz")) for b in el]

    borders = border_list(tblpr.find(w("tblBorders")) if tblpr is not None else None)
    first_tc = rows[0].find(w("tc")) if rows else None
    cb = border_list(first_tc.find("w:tcPr/w:tcBorders", NS) if first_tc is not None else None)
    if cb:
        borders.append("单元格边框:" + ",".join(cb))
    jc = tblpr.find(w("jc")) if tblpr is not None else None
    jv = wget(jc, "val")
    return {"style": ctx.style_name(tsid) if tsid else None, "rows": len(rows), "cols": len(grid),
            "total_width_twips": sum(grid) or None, "col_widths_twips": grid,
            "align": ALIGN_CN.get(jv, jv) if jv else "左对齐", "borders": borders,
            "tblPr_xml": clean_xml(tblpr),
            "header": cell_info(rows[0] if rows else None, header_cond),
            "body": cell_info(rows[1] if len(rows) > 1 else (rows[0] if rows else None), None)}


# --------------------------------------------------------------- roles -----
def is_red(color):
    if not color or not re.match(r"^[0-9A-Fa-f]{6}$", color):
        return False
    r, g, b = int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16)
    return r >= 0xB0 and g <= 0x60 and b <= 0x60


def heading_level(g, ctx):
    ol = g["pp"].get("outline_lvl")
    if ol is not None and 0 <= ol < 9:
        return ol + 1
    m = STYLE_HEADING.match(ctx.style_name(g["style_id"]) or "")
    if m:
        return int(m.group(2))
    texts = [it["text"] for it in g["items"]]
    if sum(len(t) for t in texts) / float(len(texts)) > 45:
        return None
    for pat, lvl in HEADING_PATTERNS:
        if sum(1 for t in texts if pat.match(t)) >= max(1, 0.6 * len(texts)):
            return lvl
    return None


def assign_roles(groups, ctx):
    body = [g for g in groups if g["location"] == "body" and not g["is_figure"]]
    names = {}
    for g in body:
        sname = (ctx.style_name(g["style_id"]) or "").strip()
        texts = [it["text"] for it in g["items"]]
        if STYLE_TOC.match(sname):
            names[id(g)] = "toc"
        elif is_red(g["rp"].get("color")) and g["first_idx"] <= 6 and g["count"] <= 2 and \
                g["pp"].get("align") in ("center", "distribute") and (g["rp"].get("size_pt") or 0) >= 22:
            names[id(g)] = "red_header"
        elif g["count"] <= 3 and all(DOC_NUMBER.search(t) and len(t) < 40 for t in texts):
            names[id(g)] = "doc_number"
        elif re.match(r"^(title|标题)$", sname, re.I):
            names[id(g)] = "title"
        elif re.match(r"^(subtitle|副标题)$", sname, re.I):
            names[id(g)] = "subtitle"
        elif re.match(r"^(caption|题注)$", sname, re.I):
            names[id(g)] = "caption"
    rest = [g for g in body if id(g) not in names]
    if "title" not in names.values():
        firsts = sorted(g["first_idx"] for g in rest)[:3]
        cands = [g for g in rest if g["first_idx"] in firsts and g["count"] <= 3 and
                 g["pp"].get("align") in ("center", "distribute") and heading_level(g, ctx) is None
                 and max(len(i["text"]) for i in g["items"]) <= 80]
        if cands:
            names[id(max(cands, key=lambda g: (g["rp"].get("size_pt") or 0, -g["first_idx"])))] = "title"
    title = next((g for g in body if names.get(id(g)) == "title"), None)
    bodyg = next((g for g in sorted(body, key=lambda g: -g["chars"])
                  if id(g) not in names and heading_level(g, ctx) is None and not g["pp"].get("num_id")
                  and g["pp"].get("align") not in ("center", "right")), None)
    if bodyg is None:
        bodyg = next((g for g in sorted(body, key=lambda g: -g["chars"]) if id(g) not in names), None)
    if bodyg is not None:
        names[id(bodyg)] = "body"
    for g in sorted(body, key=lambda g: g["first_idx"]):
        if id(g) in names:
            continue
        lvl = heading_level(g, ctx)
        texts = [it["text"] for it in g["items"]]
        sname = ctx.style_name(g["style_id"]) or ""
        if lvl:
            names[id(g)] = "heading%d" % lvl
        elif all(re.match(r"^(图|表|figure|fig\.|table)\s*[\d一二三四五六七八九十]", t, re.I) for t in texts):
            names[id(g)] = "caption"
        elif g["pp"].get("num_id") or re.match(r"^(list|列表)", sname, re.I):
            names[id(g)] = "list_item"
        elif g["pp"].get("align") == "right":
            names[id(g)] = "signature"
        elif title is not None and g["pp"].get("align") == "center" and 0 < g["first_idx"] - title["first_idx"] <= 4:
            names[id(g)] = "subtitle"
    used, k = collections.Counter(), 0
    for g in sorted(groups, key=lambda g: g["first_idx"]):
        if g["location"] != "body":
            continue
        n = "figure" if g["is_figure"] else names.get(id(g))
        if n is None:
            k += 1
            n = "para_%d" % k
        used[n] += 1
        if used[n] > 1:
            n = "%s_%d" % (n, used[n])
        g["name"] = n


def find_variants(roles):
    """Mark rare roles that differ from a frequent role only in minor spacing/indent details —
    these are usually accidental inconsistencies in the source document."""
    for r in roles:
        if r["is_figure"] or r["name"] in ("title", "body", "red_header", "doc_number"):
            continue
        a = json.loads(r["signature"].rsplit("|", 1)[-1])
        best = None
        for o in roles:
            if o is r or o["is_figure"] or o.get("variant_of") or o["count"] < max(2, 2 * r["count"]):
                continue
            b = json.loads(o["signature"].rsplit("|", 1)[-1])
            diff = {k for k in set(a) | set(b) if a.get(k) != b.get(k)}
            if diff and diff <= MINOR_KEYS and len(diff) <= 2:
                if best is None or o["count"] > best[0]["count"]:
                    best = (o, sorted(diff))
        if best:
            r["variant_of"] = best[0]["name"]
            r["variant_diff"] = best[1]


def md_shortcut(name):
    m = re.match(r"^heading(\d)$", name)
    if m:
        return "#" * int(m.group(1))
    return {"list_item": "-"}.get(name)


# ---------------------------------------------------------------- main -----
def extract(path, work):
    src, note = ensure_docx(path, work)
    pkg = DocxPackage(src)
    ctx = FormatContext(pkg)
    body = pkg.doc.find(w("body"))
    warnings = []
    if note:
        warnings.append(note)
    if ctx.styles_xml is None:
        warnings.append("文档缺少样式表（styles.xml），通常由第三方软件生成；格式按直接格式提取。")
    paras, tables, seq, flow = [], [], [], []
    state = {"idx": 0, "toc": 0}
    dummy_run = etree.Element(w("r"))

    def visit_para(p, location, tsid=None, cond=None):
        state["idx"] += 1
        text = one_line(para_text(p))
        fig = has_drawing(p) and not text
        if not text and not fig:
            if location == "body":
                _, pp, rp = effective_paragraph(p, ctx)
                seq.append(("blank", p, pp, rp))
            return
        r = dominant_run(p)
        sid, pp, base_rp = effective_paragraph(p, ctx, tbl_style=tsid, run=dummy_run, cond=cond)
        rp = run_props(base_rp, r)
        emph = []
        main_sig = signature({}, rp)
        for rr in runs_of(p):
            t = run_text(rr).strip()
            if not t or rr is r:
                continue
            rrp = run_props(base_rp, rr)
            if signature({}, rrp) != main_sig:
                emph.append((clean_xml(rr.find(w("rPr"))), describe_run(rrp), len(t)))
        item = {"idx": state["idx"], "location": location, "text": text, "style_id": sid, "pp": pp, "rp": rp,
                "sig": location + "|" + ("FIG|" if fig else "") + signature(pp, rp),
                "ppr_xml": clean_xml(p.find(w("pPr"))),
                "rpr_xml": clean_xml(r.find(w("rPr"))) if r is not None else None,
                "emph": emph, "is_figure": fig}
        paras.append(item)
        if location == "body":
            seq.append(("para", item))
            flow.append({"idx": state["idx"], "sig": item["sig"], "text": text[:2000],
                         "emph": [one_line(run_text(rr), 80) for rr in runs_of(p)
                                  if run_text(rr).strip() and rr is not r and
                                  signature({}, run_props(base_rp, rr)) != main_sig][:5]})

    def run_props(base_rp, r):
        rp = dict(base_rp)
        rpr = r.find(w("rPr")) if r is not None else None
        if rpr is not None:
            rs = wget(rpr.find(w("rStyle")), "val")
            if rs:
                for st in ctx.style_chain(rs):
                    rp = merge_rpr(rp, parse_rpr(st.find(w("rPr")), ctx))
            rp = merge_rpr(rp, parse_rpr(rpr, ctx))
        return rp

    for kind, el in iter_blocks(body):
        if kind == "p":
            visit_para(el, "body")
        elif kind == "toc":
            state["toc"] += 1
            seq.append(("table", None))
            flow.append({"kind": "toc"})
        else:
            tables.append(table_exemplar(el, ctx))
            tsid = table_style_id(el, ctx)
            first_on = table_first_row_on(el)
            trs = el.findall(w("tr"))
            for ri, tr in enumerate(trs):
                for p in tr.iter(w("p")):
                    visit_para(p, "table", tsid, "firstRow" if (ri == 0 and first_on) else None)
            seq.append(("table", None))
            flow.append({"kind": "table", "rows": [[one_line(para_text(p), 40) for p in
                                                    [tc.find(w("p")) for tc in tr.findall(w("tc"))] if p is not None]
                                                   for tr in trs[:12]]})

    body_paras = [p for p in paras if p["location"] == "body" and not p["is_figure"]]
    if not body_paras:
        raise DocxError("NO_CONTENT", "文档正文里没有可识别的文字段落（可能只有表格、文本框或图片）。"
                                      "请提供一份包含标题和正文的示例文档。")

    groups, gmap = [], {}
    for it in paras:
        g = gmap.get(it["sig"])
        if g is None:
            g = {"sig": it["sig"], "location": it["location"], "items": [], "first_idx": it["idx"],
                 "pp": it["pp"], "rp": it["rp"], "style_id": it["style_id"], "is_figure": it["is_figure"],
                 "ppr_xml": it["ppr_xml"], "rpr_xml": it["rpr_xml"]}
            gmap[it["sig"]] = g
            groups.append(g)
        g["items"].append(it)
    for g in groups:
        g["count"] = len(g["items"])
        g["chars"] = sum(len(i["text"]) for i in g["items"])
        # most common pPr/rPr xml inside the group is the most representative exemplar
        g["ppr_xml"] = collections.Counter(i["ppr_xml"] for i in g["items"]).most_common(1)[0][0]
        g["rpr_xml"] = collections.Counter(i["rpr_xml"] for i in g["items"]).most_common(1)[0][0]
    assign_roles(groups, ctx)
    body_size = next((g["rp"].get("size_pt") for g in groups if g.get("name") == "body"), None)

    # blank paragraphs that habitually follow a role
    after, blank_examples, last, run_len = collections.defaultdict(list), {}, None, 0
    for entry in seq + [("end", None)]:
        if entry[0] == "blank":
            run_len += 1
            if last is not None and last["sig"] not in blank_examples:
                blank_examples[last["sig"]] = entry
            continue
        if last is not None:
            after[last["sig"]].append(run_len)
        run_len = 0
        last = entry[1] if entry[0] == "para" else None

    roles = []
    for g in groups:
        if g["location"] != "body":
            continue
        ec, ed = collections.Counter(), {}
        for it in g["items"]:
            for x, desc, n in it["emph"]:
                ec[x] += n
                ed[x] = desc
        emph_xml = ec.most_common(1)[0][0] if ec else None
        counts = after.get(g["sig"], [])
        blank_after = 0
        if counts:
            val, freq = collections.Counter(counts).most_common(1)[0]
            if 0 < val <= 3 and freq >= max(1, 0.6 * len(counts)):
                blank_after = val
        pp = g["pp"]
        numinfo = ctx.num_level(pp.get("num_id"), pp.get("num_ilvl", 0) or 0) if pp.get("num_id") else None
        role = {"name": g["name"], "label": ROLE_LABELS.get(re.sub(r"_\d+$", "", g["name"]), "其他段落"),
                "md": md_shortcut(g["name"]), "count": g["count"], "chars": g["chars"], "first_idx": g["first_idx"],
                "samples": [one_line(i["text"], 60) for i in g["items"][:3]],
                "style_id": g["style_id"], "style_name": ctx.style_name(g["style_id"]),
                "font_summary": describe_run(g["rp"]),
                "paragraph_summary": describe_paragraph(pp, g["rp"].get("size_pt") or body_size),
                "auto_number": pp.get("num_format"),
                "num_id": pp.get("num_id"), "num_ilvl": pp.get("num_ilvl", 0) if pp.get("num_id") else None,
                "num_fmt": numinfo.get("numFmt") if numinfo else None,
                "is_figure": g["is_figure"], "ppr_xml": g["ppr_xml"], "rpr_xml": g["rpr_xml"],
                "emph_rpr_xml": emph_xml, "emph_summary": ed.get(emph_xml), "blank_after": blank_after,
                "signature": g["sig"], "fonts": sorted({v for k, v in g["rp"].items() if k.startswith("font_")})}
        if g["name"] == "toc":
            role["exclude"] = True
        if blank_after:
            b = blank_examples.get(g["sig"])
            if b is not None:
                role["blank_ppr_xml"] = clean_xml(b[1].find(w("pPr")))
                role["blank_summary"] = "%s；%s" % (size_label(b[3].get("size_pt")), describe_paragraph(b[2]))
        roles.append(role)
    find_variants(roles)
    order = {"red_header": 0, "doc_number": 1, "title": 2, "subtitle": 3, "body": 4}
    roles.sort(key=lambda r: (order.get(r["name"], 5), bool(re.match(r"^(para_|figure|toc)", r["name"])),
                              r["first_idx"]))

    # sections
    sect_prs = [s for s in (p.find("w:pPr/w:sectPr", NS) for p in body.iter(w("p"))) if s is not None]
    if body.find(w("sectPr")) is not None:
        sect_prs.append(body.find(w("sectPr")))
    if not sect_prs:
        warnings.append("文档没有页面设置信息，模板将使用 Word 默认 A4 页面。")
    sections = [parse_section(s, pkg, ctx) for s in sect_prs]
    if len(sections) > 1:
        warnings.append("文档有 %d 个分节（如封面/目录/正文页码不同）。模板只保留最后一节的页面设置和页眉页脚，"
                        "其他节的设置记录在报告中。" % len(sections))

    settings = {}
    sx = ctx.settings_xml
    if sx is not None:
        dts = sx.find(w("defaultTabStop"))
        if dts is not None and num(wget(dts, "val")) is not None:
            settings["默认制表位"] = "%g 磅" % tw_pt(wget(dts, "val"))
        csc = sx.find(w("characterSpacingControl"))
        if csc is not None:
            settings["标点压缩"] = {"doNotCompress": "不压缩", "compressPunctuation": "只压缩标点",
                                "compressPunctuationAndJapaneseKana": "压缩标点和假名"}.get(wget(csc, "val"), wget(csc, "val"))
        settings["奇偶页不同"] = sx.find(w("evenAndOddHeaders")) is not None
        settings["对称页边距"] = sx.find(w("mirrorMargins")) is not None
        if sx.find(w("documentProtection")) is not None:
            warnings.append("原文档设置了编辑限制，生成模板时会去除该限制。")
        if sx.find(w("mailMerge")) is not None:
            warnings.append("原文档是邮件合并主文档，生成模板时会去除邮件合并设置。")

    # document-level observations
    if body.find(".//" + w("ins")) is not None or body.find(".//" + w("del")) is not None:
        warnings.append("文档包含未处理的修订（修订模式痕迹），已按“接受修订后”的效果解析。建议先在 Word 中接受全部修订再解析。")
    if state["toc"] or any(r["name"] == "toc" for r in roles):
        warnings.append("文档包含目录。目录条目不作为可写角色；新文档的目录请在 Word 中“引用 → 目录”重新插入。")
    tb = len(body.findall(".//" + w("txbxContent")))
    if tb:
        warnings.append("文档包含 %d 个文本框，文本框内的文字不参与格式识别。" % tb)
    if body.find(".//" + w("footnoteReference")) is not None or body.find(".//" + w("endnoteReference")) is not None:
        warnings.append("文档包含脚注/尾注。脚注格式保留在样式中，但写作标记暂不支持插入脚注。")
    variants = [r for r in roles if r.get("variant_of")]
    if variants:
        warnings.append("发现 %d 个疑似“格式不统一”的段落组（与某主要角色只差段距/缩进等细节）：%s。"
                        "通常应合并进主要角色（edit_roles.py --merge）。" % (
                            len(variants), "、".join("%s≈%s" % (r["name"], r["variant_of"]) for r in variants)))
    if len([r for r in roles if not r.get("exclude")]) > 15:
        warnings.append("识别出 %d 种段落格式，偏多，说明原文档格式不太统一。建议合并/删除次要角色，只保留真正需要的。" % len(roles))
    fonts = set()
    for r in roles:
        fonts.update(f for f in r["fonts"] if not f.startswith("(主题"))
    uncommon = sorted(f for f in fonts if f not in COMMON_FONTS)
    if uncommon:
        warnings.append("以下字体不是 Windows/macOS 常见预装字体，在没有安装的电脑上会被替换显示（格式定义本身不受影响）：%s。"
                        "（例如仿宋_GB2312、楷体_GB2312 在 Windows 10/11 上默认未安装）" % "、".join(uncommon))

    spec = {"generator_version": LIB_VERSION, "source_file": os.path.basename(path), "conversion_note": note,
            "defaults": {"font": describe_run(parse_rpr(ctx.def_rpr, ctx))}, "settings": settings,
            "sections": sections, "roles": roles, "tables": tables[:3], "table_count": len(tables),
            "fonts": sorted(fonts), "uncommon_fonts": uncommon, "warnings": warnings,
            "table_paragraph_groups": [
                {"sample": one_line(g["items"][0]["text"], 40), "count": g["count"],
                 "font_summary": describe_run(g["rp"]),
                 "paragraph_summary": describe_paragraph(g["pp"], g["rp"].get("size_pt"))}
                for g in groups if g["location"] == "table"][:20]}
    # document flow (body only, in order) with role names, used by analyze_style.py.
    # Kept in a separate file because it holds the user's original text.
    sig2name = {g["sig"]: g.get("name") for g in groups if g["location"] == "body"}
    doc_flow = []
    for f in flow:
        if "sig" in f:
            doc_flow.append({"kind": "para", "role": sig2name.get(f["sig"]), "text": f["text"], "emph": f["emph"]})
        else:
            doc_flow.append(f)
    write_json_atomic(os.path.join(work, "flow.json"), {"source_file": os.path.basename(path), "flow": doc_flow})
    write_json_atomic(os.path.join(work, "spec.json"), spec)
    write_report(work, spec)
    return spec


def write_report(work, spec):
    with open(os.path.join(work, "report.md"), "w", encoding="utf-8") as f:
        f.write(render_report(spec))


def render_report(spec):
    L = ["# 格式解析报告：%s" % spec["source_file"], ""]
    if spec.get("warnings"):
        L += ["## 注意事项", ""] + ["- " + x for x in spec["warnings"]] + [""]
    L += ["## 页面设置", ""]
    for i, s in enumerate(spec["sections"]):
        if len(spec["sections"]) > 1:
            L.append("### 第 %d 节%s（分节方式：%s）" % (i + 1, "（模板采用此节）" if i == len(spec["sections"]) - 1 else "",
                                              s.get("section_break")))
        L.append("- 纸张：%s，%s，%s × %s 厘米" % (s.get("paper"), s.get("orientation"), s.get("page_width_cm"), s.get("page_height_cm")))
        L.append("- 页边距：上 %s / 下 %s / 左 %s / 右 %s 厘米；装订线 %s 厘米" % tuple(
            s.get("margin_%s_cm" % k, "-") for k in ("top", "bottom", "left", "right", "gutter")))
        L.append("- 页眉距边界 %s 厘米，页脚距边界 %s 厘米" % (s.get("margin_header_cm", "-"), s.get("margin_footer_cm", "-")))
        g = "- 文档网格：%s" % s.get("doc_grid_type", "无网格")
        if s.get("lines_per_page"):
            g += "，每页 %s 行（行跨度 %s 磅）" % (s["lines_per_page"], s.get("grid_line_pitch_pt"))
        if s.get("chars_per_line"):
            g += "，每行 %s 字（字符跨度 %s 磅）" % (s["chars_per_line"], s.get("grid_char_pitch_pt"))
        L.append(g)
        if s.get("columns"):
            L.append("- 分栏：%s 栏，间距 %s 厘米" % (s["columns"], s.get("column_space_cm")))
        if s.get("different_first_page"):
            L.append("- 首页不同：是")
        if s.get("page_number_format"):
            L.append("- 页码格式：%s，起始 %s" % (s["page_number_format"], s.get("page_number_start", "续前节")))
        for hf in s.get("headers_footers", []):
            for p in hf["paragraphs"]:
                bits = [x for x in (p["text"] and "文字「%s」" % p["text"],
                                    p["fields"] and "域 %s" % "/".join(p["fields"]),
                                    p["has_image"] and "含图片", p.get("border") and "边框线 %s" % p["border"]) if x]
                L.append("- %s（%s）：%s；%s；%s" % (hf["kind"], hf["type"], "，".join(bits) or "空", p["format"], p["paragraph"]))
        L.append("")
    L += ["## 全局设置", "", "- 文档默认字体：%s" % spec["defaults"]["font"]]
    for k, v in spec["settings"].items():
        L.append("- %s：%s" % (k, "是" if v is True else ("否" if v is False else v)))
    L.append("- 使用的字体：%s" % ("、".join(spec.get("fonts") or []) or "（无）"))
    L += ["", "## 段落角色（按格式自动聚类）", "",
          "| 角色 | 含义 | 次数 | 字体字号 | 段落格式 | 样例 |", "|---|---|---|---|---|---|"]
    for r in spec["roles"]:
        sample = one_line(r["samples"][0] if r["samples"] else "", 30).replace("|", "\\|")
        extra = ""
        if r.get("emph_summary"):
            extra += "<br>段内强调：%s" % r["emph_summary"]
        if r.get("blank_after"):
            extra += "<br>其后空 %d 行（%s）" % (r["blank_after"], r.get("blank_summary", ""))
        if r.get("variant_of"):
            extra += "<br>⚠ 疑似 `%s` 的不统一变体（差异：%s）" % (r["variant_of"], "、".join(r["variant_diff"]))
        if r.get("exclude"):
            extra += "<br>（不作为可写角色）"
        L.append("| `%s` | %s | %d | %s | %s%s | %s |" % (r["name"], r["label"], r["count"], r["font_summary"],
                                                         r["paragraph_summary"], extra, sample))
    if spec["tables"]:
        L += ["", "## 表格（共 %d 个，展示前 %d 个）" % (spec["table_count"], len(spec["tables"])), ""]
        for i, t in enumerate(spec["tables"]):
            L.append("- 表 %d：%d 行 × %d 列，%s，样式 %s，边框 %s" % (i + 1, t["rows"], t["cols"], t["align"], t["style"],
                                                            "; ".join(t["borders"]) or "（来自表格样式）"))
            if t.get("header"):
                L.append("  - 表头：%s" % t["header"]["summary"])
            if t.get("body"):
                L.append("  - 表体：%s" % t["body"]["summary"])
    L.append("")
    return "\n".join(L)


def summary(spec):
    return {"roles": [{"name": r["name"], "label": r["label"], "count": r["count"], "sample": (r["samples"] or [""])[0][:30],
                       "font": r["font_summary"], "paragraph": r["paragraph_summary"],
                       "variant_of": r.get("variant_of"), "exclude": r.get("exclude", False)} for r in spec["roles"]],
            "tables": spec["table_count"], "sections": len(spec["sections"]), "warnings": spec["warnings"]}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input")
    ap.add_argument("-o", "--out", required=True, help="work directory")
    ap.add_argument("--json", action="store_true", help="print a JSON summary instead of text")
    a = ap.parse_args()
    spec = extract(a.input, a.out)
    if a.json:
        print(json.dumps(summary(spec), ensure_ascii=False, indent=1))
        return
    print("解析完成：%d 个段落角色，%d 个表格，%d 个分节" % (len(spec["roles"]), spec["table_count"], len(spec["sections"])))
    for r in spec["roles"]:
        flag = " ⚠变体≈%s" % r["variant_of"] if r.get("variant_of") else (" (排除)" if r.get("exclude") else "")
        print("  %-12s x%-3d %s | %s | 例：%s%s" % (r["name"], r["count"], r["font_summary"], r["paragraph_summary"],
                                                (r["samples"] or [""])[0][:24], flag))
    for x in spec["warnings"]:
        print("注意：" + x)
    print("输出：%s, %s" % (os.path.join(a.out, "spec.json"), os.path.join(a.out, "report.md")))


if __name__ == "__main__":
    run_cli(main)
