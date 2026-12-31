# -*- coding: utf-8 -*-
"""Regression tests for template-anydocx-pro. No pytest needed:

    python3 tests/run_tests.py            # all tests
    python3 tests/run_tests.py -k render  # only tests whose name contains "render"

Builds fixture documents in a temp dir (python-docx + raw XML), runs the real CLI scripts
as subprocesses (exactly how an agent uses them) and checks results. Exit code 1 on failure.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import traceback
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
S = os.path.join(ROOT, "scripts")
sys.path.insert(0, S)

from docx import Document  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Cm, Pt, RGBColor  # noqa: E402

from docx_fmt_lib import DocxPackage, para_text, w  # noqa: E402

TMP = tempfile.mkdtemp(prefix="template_anydocx_pro_tests_")
TESTS = []


def test(fn):
    TESTS.append(fn)
    return fn


def run(script, *args, **kw):
    p = subprocess.run([sys.executable, os.path.join(kw.pop("base", S), script)] + list(args),
                       stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=kw.pop("timeout", 300), cwd=TMP)
    return p.returncode, p.stdout.decode("utf-8", "replace"), p.stderr.decode("utf-8", "replace")


def ok(cond, msg):
    if not cond:
        raise AssertionError(msg)


def path(*p):
    return os.path.join(TMP, *p)


def extract(src, work):
    code, out, err = run("extract_format.py", src, "-o", work)
    ok(code == 0, "extract failed (%d): %s %s" % (code, out, err))
    with open(os.path.join(work, "spec.json"), encoding="utf-8") as f:
        return json.load(f)


def build(work, name, *extra):
    """Format-layer build (style layer is covered by the pro_* tests)."""
    return run("build_template_skill.py", "--work", work, "--name", name, "--title", "测试模板",
               "--out-root", path("skills"), "--format-only", *extra)


def build_pro(work, name, *extra):
    return run("build_template_skill.py", "--work", work, "--name", name, "--title", "测试模板",
               "--out-root", path("skills"), *extra)


def roles_of(spec):
    return {r["name"]: r for r in spec["roles"]}


# ------------------------------------------------------------- fixtures ----
def _p(doc, text, ea, size, bold=False, align=None, first_chars=None, line_exact=28, before=0, after=0,
       char_spacing=None, runs=None, color=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    if align is not None:
        p.alignment = align
    pf.line_spacing = Pt(line_exact)
    pf.line_spacing_rule = 4
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    if first_chars:
        p._p.get_or_add_pPr().get_or_add_ind().set(qn("w:firstLineChars"), str(first_chars * 100))
    for t, f, b in (runs or [(text, ea, bold)]):
        r = p.add_run(t)
        r.font.size = Pt(size)
        r.font.bold = b
        r.font.name = "Times New Roman"
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), f)
        if char_spacing:
            r._r.get_or_add_rPr().append(parse_xml('<w:spacing %s w:val="%d"/>' % (nsdecls("w"), char_spacing * 20)))
    return p


BODY = "为进一步提升全市公共数据质量，规范数据采集、存储、共享和开放流程，根据有关规定，决定开展年度专项检查。现将有关事项通知如下。"


def make_gov(fn, red_header=False, extras=False):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Cm(3.7), Cm(3.5), Cm(2.8), Cm(2.6)
    sp = sec._sectPr
    for g in sp.findall(qn("w:docGrid")):
        sp.remove(g)
    sp.append(parse_xml('<w:docGrid %s w:type="linesAndChars" w:linePitch="579" w:charSpace="-849"/>' % nsdecls("w")))
    hp = sec.header.paragraphs[0]
    hp.text = "XX市数据管理局文件"
    hp._p.get_or_add_pPr().append(parse_xml('<w:pBdr %s><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>' % nsdecls("w")))
    fp = sec.footer.paragraphs[0]
    fp._p.append(parse_xml('<w:r %s><w:t xml:space="preserve">— </w:t></w:r>' % nsdecls("w")))
    fp._p.append(parse_xml('<w:fldSimple %s w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>' % nsdecls("w")))
    fp._p.append(parse_xml('<w:r %s><w:t xml:space="preserve"> —</w:t></w:r>' % nsdecls("w")))
    if red_header:
        _p(doc, "XX市人民政府文件", "方正小标宋简体", 36, align=WD_ALIGN_PARAGRAPH.CENTER, line_exact=50, color="FF0000")
        _p(doc, "X政发〔2026〕12号", "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc, "关于开展2026年度数据治理专项检查的通知", "方正小标宋简体", 22, align=WD_ALIGN_PARAGRAPH.CENTER, line_exact=36)
    doc.add_paragraph()
    _p(doc, "各区数据管理部门、市直各单位：", "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    _p(doc, BODY, "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2)
    _p(doc, "一、检查范围", "黑体", 16, first_chars=2)
    _p(doc, BODY, "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2)
    _p(doc, "（一）数据目录编制情况", "楷体_GB2312", 16, first_chars=2)
    _p(doc, "", "", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2,
       runs=[("1.目录完整性。", "仿宋_GB2312", True), ("各单位应对照职责清单全面梳理本单位数据资源，确保目录覆盖全部业务系统。", "仿宋_GB2312", False)])
    _p(doc, BODY, "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2)
    _p(doc, "（二）数据共享开放情况", "楷体_GB2312", 16, first_chars=2)
    _p(doc, "二、工作安排", "黑体", 16, first_chars=2)
    _p(doc, BODY, "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2)
    t = doc.add_table(rows=3, cols=3)
    t.style = "Table Grid"
    for i, row in enumerate([["阶段", "时间", "任务"], ["自查", "3月", "各单位自查"], ["抽查", "4月", "市局抽查"]]):
        for j, txt in enumerate(row):
            p = t.cell(i, j).paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(txt)
            r.font.size = Pt(12)
            r.font.bold = i == 0
    _p(doc, "表1  检查阶段安排", "黑体", 12, align=WD_ALIGN_PARAGRAPH.CENTER, line_exact=20)
    if extras:
        # one inconsistent body paragraph (6pt space after) -> variant
        _p(doc, BODY, "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2, after=6)
        # hidden text paragraph should be ignored
        hp2 = doc.add_paragraph()
        r = hp2.add_run("隐藏的文字不应出现")
        r.font.hidden = True
        # tracked insertion
        p = _p(doc, BODY, "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.JUSTIFY, first_chars=2)
        p._p.append(parse_xml('<w:ins %s w:id="91" w:author="张三" w:date="2026-01-01T00:00:00Z"><w:r><w:t>（新增）</w:t></w:r></w:ins>' % nsdecls("w")))
        try:
            doc.add_comment(p.runs[0], text="这是批注", author="张三", initials="ZS")
        except Exception:
            pass
    doc.add_paragraph()
    _p(doc, "XX市数据管理局", "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.RIGHT)
    _p(doc, "2026年3月1日", "仿宋_GB2312", 16, align=WD_ALIGN_PARAGRAPH.RIGHT)
    doc.core_properties.author = "张三"
    doc.core_properties.title = "机密标题"
    doc.save(fn)
    return fn


def make_report(fn, pic):
    d = Document()
    d.add_heading("年度技术报告", 0)
    for i in range(2):
        d.add_heading("第%d章 概述" % (i + 1), 1)
        d.add_paragraph("这是正文段落，使用 Normal 样式与主题字体。" * 3)
        d.add_heading("%d.1 背景" % (i + 1), 2)
        d.add_paragraph("正文内容" * 20)
        d.add_paragraph("第一条要点", style="List Number")
        d.add_paragraph("第二条要点", style="List Number")
        d.add_paragraph("无序要点", style="List Bullet")
    d.add_picture(pic, width=Cm(6))
    d.add_paragraph("图1 系统架构", style="Caption")
    t = d.add_table(rows=3, cols=2)
    t.style = "Light Grid Accent 1"
    for i in range(3):
        for j in range(2):
            t.cell(i, j).text = "表头" if i == 0 else "数据"
    d.save(fn)
    return fn


def tiny_png(fn):
    from build_template_skill import tiny_png as tp
    tp(fn)
    return fn


def rewrite_part(src, dst, part, fn):
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if it.filename == part:
                data = fn(data)
            zout.writestr(it, data)
        return dst


def add_part(src, dst, extra, rel=None, ct_override=None):
    """extra: {name: bytes}; rel: (type_url, target) added to document rels; ct_override: (part, ctype)."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            data = zin.read(it.filename)
            if rel and it.filename == "word/_rels/document.xml.rels":
                data = data.replace(b"</Relationships>", ('<Relationship Id="rIdX99" Type="%s" Target="%s"/></Relationships>' % rel).encode())
            if ct_override and it.filename == "[Content_Types].xml":
                s = data.decode("utf-8")
                s = re.sub(r'(PartName="/word/document.xml" ContentType=")[^"]+"', r'\1%s"' % ct_override, s)
                data = s.encode("utf-8")
            zout.writestr(it, data)
        for k, v in extra.items():
            zout.writestr(k, v)
    return dst


# ------------------------------------------------------------- tests -------
@test
def gov_notice_roles_and_page():
    src = make_gov(path("gov.docx"))
    spec = extract(src, path("w_gov"))
    r = roles_of(spec)
    for n in ("title", "body", "heading1", "heading2", "caption", "signature"):
        ok(n in r, "missing role %s: %s" % (n, list(r)))
    ok("仿宋_GB2312" in r["body"]["font_summary"] and "三号" in r["body"]["font_summary"], r["body"]["font_summary"])
    ok("固定值 28 磅" in r["body"]["paragraph_summary"] and "首行缩进 2 字符" in r["body"]["paragraph_summary"], "body para")
    ok(r["title"]["blank_after"] == 1, "title blank_after")
    ok(r["body"].get("emph_rpr_xml"), "emphasis captured")
    s = spec["sections"][0]
    # grid char pitch is based on the Normal style size (11pt here): (15.6cm=442.2pt) / (11 - 849/4096) = 40
    ok(s["paper"] == "A4" and s["margin_top_cm"] == 3.7 and s["lines_per_page"] == 22 and s["chars_per_line"] == 40,
       "page/grid: %s" % s)
    hf = {h["kind"]: h for h in s["headers_footers"]}
    ok("PAGE" in hf["页脚"]["paragraphs"][0]["fields"], "footer PAGE field")
    ok(hf["页眉"]["paragraphs"][0]["border"], "header border")
    ok(any("仿宋_GB2312" in x for x in spec["warnings"]), "uncommon font warning")


@test
def gov_build_render_roundtrip():
    src = make_gov(path("gov2.docx"))
    extract(src, path("w_gov2"))
    code, out, err = run("edit_roles.py", "--work", path("w_gov2"), "--rename", "para_1=salutation:主送机关")
    ok(code == 0, err)
    code, out, err = build(path("w_gov2"), "gov-t")
    ok(code == 0, "build: %s %s" % (out, err))
    sk = path("skills", "gov-t")
    for f in ("SKILL.md", "assets/template.docx", "assets/roles.json", "scripts/render_docx.py", "scripts/docx_fmt_lib.py",
              "references/format_spec.md", "references/example.md"):
        ok(os.path.isfile(os.path.join(sk, f)), "missing " + f)
    tiny_png(path("p.png"))
    with open(path("c.md"), "w", encoding="utf-8") as f:
        f.write("[[title]] 关于新事项的通知\n[[salutation]] 各单位：\n# 一、总体要求\n## （一）工作目标\n"
                "正文**重点**内容。\n| 甲 | 乙 |\n|---|---|\n| 1 | 2 |\n[[caption]] 表1 安排\n![图1 示意](p.png){width=5cm}\n"
                "[[signature]] XX局\n[[header]] 新页眉\n")
    code, out, err = run("render_docx.py", path("c.md"), "-o", path("out", "gov_new.docx"), base=os.path.join(sk, "scripts"))
    ok(code == 0 and "格式校验通过" in out, "render: %s %s" % (out, err))
    pkg = DocxPackage(path("out", "gov_new.docx"))
    txt = [para_text(p) for p in pkg.doc.iter(w("p"))]
    ok("关于新事项的通知" in txt and txt[1] == "", "title + auto blank: %s" % txt[:3])
    hdr = [n for n in pkg.names if re.match(r"word/header\d*\.xml", n)]
    ok(any("新页眉" in pkg.raw(h).decode("utf-8") for h in hdr), "header replaced")
    ftr = [n for n in pkg.names if re.match(r"word/footer\d*\.xml", n)]
    ok(any("PAGE" in pkg.raw(h).decode("utf-8") for h in ftr), "footer field kept")
    # re-extract the generated doc: role formats must match the original
    spec2 = extract(path("out", "gov_new.docx"), path("w_gov_rt"))
    orig = roles_of(json.load(open(path("w_gov2", "spec.json"), encoding="utf-8")))
    for r in spec2["roles"]:
        if r["name"] in ("title", "heading1", "heading2", "caption"):
            ok(r["signature"] == orig[r["name"]]["signature"], "roundtrip %s" % r["name"])
    core = pkg.raw("docProps/core.xml").decode("utf-8")
    ok("张三" not in core and "机密标题" not in core, "personal metadata removed")


@test
def red_header_docnumber_variants_privacy():
    src = make_gov(path("red.docx"), red_header=True, extras=True)
    spec = extract(src, path("w_red"))
    r = roles_of(spec)
    ok("red_header" in r, "red header: %s" % list(r))
    ok("doc_number" in r, "doc number: %s" % list(r))
    ok(r["title"]["samples"][0].startswith("关于"), "title is the real title")
    ok(any(x.get("variant_of") == "body" for x in spec["roles"]), "variant detected: %s" % [(x["name"], x.get("variant_of")) for x in spec["roles"]])
    ok(not any("隐藏" in s for x in spec["roles"] for s in x["samples"]), "hidden text ignored")
    ok(any("修订" in x for x in spec["warnings"]), "tracked changes warning")
    code, out, err = run("edit_roles.py", "--work", path("w_red"), "--merge-variants")
    ok(code == 0, err)
    spec = json.load(open(path("w_red", "spec.json"), encoding="utf-8"))
    ok(not any(x.get("variant_of") for x in spec["roles"]), "variants merged")
    ok(roles_of(spec)["body"].get("aliases"), "alias recorded")
    code, out, err = build(path("w_red"), "red-t")
    ok(code == 0, out + err)
    z = zipfile.ZipFile(path("skills", "red-t", "assets", "template.docx"))
    names = z.namelist()
    ok(not any("comments" in n or "people" in n for n in names), "comments removed: %s" % names)
    allxml = b"".join(z.read(n) for n in names if n.endswith(".xml"))
    ok("张三".encode() not in allxml and "检查范围".encode() not in allxml, "no personal data / body text left")


@test
def styled_report_lists_tables_theme():
    pic = tiny_png(path("pic.png"))
    src = make_report(path("rep.docx"), pic)
    spec = extract(src, path("w_rep"))
    r = roles_of(spec)
    for n in ("title", "body", "heading1", "heading2", "list_item", "caption", "figure"):
        ok(n in r, "missing %s: %s" % (n, list(r)))
    ok(r["list_item"]["num_fmt"] == "decimal", "numbering fmt")
    ok("Calibri" in r["heading1"]["font_summary"], "theme font resolved: %s" % r["heading1"]["font_summary"])
    ok(spec["tables"][0]["header"]["cond"] == "firstRow", "table conditional header")
    ok("加粗" in spec["tables"][0]["header"]["summary"], "header bold via table style: %s" % spec["tables"][0]["header"]["summary"])
    code, out, err = build(path("w_rep"), "rep-t")
    ok(code == 0 and "列表分组重新编号" in out, out + err)
    with open(path("c2.md"), "w", encoding="utf-8") as f:
        f.write("[[title]] 新报告\n# 第一章 引言\n- 1. 要点A\n- 要点B\n正文\n- 要点C\n## 1.1 小节\n")
    sk = path("skills", "rep-t", "scripts")
    code, out, err = run("render_docx.py", path("c2.md"), "-o", path("out", "rep_new.docx"), base=sk)
    ok(code == 0, out + err)
    pkg = DocxPackage(path("out", "rep_new.docx"))
    items = [p for p in pkg.doc.iter(w("p")) if para_text(p).startswith("要点")]
    ok(para_text(items[0]) == "要点A", "manual number stripped: %r" % para_text(items[0]))
    nid = lambda p: (p.find(".//" + w("numId")).get(w("val")) if p.find(".//" + w("numId")) is not None else None)  # noqa
    ok(nid(items[0]) == nid(items[1]) and nid(items[2]) != nid(items[1]), "list restart: %s" % [nid(p) for p in items])


@test
def dotx_docm_inputs_become_clean_docx():
    src = make_gov(path("base.docx"))
    dotx = add_part(src, path("tpl.dotx"), {}, ct_override="application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml")
    docm = add_part(src, path("mac.docm"), {"word/vbaProject.bin": b"\x00" * 64},
                    rel=("http://schemas.microsoft.com/office/2006/relationships/vbaProject", "vbaProject.bin"),
                    ct_override="application/vnd.ms-word.document.macroEnabled.main+xml")
    for f, name in ((dotx, "dotx-t"), (docm, "docm-t")):
        extract(f, path("w_" + name))
        code, out, err = build(path("w_" + name), name)
        ok(code == 0, out + err)
        z = zipfile.ZipFile(path("skills", name, "assets", "template.docx"))
        ok("word/vbaProject.bin" not in z.namelist(), "macro removed")
        ok(b"document.main+xml" in z.read("[Content_Types].xml"), "content type fixed")


@test
def protection_and_mailmerge_removed():
    src = make_gov(path("prot0.docx"))
    prot = rewrite_part(src, path("prot.docx"), "word/settings.xml", lambda d: d.replace(
        b"<w:defaultTabStop", b'<w:documentProtection w:edit="readOnly" w:enforcement="1"/><w:defaultTabStop', 1))
    spec = extract(prot, path("w_prot"))
    ok(any("编辑限制" in x for x in spec["warnings"]), "protection warning")
    code, out, err = build(path("w_prot"), "prot-t")
    ok(code == 0, out + err)
    z = zipfile.ZipFile(path("skills", "prot-t", "assets", "template.docx"))
    ok(b"documentProtection" not in z.read("word/settings.xml"), "protection stripped")


@test
def multi_section_uses_last():
    d = Document()
    d.add_paragraph("封面标题").alignment = WD_ALIGN_PARAGRAPH.CENTER
    from docx.enum.section import WD_ORIENT, WD_SECTION
    s2 = d.add_section(WD_SECTION.NEW_PAGE)
    s2.orientation = WD_ORIENT.LANDSCAPE
    s2.page_width, s2.page_height = Cm(29.7), Cm(21)
    d.add_paragraph("横向正文" * 30)
    d.save(path("ms.docx"))
    spec = extract(path("ms.docx"), path("w_ms"))
    ok(len(spec["sections"]) == 2 and spec["sections"][-1]["orientation"] == "横向", "sections")
    ok(any("分节" in x for x in spec["warnings"]), "multi-section warning")
    code, out, err = build(path("w_ms"), "ms-t")
    ok(code == 0, out + err)
    doc = Document(path("skills", "ms-t", "assets", "template.docx"))
    ok(doc.sections[-1].page_width > doc.sections[-1].page_height, "template landscape")


@test
def bad_inputs_fail_cleanly():
    cases = {
        "empty.docx": b"",
        "random.docx": os.urandom(2048),
        "fake.pdf": b"%PDF-1.4 xxx",
        "legacy.doc": b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 1024,
        "x.txt": b"hello",
    }
    for fn, data in cases.items():
        with open(path(fn), "wb") as f:
            f.write(data)
        code, out, err = run("extract_format.py", path(fn), "-o", path("w_bad"))
        ok(code == 2 and "错误[" in err and "Traceback" not in err, "%s -> %d %s" % (fn, code, err))
    # zip that is not a docx
    with zipfile.ZipFile(path("notdocx.docx"), "w") as z:
        z.writestr("hello.txt", "x")
    code, out, err = run("extract_format.py", path("notdocx.docx"), "-o", path("w_bad"))
    ok(code == 2 and "NOT_DOCX" in err, err)
    # corrupt XML
    src = make_gov(path("c0.docx"))
    rewrite_part(src, path("corrupt.docx"), "word/document.xml", lambda d: d[:len(d) // 2])
    code, out, err = run("extract_format.py", path("corrupt.docx"), "-o", path("w_bad"))
    ok(code == 2 and "CORRUPT_XML" in err, err)
    # only a table -> NO_CONTENT
    d = Document()
    d.add_table(rows=1, cols=1).cell(0, 0).text = "x"
    d.save(path("onlytable.docx"))
    code, out, err = run("extract_format.py", path("onlytable.docx"), "-o", path("w_bad"))
    ok(code == 2 and "NO_CONTENT" in err, err)


@test
def xxe_is_not_resolved():
    secret = path("secret.txt")
    with open(secret, "w") as f:
        f.write("TOP-SECRET-VALUE")
    src = make_gov(path("x0.docx"))

    def inject(d):
        s = d.decode("utf-8")
        s = re.sub(r"^<\?xml[^>]*\?>", '<?xml version="1.0" encoding="UTF-8"?><!DOCTYPE d [<!ENTITY xxe SYSTEM "file://%s">]>' % secret, s)
        return s.replace("一、检查范围", "&xxe;一、检查范围").encode("utf-8")
    rewrite_part(src, path("xxe.docx"), "word/document.xml", inject)
    code, out, err = run("extract_format.py", path("xxe.docx"), "-o", path("w_xxe"))
    blob = out + err + (open(path("w_xxe", "spec.json"), encoding="utf-8").read() if os.path.exists(path("w_xxe", "spec.json")) else "")
    ok("TOP-SECRET-VALUE" not in blob, "XXE resolved!")


@test
def edit_roles_validation():
    src = make_gov(path("e.docx"))
    extract(src, path("w_e"))
    before = open(path("w_e", "spec.json"), encoding="utf-8").read()
    for args in (["--rename", "para_1=Bad Name"], ["--rename", "para_1=body"], ["--drop", "nope"],
                 ["--rename", "para_1=blank"], ["--md", "body=###x"]):
        code, out, err = run("edit_roles.py", "--work", path("w_e"), *args)
        ok(code == 2 and "BAD_EDIT" in err, "%s -> %d %s" % (args, code, err))
    ok(open(path("w_e", "spec.json"), encoding="utf-8").read() == before, "spec unchanged after failed edits")
    names = [r["name"] for r in json.loads(before)["roles"]]
    code, out, err = run("edit_roles.py", "--work", path("w_e"), *sum([["--drop", n] for n in names], []))
    ok(code == 2, "dropping everything must fail")


@test
def build_validation_and_force():
    src = make_gov(path("b.docx"))
    extract(src, path("w_b"))
    code, out, err = build(path("w_b"), "Bad_Name")
    ok(code == 2 and "BAD_NAME" in err, err)
    code, out, err = build(path("w_b"), "b-t")
    ok(code == 0, out + err)
    code, out, err = build(path("w_b"), "b-t")
    ok(code == 2 and "EXISTS" in err, err)
    code, out, err = build(path("w_b"), "b-t", "--force")
    ok(code == 0, out + err)
    leftovers = [f for f in os.listdir(path("skills")) if ".building-" in f or ".old-" in f]
    ok(not leftovers, "staging leftovers: %s" % leftovers)
    md = open(path("skills", "b-t", "SKILL.md"), encoding="utf-8").read()
    m = re.match(r"^---\nname: (\S+)\ndescription: (\".*\")\n---\n", md)
    ok(m and m.group(1) == "b-t", "frontmatter")
    desc = json.loads(m.group(2))
    ok(len(desc) <= 1024 and "<" not in desc and ">" not in desc, "description constraints")
    # hostile title / triggers are sanitized
    code, out, err = run("build_template_skill.py", "--work", path("w_b"), "--name", "b-t2", "--title", 'a<b>"\nc: d',
                         "--triggers", "x<y>,周报" * 50, "--out-root", path("skills"), "--format-only")
    ok(code == 0, out + err)
    md = open(path("skills", "b-t2", "SKILL.md"), encoding="utf-8").read()
    desc = json.loads(re.match(r"^---\nname: \S+\ndescription: (\".*\")\n---\n", md).group(1))
    ok(len(desc) <= 1024 and "<" not in desc, "sanitized description")


@test
def render_edge_cases():
    src = make_gov(path("r.docx"))
    extract(src, path("w_r"))
    code, out, err = build(path("w_r"), "r-t")
    ok(code == 0, out + err)
    sk = path("skills", "r-t", "scripts")
    # GBK + CRLF content, unknown role, missing image, unpaired **, escapes, control chars
    content = "[[title]] 标题\r\n[[unknown]] 未知角色\r\n![x](missing.png)\r\n正文 **未闭合\r\n\\# 不是标题 \\*星\\*\x07\r\n"
    with open(path("g.md"), "wb") as f:
        f.write(content.encode("gb18030"))
    code, out, err = run("render_docx.py", path("g.md"), "-o", path("out", "g"), base=sk)
    ok(code == 0 and os.path.exists(path("out", "g.docx")), out + err)
    ok("未知角色" in err and "找不到图片" in err and "未配对" in err, err)
    txt = [para_text(p) for p in DocxPackage(path("out", "g.docx")).doc.iter(w("p"))]
    ok("# 不是标题 *星*" in txt, txt)
    code, out, err = run("render_docx.py", path("g.md"), "-o", path("out", "g2.docx"), "--strict", base=sk)
    ok(code == 1, "--strict must fail on warnings")
    with open(path("empty.md"), "w") as f:
        f.write("\n<!-- nothing -->\n")
    code, out, err = run("render_docx.py", path("empty.md"), "-o", path("out", "e.docx"), base=sk)
    ok(code == 2 and "内容为空" in err, err)
    code, out, err = run("render_docx.py", path("nope.md"), "-o", path("out", "e.docx"), base=sk)
    ok(code == 2, err)
    code, out, err = run("render_docx.py", "--list-roles", base=sk)
    ok(code == 0 and "[[title]]" in out, out)


@test
def unicode_paths_and_large_document():
    d = Document()
    d.add_heading("大文档", 1)
    for i in range(3000):
        d.add_paragraph("第%d段正文，测试性能。" % i + "内容" * 20)
        if i % 100 == 0:
            d.add_heading("第%d章" % (i // 100 + 1), 1)
    fn = path("我的 文档 (最终版).docx")
    d.save(fn)
    t0 = time.time()
    spec = extract(fn, path("工作 目录"))
    dt = time.time() - t0
    ok(dt < 60, "too slow: %.1fs" % dt)
    ok("body" in roles_of(spec), "body found")
    code, out, err = build(path("工作 目录"), "big-t")
    ok(code == 0, out + err)
    code, out, err = run("analyze_style.py", "--work", path("工作 目录"))
    ok(code == 0, "analyze large doc: " + err)


# ===================================================== pro: writing style ===
def make_notice_real(fn):
    d = Document()
    P = lambda t, f="仿宋_GB2312", **k: _p(d, t, f, 16, **k)  # noqa
    J = WD_ALIGN_PARAGRAPH.JUSTIFY
    _p(d, "关于开展2026年度数据安全专项检查的通知", "方正小标宋简体", 22, align=WD_ALIGN_PARAGRAPH.CENTER, line_exact=36)
    d.add_paragraph()
    P("各区数据管理局，市直各单位：", align=J)
    P("为深入贯彻落实《数据安全法》有关要求，切实加强全市公共数据安全管理，经研究，决定在全市范围内开展2026年度数据安全专项检查。现将有关事项通知如下。", align=J, first_chars=2)
    P("一、检查目标", "黑体", first_chars=2)
    P("通过专项检查，全面摸清全市公共数据安全底数，及时发现和整改安全隐患，进一步健全数据安全责任体系，确保公共数据安全可控。", align=J, first_chars=2)
    P("二、检查内容", "黑体", first_chars=2)
    P("（一）制度建设情况。", "楷体_GB2312", first_chars=2)
    P("重点检查各单位数据安全管理制度建立和执行情况。一是是否明确数据安全责任人；二是是否建立数据分类分级制度。", align=J, first_chars=2)
    P("（二）技术防护情况。", "楷体_GB2312", first_chars=2)
    P("重点检查数据加密、访问控制、日志审计等技术措施落实情况，确保各项防护措施落实到位。", align=J, first_chars=2)
    P("三、工作要求", "黑体", first_chars=2)
    P("各单位要高度重视此次专项检查，主要负责同志要亲自部署、亲自过问，确保检查工作取得实效。", align=J, first_chars=2)
    P("请各单位于2026年3月15日前将自查报告报送市数据管理局。", align=J, first_chars=2)
    P("联系人：李明，联系电话：0571-87654321，手机13912345678。", align=J, first_chars=2)
    P("特此通知。", align=J, first_chars=2)
    d.add_paragraph()
    P("XX市数据管理局", align=WD_ALIGN_PARAGRAPH.RIGHT)
    P("2026年2月20日", align=WD_ALIGN_PARAGRAPH.RIGHT)
    d.save(fn)
    return fn


GOOD_GUIDE = u"""# 通知写作风格指南

## 文体定位
- 下行通知，上对下、指令性，庄重简练；不用“我们”，对下级统称“各单位”。正文约 500 字，分目标、内容、要求三部分。

## 结构
1. ★标题：关于【开展】【事项】的通知，不加标点。2. ★主送机关，以冒号结尾。3. ★开头段，以“现将有关事项通知如下。”结尾。
4. ★一级标题“一、”四字名词短语不加标点；二级标题“（一）××情况。”以句号结尾。5. ★结尾：报送要求、联系人、特此通知。6. ★落款两行。

## 常用话术
- 开头：为深入贯彻落实【依据】有关要求，切实加强【领域】管理，经研究，决定开展【事项】。现将有关事项通知如下。（有依据时用）
- 开头：为进一步加强【领域】工作，经研究，决定开展【事项】。现将有关事项通知如下。（无依据时用）
- 目标：通过【事项】，全面摸清【对象】底数，及时发现和整改【问题】，进一步健全【体系】，确保【目标】。
- 内容：重点检查【对象】情况。一是是否【要点】；二是是否【要点】。
- 要求：各单位要高度重视【事项】，主要负责同志要亲自部署、亲自过问，确保【工作】取得实效。
- 结尾：请各单位于【日期】前将【材料】报送【单位】。联系人：【姓名】，联系电话：【电话】。特此通知。

## 写作规则
- 句子平均约 35 字，不超过 60 字；分句用逗号，句号收束；列举用“一是……；二是……。”。
- 日期写作 2026年3月1日；全角标点；法规加书名号；一级标题“一、”二级标题“（一）”分别连续。
- 不编造日期、数字、单位、联系人，缺失时用【待补充：…】。

## 扩写方法
- 每条要点扩写为“动作+对象+方式”，以“确保……”收尾，40–75 字。用户未提供工作要求时用上述要求话术的通用表述；日期、联系人必须来自用户。
- 示例：要点“检查弱口令” → “（二）账号口令情况。重点检查弱口令、默认口令清理情况，确保账号管理规范可控。”

## 示例
为进一步加强全市网络安全防护工作，经研究，决定在全市范围内开展网络安全隐患排查。现将有关事项通知如下。通过隐患排查，全面摸清网络资产底数，及时发现和整改安全隐患，进一步健全网络安全责任体系，确保关键信息系统安全稳定运行。各单位要高度重视此次排查工作，主要负责同志要亲自部署、亲自过问，确保排查工作取得实效。

```rules
{"required_phrases": ["现将有关事项通知如下", "特此通知"], "avoid_phrases": ["我们", "！"]}
```
"""
GOOD_OUTLINE = u"""[[title]] 关于开展【事项】的通知
[[salutation]] 各区【单位类别】，市直各单位：
为进一步加强【领域】工作，经研究，决定开展【事项】。现将有关事项通知如下。
# 一、【目标类标题】
【写作提示：约 60 字，“通过……，确保……。”】
# 二、【内容类标题】
## （一）【××情况。】
【写作提示：40–70 字】
# 三、工作要求
各单位要高度重视【事项】，主要负责同志要亲自部署、亲自过问，确保【工作】取得实效。
请各单位于【日期】前将【材料】报送【单位】。
联系人：【姓名】，联系电话：【电话】。
特此通知。
[[signature]] 【发文机关】
[[signature]] 【成文日期】
"""


def pro_prepare(tag):
    src = make_notice_real(path("%s.docx" % tag))
    work = path("w_" + tag)
    extract(src, work)
    code, out, err = run("edit_roles.py", "--work", work, "--rename", "para_1=salutation:主送机关")
    ok(code == 0, err)
    code, out, err = run("analyze_style.py", "--work", work)
    ok(code == 0, "analyze: %s %s" % (out, err))
    return work


def write(fn, txt):
    with open(fn, "w", encoding="utf-8") as f:
        f.write(txt)


@test
def pro_style_stats_and_source():
    work = pro_prepare("ps")
    st = json.load(open(os.path.join(work, "style_stats.json"), encoding="utf-8"))
    pf = json.load(open(os.path.join(work, "style_profile.json"), encoding="utf-8"))
    ok(st["language"] == "zh", "lang")
    ok(pf["numbering"].get("heading1", {}).get("pattern") == "一、", "h1 numbering: %s" % pf["numbering"])
    ok(pf["numbering"].get("heading2", {}).get("pattern") == "（一）", "h2 numbering")
    ok(pf["heading_ending"].get("heading2") == "。" and pf["heading_ending"].get("heading1") == "none", pf["heading_ending"])
    ok(pf["date_format"] == "2026年3月1日" and pf["fullwidth_punct"], "date/punct")
    ok("salutation" in pf["expected_roles"] and "signature" in pf["expected_roles"], pf["expected_roles"])
    cats = st["formulaic"]
    ok(any(w_ == "特此通知" for w_, _ in cats.get("结尾/收束", [])), "closing formula")
    ok(any(w_ == "现将有关事项通知如下" for w_, _ in cats.get("过渡/引出", [])), "transition formula")
    ok({"固定电话", "手机号", "联系人姓名"} <= set(st["sensitive"]), "sensitive: %s" % st["sensitive"])
    src = open(os.path.join(work, "source_content.md"), encoding="utf-8").read()
    ok("[[salutation]] 各区数据管理局" in src and "# 一、检查目标" in src and "## （一）制度建设情况。" in src, src[:300])
    draft = open(os.path.join(work, "outline_draft.md"), encoding="utf-8").read()
    ok("13912345678" not in draft and "李明" not in draft and "【待补充：姓名】" in draft, "draft placeholderized")
    ok("特此通知。" in draft, "fixed formula kept in draft")
    # source_content must itself be renderable markup with known roles
    with open(os.path.join(work, "spec.json"), encoding="utf-8") as f:
        names = {r["name"] for r in json.load(f)["roles"]}
    for line in src.splitlines():
        m = re.match(r"^\[\[(\w+)\]\]", line)
        ok(not m or m.group(1) in names, "unknown role in source_content: " + line)


@test
def pro_flow_follows_edit_roles():
    work = pro_prepare("pf")
    code, out, err = run("edit_roles.py", "--work", work, "--rename", "salutation=addressee:主送")
    ok(code == 0, err)
    flow = json.load(open(os.path.join(work, "flow.json"), encoding="utf-8"))["flow"]
    roles = {f.get("role") for f in flow}
    ok("addressee" in roles and "salutation" not in roles, roles)


@test
def pro_build_requires_valid_style_files():
    work = pro_prepare("pb")
    code, out, err = build_pro(work, "pb-t")
    ok(code == 2 and "NO_STYLE" in err, err)
    write(os.path.join(work, "outline.md"), GOOD_OUTLINE)
    write(os.path.join(work, "style_guide.md"), "## 文体定位\n太短")
    code, out, err = build_pro(work, "pb-t")
    ok(code == 2 and "BAD_STYLE" in err and "常用话术" in err and "过少" in err, err)
    # privacy leak: contact from the original copied into the guide
    write(os.path.join(work, "style_guide.md"), GOOD_GUIDE + "\n联系人：李明，联系电话：0571-87654321\n")
    code, out, err = build_pro(work, "pb-t")
    ok(code == 2 and "BAD_STYLE" in err and "0571-87654321" in err, err)
    # unknown role in outline
    write(os.path.join(work, "style_guide.md"), GOOD_GUIDE)
    write(os.path.join(work, "outline.md"), GOOD_OUTLINE + "[[nonexistent]] x\n")
    code, out, err = build_pro(work, "pb-t")
    ok(code == 2 and "nonexistent" in err, err)
    # bad rules json
    write(os.path.join(work, "outline.md"), GOOD_OUTLINE)
    write(os.path.join(work, "style_guide.md"), GOOD_GUIDE.replace('"avoid_phrases"', 'avoid_phrases'))
    code, out, err = build_pro(work, "pb-t")
    ok(code == 2 and "JSON" in err, err)
    ok(not os.path.exists(path("skills", "pb-t")), "nothing installed on failure")


@test
def pro_end_to_end_expand_from_key_points():
    work = pro_prepare("pe")
    write(os.path.join(work, "style_guide.md"), GOOD_GUIDE)
    write(os.path.join(work, "outline.md"), GOOD_OUTLINE)
    code, out, err = build_pro(work, "pe-t")
    ok(code == 0 and "结构骨架 outline.md 可渲染" in out and "风格检查器可运行" in out, out + err)
    sk = path("skills", "pe-t")
    for f in ("references/style_guide.md", "assets/outline.md", "assets/style_profile.json", "references/style_stats.json",
              "scripts/style_lint.py", "scripts/style_common.py"):
        ok(os.path.isfile(os.path.join(sk, f)), "missing " + f)
    ok(not os.path.exists(os.path.join(sk, "references", "source_example.md")), "source NOT kept by default")
    guide = open(os.path.join(sk, "references", "style_guide.md"), encoding="utf-8").read()
    ok("```rules" not in guide, "rules block stripped from installed guide")
    prof = json.load(open(os.path.join(sk, "assets", "style_profile.json"), encoding="utf-8"))
    ok("特此通知" in prof["required_phrases"], "rules merged into profile")
    md = open(os.path.join(sk, "SKILL.md"), encoding="utf-8").read()
    ok("只需用户提供核心内容" in md and "绝不编造" in md and "style_lint.py" in md, "pro SKILL.md workflow")
    allfiles = "".join(open(os.path.join(dp, f), encoding="utf-8", errors="ignore").read()
                       for dp, _, fs in os.walk(sk) for f in fs if f.endswith((".md", ".json")))
    ok("13912345678" not in allfiles and "0571-87654321" not in allfiles and "李明" not in allfiles, "no PII in skill")
    scripts = os.path.join(sk, "scripts")
    good = (u"[[title]] 关于开展2026年度个人信息保护检查的通知\n[[salutation]] 各区数据管理局，市直各单位：\n"
            u"为进一步加强全市个人信息保护工作，经研究，决定开展个人信息保护检查。现将有关事项通知如下。\n"
            u"# 一、检查目标\n通过专项检查，全面摸清个人信息处理底数，确保个人信息安全。\n# 二、检查内容\n"
            u"## （一）授权同意情况。\n重点检查收集个人信息的授权情况，确保授权规范。\n## （二）存储加密情况。\n"
            u"重点检查个人信息加密存储情况，确保存储安全。\n# 三、工作要求\n各单位要高度重视此次检查。\n"
            u"请各单位于2026年4月20日前将自查报告报送市数据管理局。\n特此通知。\n"
            u"[[signature]] XX市数据管理局\n[[signature]] 2026年3月25日\n")
    write(path("good.md"), good)
    code, out, err = run("style_lint.py", path("good.md"), base=scripts)
    ok(code == 0 and "0 个错误" in out, out + err)
    ok("含「XX」" in out, "XX is only a hint")
    code, out, err = run("render_docx.py", path("good.md"), "-o", path("out", "pe.docx"), base=scripts)
    ok(code == 0 and "格式校验通过" in out, out + err)
    bad = (u"[[title]] 关于开展培训的通知。\n各单位：\n为了提升意识,决定开展培训\n# 1. 培训对象\n全体员工。\n"
           u"# 三、培训时间\n2026-04-01开始，我们非常重视！\n## （二）方式\n线上。联系人：【待补充：姓名】\n")
    write(path("bad.md"), bad)
    code, out, err = run("style_lint.py", path("bad.md"), "--json", base=scripts)
    res = json.loads(out)
    msgs = " ".join(x["message"] for x in res)
    for needle in ("残留占位", "「1.」与原文体系「一、」不一致", "期望 1，实际 3", "期望 1，实际 2", "半角标点", "2026-04-01",
                   "以「。」结尾", "结尾为「。」", "salutation", "特此通知", "要求避免的表达「我们」"):
        ok(needle in msgs, "lint missing [%s]: %s" % (needle, msgs))
    ok(code == 1, "placeholder -> exit 1")
    code, out, err = run("render_docx.py", path("bad.md"), "-o", path("out", "bad.docx"), base=scripts)
    ok(code == 2 and "风格错误" in err and not os.path.exists(path("out", "bad.docx")), "render refuses: " + err)
    code, out, err = run("render_docx.py", path("bad.md"), "-o", path("out", "bad.docx"), "--allow-placeholders", base=scripts)
    ok(code == 0, "allow-placeholders renders: " + err)


@test
def pro_keep_source_text_consent_and_blocking():
    work = pro_prepare("pk")
    write(os.path.join(work, "style_guide.md"), GOOD_GUIDE)
    write(os.path.join(work, "outline.md"), GOOD_OUTLINE)
    code, out, err = build_pro(work, "pk-t", "--keep-source-text")
    ok(code == 0, out + err)
    ok(os.path.isfile(path("skills", "pk-t", "references", "source_example.md")), "source kept with consent")
    # an ID number in the original must block keeping the source text
    with open(os.path.join(work, "source_content.md"), "a", encoding="utf-8") as f:
        f.write("身份证号：110101199003077777\n")
    code, out, err = build_pro(work, "pk-t2", "--keep-source-text")
    ok(code == 2 and "SENSITIVE" in err, err)


@test
def pro_lint_numbering_resets_under_new_parent():
    work = pro_prepare("pn")
    write(os.path.join(work, "style_guide.md"), GOOD_GUIDE)
    write(os.path.join(work, "outline.md"), GOOD_OUTLINE)
    code, out, err = build_pro(work, "pn-t")
    ok(code == 0, out + err)
    txt = (u"# 一、甲\n## （一）子一。\n## （二）子二。\n# 二、乙\n## （一）子一。\n## （二）子二。\n"
           u"现将有关事项通知如下。特此通知。\n[[salutation]] 各单位：\n[[signature]] 某局\n")
    write(path("num.md"), txt)
    code, out, err = run("style_lint.py", path("num.md"), "--json", base=path("skills", "pn-t", "scripts"))
    res = json.loads(out)
    ok(not any("编号" in x["message"] for x in res), "numbering resets per parent: %s" % res)


@test
def pro_english_document():
    d = Document()
    d.add_heading("Quarterly Update", 0)
    d.add_paragraph("Dear Partners,")
    for i in range(4):
        d.add_heading("%d. Section %d" % (i + 1, i + 1), 1)
        d.add_paragraph("We are pleased to share the progress for this quarter. Revenue grew steadily, and we expanded "
                        "into two new markets. Please do not hesitate to contact us with any questions.")
    d.add_paragraph("Best regards,")
    d.save(path("en.docx"))
    work = path("w_en")
    extract(path("en.docx"), work)
    code, out, err = run("analyze_style.py", "--work", work)
    ok(code == 0, err)
    st = json.load(open(os.path.join(work, "style_stats.json"), encoding="utf-8"))
    ok(st["language"] == "en" and st["sentences"]["unit"] == "词", "english stats")
    ok(any(p for p, _ in st["formulaic"].get("closing", [])), "english closing formula")


@test
def pro_analyze_without_extract_fails_cleanly():
    os.makedirs(path("w_empty"), exist_ok=True)
    code, out, err = run("analyze_style.py", "--work", path("w_empty"))
    ok(code == 2 and "NO_WORK" in err, err)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-k", default="")
    ap.add_argument("--keep", action="store_true")
    a = ap.parse_args()
    failed = 0
    for t in TESTS:
        if a.k not in t.__name__:
            continue
        t0 = time.time()
        try:
            t()
            print("PASS  %-45s %.1fs" % (t.__name__, time.time() - t0))
        except Exception as e:
            failed += 1
            print("FAIL  %-45s %s" % (t.__name__, e))
            if not isinstance(e, AssertionError):
                traceback.print_exc()
    print("\n%s：%d 个失败。临时目录：%s" % ("全部通过" if not failed else "存在失败", failed, TMP))
    if not a.keep and not failed:
        shutil.rmtree(TMP, ignore_errors=True)
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
