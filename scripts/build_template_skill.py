# -*- coding: utf-8 -*-
"""Build a reusable template skill from the output of extract_format.py (+ edit_roles.py).

Usage:
    python3 build_template_skill.py --work <work_dir> --name <skill-name> --title "<模板中文名>"
        [--out-root DIR] [--triggers "周报,项目周报"] [--force] [--allow-mismatch]

Default out-root: $DOCX_TEMPLATE_SKILLS_DIR, else ~/.agents/skills.
Creates <out-root>/<skill-name>/:
    SKILL.md, assets/template.docx, assets/roles.json, scripts/render_docx.py,
    scripts/docx_fmt_lib.py, references/format_spec.md, references/example.md
The skill is built in a temporary directory, self-tested (every role, emphasis, list restart,
table, picture, blank/pagebreak, template privacy), and only then moved into place atomically.
Exit codes: 0 ok, 1 self-test failed (nothing installed), 2 input error, 3 internal error.
"""
import argparse
import json
import os
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import zipfile
import zlib

from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from docx_fmt_lib import (CT_NS, LIB_VERSION, NS, PR_NS, DocxError, DocxPackage, FormatContext,  # noqa: E402
                          dominant_run, effective_paragraph, iter_blocks, one_line, para_text, run_cli,
                          safe_xml, sig_diff, signature, table_style_id, w)

R_ATTRS = ("{%s}id" % NS["r"], "{%s}embed" % NS["r"], "{%s}link" % NS["r"], "{%s}pict" % NS["r"])
MAIN_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
DOC_REL_DROP = {"image", "hyperlink", "oleObject", "chart", "diagramData", "diagramLayout", "diagramQuickStyle",
                "diagramColors", "diagramDrawing", "package", "video", "audio", "media", "customXml", "subDocument",
                "aFChunk", "vbaProject", "keyMapCustomizations", "comments", "commentsExtended", "commentsIds",
                "commentsExtensible", "people", "glossaryDocument", "control", "embeddings", "attachedTemplate",
                "recipientData", "mailMergeSource", "mailMergeHeaderSource", "wordVbaData", "vbaData"}
PKG_REL_DROP = {"thumbnail", "custom-properties", "digital-signature/origin"}
SETTINGS_DROP = ("documentProtection", "writeProtection", "mailMerge", "attachedTemplate", "docVars",
                 "rsids", "trackRevisions", "linkStyles")
NAME_RE = re.compile(r"^[a-z0-9]+(-[a-z0-9]+)*$")


def xml_bytes(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ------------------------------------------------------- template docx -----
def strip_template(src, dst):
    """Copy the package keeping styles/theme/numbering/fonts/header/footer/sectPr; remove body
    content, macros, comments, protection, mail merge, thumbnails and personal metadata."""
    pkg = DocxPackage(src)
    zin = pkg.zip
    doc_part = pkg.doc_part
    doc = pkg.doc
    body = doc.find(w("body"))
    final_sect = body.find(w("sectPr"))
    if final_sect is None:
        sps = [s for s in (p.find("w:pPr/w:sectPr", NS) for p in body.iter(w("p"))) if s is not None]
        final_sect = sps[-1] if sps else None
    for c in list(body):
        body.remove(c)
    if final_sect is not None:
        body.append(final_sect)
    overrides = {doc_part: xml_bytes(doc)}
    used = set()
    for el in doc.iter():
        for a in R_ATTRS:
            if el.get(a):
                used.add(el.get(a))
    d, b = os.path.split(doc_part)
    rels_name = "%s/_rels/%s.rels" % (d, b) if d else "_rels/%s.rels" % b
    rels = pkg.xml(rels_name)
    if rels is not None:
        for rel in list(rels):
            t = rel.get("Type", "").rsplit("/", 1)[-1]
            if t in DOC_REL_DROP and rel.get("Id") not in used:
                rels.remove(rel)
        overrides[rels_name] = xml_bytes(rels)
    prels = pkg.xml("_rels/.rels")
    for rel in list(prels):
        t = rel.get("Type", "")
        if any(t.endswith("/" + x) for x in PKG_REL_DROP):
            prels.remove(rel)
    overrides["_rels/.rels"] = xml_bytes(prels)

    def part_xml(name):
        return safe_xml(overrides[name]) if name in overrides else pkg.xml(name)

    names = pkg.names
    reachable, stack = set(), ["_rels/.rels"]
    while stack:
        rn = stack.pop()
        if rn in reachable or rn not in names:
            continue
        reachable.add(rn)
        base_dir = os.path.dirname(os.path.dirname(rn))
        root = part_xml(rn)
        for rel in (root if root is not None else []):
            if rel.get("TargetMode") == "External":
                continue
            tgt = rel.get("Target") or ""
            tgt = tgt.lstrip("/") if tgt.startswith("/") else os.path.normpath(os.path.join(base_dir, tgt)).replace("\\", "/")
            reachable.add(tgt)
            pd, pb = os.path.split(tgt)
            stack.append("%s/_rels/%s.rels" % (pd, pb) if pd else "_rels/%s.rels" % pb)
    keep = {n for n in names if n in reachable or n == "[Content_Types].xml"}

    def scrub(name, data):
        base = name.rsplit("/", 1)[-1]
        if re.match(r"^(footnotes|endnotes)\.xml$", base) and name.startswith(d):
            root = safe_xml(data)
            for fn in list(root):
                if fn.get(w("type")) not in ("separator", "continuationSeparator", "continuationNotice"):
                    root.remove(fn)
            return xml_bytes(root)
        if base == "settings.xml" and name.startswith(d):
            root = safe_xml(data)
            for tag in SETTINGS_DROP:
                for x in root.findall(w(tag)):
                    root.remove(x)
            return xml_bytes(root)
        if name == "docProps/core.xml":
            root = safe_xml(data)
            for el in root:
                if etree.QName(el).localname in ("title", "subject", "creator", "lastModifiedBy", "description",
                                                 "keywords", "category", "contentStatus", "identifier"):
                    el.text = ""
                if etree.QName(el).localname == "revision":
                    el.text = "1"
            return xml_bytes(root)
        if name == "docProps/app.xml":
            root = safe_xml(data)
            for el in list(root):
                if etree.QName(el).localname in ("Company", "Manager", "HyperlinkBase", "HLinks"):
                    root.remove(el)
                elif etree.QName(el).localname == "Template":
                    el.text = "Normal.dotm"
            return xml_bytes(root)
        if name == "[Content_Types].xml":
            root = safe_xml(data)
            for ov in list(root.findall("{%s}Override" % CT_NS)):
                pn = ov.get("PartName", "").lstrip("/")
                if pn not in keep:
                    root.remove(ov)
                elif pn == doc_part:
                    ov.set("ContentType", MAIN_CT)  # .dotx/.docm -> plain document
            return xml_bytes(root)
        return data

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename not in keep:
                continue
            data = overrides.get(item.filename)
            if data is None:
                data = zin.read(item.filename)
            zi = zipfile.ZipInfo(item.filename, date_time=(2020, 1, 1, 0, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(zi, scrub(item.filename, data))


# -------------------------------------------------------------- docs -------
def md_cell(s):
    return one_line(s).replace("|", "\\|").replace("`", "'")


def writable(roles):
    return [r for r in roles if not r.get("exclude") and not r.get("is_figure")]


def roles_table(roles):
    rows = ["| 写法 | 含义 | 格式 |", "|---|---|---|"]
    for r in writable(roles):
        how = []
        if r.get("md"):
            how.append("`%s 文字`" % r["md"])
        elif r["name"] == "body":
            how.append("直接写一行文字")
        how.append("`[[%s]] 文字`" % r["name"])
        fmt = "%s；%s" % (r["font_summary"], r["paragraph_summary"])
        if r.get("auto_number"):
            fmt += "；**Word 自动编号，不要手写序号**"
        if r.get("blank_after"):
            fmt += "；其后自动空 %d 行" % r["blank_after"]
        label = md_cell(r["label"])
        if r.get("samples"):
            label += "（原文例：%s）" % md_cell(r["samples"][0][:24])
        rows.append("| %s | %s | %s |" % (" 或 ".join(how), label, md_cell(fmt)))
    return "\n".join(rows)


def page_md(spec):
    out = []
    if not spec["sections"]:
        return "- Word 默认页面"
    s = spec["sections"][-1]
    out.append("- 纸张 %s %s（%s × %s cm）；页边距 上%s / 下%s / 左%s / 右%s cm，装订线 %s cm；页眉 %s cm / 页脚 %s cm" % (
        s.get("paper"), s.get("orientation"), s.get("page_width_cm"), s.get("page_height_cm"),
        s.get("margin_top_cm"), s.get("margin_bottom_cm"), s.get("margin_left_cm"), s.get("margin_right_cm"),
        s.get("margin_gutter_cm", 0), s.get("margin_header_cm"), s.get("margin_footer_cm")))
    if s.get("lines_per_page") or s.get("chars_per_line"):
        out.append("- 文档网格：%s，每页 %s 行，每行 %s 字" % (s.get("doc_grid_type"), s.get("lines_per_page", "-"),
                                                     s.get("chars_per_line", "-")))
    if s.get("columns"):
        out.append("- 分栏：%s 栏" % s["columns"])
    for hf in s.get("headers_footers", []):
        for p in hf["paragraphs"]:
            desc = md_cell(p["text"] or "")
            if p["fields"]:
                desc += "（自动域：%s）" % "/".join(p["fields"])
            if p.get("border"):
                desc += "（含横线）"
            if p.get("has_image"):
                desc += "（含图片/Logo）"
            out.append("- %s·%s：%s —— %s" % (hf["kind"], hf["type"], desc or "空", p["format"]))
    if len(spec["sections"]) > 1:
        out.append("- 原文档有 %d 个分节，模板采用最后一节（正文节）的设置" % len(spec["sections"]))
    return "\n".join(out)


def example_lines(roles, spec):
    lines = []
    for r in sorted(writable(roles), key=lambda r: r.get("first_idx", 0)):
        if not r.get("samples"):
            continue
        t = one_line(r["samples"][0], 60).replace("**", "")
        if r.get("md"):
            lines.append("%s %s" % (r["md"], t))
        elif r["name"] == "body":
            lines.append(t)
        else:
            lines.append("[[%s]] %s" % (r["name"], t))
    if spec.get("tables"):
        lines += ["| 列一 | 列二 |", "|---|---|", "| 内容 | 内容 |"]
    return lines[:16]


def sanitize_title(s):
    s = re.sub(r"[<>\r\n\t\"`]", "", s or "").strip()
    return s[:30] or "Word"


def build_description(title, triggers):
    trig = "、".join(triggers[:8]) or title
    desc = ("按「%s」的固定排版生成 Word(.docx) 文档：页面、页边距、字体字号、行距、字间距、缩进、页眉页脚、编号等均从用户原始文档精确提取，"
            "生成后自动校验格式。用户要写、起草、排版或导出%s类文档，或说“按我的模板/用之前的格式/%s格式”，"
            "或给出内容要求整理成这种 Word 文档时，都应使用本 skill，不要手动设置格式。" % (title, trig, title))
    return desc[:1000]


def build_skill_md(name, title, spec, roles, triggers):
    desc = build_description(title, triggers)
    emph = [r for r in writable(roles) if r.get("emph_summary")]
    lists = [r for r in writable(roles) if r.get("auto_number") and r.get("num_fmt") not in (None, "bullet", "none")
             and not r["name"].startswith("heading")]
    notes = []
    if emph:
        notes.append("- `**文字**`：段内强调，套用原文中的段内特殊格式（%s）。" % "；".join(
            "%s：%s" % (r["name"], r["emph_summary"]) for r in emph[:3]))
    else:
        notes.append("- `**文字**`：段内加粗强调。")
    if lists:
        notes.append("- 编号列表（%s）：被其他段落隔开的两组列表会各自从 1 开始编号。" % "、".join(r["name"] for r in lists))
    if spec.get("tables"):
        t = spec["tables"][0]
        notes.append("- 表格：用 Markdown 表格书写，第一行为表头；边框、表头和表体格式沿用原文第一个表格（表头：%s；表体：%s）。"
                     "不支持合并单元格，需要时生成后在 Word 中合并。" % (
                         (t.get("header") or {}).get("summary", "-"), (t.get("body") or {}).get("summary", "-")))
    else:
        notes.append("- 表格：用 Markdown 表格书写，第一行为表头（原文没有表格，使用细实线边框，文字用正文字体）。")
    has_caption = any(r["name"] == "caption" for r in writable(roles))
    warn = spec.get("warnings") or []
    font_note = ""
    if spec.get("uncommon_fonts"):
        font_note = ("\n\n本模板使用了 %s 等字体。如果用户反映打开后“字体不对”，通常是电脑没有安装这些字体："
                     "格式定义本身是正确的，安装字体后就会正常显示。" % "、".join(spec["uncommon_fonts"][:5]))
    has_header_text = any(p["text"] for s in spec["sections"][-1:] for hf in s.get("headers_footers", [])
                          for p in hf["paragraphs"])
    hf_note = ""
    if has_header_text:
        hf_note = ("\n\n模板中的页眉页脚文字是从原文复制的。如果这些文字和新文档的内容有关（例如原文标题、文号、日期），"
                   "用 `[[header]] 新文字` 或 `[[footer]] 新文字` 替换；页码等自动域会保留。只替换文字，格式不变。")
    return u"""---
name: {name}
description: {desc}
---

# {title} 模板

这个 skill 由 template-anydocx-pro 从用户的文档「{src}」生成。`assets/template.docx` 保存了原文的样式、主题字体、页面设置、页眉页脚和编号定义，`assets/roles.json` 保存了每种段落的原始格式。渲染脚本会直接复用这些定义，生成后还会逐段校验格式。所以**不要**手动设置字体、字号、行距，也不要另外用 python-docx 或其他方式排版，否则会偏离模板。

## 工作流程

1. 确认用户要写的内容。如果用户只给了主题，就参照下方“内容示例”的结构（原文结构）起草。如果内容需要事实信息（日期、单位、数字），向用户确认，不要编造。
2. 把内容按下面的写法保存为 UTF-8 的 `content.md`，放在当前任务的工作目录。
3. 运行（`{{SKILL_DIR}}` 是本文件所在目录）：
   ```bash
   python3 {{SKILL_DIR}}/scripts/render_docx.py content.md -o <输出文件名>.docx
   ```
   需要 Python 3 以及 `python-docx`、`lxml`（缺少时运行 `pip install python-docx lxml`）。
4. 检查输出：
   - 退出码为 0，并显示“格式校验通过”，才算成功。
   - 有“警告：”时（未知角色、图片缺失、标记未配对等），按提示修改 content.md 后重新生成。
   - 有“校验失败：”或退出码不为 0 时，不要把文件交给用户，先修改内容；仍然失败就如实告诉用户。
5. 把生成的 .docx 路径告诉用户。

## 内容写法（一行 = 一个段落）

{roles_table}

其他写法：
{notes}
- `[[blank]]` 空一行；`[[pagebreak]]` 分页；`<br>` 段内换行。
- `![题注](图片路径)` 插入图片，宽度自动适配版心，可以在后面加 `{{width=8cm}}` 指定宽度{cap}。图片路径相对于 content.md 所在目录。
- 原文中某些段落后面有固定空行，生成时会自动补上，不需要手动写 `[[blank]]`。
- 标为“自动编号”的段落由 Word 生成序号，手写的序号会被自动去掉。
- 要输出 `*`、`#`、`[`、`|`、`-` 本身时，在前面加 `\\`（例如 `\\*`）。
- 运行 `render_docx.py --list-roles` 可以随时查看所有可用的写法。

## 页面与页眉页脚（已内置，无需设置）

{page}{hf_note}{font_note}

## 内容示例（原文结构）

```markdown
{example}
```

## 参考

- `references/format_spec.md`：完整的格式解析报告（各节页面、表格、默认字体、标点压缩、注意事项）。用户问“这个模板是什么格式”时，读这个文件回答。
- 用户想修改模板时（例如“正文改成小四”），最稳妥的做法是让用户在 Word 里把原文档改好，再用 template-anydocx-pro 重新生成本 skill（同名覆盖）。
- 目录、脚注、文本框、合并单元格这类写作标记不支持的元素，生成后在 Word 中补充。
""".format(name=name, desc=json.dumps(desc, ensure_ascii=False), title=title, src=md_cell(spec.get("source_file")),
           roles_table=roles_table(roles), notes="\n".join(notes),
           cap="，题注按 `caption` 格式排版" if has_caption else "", page=page_md(spec),
           hf_note=hf_note, font_note=font_note, example="\n".join(example_lines(roles, spec)))


# ------------------------------------------------------------ selftest -----
def tiny_png(path):
    raw = b"".join(b"\x00" + b"\x40\x80\xc0" * 40 for _ in range(20))

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xffffffff)
    with open(path, "wb") as f:
        f.write(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 40, 20, 8, 2, 0, 0, 0)) +
                chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def selftest(skill_dir, roles, spec):
    lines_out, ok = [], True
    tmp = tempfile.mkdtemp(prefix="tplselftest_")
    try:
        content = []
        wr = writable(roles)
        for r in wr:
            sample = one_line((r.get("samples") or ["测试文本"])[0], 60).replace("**", "") or "测试文本"
            content.append("[[%s]] %s" % (r["name"], sample))
            if r.get("emph_rpr_xml"):
                content.append("[[%s]] **强调部分**普通部分文字更长一些以保证主格式" % r["name"])
        lists = [r for r in wr if r.get("auto_number") and r.get("num_fmt") not in (None, "bullet", "none")
                 and not r["name"].startswith("heading")]
        for r in lists[:1]:
            content += ["[[%s]] 列表一-1" % r["name"], "[[%s]] 列表一-2" % r["name"], "[[blank]]",
                        "[[%s]] 列表二-1" % r["name"]]
        tiny_png(os.path.join(tmp, "img.png"))
        content += ["![图1 测试图片](img.png)", "[[pagebreak]]", "| 表头一 | 表头二 |", "|---|---|", "| 内容一 | 内容二 |",
                    "特殊字符 \\*星号\\* & < > \" ' 以及\x01控制符"]
        cpath, opath = os.path.join(tmp, "selftest.md"), os.path.join(tmp, "selftest.docx")
        with open(cpath, "w", encoding="utf-8") as f:
            f.write("\n".join(content))
        proc = subprocess.run([sys.executable, os.path.join(skill_dir, "scripts", "render_docx.py"), cpath, "-o", opath,
                               "--no-auto-blank"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=300)
        err = proc.stderr.decode("utf-8", "replace")
        if proc.returncode != 0:
            return False, ["  [失败] 渲染：退出码 %d\n%s" % (proc.returncode, err.strip())]
        lines_out.append("  [OK] 渲染 + 逐段格式校验（%d 个角色）" % len(wr))
        for ln in err.strip().splitlines():
            if "图片" in ln or "校验" in ln:
                ok = False
                lines_out.append("  [失败] " + ln)
        pkg = DocxPackage(opath)
        ctx = FormatContext(pkg)
        # numbering restart
        if lists:
            nids = []
            for p in pkg.doc.iter(w("p")):
                if para_text(p).startswith("列表"):
                    nid = p.find("w:pPr/w:numPr/w:numId", NS)
                    nids.append(nid.get(w("val")) if nid is not None else None)
            good = len(nids) == 3 and nids[0] == nids[1] and nids[2] != nids[1]
            ok &= good
            lines_out.append("  [%s] 列表分组重新编号" % ("OK" if good else "失败"))
        # table header/body
        t = (spec.get("tables") or [None])[0]
        for kind, el in iter_blocks(pkg.doc.find(w("body"))):
            if kind != "tbl":
                continue
            tsid = table_style_id(el, ctx)
            rows = el.findall(w("tr"))
            from docx_fmt_lib import table_first_row_on
            for tr, key in ((rows[0], "header"), (rows[-1], "body")):
                p = tr.find("w:tc/w:p", NS)
                cond = "firstRow" if key == "header" and table_first_row_on(el) else None
                _, pp, rp = effective_paragraph(p, ctx, tbl_style=tsid, run=dominant_run(p), cond=cond)
                exp = ((t or {}).get(key) or {}).get("sig")
                good = exp is None or exp == signature(pp, rp)
                ok &= good
                lines_out.append("  [%s] 表格%s格式%s" % ("OK" if good else "失败", "表头" if key == "header" else "表体",
                                                       "" if good else "：%s" % sig_diff(exp, signature(pp, rp))))
            break
        has_pic = pkg.doc.find(".//" + w("drawing")) is not None
        ok &= has_pic
        lines_out.append("  [%s] 图片插入" % ("OK" if has_pic else "失败"))
        txt = "".join(para_text(p) for p in pkg.doc.iter(w("p")))
        good = "*星号*" in txt and "\x01" not in txt
        ok &= good
        lines_out.append("  [%s] 转义与非法字符处理" % ("OK" if good else "失败"))
        # template privacy: no original body text remains
        tpl = DocxPackage(os.path.join(skill_dir, "assets", "template.docx"))
        body_txt = "".join(para_text(p) for p in tpl.doc.iter(w("p")))
        bad = [n for n in tpl.names if re.search(r"(vbaProject|comments|people|thumbnail|glossary)", n, re.I)]
        good = not body_txt.strip() and not bad
        ok &= good
        lines_out.append("  [%s] 模板已清除原文正文/宏/批注/缩略图%s" % ("OK" if good else "失败", "" if good else "：%s" % bad))
        return ok, lines_out
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------------------------------------------------------- style layer ----
STYLE_SECTIONS = ["文体定位", "结构", "常用话术", "写作规则", "扩写方法", "示例"]
MIN_GUIDE_CHARS = 600


def load_style_inputs(work, roles):
    """Validate style_guide.md / outline.md written by the agent; return a dict or raise."""
    need = {"style_profile.json": "analyze_style.py", "style_stats.json": "analyze_style.py",
            "style_guide.md": "按 references/style_guide_spec.md 撰写", "outline.md": "按 references/style_guide_spec.md 撰写"}
    missing = ["%s（%s）" % (f, how) for f, how in need.items() if not os.path.isfile(os.path.join(work, f))]
    if missing:
        raise DocxError("NO_STYLE", "缺少写作风格文件：%s。如只需要排版模板，请加 --format-only。" % "、".join(missing))
    with open(os.path.join(work, "style_guide.md"), encoding="utf-8") as f:
        guide = f.read()
    with open(os.path.join(work, "outline.md"), encoding="utf-8") as f:
        outline = f.read()
    with open(os.path.join(work, "style_profile.json"), encoding="utf-8") as f:
        profile = json.load(f)
    with open(os.path.join(work, "style_stats.json"), encoding="utf-8") as f:
        stats = json.load(f)
    problems = []
    heads = re.findall(r"^##\s+(.+?)\s*$", guide, re.M)
    for sec in STYLE_SECTIONS:
        if not any(sec in h for h in heads):
            problems.append("style_guide.md 缺少“## %s”章节" % sec)
    if len(re.sub(r"\s", "", guide)) < MIN_GUIDE_CHARS:
        problems.append("style_guide.md 内容过少（不足 %d 字），请按规范补充具体话术和规则" % MIN_GUIDE_CHARS)
    if re.search(u"【(填写|TODO|todo)", guide):
        problems.append("style_guide.md 中还有未完成的【填写…】标记")
    # privacy: no sensitive values from the original may leak into the reusable files
    from style_common import BLOCKING_SENSITIVE, find_sensitive
    leaks = []
    for fname, txt in (("style_guide.md", guide), ("outline.md", outline)):
        for kind, vals in find_sensitive(txt).items():
            orig = set((stats.get("sensitive") or {}).get(kind, []))
            hit = [v for v in vals if v in orig or kind in BLOCKING_SENSITIVE]
            if hit:
                leaks.append("%s 含原文%s：%s" % (fname, kind, "、".join(hit[:3])))
    problems += leaks
    # outline must be renderable markup with known roles
    names = {r["name"] for r in writable(roles)} | {al for r in roles for al in (r.get("aliases") or [])}
    for i, line in enumerate(outline.split("\n"), 1):
        m = re.match(r"^\s*\[\[([A-Za-z][\w-]*)\]\]", line)
        if m and m.group(1).lower() not in names | {"blank", "pagebreak", "header", "footer"}:
            problems.append("outline.md 第 %d 行使用了不存在的角色 [[%s]]" % (i, m.group(1)))
    if not re.search(r"\S", re.sub(r"<!--.*?-->", "", outline, flags=re.S)):
        problems.append("outline.md 为空")
    # optional machine rules the agent may add in style_guide.md (```rules json```)
    m = re.search(r"```rules\s*\n(.*?)```", guide, re.S)
    if m:
        try:
            extra = json.loads(m.group(1))
        except ValueError as e:
            problems.append("style_guide.md 中 ```rules 代码块不是合法 JSON：%s" % e)
            extra = {}
        for k in ("required_phrases", "avoid_phrases"):
            v = extra.get(k)
            if v is not None:
                if not isinstance(v, list) or not all(isinstance(x, str) and 0 < len(x) <= 40 for x in v):
                    problems.append("rules.%s 必须是字符串数组（每项 1-40 字）" % k)
                else:
                    profile[k] = v[:30]
        for k in ("numbering", "heading_ending"):
            if isinstance(extra.get(k), dict):
                profile[k].update(extra[k])
    if problems:
        raise DocxError("BAD_STYLE", "写作风格文件未通过检查：\n- " + "\n- ".join(problems))
    return {"guide": guide, "outline": outline, "profile": profile, "stats": stats}


def install_style(stage, work, style, keep_source):
    from style_common import BLOCKING_SENSITIVE, find_sensitive
    guide = re.sub(r"```rules\s*\n.*?```\s*", "", style["guide"], flags=re.S)
    with open(os.path.join(stage, "references", "style_guide.md"), "w", encoding="utf-8") as f:
        f.write(guide)
    with open(os.path.join(stage, "assets", "outline.md"), "w", encoding="utf-8") as f:
        f.write(style["outline"])
    with open(os.path.join(stage, "assets", "style_profile.json"), "w", encoding="utf-8") as f:
        json.dump(style["profile"], f, ensure_ascii=False, indent=1)
    s = style["stats"]
    slim = {k: s.get(k) for k in ("language", "total_chars", "paragraph_count", "sentences", "structure", "sections",
                                  "date_formats", "quotes", "inline_enumeration")}
    slim["roles"] = {k: {kk: v.get(kk) for kk in ("count", "chars_avg", "chars_min", "chars_max", "numbering", "endings")}
                     for k, v in (s.get("roles") or {}).items()}
    with open(os.path.join(stage, "references", "style_stats.json"), "w", encoding="utf-8") as f:
        json.dump(slim, f, ensure_ascii=False, indent=1)
    if keep_source:
        src = os.path.join(work, "source_content.md")
        with open(src, encoding="utf-8") as f:
            txt = f.read()
        blocking = [k for k in find_sensitive(txt) if k in BLOCKING_SENSITIVE]
        if blocking:
            raise DocxError("SENSITIVE", "原文含%s，不能随模板保存原文。请去掉 --keep-source-text。" % "、".join(blocking))
        with open(os.path.join(stage, "references", "source_example.md"), "w", encoding="utf-8") as f:
            f.write("<!-- 原始范文（用户同意保存）。仅用于学习写法，不要照抄其中的具体事实。 -->\n" + txt)


def style_selftest(stage):
    """The skeleton must render, and the bundled style linter must run on it."""
    tmp = tempfile.mkdtemp(prefix="tplstyle_")
    lines, ok = [], True
    try:
        outline = os.path.join(stage, "assets", "outline.md")
        out = os.path.join(tmp, "outline.docx")
        p = subprocess.run([sys.executable, os.path.join(stage, "scripts", "render_docx.py"), outline, "-o", out,
                            "--allow-placeholders"],
                           stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=300)
        err = p.stderr.decode("utf-8", "replace")
        good = p.returncode == 0 and "未知角色" not in err
        ok &= good
        lines.append("  [%s] 结构骨架 outline.md 可渲染%s" % ("OK" if good else "失败", "" if good else "：" + err.strip()[:300]))
        p = subprocess.run([sys.executable, os.path.join(stage, "scripts", "style_lint.py"), outline, "--allow-placeholders",
                            "--json"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120)
        try:
            res = json.loads(p.stdout.decode("utf-8"))
            errs = [f for f in res if f["level"] == "ERROR"]
            good = p.returncode in (0, 1) and not errs
        except ValueError:
            good, errs = False, [p.stderr.decode("utf-8", "replace")[:300]]
        ok &= good
        lines.append("  [%s] 风格检查器可运行%s" % ("OK" if good else "失败", "" if good else "：%s" % errs[:3]))
        return ok, lines
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def build_pro_skill_md(name, title, spec, roles, triggers, style, keep_source):
    base = build_skill_md(name, title, spec, roles, triggers)
    trig = "、".join(triggers[:8]) or title
    desc = ("按「%s」的排版和写作风格生成完整的 Word(.docx) 文档：格式（页面、字体字号、行距、字间距、页眉页脚、编号等）"
            "与用户原文一致，并沿用原文的结构、语气、常用话术和行文习惯，用户只需提供核心要点即可扩写成完整文档，"
            "生成前自动检查风格、生成后自动校验格式。用户要写、起草、扩写、润色或导出%s类文档，说“按我的模板/按之前的写法/%s格式”，"
            "或给出几条要点要求写成这种文档时，都应使用本 skill，不要自行发挥文风或手动排版。" % (title, trig, title))[:1000]
    base = re.sub(r"^description: .*$", "description: " + json.dumps(desc, ensure_ascii=False), base, count=1, flags=re.M)
    s = style["stats"]
    src_line = ("\n- `references/source_example.md`：用户同意保存的原始范文，仅用于学习写法，**不要照抄其中的具体事实**。"
                if keep_source else "")
    workflow = u"""## 工作流程（只需用户提供核心内容）

本模板既保留了原文的排版，也提炼了原文的写作方式（{lang}，原文约 {chars} 字，句子平均 {savg}{unit}）。用户通常只给几条要点，你负责把它扩写成一份结构、语气、话术都和原文一致的完整文档。

1. **先读写作指南**：`references/style_guide.md`（文体、结构、常用话术、写作规则、扩写方法、示例）和 `assets/outline.md`（原文结构骨架）。每次写新文档都要读，不要凭印象写。
2. **整理用户给出的事实**：列出用户提供的核心内容，并对照骨架找出缺少的**事实性**信息（日期、单位、人名、数字、电话等）。
   - 缺少关键事实时，一次性向用户问清楚（最多问 3–5 项）。用户希望先出稿，或者当前环境无法提问时，用 `【待补充：xxx】` 占位，并在交付时列出来。
   - **绝不编造**事实、数据、文号、政策名称或人名。可以按原文写法补充的，只有过渡语、套话、背景铺垫这类不涉及事实的表达。原文开头引用了法规或文件、但用户没有提供时，改用指南中不带依据的开头写法，并在交付时提示用户可以补充依据。
   - 用户原样提供的写法（例如“XX市××局”这类脱敏名称）视为事实，照写即可。
   - 骨架中的固定句（没有【】的行）可以原样使用；带【】的槽位必须填入用户提供的事实，或者写成不含具体事实的通用表述。
3. **按骨架扩写**：沿用骨架的段落顺序和角色标记，把要点扩写成完整段落。遵循 style_guide.md 中的话术、句式、编号体系和篇幅；固定套话（开头缘由、过渡句、结尾用语）按指南原样使用。用户的要点不能遗漏、不能改变原意。用户没提到的章节：属于必备部分的，按指南写成通用表述；不是必备的就删掉，不要硬凑。
4. **风格检查**：
   ```bash
   python3 {{SKILL_DIR}}/scripts/style_lint.py content.md
   ```
   - 出现“错误”（残留占位、未知角色）时必须修改。只有在用户同意先出稿时，才能加 `--allow-placeholders`。
   - “提示”（编号不一致、标点、日期格式、句子过长、缺少落款等）逐条判断：确实偏离原文风格的要修改；属于合理差异的（例如用户明确不需要落款）可以保留。
5. **渲染**（会自动先做风格检查，存在“错误”时拒绝生成）：
   ```bash
   python3 {{SKILL_DIR}}/scripts/render_docx.py content.md -o <输出文件名>.docx
   ```
   退出码为 0，并显示“格式校验通过”才算成功。用户同意保留占位符时，加 `--allow-placeholders`。
6. **交付**：给出文件路径，用 2–3 句话说明扩写了哪些部分，并列出所有 `【待补充】` 项以及需要用户核实的内容。

用户只想调整文字（例如“语气再正式一点”“第二部分写详细些”）时，修改 content.md 后从第 4 步重新执行。

""".format(lang="中文" if s.get("language") == "zh" else "英文", chars=s.get("total_chars"),
           savg=(s.get("sentences") or {}).get("avg"), unit=(s.get("sentences") or {}).get("unit", "字"))
    base = re.sub(r"## 工作流程\n.*?(?=## 内容写法)", lambda m: workflow, base, count=1, flags=re.S)
    refs = (u"\n- `references/style_guide.md`：**写作风格指南**（每次写作必读）。"
            u"\n- `assets/outline.md`：原文结构骨架（角色标记 + 写作提示 + 固定套话）。"
            u"\n- `assets/style_profile.json`：style_lint.py 使用的风格规则（编号体系、标点、日期格式、必用/禁用表达等）。"
            u"\n- `references/style_stats.json`：原文写作风格的统计数据。" + src_line)
    base = base.replace("## 参考\n", "## 参考\n" + refs, 1)
    base = base.replace("## 内容示例（原文结构）", "## 内容示例（原文各类段落的写法）", 1)
    return base


# ---------------------------------------------------------------- main -----
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--work", required=True, help="work dir produced by extract_format.py")
    ap.add_argument("--name", required=True, help="skill name, lowercase-hyphen, e.g. weekly-report-template")
    ap.add_argument("--title", required=True, help="中文模板名，如 公司周报")
    ap.add_argument("--out-root", default=os.environ.get("DOCX_TEMPLATE_SKILLS_DIR") or os.path.expanduser("~/.agents/skills"))
    ap.add_argument("--triggers", default="", help="逗号分隔的触发词，如 周报,项目周报")
    ap.add_argument("--force", action="store_true", help="replace an existing skill with the same name")
    ap.add_argument("--allow-mismatch", action="store_true", help="install even if the self-test fails (not recommended)")
    ap.add_argument("--keep-source-text", action="store_true",
                    help="also store the original text (source_content.md) as a reference example. Only with the user's consent")
    ap.add_argument("--format-only", action="store_true", help="build without the writing-style layer (like template-anydocx)")
    a = ap.parse_args()

    if not NAME_RE.match(a.name) or len(a.name) > 64:
        raise DocxError("BAD_NAME", "skill 名称只能包含小写字母、数字和单个连字符（如 weekly-report-template），最长 64：%s" % a.name)
    if a.name in ("template-anydocx", "template-anydocx-pro"):
        raise DocxError("BAD_NAME", "不能使用与生成器相同的名称。")
    spec_path = os.path.join(a.work, "spec.json")
    if not os.path.isfile(spec_path) or not os.path.isfile(os.path.join(a.work, "source.docx")):
        raise DocxError("NO_WORK", "工作目录不完整（缺少 spec.json 或 source.docx），请先运行 extract_format.py。")
    with open(spec_path, encoding="utf-8") as f:
        spec = json.load(f)
    roles = spec["roles"]
    names = [r["name"] for r in roles]
    if len(set(names)) != len(names):
        raise DocxError("BAD_SPEC", "spec.json 中角色名重复：%s。请用 edit_roles.py 修正。" % names)
    if not writable(roles):
        raise DocxError("BAD_SPEC", "没有可写的段落角色。")
    style = None if a.format_only else load_style_inputs(a.work, roles)
    title = sanitize_title(a.title)
    triggers = [sanitize_title(t)[:15] for t in re.split(r"[,，、;；]", a.triggers) if sanitize_title(t).strip() and t.strip()]

    out_root = os.path.abspath(os.path.expanduser(a.out_root))
    os.makedirs(out_root, exist_ok=True)
    final = os.path.join(out_root, a.name)
    if os.path.exists(final) and not a.force:
        raise DocxError("EXISTS", "目标已存在：%s。确认覆盖请加 --force，或换一个名称。" % final)
    stage = tempfile.mkdtemp(prefix=".%s.building-" % a.name, dir=out_root)
    try:
        for sub in ("assets", "scripts", "references"):
            os.makedirs(os.path.join(stage, sub))
        strip_template(os.path.join(a.work, "source.docx"), os.path.join(stage, "assets", "template.docx"))
        keep = ("name", "label", "md", "ppr_xml", "rpr_xml", "emph_rpr_xml", "emph_summary", "blank_after",
                "blank_ppr_xml", "auto_number", "num_id", "num_ilvl", "num_fmt", "is_figure", "exclude", "aliases",
                "font_summary", "paragraph_summary", "signature", "samples")
        cfg = {"generator_version": LIB_VERSION, "source_file": spec.get("source_file"),
               "roles": [{k: r.get(k) for k in keep if r.get(k) is not None} for r in roles],
               "tables": [{k: t.get(k) for k in ("tblPr_xml", "total_width_twips", "col_widths_twips", "header", "body")}
                          for t in spec.get("tables", [])[:1]]}
        for r in cfg["roles"]:
            r["samples"] = [one_line(s, 24) for s in r.get("samples", [])[:1]]
        with open(os.path.join(stage, "assets", "roles.json"), "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=1)
        for fn in ("render_docx.py", "docx_fmt_lib.py", "style_lint.py", "style_common.py"):
            shutil.copyfile(os.path.join(HERE, fn), os.path.join(stage, "scripts", fn))
        shutil.copyfile(os.path.join(a.work, "report.md"), os.path.join(stage, "references", "format_spec.md"))
        if style:
            install_style(stage, a.work, style, a.keep_source_text)
            md = build_pro_skill_md(a.name, title, spec, roles, triggers, style, a.keep_source_text)
        else:
            md = build_skill_md(a.name, title, spec, roles, triggers)
        with open(os.path.join(stage, "SKILL.md"), "w", encoding="utf-8") as f:
            f.write(md)
        with open(os.path.join(stage, "references", "example.md"), "w", encoding="utf-8") as f:
            f.write("\n".join(example_lines(roles, spec)) + "\n")

        ok, lines = selftest(stage, roles, spec)
        if style:
            ok2, lines2 = style_selftest(stage)
            ok, lines = ok and ok2, lines + lines2
        print("格式自检：")
        print("\n".join(lines))
        if not ok and not a.allow_mismatch:
            print("自检未通过，未安装。请根据上面的失败项排查（常见原因见 references/troubleshooting.md）。")
            sys.exit(1)
        backup = None
        if os.path.exists(final):
            backup = final + ".old-%d" % os.getpid()
            os.rename(final, backup)
        os.rename(stage, final)
        stage = None
        if backup:
            shutil.rmtree(backup, ignore_errors=True)
    finally:
        if stage and os.path.exists(stage):
            shutil.rmtree(stage, ignore_errors=True)
    print("已安装模板 skill：%s" % final)
    print("可写角色：%s" % "、".join(r["name"] for r in writable(roles)))
    unnamed = [r["name"] for r in writable(roles) if re.match(r"^para_\d+$", r["name"])]
    if unnamed:
        print("提示：%s 仍是自动编号的名字，用户写作时不直观。建议用 edit_roles.py --rename 起有意义的名字后，加 --force 重新生成。"
              % "、".join(unnamed))
    print("自检%s。" % ("通过" if ok else "存在差异（已按 --allow-mismatch 强制安装）"))


if __name__ == "__main__":
    run_cli(main)
