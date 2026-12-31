# -*- coding: utf-8 -*-
"""Check a new content.md against the template's writing-style profile before rendering.

Usage:
    python3 style_lint.py content.md [--profile ../assets/style_profile.json] [--roles ../assets/roles.json]
                          [--allow-placeholders] [--json]

Checks (each finding is ERROR or WARN):
    ERROR  placeholders left in the text (【待补充…】, XX, ____, {变量}) unless --allow-placeholders
    ERROR  unknown role tags
    WARN   numbering system per role differs from the original (e.g. "1." where the template uses "一、"),
           numbering not consecutive / not restarting under a new parent heading
    WARN   manual numbers on roles that Word numbers automatically
    WARN   heading ending punctuation differs from the original
    WARN   half-width punctuation in Chinese text, quote style, date format
    WARN   overly long sentences / paragraphs compared with the original
    WARN   missing expected parts (title, salutation, signature...), missing required phrases,
           use of phrases the style guide says to avoid
Exit codes: 0 no ERROR (warnings may exist), 1 has ERROR, 2 input problem.
"""
import argparse
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from style_common import (ASCII_PUNCT_IN_CJK, NUM_EXAMPLES, PLACEHOLDER, QUOTE_STYLES, SOFT_PLACEHOLDER, date_formats,  # noqa: E402
                          ending_of, numbering_of, split_sentences, strip_markup)


def load(path, what):
    if not os.path.isfile(path):
        sys.stderr.write("错误[NO_FILE]: 找不到%s：%s\n" % (what, path))
        sys.exit(2)
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def read_text(path):
    with open(path, "rb") as f:
        data = f.read()
    for enc in ("utf-8-sig", "gb18030"):
        try:
            return data.decode(enc).replace("\r\n", "\n").replace("\r", "\n")
        except UnicodeDecodeError:
            continue
    sys.stderr.write("错误[ENCODING]: 内容文件编码无法识别，请保存为 UTF-8\n")
    sys.exit(2)


def parse_content(text, roles_cfg):
    """Yield (line_no, role, plain_text) for paragraph lines (tables/images/markers skipped)."""
    md = {}
    names = set()
    alias = {}
    for r in roles_cfg["roles"]:
        if r.get("exclude") or r.get("is_figure"):
            continue
        names.add(r["name"])
        for al in r.get("aliases") or []:
            alias[al] = r["name"]
        if r.get("md"):
            md.setdefault(r["md"], r["name"])
    default = "body" if "body" in names else sorted(names)[0]
    out, unknown, in_comment = [], [], False
    for i, raw in enumerate(text.split("\n"), 1):
        s = raw.strip()
        if in_comment:
            if "-->" in s:
                in_comment = False
            continue
        if s.startswith("<!--"):
            if "-->" not in s:
                in_comment = True
            continue
        if not s or s.startswith("|") or s.startswith("!["):
            continue
        m = re.match(r"^\[\[([A-Za-z][\w-]*)\]\]\s?(.*)$", s)
        if m:
            name = m.group(1).lower()
            if name in ("blank", "pagebreak", "header", "footer"):
                continue
            if name not in names and name not in alias and re.sub(r"_\d+$", "", name) not in names:
                unknown.append((i, name))
                continue
            role = alias.get(name, name if name in names else re.sub(r"_\d+$", "", name))
            out.append((i, role, strip_markup(s)))
            continue
        m = re.match(r"^(#{1,9})\s+", s)
        if m:
            out.append((i, md.get(m.group(1), default), strip_markup(s)))
            continue
        if re.match(r"^[-*+]\s+", s) and "-" in md:
            out.append((i, md["-"], strip_markup(s)))
            continue
        out.append((i, default, strip_markup(s)))
    return out, unknown


def lint(content_path, profile, roles_cfg, allow_placeholders=False):
    text = read_text(content_path)
    paras, unknown = parse_content(text, roles_cfg)
    rmap = {r["name"]: r for r in roles_cfg["roles"]}
    findings = []

    def add(level, line, msg):
        findings.append({"level": level, "line": line, "message": msg})

    for ln, name in unknown:
        add("ERROR", ln, "未知角色 [[%s]]（可用：%s）" % (name, "、".join(sorted(
            r["name"] for r in roles_cfg["roles"] if not r.get("exclude") and not r.get("is_figure")))))
    if not paras:
        add("ERROR", 0, "内容为空")
        return findings
    zh = profile.get("language") == "zh"
    for ln, role, t in paras:
        for m in PLACEHOLDER.finditer(t):
            if not allow_placeholders:
                add("ERROR", ln, "残留占位内容「%s」：请向用户确认后填写，或删除该句" % m.group(0))
        m = SOFT_PLACEHOLDER.search(t)
        if m:
            add("WARN", ln, "含「%s」：如果是用户提供的真实写法可忽略，否则请向用户确认" % m.group(0))
    # numbering per role
    numbering = profile.get("numbering") or {}
    hlevel = lambda r: int(r[7:]) if re.match(r"^heading\d$", r) else None  # noqa
    counters = {}
    for ln, role, t in paras:
        lv = hlevel(role)
        if lv is not None:  # a heading resets numbering of deeper headings and of non-heading roles
            for k in list(counters):
                kl = hlevel(k)
                if (kl is not None and kl > lv) or kl is None:
                    counters.pop(k)
        key, val = numbering_of(t)
        r = rmap.get(role) or {}
        if r.get("auto_number") and key and key != "•":
            add("WARN", ln, "%s 是 Word 自动编号，不要手写序号「%s」（渲染时会自动去掉常见格式）" % (role, t[:8]))
            continue
        exp = numbering.get(role)
        if not exp:
            continue
        if key is None:
            add("WARN", ln, "%s 在原文中使用「%s」编号，此处缺少编号：%s" % (role, exp["example"], t[:20]))
            continue
        if key != exp["pattern"]:
            add("WARN", ln, "%s 的编号「%s」与原文体系「%s」不一致" % (role, NUM_EXAMPLES.get(key, key), exp["example"]))
            continue
        if val is not None:
            prev = counters.get(role)
            want = 1 if prev is None else prev + 1
            if val != want:
                add("WARN", ln, "%s 编号不连续：期望 %d，实际 %d（%s）" % (role, want, val, t[:12]))
            counters[role] = val
    # heading endings
    for ln, role, t in paras:
        exp = (profile.get("heading_ending") or {}).get(role)
        if exp is None or not t:
            continue
        got = ending_of(t)
        if got != exp:
            add("WARN", ln, "%s 结尾%s，原文同类标题%s" % (role, "无标点" if got == "none" else "为「%s」" % got,
                                                 "不加标点" if exp == "none" else "以「%s」结尾" % exp))
    # punctuation / quotes / dates
    if zh and profile.get("fullwidth_punct"):
        for ln, role, t in paras:
            m = ASCII_PUNCT_IN_CJK.search(t)
            if m:
                add("WARN", ln, "中文语境中使用了半角标点「%s」，原文统一用全角" % m.group(0))
    q = profile.get("quote_style")
    if q:
        for ln, role, t in paras:
            for k, rx in QUOTE_STYLES.items():
                if k != q and rx.search(t):
                    add("WARN", ln, "引号样式「%s」与原文「%s」不一致" % (k, q))
                    break
    df = profile.get("date_format")
    if df:
        for ln, role, t in paras:
            for k, v in date_formats(t):
                if k != df:
                    add("WARN", ln, "日期「%s」与原文格式（如 %s）不一致" % (v, df))
    # sentence / paragraph length
    smax = profile.get("sentence_max") or 0
    for ln, role, t in paras:
        if hlevel(role) or role in ("title", "caption"):
            continue
        for s in split_sentences(t, "zh" if zh else "en"):
            n = len(s) if zh else len(s.split())
            if smax and n > smax:
                add("WARN", ln, "句子过长（%d%s，原文 90%% 的句子不超过 %s）：%s…" % (n, "字" if zh else "词",
                                                                    profile.get("sentence_p90"), s[:16]))
        pl = (profile.get("para_len") or {}).get(role)
        if pl and len(t) > max(pl["max"] * 1.6, pl["p90"] * 2.2, 120):
            add("WARN", ln, "%s 段落偏长（%d 字，原文同类段落最长 %d 字），可考虑拆分" % (role, len(t), pl["max"]))
    # structure & phrases
    present = {role for _, role, _ in paras}
    for r in profile.get("expected_roles") or []:
        if r not in present and r in rmap:
            add("WARN", 0, "原文有「%s」（%s），新文档中没有。如确实不需要可忽略" % (rmap[r].get("label", r), r))
    full = "\n".join(t for _, _, t in paras)
    for ph in profile.get("required_phrases") or []:
        alts = [x.strip() for x in re.split(r"[|｜]", ph) if x.strip()]
        if alts and not any(a in full for a in alts):
            add("WARN", 0, "缺少原文固定使用的表达「%s」" % ph)
    for ph in profile.get("avoid_phrases") or []:
        if ph and ph in full:
            ln = next((l for l, _, t in paras if ph in t), 0)
            add("WARN", ln, "使用了风格指南要求避免的表达「%s」" % ph)
    return findings


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("content")
    ap.add_argument("--profile", default=os.path.join(HERE, "..", "assets", "style_profile.json"))
    ap.add_argument("--roles", default=os.path.join(HERE, "..", "assets", "roles.json"))
    ap.add_argument("--allow-placeholders", action="store_true")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    if not os.path.isfile(a.content):
        sys.stderr.write("错误[NO_FILE]: 找不到内容文件：%s\n" % a.content)
        return 2
    profile = load(a.profile, "风格配置")
    roles = load(a.roles, "角色配置")
    findings = lint(a.content, profile, roles, a.allow_placeholders)
    errors = [f for f in findings if f["level"] == "ERROR"]
    if a.json:
        print(json.dumps(findings, ensure_ascii=False, indent=1))
    else:
        for f in findings:
            print("%s  第%s行  %s" % ("错误" if f["level"] == "ERROR" else "提示", f["line"] or "-", f["message"]))
        print("风格检查：%d 个错误，%d 个提示%s" % (len(errors), len(findings) - len(errors),
                                           "" if findings else "，完全符合原文风格规则"))
    return 1 if errors else 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except Exception as e:  # noqa
        import traceback
        traceback.print_exc()
        sys.stderr.write("错误[INTERNAL]: 风格检查发生意外错误（%s: %s）\n" % (type(e).__name__, e))
        sys.exit(3)
