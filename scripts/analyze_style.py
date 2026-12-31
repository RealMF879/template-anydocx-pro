# -*- coding: utf-8 -*-
"""Analyze the writing style of the parsed document (run after extract_format.py / edit_roles.py).

Usage:
    python3 analyze_style.py --work <work_dir> [--json]

Reads <work>/spec.json + <work>/flow.json and writes:
    source_content.md     the original document rewritten in render syntax (role-tagged).
                          Contains the user's original text: read it, but it is NOT copied into
                          the template unless build is run with --keep-source-text.
    style_stats.json      measured style statistics (sentence/paragraph length, numbering systems,
                          frequent phrases, formulaic expressions, pronouns, punctuation, dates,
                          opening/closing paragraphs, structure, sensitive data found)
    style_profile.json    machine-checkable rules derived from the stats (used by style_lint.py)
    style_brief.md        compact Chinese summary for the agent who writes style_guide.md
    outline_draft.md      auto-generated structure skeleton to refine into outline.md
Exit codes: 0 ok, 2 input problem, 3 internal error.
"""
import argparse
import collections
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_fmt_lib import DocxError, run_cli, write_json_atomic  # noqa: E402
from style_common import (FORMULAIC, FORMULAIC_EN, MODALS, NUM_EXAMPLES, PRONOUNS, QUOTE_STYLES,  # noqa: E402
                          ASCII_PUNCT_IN_CJK, date_formats, ending_of, find_sensitive, is_cjk_text, numbering_of,
                          split_clauses, split_sentences)

STYLE_VERSION = "1.0.0"
NON_PROSE = {"red_header", "doc_number", "caption", "toc", "figure", "signature"}


def pct(vals, q):
    if not vals:
        return 0
    vals = sorted(vals)
    k = max(0, min(len(vals) - 1, int(round(q * (len(vals) - 1)))))
    return vals[k]


FORMULA_LINE = re.compile(u"^(请|特此|联系人|联系电话|联系方式|附件|抄送|妥否|当否|以上|此复|专此|敬请|如有|此致|"
                          u"Please|Should you|If you have|Best|Kind|Sincerely|Yours)")


def is_formula_line(text):
    """Short request/closing paragraphs whose wording is the template's fixed phrasing."""
    return len(text) <= 80 and bool(FORMULA_LINE.match(text.strip()))


def placeholderize(text):
    """Replace concrete facts (dates, contacts, amounts) with 【待补充：…】 slots."""
    from style_common import DATE_PATTERNS, SENSITIVE
    t = text
    m = SENSITIVE["联系人姓名"].search(t)
    if m:
        t = t[:m.start(1)] + u"【待补充：姓名】" + t[m.end(1):]
    for k, label in (("手机号", "电话"), ("固定电话", "电话"), ("邮箱", "邮箱"), ("网址", "网址"),
                     ("身份证号", "证件号"), ("银行卡号", "账号")):
        t = SENSITIVE[k].sub(u"【待补充：%s】" % label, t)
    for _, rx in DATE_PATTERNS:
        t = rx.sub(u"【待补充：日期】", t)
    t = re.sub(u"(?<![\\d【])\\d+(\\.\\d+)?(?=\\s*(万元|元|亿元|人|个|项|天|%|％))", u"【待补充：数字】", t)
    return t


def heading_level(name):
    m = re.match(r"^heading(\d)", name or "")
    return int(m.group(1)) if m else None


def escape_md(text):
    t = text.replace("\\", "\\\\").replace("**", "\\*\\*")
    if re.match(r"^(#|[-*+]\s|\[\[|!\[|\|)", t):
        t = "\\" + t
    return t


def mark_emph(text, emph):
    t = escape_md(text)
    for e in emph[:3]:
        ee = escape_md(e.strip())
        if ee and ee in t and len(ee) < len(t):
            t = t.replace(ee, "**%s**" % ee, 1)
    return t


def source_markdown(flow, roles):
    md = {r["name"]: r.get("md") for r in roles}
    excluded = {r["name"] for r in roles if r.get("exclude")}
    out = []
    for it in flow:
        if it.get("kind") == "table":
            rows = [r for r in it["rows"] if r]
            if rows:
                n = max(len(r) for r in rows)
                out.append("| " + " | ".join(c.replace("|", "\\|") for c in rows[0] + [""] * (n - len(rows[0]))) + " |")
                out.append("|" + "---|" * n)
                for r in rows[1:]:
                    out.append("| " + " | ".join(c.replace("|", "\\|") for c in r + [""] * (n - len(r))) + " |")
            continue
        if it.get("kind") == "toc":
            out.append("<!-- 原文此处有目录 -->")
            continue
        role = it.get("role")
        if role in excluded or role is None and not it.get("text"):
            continue
        text = mark_emph(it["text"], it.get("emph") or [])
        if role == "figure" or (role or "").startswith("figure"):
            out.append("<!-- 原文此处有图片 -->")
        elif role and md.get(role):
            out.append("%s %s" % (md[role], text))
        elif role == "body":
            out.append(text)
        else:
            out.append("[[%s]] %s" % (role or "body", text))
    return "\n".join(out) + "\n"


def ngram_phrases(texts, lang, top=40):
    """Frequent multi-character expressions repeated across *different* paragraphs."""
    if lang != "zh":
        cnt = collections.Counter()
        for t in texts:
            words = re.findall(r"[A-Za-z']+", t.lower())
            seen = set()
            for n in (3, 4, 5):
                for i in range(len(words) - n + 1):
                    g = " ".join(words[i:i + n])
                    if g not in seen:
                        seen.add(g)
                        cnt[g] += 1
        return [(g, c) for g, c in cnt.most_common(top) if c >= 2]
    cnt = collections.Counter()
    for t in texts:
        seen = set()
        for clause in split_clauses(t):
            clause = re.sub(r"[\d.%％]+", "#", clause)
            for n in range(4, 11):
                for i in range(len(clause) - n + 1):
                    g = clause[i:i + n]
                    if "#" in g or not re.match(u"^[\u4e00-\u9fff]", g):
                        continue
                    if g not in seen:
                        seen.add(g)
                        cnt[g] += 1
    cands = [(g, c) for g, c in cnt.items() if c >= 2]
    cands.sort(key=lambda x: (-len(x[0]), -x[1]))
    kept = []
    for g, c in cands:
        if any(g in k and c <= kc for k, kc in kept):
            continue
        kept.append((g, c))
    kept.sort(key=lambda x: (-x[1] * len(x[0]), x[0]))
    return kept[:top]


def analyze(work):
    for f in ("spec.json", "flow.json"):
        if not os.path.isfile(os.path.join(work, f)):
            raise DocxError("NO_WORK", "工作目录缺少 %s，请先用本 skill 的 extract_format.py 解析文档。" % f)
    with open(os.path.join(work, "spec.json"), encoding="utf-8") as f:
        spec = json.load(f)
    with open(os.path.join(work, "flow.json"), encoding="utf-8") as f:
        flow = json.load(f)["flow"]
    roles = spec["roles"]
    rmap = {r["name"]: r for r in roles}
    excluded = {r["name"] for r in roles if r.get("exclude")}
    paras = [it for it in flow if it.get("kind", "para") == "para" and it.get("text")
             and it.get("role") not in excluded and not str(it.get("role") or "").startswith("figure")]
    if not paras:
        raise DocxError("NO_CONTENT", "原文没有可分析的文字内容。")
    all_text = "\n".join(p["text"] for p in paras)
    lang = "zh" if is_cjk_text(all_text) else "en"
    prose = [p for p in paras if p["role"] not in NON_PROSE and not heading_level(p["role"]) and p["role"] != "title"]
    uniq_prose, seen = [], set()
    for p in prose:
        if p["text"] not in seen:
            seen.add(p["text"])
            uniq_prose.append(p)
    dup = len(prose) - len(uniq_prose)

    # ---- per-role stats
    per_role = collections.OrderedDict()
    for p in paras:
        per_role.setdefault(p["role"], []).append(p["text"])
    role_stats = {}
    for name, texts in per_role.items():
        lens = [len(t) for t in texts]
        nums = [numbering_of(t) for t in texts]
        pats = collections.Counter(k for k, _ in nums if k)
        ends = collections.Counter(ending_of(t) for t in texts)
        st = {"count": len(texts), "chars_avg": round(sum(lens) / float(len(lens)), 1), "chars_min": min(lens),
              "chars_max": max(lens), "chars_p10": pct(lens, 0.1), "chars_p90": pct(lens, 0.9),
              "endings": dict(ends.most_common()), "examples": [t[:60] for t in texts[:4]]}
        if pats:
            k, c = pats.most_common(1)[0]
            st["numbering"] = {"pattern": k, "example": NUM_EXAMPLES.get(k, k), "share": round(c / float(len(texts)), 2),
                               "all": dict(pats)}
        r = rmap.get(name) or {}
        if r.get("auto_number"):
            st["word_auto_number"] = r["auto_number"]
        role_stats[name] = st

    # ---- sentences
    sent_lens, clause_counts, para_sents = [], [], []
    for p in uniq_prose:
        ss = split_sentences(p["text"], lang)
        para_sents.append(len(ss))
        for s in ss:
            sent_lens.append(len(s) if lang == "zh" else len(s.split()))
            clause_counts.append(len(split_clauses(s, lang)))
    sentences = {"unit": "字" if lang == "zh" else "词", "count": len(sent_lens),
                 "avg": round(sum(sent_lens) / float(len(sent_lens)), 1) if sent_lens else 0,
                 "p50": pct(sent_lens, 0.5), "p90": pct(sent_lens, 0.9), "max": max(sent_lens or [0]),
                 "clauses_per_sentence": round(sum(clause_counts) / float(len(clause_counts)), 1) if clause_counts else 0,
                 "sentences_per_paragraph": round(sum(para_sents) / float(len(para_sents)), 1) if para_sents else 0}

    # ---- lexicon
    lex = FORMULAIC if lang == "zh" else FORMULAIC_EN
    formulaic = {}
    for cat, words in lex.items():
        hits = [(wd, all_text.count(wd)) for wd in words if all_text.count(wd)]
        hits.sort(key=lambda x: -x[1])
        if hits:
            formulaic[cat] = hits
    pronouns = sorted([(x, all_text.count(x)) for x in PRONOUNS if all_text.count(x)], key=lambda x: -x[1])
    modals = sorted([(x, len(re.findall(u"(?<![\u4e00-\u9fff])%s|%s" % (x, x), all_text))) for x in MODALS
                     if x in all_text], key=lambda x: -x[1])[:10]
    phrases = ngram_phrases([p["text"] for p in uniq_prose] + [p["text"] for p in paras if heading_level(p["role"])], lang)

    # ---- inline structures
    inline_enum = collections.Counter()
    for p in uniq_prose:
        for k in ("一是", "二是", "首先", "其次", "第一，", "第二，", "（1）", "①"):
            if k in p["text"][1:]:
                inline_enum[k] += 1
    lead_ins = []
    for p in paras:
        for e in p.get("emph") or []:
            e = e.strip()
            if e and p["text"].startswith(e) and len(e) < len(p["text"]) and len(e) <= 30:
                lead_ins.append({"role": p["role"], "lead": e, "ends_with": ending_of(e)})
    # ---- punctuation / numbers / dates
    ascii_in_cjk = len(ASCII_PUNCT_IN_CJK.findall(all_text)) if lang == "zh" else 0
    quotes = {k: len(rx.findall(all_text)) for k, rx in QUOTE_STYLES.items() if rx.findall(all_text)}
    dates = collections.Counter(k for k, _ in date_formats(all_text))
    arabic = len(re.findall(r"(?<![\d.])\d+(?![\d.])", all_text))
    cn_count = len(re.findall(u"[一二三四五六七八九十两]+(?:个|项|次|名|家|条|天|批|类|种|方面|年度)", all_text))
    percent = {"%": all_text.count("%") + all_text.count("％"), "百分之": all_text.count("百分之")}

    # ---- structure
    seq = []
    for it in flow:
        name = it.get("role") if it.get("kind", "para") == "para" else it.get("kind")
        if name in excluded or name is None:
            continue
        if seq and seq[-1][0] == name:
            seq[-1][1] += 1
        else:
            seq.append([name, 1])
    structure = " → ".join("%s×%d" % (n, c) if c > 1 else n for n, c in seq)
    title_i = next((i for i, p in enumerate(paras) if p["role"] == "title"), -1)
    after_title = [p for p in paras[title_i + 1:] if p["role"] not in NON_PROSE and not heading_level(p["role"])]
    tail = [p for p in paras if p["role"] not in ("caption",)][-4:]
    sections = []
    cur = None
    for p in paras:
        if p["role"] == "heading1":
            cur = {"heading": p["text"][:40], "paragraphs": 0, "chars": 0}
            sections.append(cur)
        elif cur is not None and p["role"] not in NON_PROSE:
            cur["paragraphs"] += 1
            cur["chars"] += len(p["text"])
    sens = find_sensitive(all_text)
    body_chars = sum(len(p["text"]) for p in paras)

    stats = {"style_version": STYLE_VERSION, "source_file": spec.get("source_file"), "language": lang,
             "total_chars": body_chars, "paragraph_count": len(paras), "duplicate_prose_paragraphs": dup,
             "roles": role_stats, "sentences": sentences, "formulaic": formulaic, "pronouns": pronouns,
             "modals": modals, "frequent_phrases": phrases, "inline_enumeration": dict(inline_enum),
             "lead_ins": lead_ins[:10], "ascii_punct_in_cjk": ascii_in_cjk, "quotes": quotes,
             "date_formats": dict(dates), "numerals": {"arabic": arabic, "chinese_counted": cn_count},
             "percent": percent, "structure": structure,
             "opening": [{"role": p["role"], "text": p["text"][:200]} for p in after_title[:2]],
             "closing": [{"role": p["role"], "text": p["text"][:200]} for p in tail],
             "sections": sections, "sensitive": sens}
    profile = build_profile(stats, roles)
    write_json_atomic(os.path.join(work, "style_stats.json"), stats)
    write_json_atomic(os.path.join(work, "style_profile.json"), profile)
    with open(os.path.join(work, "source_content.md"), "w", encoding="utf-8") as f:
        f.write(source_markdown(flow, roles))
    with open(os.path.join(work, "style_brief.md"), "w", encoding="utf-8") as f:
        f.write(brief(stats, profile))
    with open(os.path.join(work, "outline_draft.md"), "w", encoding="utf-8") as f:
        f.write(outline_draft(flow, roles, role_stats))
    return stats, profile


def build_profile(stats, roles):
    writable = {r["name"] for r in roles if not r.get("exclude") and not r.get("is_figure")}
    numbering = {}
    for name, st in stats["roles"].items():
        n = st.get("numbering")
        if name in writable and n and n["share"] >= 0.6 and st["count"] >= 1 and not st.get("word_auto_number") \
                and (heading_level(name) or st["count"] >= 2) and n["pattern"] != "•":
            numbering[name] = {"pattern": n["pattern"], "example": n["example"]}
    heading_ending = {}
    for name, st in stats["roles"].items():
        if name in writable and (heading_level(name) or name == "title"):
            k, c = collections.Counter(st["endings"]).most_common(1)[0]
            if c / float(st["count"]) >= 0.8:
                heading_ending[name] = k
    s = stats["sentences"]
    date = max(stats["date_formats"].items(), key=lambda x: x[1])[0] if stats["date_formats"] else None
    quote = max(stats["quotes"].items(), key=lambda x: x[1])[0] if stats["quotes"] else None
    present = [r for r in ("red_header", "doc_number", "title", "salutation", "signature") if r in stats["roles"]
               and r in writable]
    para_len = {}
    for name, st in stats["roles"].items():
        if name in writable and name not in NON_PROSE and not heading_level(name) and name not in ("title", "salutation"):
            para_len[name] = {"min": st["chars_min"], "max": st["chars_max"], "p90": st["chars_p90"]}
    return {"style_version": STYLE_VERSION, "language": stats["language"],
            "numbering": numbering, "heading_ending": heading_ending,
            "fullwidth_punct": stats["language"] == "zh" and stats["ascii_punct_in_cjk"] <= 1,
            "quote_style": quote, "date_format": date,
            "sentence_max": int(max(s["p90"] * 1.8, s["max"] * 1.2, 60 if stats["language"] == "zh" else 35)),
            "sentence_p90": s["p90"], "para_len": para_len, "expected_roles": present,
            "required_phrases": [], "avoid_phrases": []}


def brief(stats, profile):
    L = ["# 写作风格统计摘要：%s" % stats["source_file"], "",
         "> 以下数据由脚本精确统计。请结合 source_content.md 原文阅读，按 style_guide_spec.md 撰写 style_guide.md 和 outline.md。", ""]
    s = stats["sentences"]
    L += ["## 基本面", "",
          "- 语言：%s；正文 %d 字，%d 段%s" % ("中文" if stats["language"] == "zh" else "英文", stats["total_chars"],
                                         stats["paragraph_count"], "（有 %d 段完全重复，统计时已去重）" % stats["duplicate_prose_paragraphs"]
                                         if stats["duplicate_prose_paragraphs"] else ""),
          "- 句子：平均 %s%s，中位 %s，90%% 不超过 %s，最长 %s；每句约 %s 个分句；每段约 %s 句" % (
              s["avg"], s["unit"], s["p50"], s["p90"], s["max"], s["clauses_per_sentence"], s["sentences_per_paragraph"]),
          "- 结构：%s" % stats["structure"], ""]
    L += ["## 各类段落", "", "| 角色 | 段数 | 字数(均/最小/最大) | 编号体系 | 结尾标点 | 例 |", "|---|---|---|---|---|---|"]
    for name, st in stats["roles"].items():
        n = st.get("numbering")
        num = ("%s（%d%%）" % (n["example"], n["share"] * 100) if n else "-") + (
            "；Word 自动编号" if st.get("word_auto_number") else "")
        L.append("| %s | %d | %s/%d/%d | %s | %s | %s |" % (name, st["count"], st["chars_avg"], st["chars_min"],
                                                         st["chars_max"], num, "、".join("%s×%d" % kv for kv in st["endings"].items()),
                                                         st["examples"][0][:30].replace("|", "\\|")))
    L += ["", "## 套话与常用表达（按类别，次数）", ""]
    for cat, hits in stats["formulaic"].items():
        L.append("- %s：%s" % (cat, "、".join("%s(%d)" % h for h in hits[:12])))
    if stats["frequent_phrases"]:
        L.append("- 原文反复出现的表达：%s" % "、".join("%s(%d)" % h for h in stats["frequent_phrases"][:30]))
    if stats["pronouns"]:
        L.append("- 人称/称谓：%s" % "、".join("%s(%d)" % h for h in stats["pronouns"]))
    if stats["modals"]:
        L.append("- 情态/要求词：%s" % "、".join("%s(%d)" % h for h in stats["modals"]))
    if stats["inline_enumeration"]:
        L.append("- 段内列举：%s" % "、".join("%s(%d段)" % kv for kv in stats["inline_enumeration"].items()))
    if stats["lead_ins"]:
        L.append("- 段首强调小标题：%s" % "；".join("「%s」" % x["lead"] for x in stats["lead_ins"][:5]))
    L += ["", "## 开头与结尾", ""]
    for p in stats["opening"]:
        L.append("- 开头（%s）：%s" % (p["role"], p["text"][:120]))
    for p in stats["closing"]:
        L.append("- 结尾（%s）：%s" % (p["role"], p["text"][:120]))
    L += ["", "## 规范细节", "",
          "- 标点：%s；引号：%s" % ("全角（中文标点）" if profile["fullwidth_punct"] else "存在 %d 处半角标点" % stats["ascii_punct_in_cjk"],
                               stats["quotes"] or "未使用"),
          "- 日期格式：%s" % (stats["date_formats"] or "未出现完整日期"),
          "- 数字：阿拉伯数字 %d 处，中文计数 %d 处；百分数：%s" % (stats["numerals"]["arabic"], stats["numerals"]["chinese_counted"],
                                                     stats["percent"]), ""]
    if stats["sections"]:
        L += ["## 一级章节篇幅", ""] + ["- %s：%d 段，%d 字" % (x["heading"], x["paragraphs"], x["chars"]) for x in stats["sections"]] + [""]
    if stats["sensitive"]:
        L += ["## ⚠ 原文中的具体/敏感信息（写入风格指南时必须替换为【待补充：…】）", ""]
        for k, v in stats["sensitive"].items():
            L.append("- %s：%d 处" % (k, len(v)))
        L.append("")
    L += ["## 自动推导的校验规则（style_profile.json）", "", "```json", json.dumps(profile, ensure_ascii=False, indent=1), "```", ""]
    return "\n".join(L)


def outline_draft(flow, roles, role_stats):
    md = {r["name"]: r.get("md") for r in roles}
    excluded = {r["name"] for r in roles if r.get("exclude")}
    out = ["<!-- 自动生成的结构草稿：请改写为通用骨架 outline.md。标题写成通用的【待补充：…】或保留固定标题；",
           "     正文段替换为写作提示；固定套话保留原样。 -->"]
    last = None
    for it in flow:
        if it.get("kind") == "table":
            n = max([len(r) for r in it["rows"]] or [2])
            out += ["| " + " | ".join("【表头%d】" % (i + 1) for i in range(n)) + " |", "|" + "---|" * n,
                    "| " + " | ".join("【内容】" for _ in range(n)) + " |"]
            last = None
            continue
        role = it.get("role")
        if it.get("kind") == "toc" or role in excluded or role is None:
            continue
        if role.startswith("figure"):
            out.append("<!-- 图片：![图N 题注](图片路径) -->")
            continue
        text = it.get("text", "")
        prefix = (md.get(role) + " ") if md.get(role) else ("" if role == "body" else "[[%s]] " % role)
        if heading_level(role) or role in ("title", "red_header", "doc_number", "salutation", "signature", "caption"):
            out.append(prefix + text[:60])
            last = None
        elif is_formula_line(text):
            out.append(prefix + placeholderize(text))
            last = None
        else:
            if last == role:
                out[-1] = re.sub(r"（原文 (\d+) 段）", lambda m: "（原文 %d 段）" % (int(m.group(1)) + 1), out[-1])
                continue
            out.append(prefix + "【%s：原文此处约 %d 字。（原文 1 段）】" % (role, len(text)))
            last = role
    return "\n".join(out) + "\n"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--work", required=True)
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    stats, profile = analyze(a.work)
    if a.json:
        print(json.dumps({"stats": stats, "profile": profile}, ensure_ascii=False, indent=1))
        return
    print("风格分析完成：%s，%d 字，%d 段，句子平均 %s%s" % ("中文" if stats["language"] == "zh" else "英文", stats["total_chars"],
                                              stats["paragraph_count"], stats["sentences"]["avg"], stats["sentences"]["unit"]))
    print("编号体系：%s" % ("；".join("%s=%s" % (k, v["example"]) for k, v in profile["numbering"].items()) or "无"))
    print("结构：%s" % stats["structure"][:300])
    if stats["sensitive"]:
        print("注意：原文含具体/敏感信息（%s），风格指南中必须替换为占位符。" % "、".join(stats["sensitive"]))
    for f in ("style_brief.md", "source_content.md", "outline_draft.md", "style_stats.json", "style_profile.json"):
        print("输出：%s" % os.path.join(a.work, f))


if __name__ == "__main__":
    run_cli(main)
