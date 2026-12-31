# -*- coding: utf-8 -*-
"""Shared writing-style helpers for template-anydocx-pro (no third-party deps).

Used by analyze_style.py (when building a template) and by style_lint.py (copied into
every generated template skill, used when writing new documents).
"""
import re

CN_DIGITS = "零〇一二三四五六七八九"
CN_NUMS = "一二三四五六七八九十百零〇"
CJK = u"\u4e00-\u9fff\u3400-\u4dbf"


def cn2int(s):
    """一 -> 1, 十二 -> 12, 二十 -> 20, 一百零五 -> 105. Returns None if not a numeral."""
    if not s:
        return None
    if s.isdigit():
        return int(s)
    vals = {c: i for i, c in enumerate("零一二三四五六七八九")}
    vals["〇"] = 0
    total, cur = 0, 0
    for ch in s:
        if ch in vals:
            cur = vals[ch]
        elif ch == "十":
            total += (cur or 1) * 10
            cur = 0
        elif ch == "百":
            total += (cur or 1) * 100
            cur = 0
        else:
            return None
    return total + cur


def _circled(s):
    return ord(s) - ord(u"①") + 1


# (key, regex, value-extractor). Order matters: most specific first.
NUM_PATTERNS = [
    ("第X章", re.compile(r"^第([%s\d]+)章" % CN_NUMS), lambda m: cn2int(m.group(1))),
    ("第X节", re.compile(r"^第([%s\d]+)节" % CN_NUMS), lambda m: cn2int(m.group(1))),
    ("第X条", re.compile(r"^第([%s\d]+)条" % CN_NUMS), lambda m: cn2int(m.group(1))),
    ("第X部分", re.compile(r"^第([%s\d]+)部分" % CN_NUMS), lambda m: cn2int(m.group(1))),
    ("一、", re.compile(r"^([一二三四五六七八九十百]+)、"), lambda m: cn2int(m.group(1))),
    ("（一）", re.compile(r"^[（(]([一二三四五六七八九十百]+)[）)]"), lambda m: cn2int(m.group(1))),
    ("一是", re.compile(r"^([一二三四五六七八九十]+)是"), lambda m: cn2int(m.group(1))),
    ("1.1.1", re.compile(r"^(\d+)\.(\d+)\.(\d+)(?![\d.．])"), lambda m: int(m.group(3))),
    ("1.1", re.compile(r"^(\d+)\.(\d+)(?![\d.．])"), lambda m: int(m.group(2))),
    ("1.", re.compile(r"^(\d+)[.．](?!\d)"), lambda m: int(m.group(1))),
    ("1、", re.compile(r"^(\d+)、"), lambda m: int(m.group(1))),
    ("（1）", re.compile(r"^[（(](\d+)[）)]"), lambda m: int(m.group(1))),
    ("1）", re.compile(r"^(\d+)[)）]"), lambda m: int(m.group(1))),
    ("①", re.compile(u"^([\u2460-\u2473])"), lambda m: _circled(m.group(1))),
    ("A.", re.compile(r"^([A-Z])[.．、](?![A-Za-z])"), lambda m: ord(m.group(1)) - 64),
    ("•", re.compile(u"^[•·●○■□◆◇▪]"), lambda m: None),
]
NUM_EXAMPLES = {"第X章": "第一章", "第X节": "第一节", "第X条": "第一条", "第X部分": "第一部分", "一、": "一、",
                "（一）": "（一）", "一是": "一是", "1.1.1": "1.1.1", "1.1": "1.1", "1.": "1.", "1、": "1、",
                "（1）": "（1）", "1）": "1）", "①": "①", "A.": "A.", "•": "•"}


def numbering_of(text):
    """Return (pattern_key, value) for a leading numbering, or (None, None)."""
    t = (text or "").lstrip()
    for key, rx, val in NUM_PATTERNS:
        m = rx.match(t)
        if m:
            return key, val(m)
    return None, None


PUNCT_END = u"。！？!?；;：:，,、…”’）)」』"


def ending_of(text):
    t = (text or "").rstrip()
    if not t:
        return "none"
    c = t[-1]
    return c if c in PUNCT_END else "none"


def is_cjk_text(text):
    if not text:
        return False
    cjk = len(re.findall(u"[%s]" % CJK, text))
    letters = len(re.findall(r"[A-Za-z]", text))
    return cjk >= letters * 0.5


def split_sentences(text, lang="zh"):
    if lang == "zh":
        parts = re.split(u"(?<=[。！？!?])", text)
    else:
        parts = re.split(r"(?<=[.!?])\s+", text)
    return [p.strip() for p in parts if p.strip()]


def split_clauses(text, lang="zh"):
    if lang == "zh":
        parts = re.split(u"[，。；：！？、,;:!?（）()“”\"]", text)
    else:
        parts = re.split(r"[,.;:!?()\"]", text)
    return [p.strip() for p in parts if p.strip()]


# --------------------------------------------------------------- dates ------
DATE_PATTERNS = [
    ("二〇二六年三月一日", re.compile(u"[〇零一二三四五六七八九]{4}年[一二三四五六七八九十]{1,3}月[一二三四五六七八九十]{1,3}日")),
    ("2026年03月01日", re.compile(r"(?<!\d)\d{4}年(0\d|1[0-2])月(0\d|[12]\d|3[01])日")),
    ("2026年3月1日", re.compile(r"(?<!\d)\d{4}年\d{1,2}月\d{1,2}日")),
    ("2026-03-01", re.compile(r"(?<!\d)\d{4}-\d{1,2}-\d{1,2}(?!\d)")),
    ("2026.03.01", re.compile(r"(?<!\d)\d{4}\.\d{1,2}\.\d{1,2}(?!\d)")),
    ("2026/03/01", re.compile(r"(?<!\d)\d{4}/\d{1,2}/\d{1,2}(?!\d)")),
]


def date_formats(text):
    """Return list of (format_key, matched_text) for full dates (year-month-day)."""
    out, taken = [], []
    for key, rx in DATE_PATTERNS:
        for m in rx.finditer(text or ""):
            if any(a <= m.start() < b for a, b in taken):
                continue
            if key == "2026年3月1日" and re.search(r"年0\d月|月0\d日", m.group(0)):
                continue
            taken.append((m.start(), m.end()))
            out.append((key, m.group(0)))
    return out


# --------------------------------------------------------- punctuation ------
ASCII_PUNCT_IN_CJK = re.compile(u"(?<=[%s])[,;:?!](?=[%s\\s]|$)|(?<=[%s])\\((?=[%s])" % (CJK, CJK, CJK, CJK))
QUOTE_STYLES = {"“”": re.compile(u"[“”]"), "「」": re.compile(u"[「」]"), '""': re.compile(r'"')}
PLACEHOLDER = re.compile(u"【[^】]{0,40}】|\\{[^{}\\n]{1,40}\\}|＿{2,}|_{3,}")
# "XX市…" may be a real masked name the user typed, so it is only a hint, never an error
SOFT_PLACEHOLDER = re.compile(u"[XＸ×]{2,}")

# ------------------------------------------------------ formulaic lexicon --
FORMULAIC = {
    "开头/缘由": ["为进一步", "为切实", "为全面", "为深入", "为贯彻落实", "为认真贯彻", "为了", "根据", "按照", "依据",
              "经研究", "经研究决定", "近日", "近年来", "随着", "鉴于", "为加强", "为做好", "为规范", "为推动",
              "现将", "兹定于", "兹有"],
    "过渡/引出": ["现将有关事项通知如下", "现就有关事项通知如下", "现将有关情况报告如下", "现将有关事项报告如下",
              "具体如下", "主要情况如下", "现报告如下", "现函告如下", "通知如下", "报告如下", "汇报如下", "如下"],
    "要求/语气": ["高度重视", "切实", "认真", "严格", "积极", "确保", "务必", "必须", "进一步", "加强", "着力",
              "扎实", "全面", "统筹", "推动", "落实", "抓好", "做好", "按时", "及时", "坚决"],
    "枚举/层次": ["一是", "二是", "三是", "四是", "首先", "其次", "再次", "最后", "同时", "此外", "另外"],
    "总结/成效": ["取得了", "取得明显成效", "主要做法", "存在的问题", "存在问题", "下一步", "下步", "同比", "环比",
              "增长", "完成", "累计", "圆满完成", "稳步推进"],
    "结尾/收束": ["特此通知", "特此报告", "特此函告", "特此证明", "请遵照执行", "请认真贯彻执行", "请认真贯彻落实",
              "请结合实际", "妥否，请批示", "当否，请批示", "以上报告，请审阅", "专此函达", "此复", "敬请",
              "请予支持", "盼复", "谢谢", "感谢", "此致", "敬礼"],
    "称谓/客套": ["尊敬的", "您好", "贵司", "贵单位", "我司", "我局", "我单位", "本单位", "本公司", "烦请", "谨此",
              "如有疑问", "请随时联系", "期待"],
}
FORMULAIC_EN = {
    "opening": ["Dear", "I am writing to", "We are writing to", "Thank you for", "Further to", "Following"],
    "transition": ["As follows", "In addition", "Furthermore", "Moreover", "However", "Therefore"],
    "request": ["Please", "Kindly", "We would appreciate", "Could you", "We kindly ask"],
    "closing": ["Best regards", "Kind regards", "Sincerely", "Yours faithfully", "Yours sincerely",
                "Please do not hesitate", "Should you have any questions", "Look forward to"],
}
PRONOUNS = ["我们", "我局", "我司", "我单位", "本单位", "本公司", "本部门", "我部", "我校", "我院", "你们", "你", "您",
            "各单位", "各部门", "贵司", "贵单位", "笔者", "本人", "本文", "本报告"]
MODALS = ["要", "应", "应当", "须", "必须", "务必", "可", "可以", "不得", "严禁", "鼓励", "原则上"]

# ------------------------------------------------------------ sensitive -----
SENSITIVE = {
    "身份证号": re.compile(r"(?<![\dA-Za-z])\d{17}[\dXx](?![\dA-Za-z])"),
    "银行卡号": re.compile(r"(?<!\d)\d{16,19}(?!\d)"),
    "手机号": re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)"),
    "固定电话": re.compile(r"(?<!\d)0\d{2,3}-\d{7,8}(?!\d)"),
    "邮箱": re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+"),
    "网址": re.compile(r"https?://[^\s，。；）)]+"),
    "联系人姓名": re.compile(u"(?:联系人|经办人|负责人|承办人|联系电话|联系方式)[:：]\\s*([\u4e00-\u9fff]{2,4})"),
}
BLOCKING_SENSITIVE = ("身份证号", "银行卡号")


def find_sensitive(text):
    out = {}
    for k, rx in SENSITIVE.items():
        for m in rx.finditer(text or ""):
            v = m.group(1) if rx.groups else m.group(0)
            if k == "银行卡号" and SENSITIVE["身份证号"].search(v):
                continue
            out.setdefault(k, [])
            if v not in out[k]:
                out[k].append(v)
    return out


def strip_markup(line):
    """Content-line text without render markup (role tags, **, escapes, <br>)."""
    s = re.sub(r"^\[\[[\w-]+\]\]\s?", "", line.strip())
    s = re.sub(r"^#{1,9}\s+", "", s)
    s = re.sub(r"^[-*+]\s+", "", s)
    s = s.replace("**", "")
    s = re.sub(r"<br\s*/?>", "", s)
    s = re.sub(r"\s*<!--.*?-->\s*$", "", s)
    s = re.sub(r"\\(.)", r"\1", s)
    return s.strip()
