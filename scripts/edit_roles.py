# -*- coding: utf-8 -*-
"""Safely edit the roles in <work>/spec.json (instead of hand-editing JSON).

Usage examples:
    python3 edit_roles.py --work W --list
    python3 edit_roles.py --work W --rename para_1=salutation:主送机关 --rename para_2=note:附注
    python3 edit_roles.py --work W --merge heading1_2=heading1      # para written as heading1_2 -> heading1
    python3 edit_roles.py --work W --merge-variants                 # merge every detected inconsistency
    python3 edit_roles.py --work W --drop para_3 --exclude toc --include figure
    python3 edit_roles.py --work W --label body=正文 --md heading3=###

Every operation is validated; nothing is written if any operation fails. report.md is regenerated.
"""
import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from docx_fmt_lib import DocxError, run_cli, write_json_atomic  # noqa: E402
from extract_format import ROLE_LABELS, render_report  # noqa: E402

NAME_RE = re.compile(r"^[a-z][a-z0-9_]{0,31}$")
RESERVED = {"blank", "pagebreak", "toc_field", "header", "footer"}


def fail(msg):
    raise DocxError("BAD_EDIT", msg)


def check_name(n):
    if not NAME_RE.match(n):
        fail("角色名 “%s” 不合法：只能用小写字母开头，包含小写字母/数字/下划线，最长 32 位。" % n)
    if n in RESERVED:
        fail("角色名 “%s” 是保留字。" % n)


def pair(s, sep="="):
    if sep not in s:
        fail("参数格式应为 A%sB：%s" % (sep, s))
    a, b = s.split(sep, 1)
    return a.strip(), b.strip()


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--work", required=True)
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--rename", action="append", default=[], metavar="OLD=NEW[:中文标签]")
    ap.add_argument("--label", action="append", default=[], metavar="NAME=中文标签")
    ap.add_argument("--merge", action="append", default=[], metavar="SRC=DST")
    ap.add_argument("--merge-variants", action="store_true")
    ap.add_argument("--drop", action="append", default=[], metavar="NAME")
    ap.add_argument("--exclude", action="append", default=[], metavar="NAME")
    ap.add_argument("--include", action="append", default=[], metavar="NAME")
    ap.add_argument("--md", action="append", default=[], metavar="NAME=#|##|-|none")
    a = ap.parse_args()

    path = os.path.join(a.work, "spec.json")
    if not os.path.isfile(path):
        fail("找不到 %s，请先运行 extract_format.py。" % path)
    with open(path, encoding="utf-8") as f:
        spec = json.load(f)
    roles = spec["roles"]

    def get(n):
        for r in roles:
            if r["name"] == n:
                return r
        fail("没有名为 “%s” 的角色。现有角色：%s" % (n, "、".join(r["name"] for r in roles)))

    changed = False
    ops = []  # (old_name, new_name|None) applied to flow.json in order
    for s in a.rename:
        old, new = pair(s)
        label = None
        if ":" in new:
            new, label = new.split(":", 1)
        r = get(old)
        check_name(new)
        if new != old and any(x["name"] == new for x in roles):
            fail("角色名 “%s” 已存在，不能重名。如需合并请用 --merge %s=%s" % (new, old, new))
        r["name"] = new
        ops.append((old, new))
        r["label"] = label or ROLE_LABELS.get(re.sub(r"_\d+$", "", new), r.get("label"))
        m = re.match(r"^heading(\d)$", new)
        r["md"] = "#" * int(m.group(1)) if m else ({"list_item": "-"}.get(new))
        for x in roles:
            if x.get("variant_of") == old:
                x["variant_of"] = new
        changed = True
    for s in a.label:
        n, lab = pair(s)
        get(n)["label"] = lab
        changed = True
    merges = [pair(s) for s in a.merge]
    if a.merge_variants:
        merges += [(r["name"], r["variant_of"]) for r in roles if r.get("variant_of")]
    for src, dst in merges:
        rs, rd = get(src), get(dst)
        if rs is rd:
            fail("不能把角色合并到自身：%s" % src)
        rd.setdefault("aliases", [])
        for al in [src] + rs.get("aliases", []):
            if al not in rd["aliases"]:
                rd["aliases"].append(al)
        rd["count"] += rs["count"]
        roles.remove(rs)
        ops.append((src, dst))
        for x in roles:
            if x.get("variant_of") == src:
                x["variant_of"] = dst
        changed = True
    for n in a.drop:
        roles.remove(get(n))
        ops.append((n, None))
        changed = True
    for n in a.exclude:
        get(n)["exclude"] = True
        changed = True
    for n in a.include:
        get(n).pop("exclude", None)
        changed = True
    for s in a.md:
        n, v = pair(s)
        if v not in ("none", "-") and not re.match(r"^#{1,9}$", v):
            fail("--md 只能设为 # ~ #########、- 或 none：%s" % v)
        new_md = None if v == "none" else v
        if new_md:
            for x in roles:
                if x.get("md") == new_md and x["name"] != n:
                    x["md"] = None
        get(n)["md"] = new_md
        changed = True

    usable = [r for r in roles if not r.get("exclude") and not r.get("is_figure")]
    if not usable:
        fail("至少需要保留一个可写的段落角色。")
    names = [r["name"] for r in roles]
    if len(set(names)) != len(names):
        fail("角色名重复：%s" % names)
    if changed:
        if not any(r["name"] == "body" for r in usable):
            print("提示：当前没有 body 角色，未加标记的普通行将使用第一个角色 “%s” 的格式。" % usable[0]["name"])
        spec["warnings"] = [x for x in spec.get("warnings", []) if "格式不统一" not in x or any(r.get("variant_of") for r in roles)]
        write_json_atomic(path, spec)
        fpath = os.path.join(a.work, "flow.json")
        if ops and os.path.isfile(fpath):
            with open(fpath, encoding="utf-8") as f:
                flow = json.load(f)
            for it in flow.get("flow", []):
                for old, new in ops:
                    if it.get("role") == old:
                        it["role"] = new
            write_json_atomic(fpath, flow)
        with open(os.path.join(a.work, "report.md"), "w", encoding="utf-8") as f:
            f.write(render_report(spec))
        print("已更新 spec.json 和 report.md")
    for r in roles:
        flag = []
        if r.get("exclude"):
            flag.append("排除")
        if r.get("variant_of"):
            flag.append("疑似 %s 的变体" % r["variant_of"])
        if r.get("aliases"):
            flag.append("别名 %s" % ",".join(r["aliases"]))
        print("  %-14s %-10s x%-3d md=%-4s 例：%s %s" % (r["name"], r["label"], r["count"], r.get("md") or "",
                                                     (r["samples"] or [""])[0][:20], ("[" + "；".join(flag) + "]") if flag else ""))


if __name__ == "__main__":
    run_cli(main)
