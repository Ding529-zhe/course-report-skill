#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""course-report-skill 跨会话反馈与缺陷台账管理工具（零第三方依赖）。

用法：
  # 1. 列出当前所有待处理（OPEN）问题
  python tools/log-feedback.py list
  python tools/log-feedback.py list --status ALL

  # 2. 追加一条新的脱敏反馈记录
  python tools/log-feedback.py add \\
      --severity P1 --type Bug --component scripts/build_report.py \\
      --title "问题简述" --symptom "异常现象" --repro "最小脱敏复现" --suggestion "建议修法"

  # 3. 修复完成后关闭并归档至「已解决归档（FIXED）」
  python tools/log-feedback.py close FB-001 --version 1.5.0 --note "已收窄正则并补单元测试"
"""

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
FEEDBACK_PATH = REPO_ROOT / "FEEDBACK.md"

OPEN_HEADER = "## 待处理问题（OPEN）"
FIXED_HEADER = "## 已解决归档（FIXED）"

# 公开仓库防敏感信息泄露正则（10-14位常见学号、Windows本机用户路径、邮箱、密钥前缀）
PII_PATTERNS = [
    ("疑似学号（长数字串）", re.compile(r"(?<!\d)20\d{8,12}(?!\d)")),
    ("疑似本机用户绝对路径", re.compile(r"[A-Za-z]:\\Users\\[^\\\s]+", re.I)),
    ("疑似邮箱地址", re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")),
    ("疑似密钥/Token", re.compile(r"(?<![A-Za-z0-9_-])(?:sk-[A-Za-z0-9]{16,}|ghp_[A-Za-z0-9]{20,})")),
]

ENTRY_RE = re.compile(r"(?m)^### \[(FB-\d{3})\] (.+)$")


def check_pii(fields: dict[str, str], allow_pii: bool = False):
    if allow_pii:
        return
    hits = []
    for fname, val in fields.items():
        if not val:
            continue
        for label, pat in PII_PATTERNS:
            m = pat.search(val)
            if m:
                hits.append(f"{fname} 命中 {label}（{m.group(0)[:24]}）")
    if hits:
        print("[BLOCKED] 检测到疑似敏感信息（本仓库公开，请脱敏后再写入）：", file=sys.stderr)
        for h in hits:
            print("  -", h, file=sys.stderr)
        sys.exit(2)


def parse_entries(text: str):
    """解析 FEEDBACK.md 中的全部 FB-xxx 条目。"""
    matches = list(ENTRY_RE.finditer(text))
    fixed_pos = text.find(FIXED_HEADER)
    entries = []
    for idx, m in enumerate(matches):
        start = m.start()
        if idx + 1 < len(matches):
            end = matches[idx + 1].start()
        else:
            end = len(text)
        # 若该条在 OPEN 区，需要截断在分隔线 --- / FIXED_HEADER 之前
        if fixed_pos != -1 and start < fixed_pos < end:
            sep_idx = text.rfind("\n---", start, fixed_pos)
            end = sep_idx if sep_idx != -1 else fixed_pos

        block = text[start:end].strip()
        fb_id = m.group(1)
        title = m.group(2).strip()

        def grab(label: str) -> str:
            r = re.search(rf"^- \*\*{re.escape(label)}\*\*：(.+)$", block, re.M)
            return r.group(1).strip().replace("`", "") if r else ""

        status = grab("状态") or ("FIXED" if (fixed_pos != -1 and start > fixed_pos) else "OPEN")
        entries.append({
            "id": fb_id,
            "title": title,
            "status": status,
            "date": grab("日期"),
            "severity": grab("严重度"),
            "type": grab("类别"),
            "component": grab("涉及模块"),
            "start": start,
            "end": end,
            "block": block,
        })
    return entries


def next_fb_id(entries) -> str:
    nums = [int(e["id"].split("-")[1]) for e in entries]
    return f"FB-{max(nums, default=0) + 1:03d}"


def cmd_list(args):
    if not FEEDBACK_PATH.exists():
        print(f"未找到台账文件：{FEEDBACK_PATH}", file=sys.stderr)
        sys.exit(1)
    text = FEEDBACK_PATH.read_text(encoding="utf-8")
    entries = parse_entries(text)
    target = args.status.upper()
    shown = [e for e in entries if target == "ALL" or e["status"].upper() == target]
    if not shown:
        print(f"当前没有状态为 {target} 的反馈记录。")
        return
    print(f"{'编号':<8} {'状态':<6} {'级别':<4} {'类别':<8} {'模块':<28} 标题")
    print("-" * 92)
    for e in shown:
        comp = (e["component"][:25] + "...") if len(e["component"]) > 28 else e["component"]
        print(f"{e['id']:<8} {e['status']:<6} {e['severity']:<4} {e['type']:<8} {comp:<28} {e['title']}")
    print(f"\n共 {len(shown)} 条（总计 {len(entries)} 条，文件：{FEEDBACK_PATH}）")


def cmd_add(args):
    if not FEEDBACK_PATH.exists():
        print(f"未找到台账文件：{FEEDBACK_PATH}", file=sys.stderr)
        sys.exit(1)
    check_pii(
        {
            "title": args.title,
            "symptom": args.symptom,
            "repro": args.repro,
            "suggestion": args.suggestion,
            "component": args.component,
        },
        allow_pii=args.allow_pii,
    )
    text = FEEDBACK_PATH.read_text(encoding="utf-8")
    entries = parse_entries(text)
    fb_id = next_fb_id(entries)
    today = dt.date.today().isoformat()

    new_block = (
        f"### [{fb_id}] {args.title.strip()}\n\n"
        f"- **状态**：`OPEN`\n"
        f"- **日期**：{today}\n"
        f"- **严重度**：`{args.severity}`\n"
        f"- **类别**：`{args.type}`\n"
        f"- **涉及模块**：`{args.component.strip()}`\n"
        f"- **现象**：{args.symptom.strip()}\n"
        f"- **最小复现**：{args.repro.strip()}\n"
        f"- **建议方案**：{args.suggestion.strip()}\n"
    )

    fixed_pos = text.find(FIXED_HEADER)
    if fixed_pos == -1:
        updated = text.rstrip() + "\n\n" + new_block
    else:
        sep_pos = text.rfind("\n---", 0, fixed_pos)
        insert_at = sep_pos if sep_pos != -1 else fixed_pos
        updated = text[:insert_at].rstrip() + "\n\n" + new_block + "\n" + text[insert_at:].lstrip("\n")

    FEEDBACK_PATH.write_text(updated, encoding="utf-8", newline="\n")
    print(f"[ADDED] {fb_id} ({args.severity} / {args.type}) -> {FEEDBACK_PATH}")


def cmd_close(args):
    if not FEEDBACK_PATH.exists():
        print(f"未找到台账文件：{FEEDBACK_PATH}", file=sys.stderr)
        sys.exit(1)
    check_pii({"note": args.note}, allow_pii=args.allow_pii)
    text = FEEDBACK_PATH.read_text(encoding="utf-8")
    entries = parse_entries(text)
    target = next((e for e in entries if e["id"].upper() == args.fb_id.upper()), None)
    if not target:
        print(f"未找到编号 {args.fb_id}", file=sys.stderr)
        sys.exit(1)
    if target["status"].upper() == "FIXED":
        print(f"{target['id']} 已处于 FIXED 状态，无需重复关闭。")
        return

    today = dt.date.today().isoformat()
    closed_block = re.sub(r"^- \*\*状态\*\*：`OPEN`$", "- **状态**：`FIXED`", target["block"], flags=re.M)
    closed_block += f"\n- **解决版本**：`{args.version.strip()}`（{today}）\n- **修复记录**：{args.note.strip()}\n"

    # 从原位置移除
    before = text[:target["start"]].rstrip()
    after = text[target["end"]:].lstrip("\n")
    stripped = before + ("\n\n" if after else "") + after

    # 追加到 FIXED 区末尾
    updated = stripped.rstrip() + "\n\n" + closed_block
    FEEDBACK_PATH.write_text(updated, encoding="utf-8", newline="\n")
    print(f"[CLOSED] {target['id']} -> FIXED ({args.version}) in {FEEDBACK_PATH}")


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass
    parser = argparse.ArgumentParser(description="course-report-skill 反馈与缺陷台账 CLI")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_list = sub.add_parser("list", help="列出反馈条目")
    p_list.add_argument("--status", default="OPEN", choices=["OPEN", "FIXED", "ALL"], help="按状态过滤")
    p_list.set_defaults(func=cmd_list)

    p_add = sub.add_parser("add", help="新增一条脱敏反馈")
    p_add.add_argument("--severity", default="P1", choices=["P0", "P1", "P2"])
    p_add.add_argument("--type", default="Bug", choices=["Bug", "Feature", "Check", "Docs"])
    p_add.add_argument("--component", required=True, help="涉及文件或模块名")
    p_add.add_argument("--title", required=True, help="一句话标题")
    p_add.add_argument("--symptom", required=True, help="异常现象描述")
    p_add.add_argument("--repro", default="待补最小复现样例", help="最小脱敏复现样例")
    p_add.add_argument("--suggestion", default="待分析", help="建议修复方向")
    p_add.add_argument("--allow-pii", action="store_true", help="跳过敏感信息检测（不建议）")
    p_add.set_defaults(func=cmd_add)

    p_close = sub.add_parser("close", help="关闭条目并归档至 FIXED")
    p_close.add_argument("fb_id", help="条目编号，如 FB-001")
    p_close.add_argument("--version", required=True, help="修复发版版本号，如 1.5.0")
    p_close.add_argument("--note", required=True, help="修复摘要与验证结论")
    p_close.add_argument("--allow-pii", action="store_true")
    p_close.set_defaults(func=cmd_close)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
