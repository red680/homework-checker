# -*- coding: utf-8 -*-
"""
作业自动点名脚本
----------------
用法:
    python homework_checker.py --roster 名单.xlsx --folder 提交文件夹

功能:
    1. 读取班级名单(Excel, 需包含"学号""姓名"两列)
    2. 扫描提交文件夹里的文件名(格式如 20240201922-罗钰.docx 或 罗钰-20240201922.docx)
    3. 对照名单, 输出: 已交人数 / 未交名单 / 异常文件清单
    4. 结果同时保存为 点名结果.txt
"""

import argparse
import re
import sys
from pathlib import Path

from openpyxl import load_workbook


def load_roster(path):
    """读取名单, 返回 {学号: 姓名}"""
    wb = load_workbook(path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    header = [str(c).strip() if c else "" for c in rows[0]]
    id_col = header.index("学号")
    name_col = header.index("姓名")
    roster = {}
    for row in rows[1:]:
        sid = str(row[id_col]).strip() if row[id_col] is not None else ""
        name = str(row[name_col]).strip() if row[name_col] is not None else ""
        if sid and name:
            roster[sid] = name
    return roster


def parse_filename(filename):
    """从文件名里提取学号和姓名, 返回 (学号或None, 姓名或None)"""
    stem = Path(filename).stem
    m = re.search(r"\d{8,12}", stem)
    sid = m.group(0) if m else None
    name_match = re.search(r"[一-龥]{2,4}", stem)
    name = name_match.group(0) if name_match else None
    return sid, name


def main():
    ap = argparse.ArgumentParser(description="作业自动点名脚本")
    ap.add_argument("--roster", required=True, help="名单 Excel 路径")
    ap.add_argument("--folder", required=True, help="提交文件所在文件夹")
    ap.add_argument("--out", default="点名结果.txt", help="结果输出文件")
    args = ap.parse_args()

    roster = load_roster(args.roster)
    name_to_id = {v: k for k, v in roster.items()}

    submitted = {}   # 学号 -> 文件名
    anomalies = []   # 异常说明列表

    files = [p for p in Path(args.folder).iterdir() if p.is_file()]
    for f in files:
        sid, name = parse_filename(f.name)
        if sid and sid in roster:
            if name and name != roster[sid]:
                anomalies.append(f"{f.name}: 学号与姓名对不上(名单里是 {roster[sid]})")
            if sid in submitted:
                anomalies.append(f"{f.name}: 该同学重复提交(已有 {submitted[sid]})")
            else:
                submitted[sid] = f.name
        elif sid and sid not in roster:
            if name and name in name_to_id:
                anomalies.append(f"{f.name}: 学号不在名单里, 但姓名像 {name}(名单学号 {name_to_id[name]}), 可能学号写错")
                submitted[name_to_id[name]] = f.name
            else:
                anomalies.append(f"{f.name}: 学号 {sid} 不在名单里, 无法确认是谁交的")
        elif not sid and name and name in name_to_id:
            anomalies.append(f"{f.name}: 文件名里没有学号, 已按姓名认领")
            submitted[name_to_id[name]] = f.name
        else:
            anomalies.append(f"{f.name}: 文件名认不出学号和姓名")

    missing = [(sid, name) for sid, name in roster.items() if sid not in submitted]

    lines = []
    lines.append(f"应交 {len(roster)} 人, 实交 {len(submitted)} 人, 未交 {len(missing)} 人")
    lines.append("")
    lines.append("=== 未交名单 ===")
    if missing:
        for sid, name in missing:
            lines.append(f"{sid}  {name}")
    else:
        lines.append("(全员已交)")
    lines.append("")
    lines.append("=== 异常文件 ===")
    if anomalies:
        for a in anomalies:
            lines.append(a)
    else:
        lines.append("(无异常)")

    report = "\n".join(lines)
    print(report)
    Path(args.out).write_text(report, encoding="utf-8")
    print(f"\n结果已保存到 {args.out}")


if __name__ == "__main__":
    sys.exit(main())
