#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""fill_form.py — 把取数结果写回餐费报销表：金额、备注算式、合计行。

金额规则：
  · 单笔超过 25 元按 25 元填；
  · 备注含 *2 的日期，两笔各自封顶后相加（都超 25 就是 50），备注追加算式，
    例如「周末*2(25+19)」。

用法：
  python3 fill_form.py --workdir .work --output "2026.12.25餐费报销表.xlsx" \
      [--mark-color red|none]
"""
import argparse, datetime, json, os, sys

import openpyxl
from copy import copy
from openpyxl.styles import Font

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bills as B

CAP = 25.0


def money(x):
    return ("%.2f" % x).rstrip("0").rstrip(".") if round(x, 2) % 1 else str(int(round(x, 2)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workdir", default=".work")
    ap.add_argument("--output", required=True)
    ap.add_argument("--mark-color", default="red", choices=["red", "none"],
                    help="新增内容的字体颜色，默认红色便于校对")
    args = ap.parse_args()

    plan_path = os.path.join(args.workdir, "plan.json")
    plan = json.load(open(plan_path, encoding="utf-8"))
    wb = openpyxl.load_workbook(plan["form"])
    ws = wb[wb.sheetnames[0]]
    amt_col = plan["cols"]["amount"]
    note_col = plan["cols"].get("note")

    red = args.mark_color == "red"
    total, days, missing = 0.0, 0, []
    for it in plan["items"]:
        capped = [min(round(p["amount"], 2), CAP) for p in it["picks"]]
        if not capped:
            missing.append(it["date"])
            continue
        val = round(sum(capped), 2)
        total += val
        days += 1
        cell = ws.cell(row=it["row"], column=amt_col)
        cell.value = val
        cell.number_format = "0.00"
        if red:
            cell.font = Font(name=cell.font.name or "宋体",
                             sz=cell.font.sz or 10, b=cell.font.b,
                             color="FFFF0000")
        if "*2" in (it["note"] or "") or "×2" in (it["note"] or "") \
                or re_x2(it["note"]):
            if note_col:
                nc = ws.cell(row=it["row"], column=note_col)
                expr = "(%s)" % "+".join(money(c) for c in capped)
                nc.value = (it["note"] or "") + expr
                if red:
                    nc.font = Font(name=nc.font.name or "宋体",
                                   sz=nc.font.sz or 10, b=nc.font.b,
                                   color="FFFF0000")

    # 合计行
    first = min(it["row"] for it in plan["items"])
    last = max(it["row"] for it in plan["items"])
    total_row = plan.get("total_row")
    if total_row:
        tc = ws.cell(row=total_row, column=amt_col)
        cur = tc.value
        if not (isinstance(cur, str) and "SUM" in cur.upper()):
            tc.value = "=SUM(%s%d:%s%d)" % (
                openpyxl.utils.get_column_letter(amt_col), first,
                openpyxl.utils.get_column_letter(amt_col), last)
        tc.number_format = "0.00"
        # 合计行前面补「合计」标签（原本为空才补）
        label = ws.cell(row=total_row, column=amt_col - 1)
        if not B.clean(label.value):
            label.value = "合计"
            label.alignment = copy(tc.alignment)
            label.border = copy(tc.border)
    else:
        total_row = last + 1
        label_col = plan["cols"].get("project") or amt_col - 1
        ws.cell(row=total_row, column=amt_col - 1).value = "合计"
        ws.cell(row=total_row, column=amt_col).value = "=SUM(%s%d:%s%d)" % (
            openpyxl.utils.get_column_letter(amt_col), first,
            openpyxl.utils.get_column_letter(amt_col), last)
        ws.cell(row=total_row, column=amt_col).number_format = "0.00"

    wb.save(args.output)
    summary = {"total": round(total, 2), "days": days, "rows": len(plan["items"]),
               "missing": missing, "output": os.path.abspath(args.output),
               "total_row": total_row}
    json.dump(summary, open(os.path.join(args.workdir, "summary.json"), "w",
                            encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"已填写: {args.output}")
    print(f"合计 {summary['total']:.2f} 元 / {days} 天；缺失: "
          f"{', '.join(missing) if missing else '无'}")


def re_x2(note):
    import re
    return bool(note and re.search(r"[x×X*]\s*2", note))


if __name__ == "__main__":
    main()
