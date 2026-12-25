#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""run_all.py — 餐费报销一键成稿。

输入：餐费报销表（xlsx）+ 微信支付流水（xlsx）+ 支付宝交易明细（csv）
      + 美团账单（csv）
输出（只有这三个文件）：
      1. 支付截图.zip            每条支付一张账单详情截图
      2. 支付截图排版A3.pdf      A3 横版 3 行 × 8 列，图下标注名称
      3. <执行日期>餐费报销表.xlsx 金额、备注算式、合计已填好

用法：
  python3 scripts/run_all.py --inputs 微信.xlsx 支付宝.csv 美团.csv \
      餐费报销表.xlsx --outdir ./报销
  也可以只给目录：--inputs ./账单目录
"""
import argparse, datetime, glob, json, os, shutil, subprocess, sys

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
import integrate as I  # noqa: E402


def run(cmd):
    print("+", " ".join(os.path.basename(c) if i else c for i, c in enumerate(cmd[:1] + cmd[1:])))
    subprocess.run(cmd, check=True)


def collect(paths):
    files = []
    for p in paths:
        if os.path.isdir(p):
            for ext in ("*.xlsx", "*.csv"):
                files += glob.glob(os.path.join(p, ext))
        elif os.path.exists(p):
            files.append(p)
    seen, out = set(), []
    for f in sorted(files):
        if f not in seen:
            seen.add(f)
            out.append(f)
    return out


def find_form(files):
    """报销表 = 有「日期 + 金额 + 事由/项目」表头的 xlsx"""
    for f in files:
        if not f.lower().endswith(".xlsx"):
            continue
        try:
            I.parse_form(f)
            return f
        except SystemExit:
            continue
        except Exception:
            continue
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--inputs", nargs="+", required=True,
                    help="账单/报销表文件或目录（可混给）")
    ap.add_argument("--form", help="报销表路径（不给则自动识别）")
    ap.add_argument("--outdir", default=".", help="产物输出目录")
    ap.add_argument("--name", help="报销表文件名（不含扩展名），默认 <执行日期>餐费报销表")
    ap.add_argument("--mark-color", default="red", choices=["red", "none"])
    ap.add_argument("--keep-work", action="store_true", help="保留中间文件")
    args = ap.parse_args()

    outdir = os.path.abspath(args.outdir)
    os.makedirs(outdir, exist_ok=True)
    work = os.path.join(outdir, ".work")

    files = collect(args.inputs)
    form = os.path.abspath(args.form) if args.form else find_form(files)
    form = os.path.abspath(form) if form else None
    if not form:
        sys.exit("错误: 没找到餐费报销表（需要含「日期」和「金额」表头的 xlsx）")
    bills = [f for f in files if os.path.abspath(f) != form]
    if not bills:
        sys.exit("错误: 没找到微信/支付宝/美团账单")
    print("报销表:", os.path.basename(form))
    print("账单:", ", ".join(os.path.basename(b) for b in bills))

    name = args.name or datetime.datetime.now().strftime("%Y.%m.%d") + "餐费报销表"
    report = os.path.join(outdir, name + ".xlsx")
    shots_zip = os.path.join(outdir, "支付截图.zip")
    pdf = os.path.join(outdir, "支付截图排版A3.pdf")
    shots_dir = os.path.join(work, "截图")

    os.makedirs(work, exist_ok=True)
    run([sys.executable, os.path.join(HERE, "integrate.py"), "--form", form,
         "--bills", *bills, "--workdir", work])

    plan = json.load(open(os.path.join(work, "plan.json"), encoding="utf-8"))
    if not any(it["picks"] for it in plan["items"]):
        sys.exit("错误: 所有日期都没取到支付记录，请检查账单文件")

    pay_work = os.path.join(work, "pay")
    run([sys.executable, os.path.join(HERE, "screenshot", "prep.py"),
         "--xlsx", os.path.join(work, "清单.xlsx"), "--workdir", pay_work])
    run([sys.executable, os.path.join(HERE, "screenshot", "render.py"),
         "--workdir", pay_work,
         "--templates", os.path.join(ROOT, "assets", "templates"),
         "--out", shots_dir, "--zip", shots_zip, "--folder", "支付截图"])
    run([sys.executable, os.path.join(HERE, "layout_a3.py"),
         "--dir", shots_dir, "--out", pdf])
    run([sys.executable, os.path.join(HERE, "fill_form.py"), "--workdir", work,
         "--output", report, "--mark-color", args.mark_color])

    summ = json.load(open(os.path.join(work, "summary.json"), encoding="utf-8"))
    miss = summ["missing"]
    line = "合计 %.2f 元，共 %d 天；%s" % (
        summ["total"], summ["days"],
        ("缺失 %d 天：%s" % (len(miss), "、".join(miss))) if miss else "无缺失")

    if not args.keep_work:
        shutil.rmtree(work, ignore_errors=True)

    print("\n=== 产物 ===")
    for p in (report, shots_zip, pdf):
        print("  ", os.path.basename(p), "OK" if os.path.exists(p) else "缺失")
    print("\n【交付摘要】" + line)


if __name__ == "__main__":
    main()
