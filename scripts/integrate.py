#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""integrate.py — 读「餐费报销表」的日期，从三类账单里为每个日期挑支付记录。

规则：
  1. 只处理支付来源 = 微信支付 / 支付宝 / 美团；其他来源忽略。
  2. 每个日期挑「饮食零食奶茶超市类」金额最大的 1 笔；
     备注含 *2 / x2 / ×2 的日期挑最大的 2 笔。
  3. 饮食类不够时，才用当天的其他消费补位；仍没有则该日期留空（记为缺失）。
  4. 同日同额且文本高度重合（美团订单 vs 微信里的美团小程序支付）跨源去重，保留美团。

用法：
  python3 integrate.py --form 餐费报销表.xlsx --bills 微信.xlsx 支付宝.csv 美团.csv \
      --workdir .work
输出：
  <workdir>/plan.json    每个报销行对应的支付记录（供 fill_form.py 使用）
  <workdir>/清单.xlsx     标准 10 列清单（供 screenshot/prep.py 使用）
"""
import argparse, collections, json, os, re, sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import bills as B

HARD_EXCLUDE = (
    "转账", "红包", "还款", "提现", "充值", "缴费", "理财", "余额宝", "零钱通",
    "保险", "借还", "信用卡", "退款", "收益", "小荷包", "群收款", "收钱码", "经营码",
    "会员", "VIP", "续费", "订阅", "话费", "电费", "水费", "物业", "门票", "电影",
)
TRANSFER_TYPES = ("转账", "红包", "提现", "还款", "退款", "投资理财", "账户存取",
                  "信用借还", "充值缴费")

SOURCES = ("微信支付", "支付宝", "美团")

HEADER_ALIASES = {
    "idx": ["序号"],
    "date": ["日期", "时间", "加班日期", "消费日期"],
    "project": ["事由/项目名", "事由/项目", "事由", "项目", "项目名", "项目名称", "事项"],
    "type": ["票据类型"],
    "count": ["张数"],
    "amount": ["金额", "报销金额"],
    "shot": ["支付截图"],
    "note": ["备注"],
}


# ---------------- 报销表解析 ----------------
def parse_form(path):
    """返回 (wb, ws, header_row(1-based), cols{role:col_index(1-based)}, rows[])"""
    wb = openpyxl.load_workbook(path)
    ws = wb[wb.sheetnames[0]]
    max_col = ws.max_column
    header_row, cols = None, {}
    for r in range(1, min(ws.max_row, 25) + 1):
        vals = [B.clean(ws.cell(row=r, column=c).value) for c in range(1, max_col + 1)]
        joined = " ".join(vals)
        if "日期" in joined and ("金额" in joined or "报销金额" in joined):
            for role, alias in HEADER_ALIASES.items():
                for c, v in enumerate(vals, 1):
                    if v in alias or any(a in v for a in alias if len(a) > 1):
                        cols.setdefault(role, c)
                        break
            if "date" in cols and "amount" in cols:
                header_row = r
                break
    if not header_row:
        sys.exit("错误: 报销表里找不到含「日期 / 金额」的表头行")

    rows, total_row = [], None
    for r in range(header_row + 1, ws.max_row + 1):
        val_amt = ws.cell(row=r, column=cols["amount"]).value
        cells = [B.clean(ws.cell(row=r, column=c).value)
                 for c in range(1, max_col + 1)]
        is_total = "合计" in "".join(cells) or (
            isinstance(val_amt, str) and "SUM" in val_amt.upper())
        if is_total:
            total_row = r
            break
        d = B.parse_dt(ws.cell(row=r, column=cols["date"]).value) \
            if "date" in cols else None
        if not d:
            if not any(cells):
                continue
            continue
        rows.append({
            "row": r,
            "date": d.date().isoformat(),
            "datetime": d,
            "project": cells[cols["project"] - 1] if "project" in cols else "",
            "note": cells[cols["note"] - 1] if "note" in cols else "",
        })
    return wb, ws, header_row, cols, rows, total_row


# ---------------- 挑选 ----------------
def build_pools(payments):
    food = collections.defaultdict(list)
    other = collections.defaultdict(list)
    for p in payments:
        if p["source"] not in SOURCES:
            continue
        blob = (p["counterparty"] + " " + p["product"] + " " + p["type"])
        if any(t in p["type"] for t in TRANSFER_TYPES) or \
                any(k in blob for k in HARD_EXCLUDE):
            continue
        (food if B.is_food(p) else other)[p["date"]].append(p)
    return food, other


def rank(p):
    return (-round(p["amount"], 2), B.SOURCE_PRIORITY.get(p["source"], 9),
            -p["dt"].timestamp(), p["order"])


def pick_for(date, n, food, other, used):
    """饮食类优先；当天完全没有饮食类时才用其它消费补位（不通勤、不转账）。"""
    picks = []
    pools = (food, other) if not food.get(date) else (food,)
    for pool in pools:
        cands = [p for p in sorted(pool.get(date, []), key=rank)
                 if (p["source"], p["txn_id"], p["amount"]) not in used]
        for p in cands:
            if len(picks) >= n:
                break
            if p in picks:
                continue
            picks.append(p)
        if len(picks) >= n:
            break
    return picks[:n]


# ---------------- 主流程 ----------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--form", required=True, help="餐费报销表 xlsx")
    ap.add_argument("--bills", nargs="+", required=True, help="账单文件")
    ap.add_argument("--workdir", default=".work")
    args = ap.parse_args()
    os.makedirs(args.workdir, exist_ok=True)

    wb, ws, hrow, cols, rows, total_row = parse_form(args.form)
    print(f"报销表: 表头第 {hrow} 行，明细 {len(rows)} 行，"
          f"合计行 {total_row or '无'}")

    found = B.load_bills(args.bills)
    payments = found["wechat"] + found["alipay"] + found["meituan"]
    print("解析流水: 微信 %d / 支付宝 %d / 美团 %d，合计 %d" % (
        len(found["wechat"]), len(found["alipay"]), len(found["meituan"]),
        len(payments)))
    payments = B.dedup(payments)
    food, other = build_pools(payments)

    plan, used, missing, partial = [], set(), [], []
    for it in rows:
        n = 2 if re.search(r"[x×X*]\s*2", it["note"]) else 1
        picks = pick_for(it["date"], n, food, other, used)
        for p in picks:
            used.add((p["source"], p["txn_id"], p["amount"]))
        status = "ok"
        if not picks:
            status = "missing"
            missing.append(it["date"])
        elif len(picks) < n:
            status = "partial"
            partial.append((it["date"], n, len(picks)))
        plan.append({**it, "want": n, "picks": [{
            "source": p["source"], "date": p["date"],
            "time": p["dt"].strftime("%Y-%m-%d %H:%M:%S"),
            "merchant": p["counterparty"], "product": p["product"],
            "amount": round(p["amount"], 2), "method": p["pay_method"],
            "txn": p["txn_id"], "merchant_id": p["merchant_id"],
        } for p in picks], "status": status})

    payload = {
        "form": os.path.abspath(args.form), "header_row": hrow,
        "total_row": total_row, "cols": cols,
        "items": [{k: v for k, v in it.items() if k != "datetime"} for it in plan],
    }
    json.dump(payload,
              open(os.path.join(args.workdir, "plan.json"), "w", encoding="utf-8"),
              ensure_ascii=False, indent=1)

    # 标准清单（供截图 prep.py）
    out = openpyxl.Workbook()
    ws2 = out.active
    ws2.title = "清单"
    ws2.append(["支付来源", "支付日期", "支付时间", "项目", "交易对方",
                "商品", "金额", "支付方式", "交易单号", "商户单号"])
    for it in plan:
        for p in it["picks"]:
            ws2.append([p["source"], p["date"], p["time"], it["project"],
                        p["merchant"], p["product"], ("-%.2f" % p["amount"]),
                        p["method"], p["txn"], p["merchant_id"]])
    list_path = os.path.join(args.workdir, "清单.xlsx")
    out.save(list_path)

    print("\n=== 取数结果 ===")
    print("  日期行数:", len(plan), " 取到支付:", sum(1 for x in plan if x["picks"]),
          " 截图张数:", ws2.max_row - 1)
    print("  缺失日期:", ", ".join(missing) if missing else "无")
    if partial:
        print("  只需不到应取条数:", partial)
    print("  清单:", list_path)


if __name__ == "__main__":
    main()
