#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""bills.py — 微信 / 支付宝 / 美团账单解析、饮食分类与跨源去重。

只接受三种支付来源：微信支付、支付宝、美团；其他来源（云闪付、银行 App、
现金记录等）一律忽略。导出格式按内容识别，不依赖文件名，列名带「(元)」等
单位也能匹配。
"""
import collections, csv, datetime, glob, os, re, sys
import openpyxl

# ---------------- 常量 ----------------
PAY_HEADERS = [
    "支付来源", "支付日期", "支付时间", "交易类型/收付款方式/订单来源",
    "交易对方/对方账号/订单标题", "商品/商品说明/交易内容", "金额",
    "支付方式/交易方式", "交易单号/交易订单号/订单号",
    "商户单号/商家订单号/商家单号", "备注筛选标记",
]

FOOD_KEYWORDS = [
    # 品类词
    "餐饮", "餐厅", "饭店", "酒家", "酒楼", "外卖", "早餐", "午餐", "晚餐", "夜宵",
    "小吃", "快餐", "快餐店", "面馆", "拉面", "食堂", "美食", "饮品", "饮料", "奶茶",
    "咖啡", "茶饮", "甜品", "蛋糕", "面包", "包子", "包子铺", "馒头", "零食", "食品",
    "水果", "生鲜", "超市", "便利店", "杂货", "商店", "食杂店", "烟酒食品", "小吃店",
    "奶茶店", "咖啡店", "餐饮店", "生鲜店", "水果店", "超市便利", "麻辣烫", "麻辣",
    "香锅", "咖喱", "粗粮", "粿", "牛腩", "牛腩粉", "牛杂", "卤味", "鲜卤", "卤店",
    "烧烤", "大排档", "白切鸡", "炖汤", "草本汤", "炒饭", "炒面", "炒粉", "滑蛋",
    "排骨饭", "猪脚饭", "肠粉", "包点", "卤蛋", "肉丸", "叉烧", "大盘鸡", "粥", "饺",
    # 平台 / 品牌词（注意：不把「美团」作为泛匹配词，美团里的非餐饮订单靠具体词排除）
    "美团外卖", "饿了么", "大众点评", "汤粉", "潮乡",
    "天猫超市", "京东超市", "盒马", "叮咚买菜", "朴朴",
    "山姆", "Costco", "永辉", "华润万家", "沃尔玛", "全家", "7-11", "7-Eleven",
    "711", "便利蜂", "罗森", "肯德基", "麦当劳", "星巴克", "瑞幸", "蜜雪冰城", "古茗",
    "喜茶", "奈雪", "霸王茶姬", "茶百道", "书亦烧仙草", "沪上阿姨", "甜啦啦", "益禾堂",
    "餐饮管理", "1点点", "杨国福", "赵一鸣", "零食有鸣", "金早绿点", "精丰粗粮",
    "蒸旺", "HOT MAXX", "HotMaxx", "卜蜂莲花", "卢家妈妈", "面老爹", "汤御品",
    "粤金汤", "福建草本汤", "苏宁小店", "曼玲",
]
# 非饮食排除词（命中即不算饮食，即使文本里同时含「美团」等词）
NON_FOOD_KEYWORDS = [
    "药品", "海王星辰", "百源堂", "医保", "大药房", "药店", "药房", "洗脸", "沙龙",
    "理发", "美发", "美容", "美甲", "按摩", "足疗", "机票", "航班", "火车票",
    "12306", "中铁网络", "酒店", "住宿", "民宿", "倍思", "Baseus", "旗舰店", "数码",
    "家电", "电影", "KTV", "健身", "篮球", "足球", "迪卡侬", "体育", "滴滴", "出行",
    "打车", "地铁", "羊城通", "小荷包", "提现", "经营码", "收钱码", "群收款", "转账",
    "充值", "缴费", "顺丰", "运费", "自动售货机", "售货机",
]
# 城市-城市航线写法，如「广州-银川」；要求两侧不是其它汉字，避免「快餐店-消费」误判
ROUTE_RE = re.compile(
    r"(?<![\u4e00-\u9fa5])[\u4e00-\u9fa5]{2,4}-[\u4e00-\u9fa5]{2,4}(?![\u4e00-\u9fa5])")
SOURCE_PRIORITY = {"美团": 0, "微信支付": 1, "支付宝": 2}

# ---------------- 工具函数 ----------------
def parse_dt(v):
    if v is None:
        return None
    if isinstance(v, datetime.datetime):
        return v
    if isinstance(v, datetime.date):
        return datetime.datetime(v.year, v.month, v.day)
    s = str(v).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%Y-%m-%d %H:%M",
                "%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            return datetime.datetime.strptime(s, fmt)
        except ValueError:
            pass
    m = re.search(r"(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?[ T]?"
                  r"(\d{0,2}):?(\d{0,2}):?(\d{0,2})", s)
    if m:
        g = m.groups()
        return datetime.datetime(int(g[0]), int(g[1]), int(g[2]),
                                 int(g[3] or 0), int(g[4] or 0), int(g[5] or 0))
    return None


def parse_amount(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return abs(float(v))
    s = re.sub(r"[^\d.\-]", "", str(v))
    return abs(float(s)) if s not in ("", ".", "-") else None


def read_csv_rows(path):
    for enc in ("utf-8-sig", "utf-8", "gbk"):
        try:
            with open(path, encoding=enc, newline="") as f:
                return list(csv.reader(f))
        except UnicodeDecodeError:
            continue
    raise RuntimeError(f"无法识别编码: {path}")


def find_header(rows, names):
    for i, r in enumerate(rows):
        if r and any((r[0] or "").strip() == n for n in names):
            return i
    return -1


def clean(v):
    if v is None:
        return ""
    s = str(v).strip()
    return "" if s == "/" else s


def lcs_len(a, b):
    m, n = len(a), len(b)
    if m == 0 or n == 0:
        return 0
    prev = [0] * (n + 1)
    best = 0
    for i in range(1, m + 1):
        cur = [0] * (n + 1)
        for j in range(1, n + 1):
            if a[i - 1] == b[j - 1]:
                cur[j] = prev[j - 1] + 1
                best = max(best, cur[j])
        prev = cur
    return best


# ---------------- 账单解析 ----------------
def col_idx(hdr, aliases, required=True):
    """表头定位：先去掉「(元)」这类单位括号做精确匹配，再退化为包含匹配。"""
    norm = [re.sub(r"[（(][^)）]*[)）]", "", str(h)).strip() for h in hdr]
    for a in aliases:
        if a in norm:
            return norm.index(a)
    for a in aliases:
        for i, h in enumerate(norm):
            if a and a in h:
                return i
    if required:
        raise RuntimeError("账单缺少必需列: %s（现有: %s）" % (aliases[0], hdr[:12]))
    return None


def g(r, i, default=""):
    if i is None or i >= len(r):
        return default
    v = r[i]
    return "" if v is None else str(v).strip()


def parse_wechat(path):
    ws = openpyxl.load_workbook(path, data_only=True).active
    rows = list(ws.iter_rows(values_only=True))
    hi = next((i for i, r in enumerate(rows) if r and g(r, 0) == "交易时间"), -1)
    if hi < 0:
        raise RuntimeError("%s: 找不到微信表头「交易时间」" % os.path.basename(path))
    hdr = [g(rows[hi], i) for i in range(len(rows[hi]))]
    c_t = 0
    c_amt = col_idx(hdr, ["金额(元)", "金额"])
    c_type = col_idx(hdr, ["交易类型"], False)
    c_cp = col_idx(hdr, ["交易对方"], False)
    c_prod = col_idx(hdr, ["商品"], False)
    c_pm = col_idx(hdr, ["支付方式"], False)
    c_txn = col_idx(hdr, ["交易单号"], False)
    c_mid = col_idx(hdr, ["商户单号"], False)
    c_io = col_idx(hdr, ["收/支"], False)
    out = []
    for order, r in enumerate(rows[hi + 1:]):
        dt = parse_dt(r[c_t] if c_t < len(r) else None)
        amt = parse_amount(r[c_amt] if c_amt < len(r) else None)
        if not dt or amt is None:
            continue
        if c_io is not None and "收入" in g(r, c_io):
            continue  # 只取支出
        out.append({
            "source": "微信支付", "dt": dt, "date": dt.date().isoformat(),
            "type": g(r, c_type), "counterparty": g(r, c_cp),
            "product": g(r, c_prod), "amount": amt, "pay_method": g(r, c_pm),
            "txn_id": g(r, c_txn), "merchant_id": g(r, c_mid), "order": order,
        })
    return out


def parse_alipay(path):
    rows = read_csv_rows(path)
    hi = find_header(rows, ["交易时间", "创建时间", "交易创建时间"])
    if hi < 0:
        raise RuntimeError("%s: 找不到支付宝表头「交易时间」" % os.path.basename(path))
    hdr = [h.strip() for h in rows[hi]]
    c_amt = col_idx(hdr, ["金额(元)", "金额"])
    c_type = col_idx(hdr, ["交易分类"], False)
    c_cp = col_idx(hdr, ["交易对方"], False)
    c_prod = col_idx(hdr, ["商品说明"], False)
    c_pm = col_idx(hdr, ["收/付款方式"], False)
    c_txn = col_idx(hdr, ["交易订单号"], False)
    c_mid = col_idx(hdr, ["商家订单号"], False)
    c_io = col_idx(hdr, ["收/支"], False)
    out = []
    for order, r in enumerate(rows[hi + 1:]):
        if not r or not r[0].strip():
            continue
        dt = parse_dt(r[0])
        amt = parse_amount(r[c_amt] if c_amt < len(r) else None)
        if not dt or amt is None:
            continue
        if c_io is not None and "收入" in g(r, c_io):
            continue
        out.append({
            "source": "支付宝", "dt": dt, "date": dt.date().isoformat(),
            "type": g(r, c_type), "counterparty": g(r, c_cp),
            "product": g(r, c_prod), "amount": amt,
            "pay_method": g(r, c_pm) or g(r, c_type),
            "txn_id": g(r, c_txn), "merchant_id": g(r, c_mid), "order": order,
        })
    return out


def parse_meituan(path):
    rows = read_csv_rows(path)
    hi = find_header(rows, ["交易创建时间", "下单时间"])
    if hi < 0:
        raise RuntimeError("%s: 找不到美团表头「交易创建时间」" % os.path.basename(path))
    hdr = [h.strip() for h in rows[hi]]
    c_amt_pay = col_idx(hdr, ["实付金额"], False)
    c_amt_ord = col_idx(hdr, ["订单金额"], False)
    c_title = col_idx(hdr, ["订单标题"], False)
    c_pm = col_idx(hdr, ["支付方式"], False)
    c_ttype = col_idx(hdr, ["交易类型"], False)
    c_txn = col_idx(hdr, ["交易单号"], False)
    c_mid = col_idx(hdr, ["商家单号", "商家订单号"], False)
    c_io = col_idx(hdr, ["收/支"], False)
    out = []
    for order, r in enumerate(rows[hi + 1:]):
        if not r or not r[0].strip():
            continue
        dt = parse_dt(r[0])
        amt = parse_amount(g(r, c_amt_pay)) if c_amt_pay is not None else None
        if amt is None and c_amt_ord is not None:
            amt = parse_amount(g(r, c_amt_ord))
        if not dt or amt is None:
            continue
        if c_io is not None and "收入" in g(r, c_io):
            continue
        ttype = g(r, c_ttype)
        if "退款" in ttype:
            continue
        title = g(r, c_title)
        out.append({
            "source": "美团", "dt": dt, "date": dt.date().isoformat(),
            "type": ttype or g(r, c_pm), "counterparty": title, "product": title,
            "amount": amt, "pay_method": g(r, c_pm), "txn_id": g(r, c_txn),
            "merchant_id": g(r, c_mid), "order": order,
        })
    return out


# ---------------- 去重 ----------------
def dedup(payments):
    # 1) 同来源按交易单号去重
    seen_id, p1 = set(), []
    for p in payments:
        key = (p["source"], p["txn_id"])
        if p["txn_id"] and key in seen_id:
            continue
        if p["txn_id"]:
            seen_id.add(key)
        p1.append(p)
    # 2) 跨来源：同日同额且文本高度重合
    groups = collections.defaultdict(list)
    for p in p1:
        groups[(p["date"], round(p["amount"], 2))].append(p)
    drop = set()
    for key, recs in groups.items():
        if len(recs) < 2:
            continue
        for i in range(len(recs)):
            for j in range(i + 1, len(recs)):
                a, b = recs[i], recs[j]
                if a["source"] == b["source"]:
                    continue
                ta = a["counterparty"] + a["product"]
                tb = b["counterparty"] + b["product"]
                if lcs_len(ta, tb) >= 3:
                    loser = a if SOURCE_PRIORITY[a["source"]] > \
                        SOURCE_PRIORITY[b["source"]] else b
                    drop.add(id(loser))
    return [p for p in p1 if id(p) not in drop]


def is_food(p):
    text = p["counterparty"] + p["product"] + p["type"]
    if ROUTE_RE.search(text):
        return False
    if any(k in text for k in NON_FOOD_KEYWORDS):
        return False
    if any(k in text for k in FOOD_KEYWORDS):
        return True
    # 平台兜底：美团账单里的餐饮/外卖订单标题常常只有商户名（如「常平竹升云吞面」
    # 「丰圆轩·粤式茶楼」），不含品类词，靠来源判断；非餐饮订单由排除词拦住
    if p["source"] == "美团" and ("支付" in p["type"] or "月付" in p["type"]):
        return True
    if ("美团" in text or "大众点评" in text) and \
            any(k in text for k in ("点餐", "外卖", "订单")):
        return True
    return False




def classify_bill(path):
    """按内容判断账单类型：wechat / alipay / meituan；无法识别返回 None。"""
    if not str(path).lower().endswith((".xlsx", ".xls", ".csv")):
        return None
    try:
        if str(path).lower().endswith(".csv"):
            rows = read_csv_rows(path)
            joined = " ".join(x for r in rows[:30] for x in r)
            if "交易创建时间" in joined or "订单标题" in joined:
                return "meituan"
            if "交易订单号" in joined or "商品说明" in joined:
                return "alipay"
            return None
        wb = openpyxl.load_workbook(path, data_only=True)
        for sn in wb.sheetnames:
            ws = wb[sn]
            flat = []
            for r in ws.iter_rows(min_row=1, max_row=min(30, ws.max_row),
                                  values_only=True):
                flat.extend(str(x) for x in r if x is not None)
            joined = " ".join(flat)
            if "交易时间" in joined and "交易单号" in joined:
                return "wechat"
        return None
    except Exception as e:
        print("[警告] 识别 %s 失败: %s" % (os.path.basename(str(path)), e),
              file=sys.stderr)
        return None


def load_bills(paths):
    """解析全部账单；返回 {wechat: [...], alipay: [...], meituan: [...]}"""
    out = {"wechat": [], "alipay": [], "meituan": []}
    for p in paths:
        kind = classify_bill(p)
        if kind:
            out[kind] += {"wechat": parse_wechat, "alipay": parse_alipay,
                          "meituan": parse_meituan}[kind](p)
        else:
            print("[忽略] %s：不是微信/支付宝/美团账单" % os.path.basename(p))
    return out
