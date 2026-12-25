#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""layout_a3.py — 把支付截图拼成 A3 横版（420×297mm）多页 PDF。

每页默认 3 行 × 8 列，每张截图下方居中标注文件名（不含扩展名），
标注 12pt，页内行高统一、图片高度一致；只留 3mm 打印安全边。

用法：
  python3 layout_a3.py --dir 支付截图 --out 支付截图排版A3.pdf \
      [--cols 8] [--rows 3] [--font 12] [--dpi 300]
"""
import argparse, glob, os, re, sys

from PIL import Image, ImageDraw, ImageFont

FONT_CANDIDATES = [
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Medium.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "C:/Windows/Fonts/msyh.ttc",
    "C:/Windows/Fonts/simsun.ttc",
]


def load_font(size):
    for p in FONT_CANDIDATES:
        if not os.path.exists(p):
            continue
        if p.lower().endswith(".ttc"):
            for i in range(10):
                try:
                    f = ImageFont.truetype(p, size, index=i)
                except Exception:
                    break
                if "SC" in " ".join(f.getname()) or "msyh" in p.lower() \
                        or "PingFang" in p:
                    return f
            try:
                return ImageFont.truetype(p, size, index=0)
            except Exception:
                continue
        try:
            return ImageFont.truetype(p, size)
        except Exception:
            continue
    return ImageFont.load_default()


def sort_key(p):
    stem = os.path.splitext(os.path.basename(p))[0]
    m = re.match(r"^(\d{2}-\d{2})(?:-(\d+))?", stem)
    return (m.group(1) if m else stem, int(m.group(2) or 1) if m else 0, stem)


def wrap(draw, text, max_w, font):
    lines, cur = [], ""
    for ch in text:
        if draw.textlength(cur + ch, font=font) <= max_w or not cur:
            cur += ch
        else:
            lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    return lines


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", required=True, help="截图目录")
    ap.add_argument("--out", required=True, help="输出 PDF")
    ap.add_argument("--cols", type=int, default=8)
    ap.add_argument("--rows", type=int, default=3)
    ap.add_argument("--font", type=float, default=12, help="标注字号 pt")
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--page", default="420x297", help="纸张 mm，宽x高")
    args = ap.parse_args()

    pw_mm, ph_mm = (float(x) for x in args.page.lower().split("x"))
    W, H = round(pw_mm / 25.4 * args.dpi), round(ph_mm / 25.4 * args.dpi)
    MT = round(3 / 25.4 * args.dpi)
    GW, GH = W - 2 * MT, H - 2 * MT
    CW, CH = GW / args.cols, GH / args.rows
    PT = args.dpi / 72.0
    per_page = args.cols * args.rows

    files = sorted(glob.glob(os.path.join(args.dir, "*.png")), key=sort_key)
    if not files:
        sys.exit(f"错误: {args.dir} 里没有 png 截图")

    font = load_font(round(args.font * PT))
    pdf_pages = []
    for start in range(0, len(files), per_page):
        chunk = files[start:start + per_page]
        page = Image.new("RGB", (W, H), "white")
        d = ImageDraw.Draw(page)
        labels = []
        for fp in chunk:
            name = os.path.splitext(os.path.basename(fp))[0]
            lines = wrap(d, name, CW - 16, font)
            if len(lines) > 4:
                small = load_font(round((args.font - 1.5) * PT))
                lines = wrap(d, name, CW - 16, small)
                labels.append((name, small, lines))
            else:
                labels.append((name, font, lines))
        lh = round(args.font * PT * 1.28)
        cap_h = lh * max(len(x[2]) for x in labels) + 6
        avail_h, avail_w = CH - cap_h, CW - 16
        for i, (fp, (name, f, lines)) in enumerate(zip(chunk, labels)):
            r, c = divmod(i, args.cols)
            x0, y0 = MT + c * CW, MT + r * CH
            im = Image.open(fp).convert("RGB")
            k = min(avail_w / im.width, avail_h / im.height)
            nw, nh = max(1, round(im.width * k)), max(1, round(im.height * k))
            im = im.resize((nw, nh), Image.LANCZOS)
            page.paste(im, (round(x0 + (CW - nw) / 2), round(y0 + (avail_h - nh) / 2)))
            ty = y0 + avail_h + 3
            for ln in lines:
                d.text((x0 + (CW - d.textlength(ln, font=f)) / 2, ty), ln,
                       font=f, fill=(0, 0, 0))
                ty += round(args.font * PT * 1.28)
        pdf_pages.append(page)

    pdf_pages[0].save(args.out, "PDF", resolution=args.dpi, save_all=True,
                      append_images=pdf_pages[1:])
    print(f"排版完成: {args.out}（{len(pdf_pages)} 页，每页 {args.cols}×{args.rows}，"
          f"共 {len(files)} 张）")


if __name__ == "__main__":
    main()
