"""Tổng hợp file 先行発注明細 (chi tiết đặt trước theo SKU) thành bảng theo mã hàng / màu.

Chạy:
    python3 -I scripts/tonghop_dat_truoc.py <file_明細.xlsx> [file_ra.xlsx]

Quy tắc đặt nguyên phụ liệu khi đặt trước (TIJ, mỗi mùa như nhau):
    SKU発注   → đặt vải + phụ liệu (có thể chuẩn bị sản xuất trọn vẹn)
    カラー発注 → chỉ đặt vải (phụ liệu chờ đơn chính thức)
Phần 修正MD計画数 chưa nằm trong SKU/カラー = chưa có nguyên liệu nào.

Đọc theo tên tiêu đề dòng 1 (品番, 品名, カラーコード, 展開月, 修正MD計画数, 数量(SKU発注),
数量(カラー発注), 先行内容, 備考...). Bỏ dòng 集計. Kết quả ghi vào out/ (không đưa lên git).
"""
import os
import re
import sys
from collections import OrderedDict

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

FONT, INK, MUTED, ACCENT, HEAD = "Arial", "17203B", "5B6482", "2B3F9E", "EEF0F6"
GOOD, WARN, BAD = "E1F3E9", "FFF1D6", "FBE6E4"
thin = Side(style="thin", color="D8DDE8")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP = Alignment(wrap_text=True, vertical="top")

WANT = OrderedDict([
    ("div", ["DIV"]), ("cate", ["Cate"]), ("factory", ["TI工場"]), ("month", ["展開月"]),
    ("nk", ["品番新/継"]), ("code", ["品番"]), ("name", ["品名"]), ("color", ["カラーコード"]),
    ("cname", ["カラー名"]), ("price", ["上代"]), ("md", ["MD計画数"]), ("fc", ["営業FC(営業先行)"]),
    ("rev", ["修正MD計画数"]), ("pre", ["先行内容"]), ("sku", ["数量(SKU発注)"]),
    ("col", ["数量(カラー発注)"]), ("note", ["備考"]), ("super", ["超先行"]), ("due", ["指定納期"]),
])
NUM = ("md", "fc", "rev", "sku", "col")


def norm(s):
    return re.sub(r"\s+", "", str(s or ""))


def month_key(m):
    m = str(m or "")
    mo = re.search(r"(\d+)月", m)
    part = 0 if "上旬" in m else (1 if "中旬" in m else 2)
    return (int(mo.group(1)) if mo else 99, part, "以降" in m)


def read(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    out = []
    for ws in wb.worksheets:
        it = ws.iter_rows(values_only=True)
        heads = [norm(h) for h in next(it)]
        idx = {}
        for k, names in WANT.items():
            for n in names:
                if n in heads:
                    idx[k] = heads.index(n)
                    break
        if "code" not in idx or "rev" not in idx:
            continue
        for row in it:
            rec = {k: (row[i] if i < len(row) else None) for k, i in idx.items()}
            if not rec.get("div") or not rec.get("code"):
                continue  # dòng 集計 / trống
            for k in NUM:
                v = rec.get(k)
                rec[k] = v if isinstance(v, (int, float)) else 0
            rec["sheet"] = ws.title
            out.append(rec)
    return out


def aggregate(recs):
    styles = OrderedDict()
    for r in recs:
        s = styles.setdefault(r["code"], dict(
            code=r["code"], name=r.get("name"), cate=r.get("cate"), month=r.get("month"), nk=r.get("nk"),
            factory=r.get("factory"), div=r.get("div"), price=r.get("price"), pre=set(), note=set(),
            colors=OrderedDict(), **{k: 0 for k in NUM}))
        c = s["colors"].setdefault(r.get("color"), dict(color=r.get("color"), cname=r.get("cname"), **{k: 0 for k in NUM}))
        for k in NUM:
            s[k] += r[k]
            c[k] += r[k]
        for k in ("pre", "note"):
            if r.get(k) not in (None, ""):
                s[k].add(str(r[k]).replace("　", " ").strip())
    return sorted(styles.values(), key=lambda s: (month_key(s["month"]), str(s["cate"]), -s["rev"]))


def font(size=10, bold=False, color=INK, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def put(ws, r, c, v, fnt=None, bg=None, al=None, fmt=None):
    cell = ws.cell(r, c, v)
    cell.font = fnt or font()
    cell.border = BOX
    if bg:
        cell.fill = PatternFill("solid", start_color=bg, end_color=bg)
    if al:
        cell.alignment = al
    if fmt:
        cell.number_format = fmt
    return cell


def header(ws, row, heads):
    for i, (h, w) in enumerate(heads, 1):
        put(ws, row, i, h, font(9, True), HEAD, CENTER)
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[row].height = 48


def qty_cols(ws, r, c0, d):
    """修正MD, SKU, カラー, 先行計, 未手配, 先行率 (công thức)."""
    put(ws, r, c0, d["rev"], fmt="#,##0")
    put(ws, r, c0 + 1, d["sku"], fmt="#,##0;-#,##0;\"\"")
    put(ws, r, c0 + 2, d["col"], fmt="#,##0;-#,##0;\"\"")
    a, b, c = L(c0), L(c0 + 1), L(c0 + 2)
    put(ws, r, c0 + 3, "={1}{0}+{2}{0}".format(r, b, c), font(10, True), fmt="#,##0")
    put(ws, r, c0 + 4, "=MAX(0,{1}{0}-{2}{0}-{3}{0})".format(r, a, b, c), fmt="#,##0;-#,##0;\"\"")
    put(ws, r, c0 + 5, "=IF({1}{0}=0,\"\",({2}{0}+{3}{0})/{1}{0})".format(r, a, b, c), al=CENTER, fmt="0%")


def build(src, styles, out):
    wb = Workbook()
    ws = wb.active
    ws.title = "品番別"
    ws["A1"] = "先行発注 品番別集計 / Tổng hợp đặt trước theo mã hàng"
    ws["A1"].font = font(15, True, ACCENT)
    ws["A2"] = ("SKU発注 = 生地＋資材 / vải + phụ liệu；カラー発注 = 生地のみ / chỉ vải；"
                "未手配 = 修正MD − SKU − カラー (chưa đặt nguyên liệu)。出典: %s" % os.path.basename(src))
    ws["A2"].font = font(9, False, MUTED)
    heads = [("展開月\nTháng lên kệ", 12), ("カテゴリー\nNhóm", 16), ("新/継\nMới/LL", 7), ("品番\nMã hàng", 11),
             ("品名\nTên hàng", 30), ("カラー数\nSố màu", 7), ("MD計画数\nKH MD", 9),
             ("修正MD計画数\nKH MD sửa", 10), ("SKU発注\n生地＋資材\nVải + PL", 10), ("カラー発注\n生地のみ\nChỉ vải", 10),
             ("先行計\nTổng đặt trước", 10), ("未手配\nChưa đặt", 9), ("先行率\nTỷ lệ", 8),
             ("先行内容\nNội dung", 16), ("備考\nGhi chú", 30)]
    H = 4
    header(ws, H, heads)
    r = H + 1
    for s in styles:
        ncol = sum(1 for c in s["colors"].values() if c["rev"])
        put(ws, r, 1, s["month"], al=CENTER)
        put(ws, r, 2, s["cate"])
        put(ws, r, 3, s["nk"], al=CENTER)
        put(ws, r, 4, s["code"], font(10, True))
        put(ws, r, 5, s["name"], al=WRAP)
        put(ws, r, 6, ncol, al=CENTER)
        put(ws, r, 7, s["md"], fmt="#,##0")
        qty_cols(ws, r, 8, s)
        put(ws, r, 14, " / ".join(sorted(s["pre"])), font(9), al=WRAP)
        put(ws, r, 15, " / ".join(sorted(s["note"])), font(9), al=WRAP)
        r += 1
    last = r - 1
    put(ws, r, 4, "合計 / Tổng", font(10, True), HEAD)
    for c in (7, 8, 9, 10, 11, 12):
        put(ws, r, c, "=SUM({0}{1}:{0}{2})".format(L(c), H + 1, last), font(10, True), HEAD, fmt="#,##0")
    put(ws, r, 13, "=IF(H{0}=0,\"\",K{0}/H{0})".format(r), font(10, True), HEAD, CENTER, "0%")
    ws.conditional_formatting.add("M%d:M%d" % (H + 1, last), DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="8FA3E8"))
    ws.conditional_formatting.add("L%d:L%d" % (H + 1, last), DataBarRule(start_type="min", end_type="max", color="E8A08F"))
    ws.freeze_panes = "F5"
    ws.auto_filter.ref = "A%d:O%d" % (H, last)

    # ---- カラー別
    cs = wb.create_sheet("カラー別")
    cs["A1"] = "先行発注 カラー別 / Theo màu"
    cs["A1"].font = font(15, True, ACCENT)
    heads = [("展開月\nTháng lên kệ", 12), ("品番\nMã hàng", 11), ("品名\nTên hàng", 30), ("カラー\nMàu", 7),
             ("カラー名\nTên màu", 16), ("修正MD計画数\nKH MD sửa", 10), ("SKU発注\nVải + PL", 10),
             ("カラー発注\nChỉ vải", 10), ("先行計\nTổng", 10), ("未手配\nChưa đặt", 9), ("先行率\nTỷ lệ", 8)]
    header(cs, 3, heads)
    r = 4
    for s in styles:
        for c in s["colors"].values():
            if not (c["rev"] or c["sku"] or c["col"]):
                continue
            put(cs, r, 1, s["month"], al=CENTER)
            put(cs, r, 2, s["code"], font(10, True))
            put(cs, r, 3, s["name"])
            put(cs, r, 4, c["color"], al=CENTER)
            put(cs, r, 5, c["cname"])
            qty_cols(cs, r, 6, c)
            r += 1
    cs.freeze_panes = "D4"
    cs.auto_filter.ref = "A3:K%d" % (r - 1)

    # ---- 展開月別
    ms = wb.create_sheet("展開月別")
    ms["A1"] = "展開月別集計 / Tổng theo tháng lên kệ"
    ms["A1"].font = font(15, True, ACCENT)
    heads = [("展開月\nTháng lên kệ", 14), ("品番数\nSố mã", 8), ("修正MD計画数\nKH MD sửa", 11), ("SKU発注\nVải + PL", 11),
             ("カラー発注\nChỉ vải", 11), ("先行計\nTổng", 11), ("未手配\nChưa đặt", 11), ("先行率\nTỷ lệ", 8)]
    header(ms, 3, heads)
    months = OrderedDict()
    for s in styles:
        m = months.setdefault(s["month"], dict(n=0, rev=0, sku=0, col=0, open=0))
        m["n"] += 1
        m["open"] += max(0, s["rev"] - s["sku"] - s["col"])  # cộng theo mã, không bù trừ mã đặt dư
        for k in ("rev", "sku", "col"):
            m[k] += s[k]
    r = 4
    for m, d in sorted(months.items(), key=lambda x: month_key(x[0])):
        put(ms, r, 1, m, al=CENTER)
        put(ms, r, 2, d["n"], al=CENTER)
        put(ms, r, 3, d["rev"], fmt="#,##0")
        put(ms, r, 4, d["sku"], fmt="#,##0")
        put(ms, r, 5, d["col"], fmt="#,##0")
        put(ms, r, 6, "=D{0}+E{0}".format(r), font(10, True), fmt="#,##0")
        put(ms, r, 7, d["open"], fmt="#,##0")
        put(ms, r, 8, "=IF(C{0}=0,\"\",F{0}/C{0})".format(r), al=CENTER, fmt="0%")
        r += 1
    put(ms, r, 1, "合計 / Tổng", font(10, True), HEAD)
    for c in range(2, 8):
        put(ms, r, c, "=SUM({0}4:{0}{1})".format(L(c), r - 1), font(10, True), HEAD, fmt="#,##0")
    put(ms, r, 8, "=IF(C{0}=0,\"\",F{0}/C{0})".format(r), font(10, True), HEAD, CENTER, "0%")

    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    wb.save(out)


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else os.path.join("out", os.path.splitext(os.path.basename(src))[0] + "_tong-hop.xlsx")
    recs = read(src)
    factories = sorted({str(r.get("factory")) for r in recs})
    styles = aggregate(recs)
    build(src, styles, out)
    tot = {k: sum(s[k] for s in styles) for k in NUM}
    print("%d dòng SKU, %d mã, nhà máy: %s" % (len(recs), len(styles), ", ".join(factories)))
    print("修正MD %(rev)d | SKU %(sku)d | カラー %(col)d" % tot, "| chưa đặt %d" % sum(max(0, s["rev"] - s["sku"] - s["col"]) for s in styles))
    for s in styles:
        print("%-12s %-10s %-34s rev=%6d sku=%6d col=%6d chua=%6d  %s" % (
            s["month"], s["code"], str(s["name"])[:34], s["rev"], s["sku"], s["col"],
            max(0, s["rev"] - s["sku"] - s["col"]), " / ".join(sorted(s["pre"]))))
    print("Đã ghi:", out)


if __name__ == "__main__":
    main()
