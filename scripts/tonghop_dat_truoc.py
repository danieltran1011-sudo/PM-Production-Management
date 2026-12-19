"""Tổng hợp file 先行発注明細 (chi tiết đặt trước theo SKU) thành bảng theo mã hàng / màu.

Chạy:
    python3 -I scripts/tonghop_dat_truoc.py <file_明細.xlsx> [file_明細_2.xlsx ...] [-o file_ra.xlsx]
        [--them-nha-may <tên nhà máy>]   (tính cả mã ghi nhà máy này, vd mã đang chuyển sang APIC)
Nhiều file thì gộp chung một bảng (vd các nhóm hàng của từng người phụ trách TIJ).

Quy tắc đặt nguyên phụ liệu khi đặt trước (TIJ, mỗi mùa như nhau):
    SKU発注   → đặt vải + phụ liệu (có thể chuẩn bị sản xuất trọn vẹn)
    カラー発注 → chỉ đặt vải (phụ liệu chờ đơn chính thức)
Phần 修正MD計画数 chưa nằm trong SKU/カラー = chưa có nguyên liệu nào.

Tìm dòng tiêu đề trong 6 dòng đầu (品番, 品名, カラーコード, 展開月, 指定納期, 修正MD計画数,
数量(超先行), 数量(SKU発注), 数量(カラー発注), 先行内容, 備考...). Số của mỗi màu lấy ở dòng 集計
của màu nếu có, không thì cộng dòng chi tiết. Sheet 確認事項 liệt kê chỗ lệch cần hỏi lại.
Kết quả ghi vào out/ (không đưa lên git).
"""
import datetime as dt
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
    ("div", ["DIV"]), ("cate", ["Cate"]), ("factory", ["TI工場", "工場"]), ("month", ["展開月"]),
    ("nk", ["品番新/継"]), ("code", ["品番"]), ("name", ["品名"]), ("color", ["カラーコード"]),
    ("cname", ["カラー名"]), ("price", ["上代"]), ("md", ["MD計画数"]), ("fc", ["営業FC(営業先行)", "営業FC"]),
    ("rev", ["修正MD計画数"]), ("pre", ["先行内容"]), ("sup", ["数量(超先行)"]), ("sku", ["数量(SKU発注)"]),
    ("col", ["数量(カラー発注)"]), ("note", ["備考"]), ("due", ["指定納期"]),
])
NUM = ("md", "fc", "rev", "sup", "sku", "col")
ORDER = ("sup", "sku", "col")  # các phần đã đặt trước
FACTORY = "APIC"  # chỉ tính mã may tại nhà máy này


def norm(s):
    return re.sub(r"\s+", "", str(s or ""))


def month_key(m):
    m = str(m or "")
    mo = re.search(r"(\d+)月", m)
    part = 0 if "上旬" in m else (1 if "中旬" in m else 2)
    return (int(mo.group(1)) if mo else 99, part, "以降" in m)


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and 30000 < v < 60000:  # số serial Excel
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(v))
    return None


def is_total(v):
    return "集計" in str(v or "")


def read(path):
    """Trả về (danh sách màu, mã → MD theo dòng 集計 mã, danh sách lệch giữa dòng 集計 và chi tiết).

    Mỗi màu lấy số ở dòng 集計 của màu nếu có (có file chỉ ghi số ở dòng này), không thì cộng
    các dòng chi tiết. Dòng 集計 gán cho màu của dòng chi tiết ngay trước nó (có file ghi nhầm mã màu).
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    colors, style_md, diffs = OrderedDict(), {}, []
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        idx, head_row = None, None
        for i, row in enumerate(rows, 1):
            heads = [norm(h) for h in row]
            if "品番" in heads and "修正MD計画数" in heads:
                idx = {}
                for k, names in WANT.items():
                    for n in names:
                        if n in heads:
                            idx[k] = heads.index(n)
                            break
                head_row = i
                break
            if i >= 6:
                break
        if not idx:
            continue
        ctx = None
        for row in rows:
            rec = {k: (row[i] if i < len(row) else None) for k, i in idx.items()}
            nums = {k: (rec.get(k) if isinstance(rec.get(k), (int, float)) else None) for k in NUM}
            if is_total(rec.get("code")):  # dòng 集計 của mã
                code = norm(str(rec["code"]).replace("集計", ""))
                if nums["md"]:
                    style_md[code] = nums["md"]
                continue
            if is_total(rec.get("color")) or any(is_total(v) for v in row[:1]):  # dòng 集計 của màu
                if ctx is None:
                    continue
                c = colors[ctx]
                c["total"] = nums
                continue
            if not rec.get("div") or not rec.get("code"):
                continue
            key = (ws.title, rec["code"], rec.get("color"))
            c = colors.get(key)
            if c is None:
                c = colors[key] = dict(meta=rec, detail={k: 0 for k in NUM}, total=None, pre=set(), note=set(), due=None)
            for k in NUM:
                c["detail"][k] += nums[k] or 0
            for k in ("pre", "note"):
                if rec.get(k) not in (None, ""):
                    c[k].add(str(rec[k]).replace("\u3000", " ").strip())
            c["due"] = c["due"] or to_date(rec.get("due"))
            ctx = key
    out = []
    for (sheet, code, color), c in colors.items():
        q = {}
        for k in NUM:
            t = c["total"].get(k) if c["total"] else None
            d = c["detail"][k]
            q[k] = t if t is not None else d
            if t is not None and d and k in ORDER + ("rev",) and abs(t - d) > 0.5:
                diffs.append((code, color, k, d, t))
        m = c["meta"]
        out.append(dict(sheet=sheet, code=code, color=color, cname=m.get("cname"), name=m.get("name"),
                        cate=str(m.get("cate") or "").replace("\xa0", " "), month=m.get("month"), nk=m.get("nk"),
                        factory=m.get("factory"), div=m.get("div"), price=m.get("price"),
                        pre=c["pre"], note=c["note"], due=c["due"], **q))
    return out, style_md, diffs


def aggregate(recs, style_md=None):
    styles = OrderedDict()
    for r in recs:
        s = styles.setdefault(r["code"], dict(
            code=r["code"], name=r.get("name"), cate=r.get("cate"), month=r.get("month"), nk=r.get("nk"),
            factory=r.get("factory"), div=r.get("div"), price=r.get("price"), pre=set(), note=set(), due=None,
            colors=OrderedDict(), **{k: 0 for k in NUM}))
        s["colors"][r.get("color")] = r
        s.setdefault("months", [])
        if r.get("month") and r["month"] not in s["months"]:
            s["months"].append(r["month"])
        for k in NUM:
            s[k] += r[k]
        s["pre"] |= r["pre"]
        s["note"] |= r["note"]
        s["due"] = s["due"] or r.get("due")
    for code, md in (style_md or {}).items():
        if code in styles:
            styles[code]["md"] = md
    for st in styles.values():
        st["months"] = sorted(st.get("months") or [st["month"]], key=month_key)
        st["month"] = " / ".join(str(m) for m in st["months"])
        st["mkey"] = month_key(st["months"][0])
    return sorted(styles.values(), key=lambda s: (s["mkey"], str(s["cate"]), -s["rev"]))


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
    """修正MD, 超先行, SKU, カラー, 先行計, 未手配, 先行率 (công thức)."""
    put(ws, r, c0, d["rev"], fmt="#,##0")
    for i, k in enumerate(ORDER, 1):
        put(ws, r, c0 + i, d[k], fmt="#,##0;-#,##0;\"\"")
    a, b, c, e = L(c0), L(c0 + 1), L(c0 + 2), L(c0 + 3)
    put(ws, r, c0 + 4, "={1}{0}+{2}{0}+{3}{0}".format(r, b, c, e), font(10, True), fmt="#,##0")
    put(ws, r, c0 + 5, "=MAX(0,{1}{0}-{2}{0})".format(r, a, L(c0 + 4)), fmt="#,##0;-#,##0;\"\"")
    put(ws, r, c0 + 6, "=IF({1}{0}=0,\"\",{2}{0}/{1}{0})".format(r, a, L(c0 + 4)), al=CENTER, fmt="0%")


QTY_HEADS = [("修正MD計画数\nKH MD sửa", 10), ("超先行\nĐặt siêu sớm", 9), ("SKU発注\n生地＋資材\nVải + PL", 10),
             ("カラー発注\n生地のみ\nChỉ vải", 10), ("先行計\nTổng đặt trước", 10), ("未手配\nChưa đặt", 9),
             ("先行率\nTỷ lệ", 8)]


def placed(d):
    return sum(d[k] for k in ORDER)


def checks(styles, diffs, today):
    out = []
    for code, color, k, d, t in diffs:
        out.append((code, color, "集計行と明細の合計が不一致 / Dòng 集計 khác tổng chi tiết",
                    "%s: 明細 %d / 集計 %d (dùng số 集計)" % (k, d, t)))
    for s in styles:
        frac = [(c["color"], k, c[k]) for c in s["colors"].values() for k in ORDER + ("rev",)
                if isinstance(c[k], float) and abs(c[k] - round(c[k])) > 0.001]
        if frac:
            out.append((s["code"], ", ".join(sorted({str(f[0]) for f in frac})),
                        "数量に小数あり（端数処理未了）/ Số lượng lẻ thập phân, chưa làm tròn",
                        "; ".join("%s %s=%.2f" % f for f in frac[:6]) + (" …" if len(frac) > 6 else "")))
        pre = " ".join(s["pre"])
        if re.search(r"SKU\d", pre) and not s["sku"]:
            out.append((s["code"], "", "先行内容にSKUとあるがSKU数量0 / Ghi SKU nhưng SKU = 0", pre))
        if re.search(r"(ｶﾗｰ|カラー)\d", pre) and not s["col"] and not s["sku"] and not s["sup"]:
            out.append((s["code"], "", "先行内容にカラーとあるが数量0 / Ghi カラー nhưng số lượng = 0", pre))
        if placed(s) > s["rev"] + 0.5:
            out.append((s["code"], "", "先行数量が修正MDを超過 / Đặt trước nhiều hơn KH sửa",
                        "修正MD %d / 先行 %d" % (s["rev"], placed(s))))
        if s["due"] and s["due"] < today:
            out.append((s["code"], "", "指定納期が過去日付（年の誤りの可能性）/ Ngày giao đã qua, có thể sai năm",
                        s["due"].strftime("%Y/%m/%d")))
    return out


def build(srcs, styles, out, issues):
    wb = Workbook()
    ws = wb.active
    ws.title = "品番別"
    ws["A1"] = "先行発注 品番別集計 / Tổng hợp đặt trước theo mã hàng"
    ws["A1"].font = font(15, True, ACCENT)
    ws["A2"] = ("SKU発注 = 生地＋資材 / vải + phụ liệu；カラー発注 = 生地のみ / chỉ vải；"
                "未手配 = 修正MD − 先行計 (chưa đặt nguyên liệu)。出典: %s" % ", ".join(os.path.basename(x) for x in srcs))
    ws["A2"].font = font(9, False, MUTED)
    heads = ([("展開月\nTháng lên kệ", 12), ("指定納期\nNgày giao", 10), ("カテゴリー\nNhóm", 18), ("新/継\nMới/LL", 7),
              ("品番\nMã hàng", 11), ("品名\nTên hàng", 28), ("カラー数\nSố màu", 7), ("MD計画数\nKH MD", 9)]
             + QTY_HEADS + [("先行内容\nNội dung", 18), ("備考\nGhi chú", 30), ("ファイル\nFile", 14)])
    H = 4
    header(ws, H, heads)
    r = H + 1
    for s in styles:
        ncol = sum(1 for c in s["colors"].values() if c["rev"])
        put(ws, r, 1, s["month"], al=CENTER)
        put(ws, r, 2, s["due"], al=CENTER, fmt="yyyy/mm/dd")
        put(ws, r, 3, s["cate"])
        put(ws, r, 4, s["nk"], al=CENTER)
        put(ws, r, 5, s["code"], font(10, True))
        put(ws, r, 6, s["name"], al=WRAP)
        put(ws, r, 7, ncol, al=CENTER)
        put(ws, r, 8, s["md"], fmt="#,##0")
        qty_cols(ws, r, 9, s)
        put(ws, r, 16, " / ".join(sorted(s["pre"])), font(9), al=WRAP)
        put(ws, r, 17, " / ".join(sorted(s["note"])), font(9), al=WRAP)
        put(ws, r, 18, s.get("file"), font(8, False, MUTED), al=WRAP)
        r += 1
    last = r - 1
    put(ws, r, 5, "合計 / Tổng", font(10, True), HEAD)
    for c in range(8, 15):
        put(ws, r, c, "=SUM({0}{1}:{0}{2})".format(L(c), H + 1, last), font(10, True), HEAD, fmt="#,##0")
    put(ws, r, 15, "=IF(I{0}=0,\"\",M{0}/I{0})".format(r), font(10, True), HEAD, CENTER, "0%")
    ws.conditional_formatting.add("O%d:O%d" % (H + 1, last), DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="8FA3E8"))
    ws.conditional_formatting.add("N%d:N%d" % (H + 1, last), DataBarRule(start_type="min", end_type="max", color="E8A08F"))
    ws.freeze_panes = "G5"
    ws.auto_filter.ref = "A%d:R%d" % (H, last)

    # ---- カラー別
    cs = wb.create_sheet("カラー別")
    cs["A1"] = "先行発注 カラー別 / Theo màu"
    cs["A1"].font = font(15, True, ACCENT)
    heads = [("展開月\nTháng lên kệ", 12), ("品番\nMã hàng", 11), ("品名\nTên hàng", 28), ("カラー\nMàu", 7),
             ("カラー名\nTên màu", 16)] + QTY_HEADS
    header(cs, 3, heads)
    r = 4
    for s in styles:
        for c in s["colors"].values():
            if not (c["rev"] or placed(c)):
                continue
            put(cs, r, 1, s["month"], al=CENTER)
            put(cs, r, 2, s["code"], font(10, True))
            put(cs, r, 3, s["name"])
            put(cs, r, 4, c["color"], al=CENTER)
            put(cs, r, 5, c["cname"])
            qty_cols(cs, r, 6, c)
            r += 1
    cs.freeze_panes = "D4"
    cs.auto_filter.ref = "A3:L%d" % (r - 1)

    # ---- 展開月別
    ms = wb.create_sheet("展開月別")
    ms["A1"] = "展開月別集計 / Tổng theo tháng lên kệ"
    ms["A1"].font = font(15, True, ACCENT)
    header(ms, 3, [("展開月\nTháng lên kệ", 14), ("品番数\nSố mã", 8)] + QTY_HEADS)
    ms.cell(2, 1, "カラー単位で集計（品番が複数の展開月にまたがる場合あり）/ Cộng theo màu; một mã có thể có nhiều tháng lên kệ").font = font(9, False, MUTED)
    months = OrderedDict()
    for s in styles:
        for c in s["colors"].values():  # theo tháng của từng màu (một mã có thể lên kệ nhiều đợt)
            m = months.setdefault(c.get("month"), dict(n=set(), open=0, **{k: 0 for k in NUM}))
            m["n"].add(s["code"])
            m["open"] += max(0, c["rev"] - placed(c))  # cộng theo màu, không bù trừ màu đặt dư
            for k in NUM:
                m[k] += c[k]
    for m in months.values():
        m["n"] = len(m["n"])
    r = 4
    for m, d in sorted(months.items(), key=lambda x: month_key(x[0])):
        put(ms, r, 1, m, al=CENTER)
        put(ms, r, 2, d["n"], al=CENTER)
        qty_cols(ms, r, 3, d)
        put(ms, r, 8, d["open"], fmt="#,##0;-#,##0;\"\"")
        r += 1
    put(ms, r, 1, "合計 / Tổng", font(10, True), HEAD)
    put(ms, r, 2, len(styles), font(10, True), HEAD, CENTER)
    for c in range(3, 9):
        put(ms, r, c, "=SUM({0}4:{0}{1})".format(L(c), r - 1), font(10, True), HEAD, fmt="#,##0")
    put(ms, r, 9, "=IF(C{0}=0,\"\",G{0}/C{0})".format(r), font(10, True), HEAD, CENTER, "0%")

    # ---- 確認事項
    ks = wb.create_sheet("確認事項")
    ks["A1"] = "確認事項 / Điểm cần xác nhận với TIJ"
    ks["A1"].font = font(15, True, ACCENT)
    header(ks, 3, [("品番\nMã hàng", 11), ("カラー\nMàu", 7), ("内容\nNội dung", 52), ("詳細\nChi tiết", 40)])
    for i, row in enumerate(issues, 4):
        for j, v in enumerate(row, 1):
            put(ks, i, j, v, al=WRAP)
    if not issues:
        ks.cell(4, 1, "なし / Không có").font = font(10, False, MUTED)

    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    wb.save(out)


def main():
    args = sys.argv[1:]
    out = None
    extra = []  # nhà máy ghi trong file nhưng đang chuyển sang APIC: --them-nha-may <tên>
    while "--them-nha-may" in args:
        i = args.index("--them-nha-may")
        extra.append(args[i + 1].upper())
        args = args[:i] + args[i + 2:]
    if "-o" in args:
        i = args.index("-o")
        out = args[i + 1]
        args = args[:i] + args[i + 2:]
    if not args:
        raise SystemExit(__doc__)
    out = out or os.path.join("out", os.path.splitext(os.path.basename(args[0]))[0] + "_tong-hop.xlsx")
    recs, style_md, diffs = [], {}, []
    for src in args:
        r_, m_, d_ = read(src)
        for x in r_:
            x["file"] = os.path.basename(src)
        recs += r_
        style_md.update(m_)
        diffs += d_
    ok = {FACTORY} | set(extra)
    moved = [r for r in recs if str(r.get("factory") or "").upper() in extra]
    others = [r for r in recs if str(r.get("factory") or "").upper() not in ok]
    recs = [r for r in recs if str(r.get("factory") or "").upper() in ok]
    styles = aggregate(recs, style_md)
    for s in styles:
        s["file"] = next(iter(s["colors"].values()))["file"]
    issues = checks(styles, diffs, dt.date.today())
    seen = set()
    for r in moved:
        if r["code"] not in seen:
            seen.add(r["code"])
            issues.insert(0, (r["code"], "", "工場欄が%s（%s移管検討中として集計）/ File ghi %s, đang tính như chuyển sang %s"
                              % (r.get("factory"), FACTORY, r.get("factory"), FACTORY), ""))
    for r in others:
        if r["code"] not in seen:
            seen.add(r["code"])
            q = sum(x["rev"] for x in others if x["code"] == r["code"])
            issues.insert(0, (r["code"], "", "工場が%s以外のため集計対象外 / Không may tại %s, không tính vào tổng" % (FACTORY, FACTORY),
                              "工場: %s / 修正MD %d" % (r.get("factory"), q)))
    build(args, styles, out, issues)
    tot = {k: sum(s[k] for s in styles) for k in NUM}
    factories = sorted({str(r.get("factory")) for r in recs})
    print("%d màu, %d mã, nhà máy: %s" % (len(recs), len(styles), ", ".join(factories)))
    print("修正MD %(rev)d | 超先行 %(sup)d | SKU %(sku)d | カラー %(col)d" % tot,
          "| chưa đặt %d" % sum(max(0, s["rev"] - placed(s)) for s in styles))
    for s in styles:
        print("%-12s %-10s %-10s %-30s rev=%6d sup=%5d sku=%6d col=%6d chua=%6d  %s" % (
            s["month"], s["due"].strftime("%Y-%m-%d") if s["due"] else "-", s["code"], str(s["name"])[:30],
            s["rev"], s["sup"], s["sku"], s["col"], max(0, s["rev"] - placed(s)), " / ".join(sorted(s["pre"]))[:60]))
    print("Cần xác nhận: %d" % len(issues))
    for x in issues:
        print("  ", " | ".join(str(v) for v in x))
    print("Đã ghi:", out)


if __name__ == "__main__":
    main()
