"""Kiểm tra kế hoạch sản xuất TIJ (生産計画表) theo chuẩn lead time mới: ETA (HCM着) trước START 28 ngày.

Chạy:
    python3 -I scripts/kiemtra_ke_hoach.py <file_ke_hoach.xlsx> [sheet] [file_ra.xlsx] [ngay_giao_ma_giat]
        [--so-sanh <file_bản_trước.xlsx> <sheet>]   (thêm sheet 前回比較: TIJ đổi gì so với bản trước)

- sheet: tên sheet kế hoạch (mặc định: sheet đầu tiên).
- file_ra: mặc định out/<tên file gốc>_kiem-tra.xlsx (thư mục out/ không đưa lên git
  vì dữ liệu khách hàng; repo này public).
- ngay_giao_ma_giat: nếu các mã giặt sản phẩm (製品洗い) đổi ngày giao, thêm dòng phương án
  tính lại theo cùng công thức của TIJ (vd 2027-07-15).

Đọc các cột theo tên tiêu đề ở dòng 2 (品番, 枚数, 秒数, 縫製期間 バッファ/見込み, 納期,
HCM発, 縫製END, 縫製START, HCM着, 入船着...). Chỉ lấy mã sản xuất tại APIC.

File ra (song ngữ Nhật–Việt):
  確認結果   từng mã: ETA→START so với chuẩn, START theo chuẩn mới, số ngày trễ so với buffer may.
             Ngày ETA, START, buffer là ô nhập (nền vàng); các cột kiểm tra là công thức.
  週別負荷   tải may theo tuần (giờ chuẩn = số lượng × giây / 3600, rải đều trong thời gian may).
  前提       chuẩn, ngày nghỉ (sửa được), giả định.
"""
import datetime as dt
import math
import os
import re
import sys
from collections import OrderedDict

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName

# ------------------------------------------------------------------ tham số
STD_CAL_DAYS = 28   # chuẩn mới: ETA trước START 28 ngày lịch
STD_WORK_DAYS = 24  # = 28 ngày lịch trừ 4 Chủ nhật
OLD_CAL_DAYS = 21   # chuẩn cũ / cách TIJ đang tính HCM着 (= START − 21, lùi về thứ Tư)

# Ngày nghỉ của nhà máy (ngoài Chủ nhật). Tết 2027: 2/3〜2/11 (lịch APIC). Chủ nhật 2/7 đã nghỉ sẵn.
HOLIDAYS = [
    ("2027-01-01", "Tết Dương lịch / 元日"),
    ("2027-02-03", "Tết Nguyên đán / 旧正月"),
    ("2027-02-04", "Tết Nguyên đán / 旧正月"),
    ("2027-02-05", "Tết Nguyên đán / 旧正月"),
    ("2027-02-06", "Mùng 1 Tết / 旧正月元日"),
    ("2027-02-08", "Tết Nguyên đán / 旧正月"),
    ("2027-02-09", "Tết Nguyên đán / 旧正月"),
    ("2027-02-10", "Tết Nguyên đán / 旧正月"),
    ("2027-02-11", "Tết Nguyên đán / 旧正月"),
    ("2027-04-16", "Giỗ Tổ Hùng Vương (10/3 âm lịch) / 雄王記念日"),
    ("2027-04-30", "Giải phóng miền Nam / 南部解放記念日"),
    ("2027-05-01", "Quốc tế Lao động / メーデー"),
    ("2027-07-27", "Ngày Thương binh liệt sĩ / 傷病兵・殉職者の日"),
    ("2027-09-02", "Quốc khánh / 国慶節"),
    ("2027-09-03", "Quốc khánh (nghỉ thêm) / 国慶節 連休"),
    ("2027-11-24", "Ngày Văn hóa Việt Nam / ベトナム文化の日"),
]

# Ngày giao mới cho các mã giặt sản phẩm (tham số thứ 4, vd 2027-07-15): thêm dòng phương án.
WASH_DUE = None

# ------------------------------------------------------------------ đọc file
COLS = OrderedDict([
    ("cat", ["カテゴリー"]),
    ("nk", ["新/継"]),
    ("code", ["品番"]),
    ("name", ["品名"]),
    ("factory", ["工場"]),
    ("pre", ["先行発注有無"]),
    ("pre_txt", ["先行発注内容"]),
    ("qty", ["枚数"]),
    ("sec", ["秒数"]),
    ("sew", ["縫製期間"]),
    ("buf", ["縫製期間バッファ"]),
    ("sew_tot", ["縫製期間見込み"]),
    ("due", ["納期", "納品"]),
    ("kitami", ["キタミ着"]),
    ("hcm_dep", ["HCM発"]),
    ("wash", ["追加加工（洗いなど）", "加工"]),
    ("end", ["縫製END", "END"]),
    ("start", ["縫製START", "START"]),
    ("eta", ["HCM着"]),
    ("iribune", ["入船着＝生地資材出荷", "入船着"]),
    ("note_pre", ["先行"]),
])


def norm(s):
    return re.sub(r"\s+", "", str(s or ""))


def read_plan(path, sheet):
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    heads = {}
    filled = lambda col: sum(1 for r in range(3, ws.max_row + 1) if ws.cell(r, col).value not in (None, ""))
    for c in ws[2]:
        h = norm(c.value)
        if not h:
            continue
        # Trùng tên tiêu đề (vd 2 cột 先行発注内容): lấy cột có nhiều dữ liệu hơn
        if h not in heads or filled(c.column) > filled(heads[h]):
            heads[h] = c.column
    col = {}
    for key, names in COLS.items():
        for n in names:
            if n in heads:
                col[key] = heads[n]
                break
            alt = [h for h in heads if h.startswith(n + "/")]  # vd "HCM発/SHA発"
            if alt:
                col[key] = heads[alt[0]]
                break
    # 'pre' (Z) và 'note_pre' (BJ) trùng chữ 先行 ở vài file: lấy cột 先行 sau cùng cho note_pre
    last_pre = [c.column for c in ws[2] if norm(c.value) == "先行"]
    if last_pre:
        col["note_pre"] = last_pre[-1]
    missing = [k for k in ("code", "qty", "sec", "buf", "sew_tot", "end", "start", "eta") if k not in col]
    if missing:
        raise SystemExit("Không tìm thấy cột: %s" % ", ".join(missing))

    rows, skipped = [], []
    for r in range(3, ws.max_row + 1):
        code = ws.cell(r, col["code"]).value
        if not code or not re.match(r"^[A-Z]{1,3}W?\d", str(code)):
            continue
        rec = {k: ws.cell(r, c).value for k, c in col.items()}
        rec["row"] = r
        rec["code"] = str(code).replace("\xa0", " ").strip()
        for k in ("due", "kitami", "hcm_dep", "wash", "end", "start", "eta", "iribune"):
            v = rec.get(k)
            rec[k] = v.date() if isinstance(v, dt.datetime) else (v if isinstance(v, dt.date) else None)
        # Ô số đang ghi chữ (vd "確認中"): ghi chú lại, dùng số tạm để vẫn tính được
        rec["pending"] = []
        for k, lab in (("qty", "枚数"), ("sec", "秒数"), ("sew", "縫製期間"), ("buf", "バッファ"), ("sew_tot", "縫製期間見込み")):
            v = rec.get(k)
            if v is not None and not isinstance(v, (int, float)):
                rec["pending"].append("%s「%s」" % (lab, str(v).strip()))
                rec[k] = None
        if rec.get("sec") is None and "秒数" not in " ".join(rec["pending"]):
            rec["pending"].append("秒数 trống")
        if rec.get("sew_tot") is None:
            rec["sew_tot"] = rec.get("sew") if isinstance(rec.get("sew"), (int, float)) else (
                (rec["end"] - rec["start"]).days if rec.get("end") and rec.get("start") else 0)
        if rec.get("buf") is None:
            rec["buf"] = 0
        # Thời gian dư thực tế = END − START − ngày may (không gồm buffer). Mã thường: = buffer.
        sew = rec.get("sew") if isinstance(rec.get("sew"), (int, float)) else None
        if sew is not None and rec.get("end") and rec.get("start"):
            rec["buf"] = max(0, (rec["end"] - rec["start"]).days - int(sew))
        if str(rec.get("factory") or "").upper() != "APIC":
            skipped.append(rec)
            continue
        rows.append(rec)
    return ws.title, rows, skipped


# ------------------------------------------------------------------ lịch
HOL = {dt.date.fromisoformat(d) for d, _ in HOLIDAYS}


def is_work(d):
    return d.weekday() != 6 and d not in HOL


def workday(d, n):
    """Ngày làm việc thứ n sau d (như WORKDAY.INTL(d, n, 11, holidays))."""
    while n > 0:
        d += dt.timedelta(days=1)
        if is_work(d):
            n -= 1
    return d


def networkdays_excl_start(a, b):
    """Số ngày làm việc trong (a, b] (như NETWORKDAYS.INTL(a+1, b, 11, holidays))."""
    c, d = 0, a
    while d < b:
        d += dt.timedelta(days=1)
        if is_work(d):
            c += 1
    return c


def wed_before(d):
    """Cách TIJ tính HCM着: thứ Tư gần nhất trước ngày d (LET(d, d - MOD(WEEKDAY(d,2)-4,7) - 1))."""
    wd = d.isoweekday()  # Mon=1..Sun=7
    return d - dt.timedelta(days=((wd - 4) % 7) + 1)


def evaluate(rec):
    eta, start = rec["eta"], rec["start"]
    sew_tot = int(rec["sew_tot"] or 0)
    buf = int(rec["buf"] or 0)
    std_start = workday(eta, STD_WORK_DAYS)
    late = max(0, (std_start - start).days)
    out = dict(
        cal=(start - eta).days,
        work=networkdays_excl_start(eta, start),
        std_start=std_start,
        late=late,
        verdict="OK" if late == 0 else ("バッファ内 / Trong buffer" if late <= buf else "要対策 / Cần xử lý"),
        plan_start=max(start, std_start),
    )
    out["plan_end"] = out["plan_start"] + dt.timedelta(days=sew_tot)
    hol_in = sorted(h for h in HOL if eta < h <= start)
    out["hol_in"] = hol_in
    return out


def has_wash(rec):
    """Mã giặt sản phẩm: có ~1 tháng giặt giữa END và HCM発.

    TIJ ghi khoảng này ở hai chỗ tùy bản: sau cột 加工 (HCM発 − 加工 ≈ 37 ngày, bản 12/08) hoặc
    trước cột 加工 (加工 − END ≈ 31 ngày, bản 12/18). Mã thường: 6 và 14 ngày; tuyến SHA: 16 và 7.
    """
    w = rec.get("wash")
    gaps = []
    if w and rec.get("hcm_dep"):
        gaps.append((rec["hcm_dep"] - w).days)
    if w and rec.get("end"):
        gaps.append((w - rec["end"]).days)
    return bool(gaps) and max(gaps) > 25


def remarks(rec, ev):
    notes = []
    if rec.get("pending"):
        notes.append("Chưa chốt / 未確定: %s → tạm dùng ngày may %s, buffer %s"
                     % ("、".join(rec["pending"]), rec.get("sew_tot"), rec.get("buf")))
    if ev["hol_in"]:
        notes.append("Tết/lễ trong khoảng ETA→START (%d ngày nghỉ) / 期間内に祝日%d日" % (len(ev["hol_in"]), len(ev["hol_in"])))
    if has_wash(rec):
        notes.append("Giặt sản phẩm ~1 tháng sau END / 製品洗い約1ヶ月")
    np_ = str(rec.get("note_pre") or "")
    if "左日付着" in np_ and rec.get("iribune") and rec.get("eta"):
        est = rec["iribune"] + dt.timedelta(days=14)
        notes.append("Vải đặt trước: 入船着 %s → HCM着 dự kiến ~%s, sớm hơn cột HCM着 / 生地先行手配：HCM着は計画より早い見込み"
                     % (rec["iribune"].strftime("%m/%d"), est.strftime("%m/%d")))
    if rec.get("pre") == "有" or "先行" in str(rec.get("pre_txt") or ""):
        if "SKU" in str(rec.get("pre_txt") or ""):
            notes.append("Đặt trước gồm SKU (12/10) — số lượng có thể đổi / SKU含む先行発注（12/10）数量変更あり")
        else:
            txt = str(rec.get("pre_txt") or "").strip()
            notes.append("Đặt trước / 先行発注: %s" % txt if txt else "Đặt trước vải / 生地先行発注")
    return "\n".join(notes)


def reschedule(rec, new_due, kitami_map):
    """Tính lại chuỗi ngày của TIJ khi đổi 納期 (cùng công thức trong file gốc)."""
    r = dict(rec)
    due = dt.date.fromisoformat(new_due)
    kit = kitami_map.get(due) or (due - dt.timedelta(days=6))
    osaka = kit - dt.timedelta(days=8)
    hcm_dep = osaka - dt.timedelta(days=15)
    ship = hcm_dep - dt.timedelta(days=4)
    insp = ship - dt.timedelta(days=2)
    wash = insp - dt.timedelta(days=31) if has_wash(rec) else insp
    end = wash - dt.timedelta(days=14)
    start = end - dt.timedelta(days=int(rec["sew_tot"]))
    eta = wed_before(start - dt.timedelta(days=OLD_CAL_DAYS))
    r.update(due=due, kitami=kit, hcm_dep=hcm_dep, wash=wash, end=end, start=start, eta=eta,
             iribune=eta - dt.timedelta(days=14), scenario="納期%s案 / Phương án giao %s" % (due.strftime("%-m/%-d"), due.strftime("%d/%m")))
    return r


# ------------------------------------------------------------------ định dạng
FONT = "Arial"
INK, MUTED, ACCENT = "17203B", "5B6482", "2B3F9E"
HEAD, INPUT_FILL = "EEF0F6", "FFF7CC"
GOOD, GOOD_INK, WARN, WARN_INK, BAD, BAD_INK = "E1F3E9", "1D7A4B", "FFF1D6", "8A5A00", "FBE6E4", "B3261E"
thin = Side(style="thin", color="D8DDE8")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
WRAP = Alignment(wrap_text=True, vertical="top")
DATE = "mm/dd (aaa)"


def font(size=10, bold=False, color=INK, italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(h):
    return PatternFill("solid", start_color=h, end_color=h)


def put(ws, r, c, v, fnt=None, bg=None, al=None, fmt=None, border=True):
    cell = ws.cell(r, c, v)
    cell.font = fnt or font()
    if bg:
        cell.fill = fill(bg)
    if al:
        cell.alignment = al
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = BOX
    return cell


def build(src_name, sheet_name, rows, skipped, out):
    wb = Workbook()

    # ---------------- 前提 (tạo trước để có tên vùng ngày nghỉ)
    pre = wb.active
    pre.title = "前提"
    ws = wb.create_sheet("確認結果", 0)
    load = wb.create_sheet("週別負荷", 1)

    pre["A1"] = "前提・祝日 / Giả định, ngày nghỉ"
    pre["A1"].font = font(14, True, ACCENT)
    put(pre, 3, 1, "新基準：HCM着→START（暦日）\nChuẩn mới: ETA→START (ngày lịch)", font(10, True), HEAD, WRAP)
    put(pre, 3, 2, STD_CAL_DAYS, font(10, True, "1F4FBF"), INPUT_FILL, CENTER)
    put(pre, 4, 1, "新基準：稼働日換算（日曜休み）\nChuẩn mới quy ra ngày làm việc (nghỉ CN)", font(10, True), HEAD, WRAP)
    put(pre, 4, 2, STD_WORK_DAYS, font(10, True, "1F4FBF"), INPUT_FILL, CENTER)
    put(pre, 5, 1, "旧基準（TIJ計画の算出）\nChuẩn cũ (cách TIJ tính HCM着)", font(10, True), HEAD, WRAP)
    put(pre, 5, 2, OLD_CAL_DAYS, font(10), None, CENTER)
    wb.defined_names["STD_WORK"] = DefinedName("STD_WORK", attr_text="'前提'!$B$4")

    put(pre, 7, 1, "祝日（日曜以外）/ Ngày nghỉ (ngoài CN)", font(10, True), HEAD)
    put(pre, 7, 2, "内容 / Nội dung", font(10, True), HEAD)
    for i, (d, lab) in enumerate(HOLIDAYS):
        put(pre, 8 + i, 1, dt.date.fromisoformat(d), font(10, False, "1F4FBF"), INPUT_FILL, CENTER, "yyyy/mm/dd (aaa)")
        put(pre, 8 + i, 2, lab)
    hol_last = 8 + len(HOLIDAYS) + 5  # chừa 5 dòng trống để thêm ngày nghỉ
    for r in range(8 + len(HOLIDAYS), hol_last + 1):
        put(pre, r, 1, None, bg=INPUT_FILL, fmt="yyyy/mm/dd (aaa)")
        put(pre, r, 2, None)
    wb.defined_names["HOLIDAYS"] = DefinedName("HOLIDAYS", attr_text="'前提'!$A$8:$A$%d" % hol_last)

    notes = [
        "出典 / Nguồn: %s — sheet「%s」" % (src_name, sheet_name),
        "HCM着・縫製START・縫製END・バッファはTIJ計画値。TIJ計画ではHCM着 = START − 21日を水曜に繰り上げ（21〜27日前）。",
        "Ngày HCM着, START, END, buffer lấy từ kế hoạch TIJ. TIJ tính HCM着 = START − 21 ngày, lùi về thứ Tư (21–27 ngày).",
        "新基準START = HCM着 + 稼働日%d日（日曜・祝日除く）。通常は暦日%d日。" % (STD_WORK_DAYS, STD_CAL_DAYS),
        "START theo chuẩn mới = ETA + %d ngày làm việc (trừ CN, ngày lễ), bình thường = %d ngày lịch." % (STD_WORK_DAYS, STD_CAL_DAYS),
        "遅れ日数 = 新基準START − TIJ計画START。余裕日数（END − START − 縫製期間。通常は縫製期間の20%バッファ）以内なら工場出荷日に影響なし。",
        "Số ngày trễ = START chuẩn mới − START TIJ. Nếu ≤ dư thời gian (END − START − ngày may; mã thường = buffer 20%) thì không ảnh hưởng ngày xuất xưởng.",
        "週別負荷：標準時間 = 枚数×秒数/3600 を開始日（TIJ STARTと新基準STARTの遅い方）から縫製期間（見込み）に均等配分。",
        "Tải tuần: giờ chuẩn = số lượng × giây / 3600, rải đều từ START (muộn hơn giữa TIJ và chuẩn mới) trong thời gian may (gồm buffer).",
        "数量は12/10の先行発注で変更予定。新ファイル受領後、本スクリプトを再実行。",
        "Số lượng sẽ đổi sau đơn đặt trước 12/10: nhận file mới thì chạy lại script này.",
        "旧正月の休日は 2/3〜2/11（APIC工場カレンダー）。雄王記念日 4/16、4/30、5/1 を含む。",
        "Nghỉ Tết 2/3〜2/11 theo lịch APIC; có cả Giỗ Tổ 16/4, 30/4, 1/5.",
    ]
    if skipped:
        notes.append("対象外（APIC以外）/ Không tính (không may tại APIC): " +
                     ", ".join("%s (%s)" % (s["code"], s.get("factory")) for s in skipped))
    r0 = hol_last + 2
    put(pre, r0, 1, "注記 / Ghi chú", font(10, True), HEAD)
    for i, t in enumerate(notes):
        c = pre.cell(r0 + 1 + i, 1, t)
        c.font = font(10, False, MUTED)
    pre.column_dimensions["A"].width = 42
    pre.column_dimensions["B"].width = 44

    # ---------------- 確認結果
    ws["A1"] = "F27 生産計画 リードタイム確認（新基準：HCM着→START %d日）" % STD_CAL_DAYS
    ws["A1"].font = font(15, True, ACCENT)
    ws["A2"] = ("Kiểm tra kế hoạch sản xuất F27 theo chuẩn mới ETA→START %d ngày. "
                "Ô nền vàng là số liệu TIJ (sửa được); các cột còn lại là công thức." % STD_CAL_DAYS)
    ws["A2"].font = font(10, False, MUTED)

    heads = [
        ("No", 4), ("品番\nMã hàng", 11), ("品名\nTên hàng", 26), ("新/継\nMới/LL", 7), ("枚数\nSL", 7),
        ("秒数\nSố giây\n/sp", 8), ("縫製期間\n見込み\nNgày may\n(gồm buffer)", 9), ("余裕日数\nDư thời gian\n(END−START\n−ngày may)", 10),
        ("納期\nGiao hàng", 10), ("HCM発\nRời HCM", 10), ("縫製END\nEND", 10),
        ("TIJ 縫製START\nSTART TIJ", 11), ("HCM着\nETA HCM", 11),
        ("暦日\nETA→START\nNgày lịch", 9), ("稼働日\nETA→START\nNgày làm việc", 10),
        ("新基準START\nSTART chuẩn mới", 11), ("遅れ日数\nSố ngày trễ", 8),
        ("判定\nĐánh giá", 13), ("新基準END\nEND theo chuẩn mới", 11), ("END余裕\nDư so với END\n(+ = dư)", 10),
        ("新基準で必要なHCM着\nETA cần có để giữ START TIJ", 13), ("備考 / Ghi chú", 46),
    ]
    HR = 4
    for i, (h, w) in enumerate(heads, 1):
        put(ws, HR, i, h, font(9, True), HEAD, CENTER)
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[HR].height = 66

    data = list(rows)
    kit_map = {}
    for rec in rows:
        if rec.get("due") and rec.get("kitami"):
            kit_map.setdefault(rec["due"], rec["kitami"])
    extra = [reschedule(rec, WASH_DUE, kit_map) for rec in rows if WASH_DUE and has_wash(rec)]

    results = []
    r = HR + 1
    for idx, rec in enumerate(data + extra, 1):
        ev = evaluate(rec)
        results.append((rec, ev))
        scen = rec.get("scenario")
        inp = font(10, False, "1F4FBF")
        put(ws, r, 1, idx, al=CENTER)
        put(ws, r, 2, rec["code"], font(10, True))
        put(ws, r, 3, (rec.get("name") or "") + ("\n【%s】" % scen if scen else ""), al=WRAP)
        put(ws, r, 4, rec.get("nk"), al=CENTER)
        put(ws, r, 5, rec.get("qty"), fmt="#,##0")
        put(ws, r, 6, rec.get("sec"), fmt="#,##0")
        put(ws, r, 7, rec.get("sew_tot"), inp, INPUT_FILL, CENTER)
        put(ws, r, 8, rec.get("buf"), inp, INPUT_FILL, CENTER)
        put(ws, r, 9, rec.get("due"), fmt="mm/dd", al=CENTER)
        put(ws, r, 10, rec.get("hcm_dep"), fmt=DATE, al=CENTER)
        put(ws, r, 11, rec.get("end"), inp, INPUT_FILL, CENTER, DATE)
        put(ws, r, 12, rec.get("start"), inp, INPUT_FILL, CENTER, DATE)
        put(ws, r, 13, rec.get("eta"), inp, INPUT_FILL, CENTER, DATE)
        put(ws, r, 14, "=L{0}-M{0}".format(r), al=CENTER, fmt="0")
        put(ws, r, 15, "=NETWORKDAYS.INTL(M{0}+1,L{0},11,HOLIDAYS)".format(r), al=CENTER, fmt="0")
        put(ws, r, 16, "=WORKDAY.INTL(M{0},STD_WORK,11,HOLIDAYS)".format(r), al=CENTER, fmt=DATE)
        put(ws, r, 17, "=MAX(0,P{0}-L{0})".format(r), font(10, True), al=CENTER, fmt="0")
        put(ws, r, 18, '=IF(Q{0}=0,"OK",IF(Q{0}<=H{0},"バッファ内 / Trong buffer","要対策 / Cần xử lý"))'.format(r), al=CENTER)
        put(ws, r, 19, "=MAX(L{0},P{0})+G{0}".format(r), al=CENTER, fmt=DATE)
        put(ws, r, 20, "=K{0}-S{0}".format(r), al=CENTER, fmt="+0;-0;0")
        # ETA muộn nhất để START TIJ vẫn đủ chuẩn mới: thứ Tư ≤ ngày cần
        put(ws, r, 21, "=WORKDAY.INTL(L{0},-STD_WORK,11,HOLIDAYS)-MOD(WEEKDAY(WORKDAY.INTL(L{0},-STD_WORK,11,HOLIDAYS),2)-3,7)".format(r),
            al=CENTER, fmt=DATE)
        put(ws, r, 22, remarks(rec, ev), font(9), al=WRAP)
        if scen:
            for c in range(1, 23):
                ws.cell(r, c).border = Border(left=thin, right=thin, top=Side(style="thin", color="8A5A00"), bottom=thin)
        ws.row_dimensions[r].height = max(30, 14 * (1 + remarks(rec, ev).count("\n")) + 6)
        r += 1
    last = r - 1

    rng = "R%d:R%d" % (HR + 1, last)
    ws.conditional_formatting.add(rng, FormulaRule(formula=['$Q%d=0' % (HR + 1)], fill=fill(GOOD), font=Font(name=FONT, color=GOOD_INK, bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=['AND($Q{0}>0,$Q{0}<=$H{0})'.format(HR + 1)], fill=fill(WARN), font=Font(name=FONT, color=WARN_INK, bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=['$Q{0}>$H{0}'.format(HR + 1)], fill=fill(BAD), font=Font(name=FONT, color=BAD_INK, bold=True)))
    ws.conditional_formatting.add("N%d:N%d" % (HR + 1, last), CellIsRule(operator="lessThan", formula=["'前提'!$B$3"], font=Font(name=FONT, color=BAD_INK, bold=True)))
    ws.conditional_formatting.add("T%d:T%d" % (HR + 1, last), CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, color=BAD_INK, bold=True)))

    # tổng hợp
    s = last + 2
    put(ws, s, 2, "集計 / Tổng hợp", font(10, True), HEAD)
    put(ws, s, 3, None, bg=HEAD)
    items = [("OK", 'COUNTIF(R{0}:R{1},"OK")'), ("バッファ内 / Trong buffer", 'COUNTIF(R{0}:R{1},"バッファ*")'),
             ("要対策 / Cần xử lý", 'COUNTIF(R{0}:R{1},"要対策*")'),
             ("暦日<%d の品番 / Mã có ETA→START < %d ngày" % (STD_CAL_DAYS, STD_CAL_DAYS), "COUNTIF(N{0}:N{1},\"<\"&'前提'!$B$3)")]
    for i, (lab, fm) in enumerate(items, 1):
        put(ws, s + i, 2, lab, al=WRAP)
        ws.merge_cells(start_row=s + i, start_column=2, end_row=s + i, end_column=3)
        put(ws, s + i, 4, "=" + fm.format(HR + 1, last), font(10, True), al=CENTER)
    ws.cell(s + len(items) + 1, 2, "※ 品番数は%s案の行を含む / Số mã gồm cả dòng phương án." % "納期変更").font = font(9, False, MUTED, True)

    ws.freeze_panes = ws.cell(HR + 1, 4)
    ws.auto_filter.ref = "A%d:V%d" % (HR, last)
    ws.sheet_view.zoomScale = 90
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ---------------- 週別負荷
    load["A1"] = "週別縫製負荷（標準時間）/ Tải may theo tuần (giờ chuẩn)"
    load["A1"].font = font(14, True, ACCENT)
    load["A2"] = ("開始 = TIJ STARTと新基準STARTの遅い方、期間 = 縫製期間（見込み）。"
                  "Bắt đầu = muộn hơn giữa START TIJ và START chuẩn mới; kéo dài = ngày may gồm buffer. Số liệu tĩnh, chạy lại script khi đổi.")
    load["A2"].font = font(9, False, MUTED)
    base_rows = [(rec, ev) for rec, ev in results if not rec.get("scenario")]
    starts = [ev["plan_start"] for _, ev in base_rows]
    ends = [ev["plan_end"] for _, ev in base_rows]
    w0 = min(starts) - dt.timedelta(days=min(starts).weekday())
    weeks = []
    d = w0
    while d <= max(ends):
        weeks.append(d)
        d += dt.timedelta(days=7)
    H = 4
    fixed = [("品番\nMã hàng", 11), ("枚数\nSL", 7), ("標準時間\nGiờ chuẩn", 9), ("開始\nBắt đầu", 10), ("終了\nKết thúc", 10)]
    for i, (h, wdt) in enumerate(fixed, 1):
        put(load, H, i, h, font(9, True), HEAD, CENTER)
        load.column_dimensions[L(i)].width = wdt
    for j, wk in enumerate(weeks):
        c = len(fixed) + 1 + j
        put(load, H, c, wk, font(8, True), HEAD, CENTER, "mm/dd")
        load.column_dimensions[L(c)].width = 6.5
    load.row_dimensions[H].height = 32
    totals = [0.0] * len(weeks)
    counts = [0] * len(weeks)
    rr = H + 1
    for rec, ev in sorted(base_rows, key=lambda x: x[1]["plan_start"]):
        hrs = (rec.get("qty") or 0) * (rec.get("sec") or 0) / 3600.0
        days = max(1, int(rec.get("sew_tot") or 1))
        per_day = hrs / days
        put(load, rr, 1, rec["code"], font(9, True))
        put(load, rr, 2, rec.get("qty"), font(9), fmt="#,##0")
        put(load, rr, 3, round(hrs), font(9), fmt="#,##0")
        put(load, rr, 4, ev["plan_start"], font(9), al=CENTER, fmt="mm/dd")
        put(load, rr, 5, ev["plan_end"], font(9), al=CENTER, fmt="mm/dd")
        for j, wk in enumerate(weeks):
            lo, hi = max(wk, ev["plan_start"]), min(wk + dt.timedelta(days=7), ev["plan_end"])
            n = max(0, (hi - lo).days)
            v = per_day * n
            c = put(load, rr, len(fixed) + 1 + j, round(v) if v else None, font(8), al=CENTER, fmt="#,##0")
            if v:
                totals[j] += v
                counts[j] += 1
                late = ev["plan_start"] > rec["start"]
                c.fill = fill("F6D9A8" if late else "C9D3F2")
        rr += 1
    put(load, rr, 1, "合計時間\nTổng giờ", font(9, True), HEAD, WRAP)
    put(load, rr + 1, 1, "並行品番数\nSố mã may song song", font(9, True), HEAD, WRAP)
    for k in (2, 3, 4, 5):
        put(load, rr, k, None, bg=HEAD)
        put(load, rr + 1, k, None, bg=HEAD)
    peak = max(totals) if totals else 0
    for j in range(len(weeks)):
        c = put(load, rr, len(fixed) + 1 + j, round(totals[j]) if totals[j] else None, font(8, True), al=CENTER, fmt="#,##0")
        if totals[j] and peak:
            shade = int(255 - (totals[j] / peak) * 120)
            c.fill = fill("FF%02X%02X" % (shade, shade))
        put(load, rr + 1, len(fixed) + 1 + j, counts[j] or None, font(8, True), al=CENTER)
    load.row_dimensions[rr].height = 28
    load.row_dimensions[rr + 1].height = 40
    note_r = rr + 3
    load.cell(note_r, 1, "色：青 = TIJ計画どおり開始 / xanh = bắt đầu đúng START TIJ；橙 = 新基準で開始が遅れる / cam = START lùi theo chuẩn mới").font = font(9, False, MUTED)
    load.cell(note_r + 1, 1, "工場能力（1週間あたり標準時間・ライン数）と比較して要調整。/ So với năng lực chuyền (giờ chuẩn/tuần, số chuyền) để cân đối.").font = font(9, False, MUTED)
    load.freeze_panes = load.cell(H + 1, len(fixed) + 1)
    load.page_setup.orientation = "landscape"
    load.page_setup.fitToWidth = 1
    load.page_setup.fitToHeight = 0
    load.sheet_properties.pageSetUpPr.fitToPage = True

    os.makedirs(os.path.dirname(out) or ".", exist_ok=True)
    wb.save(out)
    return results, weeks, totals, counts


def compare(old_rows, new_results):
    """So với bản trước: thay đổi số lượng, giây, ETA, START, đánh giá; mã thêm / bỏ."""
    old = {r["code"]: (r, evaluate(r)) for r in old_rows}
    new = {rec["code"]: (rec, ev) for rec, ev in new_results if not rec.get("scenario")}
    out = []
    for code, (rec, ev) in new.items():
        if code not in old:
            out.append((code, "Mã mới / 追加", "", "SL %s, giây %s, ETA %s, START %s" % (
                rec.get("qty"), rec.get("sec") or "—", rec["eta"].strftime("%m/%d"), rec["start"].strftime("%m/%d"))))
            continue
        o, oev = old[code]
        for k, lab in (("qty", "枚数 / SL"), ("sec", "秒数 / giây"), ("sew_tot", "縫製期間 / ngày may"),
                       ("eta", "HCM着 / ETA"), ("start", "START"), ("end", "END"), ("due", "納期")):
            a, b = o.get(k), rec.get(k)
            if a != b:
                f = (lambda x: x.strftime("%m/%d")) if isinstance(a or b, dt.date) else (lambda x: "—" if x is None else x)
                out.append((code, lab, f(a) if a is not None else "—", f(b) if b is not None else "—"))
        if oev["verdict"] != ev["verdict"]:
            out.append((code, "判定 / Đánh giá", "%s (trễ %d)" % (oev["verdict"], oev["late"]), "%s (trễ %d)" % (ev["verdict"], ev["late"])))
    for code in old:
        if code not in new:
            out.append((code, "Bỏ khỏi kế hoạch / 削除", "", ""))
    return out


def add_compare_sheet(path, label, diffs):
    wb = load_workbook(path)
    ws = wb.create_sheet("前回比較", 1)
    ws["A1"] = "前回比較 / So với bản trước (%s)" % label
    ws["A1"].font = font(14, True, ACCENT)
    for i, (h, w) in enumerate([("品番\nMã hàng", 13), ("項目\nMục", 22), ("前回\nBản trước", 26), ("今回\nBản này", 44)], 1):
        put(ws, 3, i, h, font(9, True), HEAD, CENTER)
        ws.column_dimensions[L(i)].width = w
    for r, row in enumerate(diffs, 4):
        for c, v in enumerate(row, 1):
            put(ws, r, c, v, font(10, c == 1), al=WRAP)
    if not diffs:
        ws.cell(4, 1, "Không có thay đổi / 変更なし").font = font(10, False, MUTED)
    wb.save(path)


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    prev = None
    if "--so-sanh" in sys.argv:  # --so-sanh <file_bản_trước.xlsx> <sheet>
        i = sys.argv.index("--so-sanh")
        prev = sys.argv[i + 1:i + 3]
        del sys.argv[i:i + 3]
    src = sys.argv[1]
    sheet = sys.argv[2] if len(sys.argv) > 2 and sys.argv[2] else None
    base = os.path.splitext(os.path.basename(src))[0]
    out = sys.argv[3] if len(sys.argv) > 3 and sys.argv[3] else os.path.join("out", base + "_kiem-tra.xlsx")
    global WASH_DUE
    WASH_DUE = sys.argv[4] if len(sys.argv) > 4 else None
    title, rows, skipped = read_plan(src, sheet)
    results, weeks, totals, counts = build(os.path.basename(src), title, rows, skipped, out)

    print("Sheet: %s — %d mã APIC, bỏ qua %d mã (%s)" % (title, len(rows), len(skipped),
          ", ".join("%s/%s" % (s["code"], s.get("factory")) for s in skipped)))
    print("%-9s %-5s %-6s %-6s %4s %4s %-6s %4s %3s  %s" % ("品番", "SL", "ETA", "START", "lịch", "lv", "STD", "trễ", "buf", "đánh giá"))
    for rec, ev in results:
        print("%-9s %5s %-6s %-6s %4d %4d %-6s %4d %3s  %s%s" % (
            rec["code"], rec.get("qty"), rec["eta"].strftime("%m/%d"), rec["start"].strftime("%m/%d"),
            ev["cal"], ev["work"], ev["std_start"].strftime("%m/%d"), ev["late"], rec.get("buf"), ev["verdict"],
            "  [%s]" % rec["scenario"] if rec.get("scenario") else ""))
    if prev:
        _, old_rows, _ = read_plan(prev[0], prev[1])
        diffs = compare(old_rows, results)
        add_compare_sheet(out, "%s / %s" % (os.path.basename(prev[0]), prev[1]), diffs)
        print("So với bản trước (%d thay đổi):" % len(diffs))
        for d in diffs:
            print("  ", " | ".join(str(x) for x in d))
    print("Tải tuần (giờ chuẩn / số mã):")
    for wk, t, c in zip(weeks, totals, counts):
        print("  %s  %6.0f h  %d mã" % (wk.strftime("%Y-%m-%d"), t, c))
    print("Đã ghi:", out)


if __name__ == "__main__":
    main()
