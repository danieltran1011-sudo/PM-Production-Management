"""Gộp 工賃実績比較表 và ライン空き実績 (thư mục Drive 工賃ロス) thành một bảng dữ liệu chung.

Cách chạy:
    python3 scripts/tong_hop_kochin_loss.py <thư_mục_file_gốc> docs/KochinLoss-TongHop.xlsx

<thư_mục_file_gốc> gồm hai thư mục con, tên file như trong FILES bên dưới:
    hikaku/  các file 工賃実績比較表 (tải từ Drive, đổi tên)
    akisu/   các file ライン空き実績, đặt tên theo tháng của file: YYYY-MM.xlsx
"""
import collections
import datetime
import os
import re
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

DRIVE = 'https://drive.google.com/file/d/{}/view'

# Tên file gốc trên Drive -> tên file trong thư mục tải về
FILES = {
    'hikaku/APIC_FY24_01.xlsx': ('2501', 'APIC：工賃実績比較表 24年度(標準版)1月.xlsx', '1eFO6BFSXmvqebYBTaIQgJRVyXsz_IwCc'),
    'hikaku/BTNB_FY24_01.xlsx': ('2501', 'BTNB：工賃実績比較表 24年度(標準版)1月.xlsx', '1x1DJ6dM4UoowiDU-HCHvQEjP3lNDD_xp'),
    'hikaku/APIC_FY26label_02.xlsx': ('2602', 'APIC：工賃実績比較表 26年度(標準版)2月.xlsx', '1XyYVNT6iFC2Hxxj0rXYvFcY_CaOFWS1t'),
    'hikaku/BTNB_FY25_04.xlsx': ('2504', 'BTNB：工賃実績比較表 25年度(標準版)4月.xlsx', '1Mt3rWonu3U0B1qwRkmeJxS-kTdHIMpfo'),
    'hikaku/APIC_FY26_09.xlsx': ('2609', 'APIC：工賃実績比較表 26年度(標準版)9月 .xlsx', '1R1W4RQHWSKux4Kj-uBf3YnhhUDxdMyVL'),
    'akisu/2025-06.xlsx': ('2506', 'ライン空き実績 (2025年6月).xlsx', '1suSMmxxP0l7qpY7-Ac3DHbIkf9lBwzci'),
    'akisu/2025-07.xlsx': ('2507', 'ライン空き実績 (2025年7月).xlsx', '1nhuxWdxmas5GIcRsNar3CZWdPDxJdEAV'),
    'akisu/2025-09.xlsx': ('2509', 'ライン空き実績 (2025年9月).xlsx', '1yr2caLvorf3ypVpwK6gSJcHIKkRWbS3k'),
    'akisu/2025-10.xlsx': ('2510', 'ライン空き実績 (2025年10月).xlsx', '1aT_5jIoUkyM_Utj8Tq6cGHfiqrCm_TxB'),
    'akisu/2025-11.xlsx': ('2511', 'ライン空き実績 (2025年11月).xlsx', '1OuOg96T-RphCMg8waydpM36j-1aFqovz'),
    'akisu/2025-12.xlsx': ('2512', 'ライン空き実績 (2025年12月).xlsx', '10u6SiBtn1lQAx4wzENzvFKjhhyizkRQ1'),
    'akisu/2026-01.xlsx': ('2601', 'ライン空き実績 (2026年1月).xlsx', '1wnS37bBDYnKP_gIiUK0cQ6oXRC2ax4fr'),
    'akisu/2026-02.xlsx': ('2602', 'ライン空き実績 (2026年2月).xlsx', '16ZVLWh8MRrQ-jXS8js3bXMplYhoErQoF'),
    'akisu/2026-04.xlsx': ('2604', 'ライン空き実績 (2026年4月).xlsx', '1Kzdi-qHVSbTUr6ezg2L54ViPwdz1E0tV'),
    'akisu/2026-05.xlsx': ('2605', 'ライン空き実績 (2026年5月).xlsx', '1-azc5x5da3BurDAkn-IRZehMlMrdLfXG'),
    'akisu/2026-06.xlsx': ('2606', 'ライン空き実績 (2026年6月).xlsx', '1iBMdsfu5Wwv5vR98kktEaaJDpsRMSZhg'),
    'akisu/2026-07.xlsx': ('2607', 'ライン空き実績 (2026年7月).xlsx', '1hRSwmM28RszmCdwZuyhfqN7sFj8Kt_jK'),
    'akisu/2026-09.xlsx': ('2609', 'ライン空き実績 (2026年9月).xlsx', '1KvVkAbEEmgRhPcd4RfNOLt2JV47MOb-s'),
    'akisu/2026-10.xlsx': ('2610', 'ライン空き実績 (2026年10月)_修正.xlsx', '1HxPQ_mei0RS60zh_1tZP0CNhkYwonq13'),
}

# 工賃実績比較表: mỗi năm tài chính lấy file mới nhất (các file cộng dồn từ tháng 4).
# Năm tài chính 2026 dùng bản không gồm truy thu (遡及分載せない), tháng 8 dùng bản đã sửa 8h.
HIKAKU = [
    ('APIC', 2024, 'hikaku/APIC_FY24_01.xlsx', None),
    ('BTNB', 2024, 'hikaku/BTNB_FY24_01.xlsx', None),
    ('APIC', 2025, 'hikaku/APIC_FY26label_02.xlsx', None),
    ('BTNB', 2025, 'hikaku/BTNB_FY25_04.xlsx', None),
    ('APIC', 2026, 'hikaku/APIC_FY26_09.xlsx', ['4月', '5月', '6月 ', '7月', '8月(8h修正済）', '9月']),
]

KA = {'AD5': 'SW1課', 'AD8': 'SW2課', 'ADC': 'SW2課', 'AD9': 'SW3課', 'AD6': 'SW3課'}
Z = str.maketrans('０１２３４５６７８９', '0123456789')


def norm(s):
    return re.sub(r'\s+', '', str(s)).translate(Z) if s is not None else ''


def num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str) and re.fullmatch(r'-?\d+(\.\d+)?', v.strip()):
        return float(v)
    return None


def ka_of(code):
    return KA.get(re.sub(r'\(.*\)$', '', code or ''), '')


# ---------------------------------------------------------------- 工賃実績比較表
GROUPS = [('標準原価①', '原価1'), ('標準原価②', '原価2'), ('工場計画', '計画')]


def parse_hikaku(ws):
    rows = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 400), values_only=True))
    hdr = next((i for i, r in enumerate(rows[:15])
                if r and len(r) > 8 and norm(r[0]) == '工場' and norm(r[8]) == '品番'), None)
    if hdr is None:
        return None
    grp = [norm(v) for v in rows[hdr - 1]]
    head = [norm(v) for v in rows[hdr]]
    meta = {'稼働日': None, '合計金額差': None}
    col, cur, comment = {}, None, None
    for j, f in enumerate(head):
        g = grp[j] if j < len(grp) else ''
        if g:
            cur = next((n for k, n in GROUPS if g.startswith(k)), None)
            if cur is None and '実績' in g:
                cur = '実績'
                m = re.search(r'稼働日[：:]?(\d+)', g)
                if m:
                    meta['稼働日'] = int(m.group(1))
            if g == 'コメント':
                comment = j
        if f in ('基準人数', '見積基準人数'):
            col.setdefault('基準人数', j)
        elif cur and f in ('期間', '数量', '単価($)', '金額($)'):
            col.setdefault(f"{cur}_{f.replace('($)', '')}", j)
        for k in ('金額差', '日数差', '単価差'):
            if k in f and '標準原価①' not in f:
                col.setdefault(k, j)
        if 'ライン空' in f:
            col.setdefault('ライン空ロス', j)
    assert head[9] == '秒数' and head[10] == '数量', head
    assert {'実績_金額', '原価2_金額', '金額差'} <= set(col), col

    def g(r, k):
        return r[col[k]] if k in col and col[k] < len(r) else None

    out = []
    for r in rows[hdr + 1:]:
        a = norm(r[0])
        if a.startswith('合計') or a in ('計', 'TTL'):
            meta['合計金額差'] = num(g(r, '金額差'))
            break
        if not a or not norm(r[8]):
            continue
        d = dict(工場=a, LINE=norm(r[1]), Status=norm(r[2]), line人数=num(r[3]), Part=norm(r[4]),
                 営業=norm(r[5]), 部署コード=norm(r[6]), ブランド=str(r[7]).strip() if r[7] is not None else '',
                 品番=str(r[8]).strip(), 秒数=num(r[9]), 受注数量=num(r[10]), 基準人数=num(g(r, '基準人数')))
        for p in ('原価1', '原価2', '計画', '実績'):
            for f in ('期間', '数量', '単価', '金額'):
                d[f'{p}_{f}'] = num(g(r, f'{p}_{f}'))
        for k in ('金額差', '日数差', '単価差', 'ライン空ロス'):
            d[k] = num(g(r, k))
        d['生産月'] = norm(r[comment]) if comment is not None and comment < len(r) else ''
        out.append(d)
    meta['rows'] = out
    return meta


# ---------------------------------------------------------------- ライン空き実績
SEC = {'【1A工場】': ('APIC', 'APIC1A'), '【1B工場】': ('APIC', 'APIC1B'), '【BTNB工場】': ('BTNB', 'BTNB')}


def parse_akisu(ws):
    merged = {}
    for rng in ws.merged_cells.ranges:
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                merged[(r, c)] = (rng.min_row, rng.min_col)

    def val(r, c):
        a = merged.get((r, c), (r, c))
        return ws.cell(*a).value, a != (r, c)

    out, cap, totals = [], [], {}
    sec, sub = None, None
    for r in range(1, ws.max_row + 1):
        a = norm(ws.cell(r, 1).value)
        # bảng tỷ lệ vận hành ở cột J..N
        j = norm(ws.cell(r, 10).value)
        if j.startswith('【'):
            sub = j.strip('【】')
        elif j.startswith('＜'):
            sub = None
        elif sub and j and j != '課' and any(num(ws.cell(r, c).value) is not None for c in (11, 12, 13)):
            cap.append(dict(区分=sub, 課=j, 実質稼働金額=num(ws.cell(r, 11).value),
                            空きライン金額=num(ws.cell(r, 12).value), 合計=num(ws.cell(r, 13).value),
                            実質稼働率=num(ws.cell(r, 14).value)))
        if a in ('APIC合計', 'BTNB合計', 'APICBTNB合計'):
            totals[a] = (num(ws.cell(r, 4).value), num(ws.cell(r, 5).value))
        if a.startswith('【'):
            sec = SEC.get(a.replace('１', '1'))
            continue
        if not sec or not a or a == 'ライン' or '計' in a:
            continue
        b = norm(ws.cell(r, 2).value)
        days = num(ws.cell(r, 4).value)
        if not b and days is None:
            continue
        amt, am = val(r, 5)
        cause, _ = val(r, 6)
        per, _ = val(r, 3)
        if isinstance(per, datetime.datetime):
            per = f'{per.month}/{per.day}'
        out.append(dict(会社=sec[0], 工場=sec[1], LINE=a, 責任部課=b, 空き期間=norm(per), 空き日数=days,
                        原価金額=None if am else num(amt), 金額結合=am, 空き原因=norm(cause)))
    return out, cap, totals


def cause_class(c):
    if not c:
        return ''
    if '投入物な' in c or '投入物無' in c:
        return '投入物なし(NYABEオーダー縫製)'
    if '耐水圧' in c or '不良' in c or '修理' in c:
        return '品質問題・修理'
    if '材料' in c:
        return '材料遅延'
    if 'PPS' in c or '締切' in c or '型紙' in c or '承認' in c:
        return '情報共有・承認遅れ'
    if '移動' in c or '計画変更' in c or '投入遅れ' in c:
        return '計画変更'
    return 'その他'


BRAND_IN_CAUSE = [('TNF', 'TNF'), ('ALLTERAIN', 'ALLTERAIN'), ('TETONBROS', 'Teton Bros'), ('MONTBELL', 'montbell'),
                  ('DESCSENTE', 'DESCENTE'), ('DESCENTE', 'DESCENTE'), ('MIZUNO', 'MIZUNO'), ('NANGA', 'NANGA')]


def brand_from_cause(c):
    k = re.sub(r'[\s\-]', '', c.upper())
    return next((b for key, b in BRAND_IN_CAUSE if key in k), '')


def fy_month(fy, m):
    return f'{fy if m >= 4 else fy + 1}-{m:02d}'


# ---------------------------------------------------------------- đọc dữ liệu
def collect(raw):
    lots, checks, used = [], [], set()
    for company, fy, fname, sheets in HIKAKU:
        wb = openpyxl.load_workbook(os.path.join(raw, fname), read_only=True, data_only=True)
        for sh in sheets or wb.sheetnames:
            m = re.match(r'(\d+)月', norm(sh))
            if not m:
                continue
            meta = parse_hikaku(wb[sh])
            if not meta or not meta['rows']:
                continue
            ym = fy_month(fy, int(m.group(1)))
            used.add(fname)
            for d in meta['rows']:
                d.update(会社=company, 年度=fy, 年月=ym, 稼働日=meta['稼働日'], 出典=fname, シート=sh.strip())
                lots.append(d)
            checks.append(dict(種別='工賃実績', 会社=company, 年月=ym, 出典=fname, シート=sh.strip(),
                               件数=len(meta['rows']), 原本合計=meta['合計金額差'],
                               説明='シートの「合計」行の金額差（標準原価②比）'))

    # ライン空き: mỗi tháng lấy file mới nhất có chứa tháng đó
    best = {}
    for fname in sorted(k for k in FILES if k.startswith('akisu/')):
        y, mth = map(int, os.path.basename(fname)[:7].split('-'))
        wb = openpyxl.load_workbook(os.path.join(raw, fname), data_only=True)
        names = wb.sheetnames
        for i, sh in enumerate(reversed(names)):
            mm = int(re.match(r'(\d+)月', norm(sh)).group(1))
            yy = y - (1 if mm > mth else 0)
            best[f'{yy}-{mm:02d}'] = (fname, sh)
    idles, caps = [], []
    cache = {}
    for ym in sorted(best):
        fname, sh = best[ym]
        if fname not in cache:
            cache[fname] = openpyxl.load_workbook(os.path.join(raw, fname), data_only=True)
        out, cap, totals = parse_akisu(cache[fname][sh])
        used.add(fname)
        y, m = map(int, ym.split('-'))
        fy = y if m >= 4 else y - 1
        for d in out:
            d.update(年度=fy, 年月=ym, 出典=fname, シート=sh)
            idles.append(d)
        for d in cap:
            d.update(年月=ym, 出典=fname, シート=sh)
            caps.append(d)
        for comp, key in (('APIC', 'APIC合計'), ('BTNB', 'BTNB合計')):
            n = sum(1 for d in out if d['会社'] == comp)
            checks.append(dict(種別='ライン空き', 会社=comp, 年月=ym, 出典=fname, シート=sh, 件数=n,
                               原本合計=totals.get(key, (None, None))[1], 説明=f'シートの「{key}」行の原価金額'))
    return lots, idles, caps, checks, used


# ---------------------------------------------------------------- ghi Excel
FONT = 'Arial'
HFILL = PatternFill('solid', start_color='1F4E78')
SUBFILL = PatternFill('solid', start_color='DDEBF7')
THIN = Side(style='thin', color='BFBFBF')
USD = '#,##0;(#,##0);"-"'
DAY = '0.0;(0.0);"-"'
PRICE = '#,##0.00;(#,##0.00);"-"'
INT = '#,##0'
PCT = '0.0%'

# (tên cột, khóa dữ liệu lô, khóa dữ liệu line trống, định dạng, độ rộng)
COLS = [
    ('データ種別', None, None, None, 10),
    ('年度', '年度', '年度', '0', 7),
    ('年月', '年月', '年月', '@', 9),
    ('会社', '会社', '会社', None, 7),
    ('工場', '工場', '工場', None, 9),
    ('課', None, None, None, 8),
    ('部署コード', '部署コード', None, None, 9),
    ('LINE', 'LINE', 'LINE', None, 6),
    ('ブランド', None, None, None, 14),
    ('品番', '品番', None, None, 14),
    ('シーズン', 'Status', None, None, 8),
    ('Part', 'Part', None, None, 6),
    ('営業', '営業', None, None, 10),
    ('秒数', '秒数', None, INT, 8),
    ('実績数量', '実績_数量', None, INT, 9),
    ('line人数', 'line人数', None, '0', 7),
    ('稼働日', '稼働日', None, '0', 7),
    ('標準原価②_日数', '原価2_期間', None, DAY, 10),
    ('標準原価②_金額', '原価2_金額', None, USD, 12),
    ('実績_日数', '実績_期間', None, DAY, 9),
    ('実績_金額', '実績_金額', None, USD, 12),
    ('金額差(実績-標準②)', '金額差', None, USD, 13),
    ('日数差', '日数差', None, DAY, 8),
    ('単価差', '単価差', None, PRICE, 8),
    ('勝負', None, None, None, 6),
    ('空き日数', None, '空き日数', '0', 8),
    ('空き金額', None, '原価金額', USD, 11),
    ('空き期間', None, '空き期間', '@', 12),
    ('空き原因', None, '空き原因', None, 40),
    ('原因分類', None, None, None, 20),
    ('ロス金額', None, None, USD, 12),
    ('標準原価①_日数', '原価1_期間', None, DAY, 10),
    ('標準原価①_金額', '原価1_金額', None, USD, 12),
    ('計画_日数', '計画_期間', None, DAY, 9),
    ('計画_金額', '計画_金額', None, USD, 11),
    ('受注数量', '受注数量', None, INT, 9),
    ('標準②_数量', '原価2_数量', None, INT, 9),
    ('基準人数', '基準人数', None, '0', 8),
    ('実績_単価', '実績_単価', None, PRICE, 9),
    ('標準②_単価', '原価2_単価', None, PRICE, 9),
    ('生産月', '生産月', None, '@', 8),
    ('ライン空ロス(原本)', 'ライン空ロス', None, USD, 11),
    ('ブランド(原本)', 'ブランド', None, None, 14),
    ('備考', None, None, None, 30),
    ('出典ファイル', None, None, None, 40),
    ('シート', 'シート', 'シート', None, 10),
]
CI = {c[0]: i + 1 for i, c in enumerate(COLS)}
CL = {k: get_column_letter(v) for k, v in CI.items()}


def style_header(ws, row, ncol, fill=HFILL):
    for c in range(1, ncol + 1):
        cell = ws.cell(row, c)
        cell.font = Font(name=FONT, bold=True, color='FFFFFF' if fill is HFILL else '000000', size=10)
        cell.fill = fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)


def brand_canon(lots):
    groups = collections.defaultdict(collections.Counter)
    for d in lots:
        b = d['ブランド']
        groups[re.sub(r'[\s\-]', '', b.upper())][b] += 1
    return {b: cnt.most_common(1)[0][0] for cnt in groups.values() for b in cnt}


def build(raw, out):
    lots, idles, caps, checks, used = collect(raw)
    canon = brand_canon(lots)

    records = []
    for d in lots:
        notes = []
        if d['原価2_金額'] in (None, 0):
            notes.append('標準原価②なし（分割ロットの後半、または新規）')
        elif d['金額差'] is not None and d['実績_金額'] is not None and abs(d['金額差'] - (d['実績_金額'] - d['原価2_金額'])) > 1:
            notes.append('金額差 ≠ 実績-標準②（原本の値を使用）')
        if d['金額差'] is None:
            notes.append('金額差が空欄')
        rec = {'データ種別': '工賃実績', '課': ka_of(d['部署コード']), 'ブランド': canon.get(d['ブランド'], d['ブランド']),
               '備考': '; '.join(notes), '出典ファイル': FILES[d['出典']][1]}
        for name, lk, _, _, _ in COLS:
            if lk:
                rec[name] = d.get(lk)
        records.append(rec)
    for d in idles:
        notes = []
        if d['金額結合']:
            notes.append('金額は上の行と合算（結合セル）')
        elif d['原価金額'] is None and (d['空き日数'] or 0) > 0:
            notes.append('金額空欄（ペアライン等で前の行に計上と推定）')
        ka = d['責任部課'] if d['責任部課'].endswith('課') else ka_of(d['責任部課'])
        rec = {'データ種別': 'ライン空き', '課': ka, '部署コード': '' if d['責任部課'].endswith('課') else d['責任部課'],
               'ブランド': brand_from_cause(d['空き原因']), '原因分類': cause_class(d['空き原因']),
               '備考': '; '.join(notes), '出典ファイル': FILES[d['出典']][1]}
        for name, _, ik, _, _ in COLS:
            if ik:
                rec[name] = d.get(ik)
        records.append(rec)
    order = {'APIC1A': 0, 'APIC1B': 1, 'BTNB': 2}
    records.sort(key=lambda r: (r['年月'], r['データ種別'] != '工賃実績', order.get(r['工場'], 9)))

    wb = openpyxl.Workbook()
    readme = wb.active
    readme.title = 'README'
    ws = wb.create_sheet('統合データ')
    sm = wb.create_sheet('月次サマリー')
    ck = wb.create_sheet('照合')
    cp = wb.create_sheet('稼働率_月次')
    src = wb.create_sheet('出典ファイル')

    # ---- 統合データ
    for j, (name, *_rest) in enumerate(COLS, 1):
        ws.cell(1, j, name)
    style_header(ws, 1, len(COLS))
    ws.row_dimensions[1].height = 32
    n = len(records)
    last = n + 1
    for i, rec in enumerate(records, 2):
        for j, (name, _, _, fmt, _) in enumerate(COLS, 1):
            v = rec.get(name)
            if name == '勝負':
                k = f'{CL["金額差(実績-標準②)"]}{i}'
                v = f'=IF(OR({CL["データ種別"]}{i}<>"工賃実績",{k}=""),"",IF({k}>0,"負け",IF({k}<0,"勝ち","±0")))'
            elif name == 'ロス金額':
                v = f'=IF({CL["データ種別"]}{i}="工賃実績",{CL["金額差(実績-標準②)"]}{i},{CL["空き金額"]}{i})'
            if v == '':
                v = None
            c = ws.cell(i, j, v)
            c.font = Font(name=FONT, size=10)
            if fmt:
                c.number_format = fmt
    for j, (name, _, _, _, w) in enumerate(COLS, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(2, CI['品番'] + 1)
    tab = Table(displayName='KochinLoss', ref=f'A1:{get_column_letter(len(COLS))}{last}')
    tab.tableStyleInfo = TableStyleInfo(name='TableStyleLight9', showRowStripes=True)
    ws.add_table(tab)
    ws.cell(1, CI['ロス金額']).comment = Comment(
        '工賃実績: 金額差（正=負け/コスト増, 負=勝ち）\nライン空き: 空き金額\n計算式で算出', 'tong_hop')
    ws.cell(1, CI['ブランド']).comment = Comment(
        '工賃実績: 表記ゆれを統一（mont-bell→montbell 等）。原本は「ブランド(原本)」列\n'
        'ライン空き: 空き原因の文中から抽出（該当なしは空欄）', 'tong_hop')
    ws.cell(1, CI['原因分類']).comment = Comment('空き原因の文言からキーワードで自動分類（本ツールで付与）', 'tong_hop')
    ws.cell(1, CI['課']).comment = Comment('部署コードから: AD5→SW1課, AD8/ADC→SW2課, AD6/AD9→SW3課（AP2部会資料の区分）', 'tong_hop')

    def rng(col):
        return f"'統合データ'!${CL[col]}$2:${CL[col]}${last}"

    # ---- 月次サマリー
    months = sorted({r['年月'] for r in records} | {c['年月'] for c in checks})
    heads = ['年度', '年月', 'APIC 工賃差額', 'BTNB 工賃差額', 'APIC ライン空き', 'BTNB ライン空き',
             'ロス合計', 'APIC ロット数', 'BTNB ロット数', 'APIC 空き件数', 'BTNB 空き件数']
    sm['A1'] = '月次サマリー（単位: USD。工賃差額は標準原価②比、正=負け/コスト増、負=勝ち）'
    sm['A1'].font = Font(name=FONT, bold=True, size=12)
    sm['A2'] = '空欄 = その月のデータが統合データに無い（ファイル未提供）。数値は統合データからの計算式。'
    sm['A2'].font = Font(name=FONT, italic=True, size=9, color='595959')
    for j, h in enumerate(heads, 1):
        sm.cell(4, j, h)
    style_header(sm, 4, len(heads))
    sm.row_dimensions[4].height = 30
    for i, ym in enumerate(months, 5):
        y, m = map(int, ym.split('-'))
        sm.cell(i, 1, y if m >= 4 else y - 1)
        sm.cell(i, 2, ym)
        for j, (kind, comp) in enumerate([('工賃実績', 'APIC'), ('工賃実績', 'BTNB'), ('ライン空き', 'APIC'), ('ライン空き', 'BTNB')], 3):
            crit = f'{rng("データ種別")},"{kind}",{rng("会社")},"{comp}",{rng("年月")},$B{i}'
            if kind == '工賃実績':
                f = f'=IF(COUNTIFS({crit})=0,"",SUMIFS({rng("ロス金額")},{crit}))'
            else:
                # ライン空き: có số liệu tháng đó nếu sheet 照合 có dòng tương ứng
                f = (f'=IF(COUNTIFS(\'照合\'!$A:$A,"ライン空き",\'照合\'!$B:$B,"{comp}",\'照合\'!$C:$C,$B{i})=0,"",'
                     f'SUMIFS({rng("ロス金額")},{crit}))')
            sm.cell(i, j, f).number_format = USD
        sm.cell(i, 7, f'=SUM(C{i}:F{i})').number_format = USD
        for j, (kind, comp) in enumerate([('工賃実績', 'APIC'), ('工賃実績', 'BTNB'), ('ライン空き', 'APIC'), ('ライン空き', 'BTNB')], 8):
            sm.cell(i, j, f'=COUNTIFS({rng("データ種別")},"{kind}",{rng("会社")},"{comp}",{rng("年月")},$B{i})').number_format = INT
        for j in range(1, len(heads) + 1):
            sm.cell(i, j).font = Font(name=FONT, size=10)
    sm_last = 4 + len(months)
    t = sm_last + 1
    sm.cell(t, 2, '合計')
    for j in range(3, len(heads) + 1):
        L = get_column_letter(j)
        sm.cell(t, j, f'=SUM({L}5:{L}{sm_last})').number_format = USD if j <= 7 else INT
    for j in range(1, len(heads) + 1):
        sm.cell(t, j).font = Font(name=FONT, bold=True, size=10)
        sm.cell(t, j).fill = SUBFILL
    for j, w in enumerate([7, 9, 14, 14, 14, 14, 14, 10, 10, 10, 10], 1):
        sm.column_dimensions[get_column_letter(j)].width = w
    sm.freeze_panes = 'C5'

    # ---- 照合
    ck_heads = ['種別', '会社', '年月', '原本の合計 (USD)', '統合データの合計 (USD)', '差 (USD)', '件数',
                '原本の値の場所', '出典ファイル', 'シート']
    ck['A1'] = '照合: 原本シートの合計行と、統合データの明細合計の比較'
    ck['A1'].font = Font(name=FONT, bold=True, size=12)
    ck['A2'] = '青字 = 原本から転記した値。差が0でない月は、原本の明細と合計行が一致していない（統合データは明細を採用）。'
    ck['A2'].font = Font(name=FONT, italic=True, size=9, color='595959')
    for j, h in enumerate(ck_heads, 1):
        ck.cell(4, j, h)
    style_header(ck, 4, len(ck_heads))
    ck.row_dimensions[4].height = 30
    checks.sort(key=lambda c: (c['種別'], c['会社'], c['年月']))
    for i, c in enumerate(checks, 5):
        crit = f'{rng("データ種別")},$A{i},{rng("会社")},$B{i},{rng("年月")},$C{i}'
        vals = [c['種別'], c['会社'], c['年月'], c['原本合計'], f'=SUMIFS({rng("ロス金額")},{crit})',
                f'=IF(D{i}="","",E{i}-D{i})', f'=COUNTIFS({crit})', c['説明'], FILES[c['出典']][1], c['シート']]
        for j, v in enumerate(vals, 1):
            cell = ck.cell(i, j, v)
            cell.font = Font(name=FONT, size=10, color='0000FF' if j == 4 else '000000')
            if j in (4, 5, 6):
                cell.number_format = USD
    for j, w in enumerate([10, 7, 9, 14, 14, 12, 7, 34, 44, 18], 1):
        ck.column_dimensions[get_column_letter(j)].width = w
    ck.freeze_panes = 'D5'

    # ---- 稼働率_月次
    cp_heads = ['年月', '区分', '課', '実質稼働金額 (USD)', '空きライン金額 (USD)', '合計 (USD)', '実質稼働率', 'シート']
    cp['A1'] = '実質稼働率（ライン空き実績の課別表をそのまま転記）'
    cp['A1'].font = Font(name=FONT, bold=True, size=12)
    for j, h in enumerate(cp_heads, 1):
        cp.cell(3, j, h)
    style_header(cp, 3, len(cp_heads))
    cp.row_dimensions[3].height = 30
    for i, c in enumerate(caps, 4):
        vals = [c['年月'], c['区分'], c['課'], c['実質稼働金額'], c['空きライン金額'], c['合計'], c['実質稼働率'], c['シート']]
        for j, v in enumerate(vals, 1):
            cell = cp.cell(i, j, v)
            cell.font = Font(name=FONT, size=10)
            if j in (4, 5, 6):
                cell.number_format = USD
            if j == 7:
                cell.number_format = PCT
    for j, w in enumerate([9, 18, 12, 16, 16, 14, 10, 10], 1):
        cp.column_dimensions[get_column_letter(j)].width = w
    cp.freeze_panes = 'A4'
    cp.auto_filter.ref = f'A3:H{3 + len(caps)}'

    # ---- 出典ファイル
    src_heads = ['Drive フォルダ', 'ファイル名', '使用', 'リンク']
    for j, h in enumerate(src_heads, 1):
        src.cell(1, j, h)
    style_header(src, 1, 4)
    for i, (k, (folder, title, fid)) in enumerate(sorted(FILES.items(), key=lambda x: (x[1][0], x[1][1])), 2):
        src.cell(i, 1, folder)
        src.cell(i, 2, title)
        src.cell(i, 3, '使用' if k in used else '不使用（より新しいファイルに同じ月を含む）')
        cell = src.cell(i, 4, DRIVE.format(fid))
        cell.hyperlink = DRIVE.format(fid)
        cell.font = Font(name=FONT, size=10, color='0563C1', underline='single')
        for j in (1, 2, 3):
            src.cell(i, j).font = Font(name=FONT, size=10)
    for j, w in enumerate([10, 52, 34, 62], 1):
        src.column_dimensions[get_column_letter(j)].width = w

    write_readme(readme, records, checks, months)
    wb.save(out)
    return len(records), sum(1 for r in records if r['データ種別'] == '工賃実績'), months


def write_readme(ws, records, checks, months):
    lot_m = sorted({(r['会社'], r['年月']) for r in records if r['データ種別'] == '工賃実績'})

    def span(comp):
        ms = [m for c, m in lot_m if c == comp]
        return f'{ms[0]} → {ms[-1]} ({len(ms)} tháng)' if ms else '-'

    idle_m = sorted({c['年月'] for c in checks if c['種別'] == 'ライン空き'})
    n_lot = sum(1 for r in records if r['データ種別'] == '工賃実績')
    lines = [
        ('Bảng dữ liệu tổng hợp 工賃ロス (tiền công: thực tế so với giá thành tiêu chuẩn, và line trống)', 'title'),
        (f'Tạo ngày {datetime.date.today():%Y-%m-%d} từ thư mục Google Drive 工賃ロス bằng scripts/tong_hop_kochin_loss.py', 'note'),
        ('', None),
        ('Các sheet', 'h'),
        ('統合データ: bảng chung. Mỗi dòng là 1 lô may hoàn thành trong tháng (データ種別 = 工賃実績) hoặc 1 lần line trống (データ種別 = ライン空き). Có bộ lọc ở dòng tiêu đề.', None),
        ('月次サマリー: tổng theo tháng × công ty, tính bằng công thức từ 統合データ.', None),
        ('照合: đối chiếu dòng tổng của từng sheet gốc với tổng các dòng chi tiết trong 統合データ.', None),
        ('稼働率_月次: tỷ lệ vận hành thực tế theo nhà máy và khoa, chép từ file ライン空き実績.', None),
        ('出典ファイル: danh sách file gốc trên Drive, kèm link.', None),
        ('', None),
        ('Phạm vi dữ liệu', 'h'),
        (f'工賃実績 APIC: {span("APIC")}', None),
        (f'工賃実績 BTNB: {span("BTNB")}', None),
        (f'ライン空き (APIC + BTNB): {idle_m[0]} → {idle_m[-1]} ({len(idle_m)} tháng)', None),
        (f'Tổng: {len(records):,} dòng ({n_lot:,} lô, {len(records) - n_lot:,} lần line trống)', None),
        ('', None),
        ('Quy tắc chọn file', 'h'),
        ('File 工賃実績比較表 cộng dồn từ tháng 4 (mỗi tháng 1 sheet). Mỗi năm tài chính lấy file mới nhất trong thư mục.', None),
        ('Năm tài chính 2026 (APIC): dùng các sheet không gồm tiền truy thu (遡及分載せない). Tháng 8 dùng sheet 8月(8h修正済）. Bỏ các sheet 遡及分載せた, 実績ベース調査.', None),
        ('Tháng 12/2025: dùng bản thường, không dùng bản 新標準原価 (giá thành tiêu chuẩn mới).', None),
        ('File ライン空き実績 chứa 12 tháng gần nhất. Mỗi tháng lấy từ file mới nhất có chứa tháng đó.', None),
        ('', None),
        ('Ý nghĩa cột (統合データ)', 'h'),
        ('年度: năm tài chính, tháng 4 → tháng 3. 年月: tháng hoàn thành lô hoặc tháng xảy ra line trống.', None),
        ('課: suy ra từ 部署コード: AD5 → SW1課; AD8, ADC → SW2課; AD6, AD9 → SW3課 (theo tài liệu AP2部会).', None),
        ('ブランド: lô may lấy từ file gốc và gộp các cách viết khác nhau (mont-bell → montbell...); bản gốc ở cột ブランド(原本). Line trống: tách tên thương hiệu nhắc trong 空き原因; để trống nếu không có.', None),
        ('金額差(実績-標準②): chênh lệch tiền công thực tế với giá thành tiêu chuẩn ② (theo lô sản xuất). Dương = 負け (vượt chi phí), âm = 勝ち.', None),
        ('勝負: 勝ち / 負け, tính bằng công thức từ 金額差.', None),
        ('ロス金額: cột thống nhất để cộng. Lô = 金額差; line trống = 空き金額. Tính bằng công thức.', None),
        ('原因分類: nhóm nguyên nhân line trống, script tự gán theo từ khóa: 投入物なし / 材料遅延 / 品質問題・修理 / 情報共有・承認遅れ / 計画変更.', None),
        ('生産月: cột コメント trong file gốc, ghi các tháng sản xuất của lô (vd. 8+9).', None),
        ('備考: các điểm cần lưu ý về dữ liệu (xem bên dưới).', None),
        ('', None),
        ('Lưu ý về dữ liệu', 'h'),
        ('Lô chia qua 2 tháng hoặc 2 mùa: file gốc thường để giá thành tiêu chuẩn ở dòng đầu, dòng sau = 0 nên 金額差 của dòng sau bằng toàn bộ thực tế. Hai dòng này cần xem cùng nhau. Cột 備考 đánh dấu "標準原価②なし".', None),
        ('Line trống có ô tiền gộp cho 2 line (vd. 4A + 4B): tiền nằm ở dòng đầu, dòng sau để trống, 備考 ghi "結合セル".', None),
        ('Sheet 照合 cho thấy các tháng mà tổng chi tiết trong file gốc khác dòng tổng (vd. line trống 2025-12). 統合データ giữ nguyên số chi tiết của file gốc.', None),
        ('Còn thiếu: 工賃実績 APIC tháng 2–3/2025 và 3/2026; BTNB sau 4/2025 (trong thư mục không có file 実績比較表); ライン空き trước 4/2025.', None),
        ('Không đưa vào: 工賃ロス実績表/差異原因分析表 (năm tài chính 2024, bảng phân tích nguyên nhân), 縫製実績・コスト表, PDF 稼働ロス実績, email .msg.', None),
        ('', None),
        ('Cập nhật hằng tháng', 'h'),
        ('Tải file mới về thư mục gốc (đặt tên như trong FILES của script), thêm vào FILES/HIKAKU, rồi chạy lại script.', None),
    ]
    for i, (text, kind) in enumerate(lines, 1):
        c = ws.cell(i, 1, text)
        if kind == 'title':
            c.font = Font(name=FONT, bold=True, size=14)
        elif kind == 'h':
            c.font = Font(name=FONT, bold=True, size=11, color='1F4E78')
        elif kind == 'note':
            c.font = Font(name=FONT, italic=True, size=9, color='595959')
        else:
            c.font = Font(name=FONT, size=10)
        c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.column_dimensions['A'].width = 140


if __name__ == '__main__':
    raw, out = sys.argv[1], sys.argv[2]
    total, lots, months = build(raw, out)
    print(f'{out}: {total} dòng ({lots} lô, {total - lots} line trống), {months[0]} → {months[-1]}')
