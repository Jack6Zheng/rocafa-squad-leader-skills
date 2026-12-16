# 不用 Excel 產生名冊（網頁版 AI 用）：只需要 Python 和 openpyxl。來源檔不會被改。
# 用法：python build.py --source snap.xlsx --plan plan.json --out new.xlsx [--log log.json] [--newday] [--dorm 寢室表.xlsx] [--unit 第三中隊]
# 跟 build.ps1 產生一樣的名冊。差別：沒辦法讓 Excel 實際排版來檢查換行，所以印之前要用 Excel 打開看一眼。
import argparse, copy, json, os, re, sys
import openpyxl
try:   # 同一格不同字級、顏色要 openpyxl 3.1 以上
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
except ImportError:
    sys.exit(f'停止：openpyxl {openpyxl.__version__} 太舊，先執行 pip install -U openpyxl（要 3.1 以上）')
from openpyxl.styles import Alignment, Border, Side, Font

WHITE, BLACK = 'FFFFFFFF', 'FF000000'
THIN, MEDIUM = Side(style='thin'), Side(style='medium')
D_WIDTH = 124.5   # 檔案裡存的寬度含邊距，Excel 顯示為 123.875（跟 build.ps1 一樣）；roster.py 的 WIDTH 跟著這個寬度


def die(msg): sys.exit('停止：' + msg)


def label(ws, r): return str(ws.cell(r, 1).value or '')


def total_row(ws):
    for r in range(3, 61):
        if label(ws, r).startswith('共計'): return r
    die(f'{ws.title} 找不到共計列')


def pick_master(wb):
    for ws in wb.worksheets:
        if not ws.title.strip().startswith('中獎'): continue
        for r in range(4, 61):
            if label(ws, r).startswith('共計') and '實習班部' in label(ws, r + 1) and re.search('批.*示', label(ws, r + 2)):
                return ws
    die('來源檔沒有一張表有完整的共計、簽章、批示，換一個來源檔')


def snap_row(ws, r, cols=8):
    """記下一列每格的值和樣式，之後貼到別的列。"""
    return dict(h=ws.row_dimensions[r].height,
                cells=[(ws.cell(r, c).value, copy.copy(ws.cell(r, c)._style)) for c in range(1, cols + 1)])


def put_row(ws, r, snap, values=True):
    ws.row_dimensions[r].height = snap['h']
    for c, (v, st) in enumerate(snap['cells'], 1):
        cell = ws.cell(r, c)
        if values and v is not None: cell.value = v
        cell._style = copy.copy(st)


def font_of(cell, **kw):
    f = cell.font
    return InlineFont(rFont=f.name, sz=kw.get('sz', f.sz), color=kw.get('color', BLACK), charset=f.charset)


def dotted(cell, text, dots):
    """事由：整格黑色 20 號，dots 裡的 [起點(從1起), 長度, 字級] 是白色補點。"""
    cell.font = Font(name=cell.font.name, size=20, color=BLACK)
    marks = [None] * len(text)
    for start, n, size in dots:
        for i in range(int(start) - 1, int(start) - 1 + int(n)): marks[i] = float(size)
    rt, i = CellRichText(), 0
    while i < len(text):
        j = i
        while j < len(text) and marks[j] == marks[i]: j += 1
        size = marks[i]
        rt.append(TextBlock(font_of(cell, sz=size or 20, color=WHITE if size else BLACK), text[i:j]))
        i = j
    cell.value = rt


def padded(cell, text, pad):
    """規定欄：文字黑色，後面補白色「。」讓兩行一樣長。"""
    cell.value = CellRichText([TextBlock(font_of(cell), text)] + ([TextBlock(font_of(cell, color=WHITE), pad)] if pad else []))
    cell.font = Font(name=cell.font.name, size=cell.font.sz, color=BLACK)


def set_border(cell, **sides):
    b = cell.border
    cell.border = Border(left=sides.get('left', b.left), right=sides.get('right', b.right),
                         top=sides.get('top', b.top), bottom=sides.get('bottom', b.bottom))


def build_page(wb, master, page, title, idx, unit=None):
    ws = wb.copy_worksheet(master); ws.title = f'tmp_{idx}'
    t = total_row(master)
    head = [snap_row(master, 1), snap_row(master, 2)]
    body = snap_row(master, 3)
    foot = [snap_row(master, r) for r in range(t, t + 4)]
    foot_merges = [(m.min_row - t, m.min_col, m.max_row - t, m.max_col) for m in master.merged_cells.ranges if t <= m.min_row <= t + 3]
    for m in list(ws.merged_cells.ranges):
        if m.min_row >= 3: ws.unmerge_cells(str(m))
    ws.delete_rows(3, ws.max_row)
    for r in range(3, 200): ws.row_dimensions[r].height = None
    put_row(ws, 1, head[0]); put_row(ws, 2, head[1])
    ws.cell(1, 1).value = re.sub(r'\d{3}年\d{1,2}月\d{1,2}日', title, str(master.cell(1, 1).value))
    if title not in ws.cell(1, 1).value: die('標題找不到日期')
    if unit: ws.cell(1, 1).value = ws.cell(1, 1).value.replace('第○中隊', unit)
    ws.column_dimensions['D'].width = D_WIDTH

    r = 3
    for i, q in enumerate(page, 1):
        r0 = r
        for e in q['rows']:
            put_row(ws, r, body, values=False); ws.row_dimensions[r].height = 75
            for c in range(1, 8): ws.cell(r, c).value = None
            dotted(ws.cell(r, 4), e['d'], e['dots']); padded(ws.cell(r, 5), e['e'], e['epad'])
            ws.cell(r, 6).value = e['f']; r += 1
        ws.cell(r0, 1).value = i; ws.cell(r0, 2).value = int(q['id'])
        name = str(q['name']); k = name.find('。')
        ws.cell(r0, 3).value = name if k < 0 else CellRichText(
            [TextBlock(font_of(ws.cell(r0, 3)), name[:k]), TextBlock(font_of(ws.cell(r0, 3), color=WHITE), '。'),
             TextBlock(font_of(ws.cell(r0, 3)), name[k + 1:])])
        # 備註：同一人相鄰且相同就合併
        j = 0; rows = q['rows']
        while j < len(rows):
            g = rows[j].get('g') or ''; z = j
            while g and z + 1 < len(rows) and (rows[z + 1].get('g') or '') == g: z += 1
            if g:
                a = ws.cell(r0 + j, 7); a.value = g; a.font = Font(name=a.font.name, size=16, color=BLACK)
                a.alignment = Alignment(horizontal='center', vertical=a.alignment.vertical, wrap_text=a.alignment.wrap_text)
                if z > j: ws.merge_cells(start_row=r0 + j, start_column=7, end_row=r0 + z, end_column=7)
            j = z + 1
        if r - r0 > 1:
            for c in (1, 2, 3): ws.merge_cells(start_row=r0, start_column=c, end_row=r - 1, end_column=c)
    L, t2 = r - 1, r
    for k, snap in enumerate(foot): put_row(ws, t2 + k, snap)
    for a, b, c, d in foot_merges: ws.merge_cells(start_row=t2 + a, start_column=b, end_row=t2 + c, end_column=d)
    ws.cell(t2, 1).value = f'共計{len(page)}員'

    # 框線：內容區全細線、左右外框粗線；第 1 列和頁尾四列右側粗線。合併格的每一格都要設，不然存檔後會變細。
    for rr in range(3, L + 1):
        for c in range(1, 8):
            set_border(ws.cell(rr, c), top=THIN, bottom=THIN, left=MEDIUM if c == 1 else THIN, right=MEDIUM if c == 7 else THIN)
    for rr in [1] + list(range(t2, t2 + 4)): set_border(ws.cell(rr, 7), right=MEDIUM)
    for rr in [2]: set_border(ws.cell(rr, 7), right=MEDIUM)
    ws.print_area = f'A1:H{t2 + 3}'
    ws.sheet_view.view = 'pageBreakPreview'; ws.sheet_view.zoomScale = 60
    ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 1; ws.page_setup.fitToWidth = 1
    return ws, L - 2


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--source', required=True); ap.add_argument('--plan', required=True); ap.add_argument('--out', required=True)
    ap.add_argument('--log'); ap.add_argument('--dorm'); ap.add_argument('--newday', action='store_true'); ap.add_argument('--unit')
    a = ap.parse_args()
    if os.path.exists(a.out): die(f'輸出檔已存在：{a.out}')
    p = json.load(open(a.plan, encoding='utf-8-sig'))
    wb = openpyxl.load_workbook(a.source, rich_text=True)
    old = [ws for ws in wb.worksheets if ws.title.strip().startswith('中獎')]
    master = pick_master(wb)
    pages, rows = [], 0
    for i, pg in enumerate(p['pages'], 1):
        ws, n = build_page(wb, master, pg, p['title'], i, a.unit); pages.append(ws); rows += n
    for ws in old: wb.remove(ws)
    for i, ws in enumerate(pages, 1): ws.title = '中獎  ' if i == 1 else f'中獎   ({i})'
    wb._sheets = pages + [s for s in wb._sheets if s not in pages]
    if a.dorm:
        src = openpyxl.load_workbook(a.dorm)['寢室表']
        if '寢室表' in wb.sheetnames: wb.remove(wb['寢室表'])
        d = wb.create_sheet('寢室表')
        for row in src.iter_rows():
            for c in row:
                if c.value is not None: d.cell(c.row, c.column).value = c.value
    if a.log:
        j = json.load(open(a.log, encoding='utf-8-sig'))
        g = next((s for s in wb.worksheets if s.title in ('AI Log', 'Claude Log')), None)
        if g is None:
            g = wb.create_sheet('AI Log', len(pages))
            for c, h in enumerate(['Turn #', 'Date', 'User Request', 'Action Taken', 'Details', 'Outcome'], 1): g.cell(1, c).value = h
        if a.newday:
            for rr in range(2, 201):
                for c in range(1, 7): g.cell(rr, c).value = None
        rr = 2
        while g.cell(rr, 1).value is not None: rr += 1
        g.cell(rr, 1).value = rr - 1; g.cell(rr, 2).number_format = '@'; g.cell(rr, 2).value = p['iso']
        for c, v in enumerate(j, 3): g.cell(rr, c).value = str(v)
    wb.active = 0
    for ws in wb.worksheets: ws.sheet_view.tabSelected = ws is pages[0]
    wb.save(a.out)
    print(f'完成 {len(pages)} 張、{rows} 項：{a.out}（沒有 Excel 排版檢查，印之前用 Excel 打開看一眼）')


if __name__ == '__main__':
    main()
