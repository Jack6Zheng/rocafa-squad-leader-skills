"""中獎名冊：匯出、查寢室、排頁、核對、存回。用法見 SKILL.md。"""
import sys, re, json, argparse, shutil, time, hashlib, os, collections
import openpyxl

CN = '〇一二三四五六七八九'
MAXROWS = 24
HEAD = {'獎': '　　依據空軍軍官學校學生學務章則第一篇第一章第三節學生生活管理獎懲',
        '懲': '　　依據空軍軍官學校學生學務章則第三篇第二章第三節學生生活管理獎懲'}
VERB = {'獎': '嘉許', '懲': '糾正'}
SIGN = {'獎': '加', '懲': '扣'}
# 寢室表上沒寫號碼、只寫組名的寢室（例如「組訓組」），在 references/config.json 的 "groups" 填 {"組訓組": 325}
_cfg = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'references', 'config.json')
GROUPS = {k: int(v) for k, v in (json.load(open(_cfg, encoding='utf-8-sig')).get('groups', {}) if os.path.exists(_cfg) else {}).items()}
squash = lambda s: re.sub(r'[\s。]', '', str(s))
hw = lambda s: sum(1 if ord(c) < 256 else 2 for c in s)

def die(msg): sys.exit('停止：' + msg)
def book(p): return openpyxl.load_workbook(p, data_only=True)
def sheets(wb): return [s for s in wb.worksheets if s.title.strip().startswith('中獎')]
def load(p): return json.load(open(p, encoding='utf-8-sig'))

def ids(wb):
    out = {}
    for row in wb['學號'].iter_rows(values_only=True):
        for a, b in zip(row, row[1:]):
            if str(a).isdigit() and len(str(a)) == 6 and b: out[int(a)] = str(b).strip()
    return out

def clauses(wb):
    out = {}
    for r in wb['規定'].iter_rows(values_only=True):
        for kind, n, t in (('獎', r[0], r[1]), ('懲', r[2], r[3])):
            if n and t: out[kind, int(n)] = str(t).split('\n')[1].rstrip('　。 ')
    return out

def spread(l1, l2):
    """事由兩行頭尾貼齊、上下對齊，兩行的格子完全重疊。
    第一行排到職稱（以「長」結尾），人名和「所糾正。」換到第二行。
    每格 = 一個中文字寬加一個字距 g。半形數字佔 2 格：Excel 把一串數字當成 1 個字分散，少了中間那個字距，
    所以在每個數字之間平均夾白色「.」補回 g，四位數多出的空隙才不會集中在中間。
    第二行補白色全形「。」到跟第一行一樣的格數。原因要另外統一字數，第一行才會每列一樣長。"""
    WIDTH = 715.25
    k = l1.rindex('長') + 1; toks = re.findall(r'[\x21-\xff]+|[^\x00-\xff]', l1[:k])
    cells = sum(2 if ord(t[0]) < 256 else 1 for t in toks)
    g = (WIDTH - 20 * cells) / (cells - 1)
    a = ''; runs = []
    for t in toks:
        if ord(t[0]) < 256:
            if len(t) not in (3, 4): die(f'數字要 3 或 4 位才排得進 2 格：{t}')
            halves = round((40 - 10 * len(t) + g) * 4); q, r = divmod(halves, len(t) - 1)   # 白點字級以 0.5 為單位，總寬盡量準
            for n, ch in enumerate(t):
                a += ch
                if n < len(t) - 1: runs.append([len(a) + 1, 1, (q + (n < r)) / 2]); a += '.'
        else: a += t
    b = l1[k:] + l2; m = cells - len(b)
    if not all(ord(ch) > 255 for ch in b) or m < 0: die(f'第二行放不下：{b}')
    out = a + '\n' + b
    if m: runs.append([len(out) + 1, m, 20]); out += '。' * m
    return out, runs

def line1(e): return f"{e['time']}，於{e['place']}，因{e['reason']}，為{e['officer']}"

def export(a):
    wb = book(a.book); law = {v: k for k, v in clauses(wb).items()}; out = []; bad = []
    for s in sheets(wb):
        cur = None; note = {}
        for m in s.merged_cells.ranges:
            if m.min_col == 7 == m.max_col: note.update({r: s.cell(m.min_row, 7).value for r in range(m.min_row, m.max_row + 1)})
        for r in range(3, s.max_row + 1):
            if str(s.cell(r, 1).value or '').startswith('共計'): break
            if s.cell(r, 2).value: cur = int(s.cell(r, 2).value)
            d, e, f = (str(s.cell(r, c).value or '') for c in (4, 5, 6)); d = d.replace('.', '').replace('\n', '')   # 去掉白色小點並接回一行
            m = re.match(r'(.+?)，於(.+?)，因(.+)，為(.+?)所(嘉許|糾正)。', d); p = re.fullmatch(r'([加扣])(\d+)點', f)
            k = law.get(e.split('\n')[-1].rstrip('　。 '))
            if not (m and p and k and cur): bad.append(f'{s.title.strip()} 第{r}列：{d[:40]}｜{f}'); continue
            out.append(dict(id=cur, kind=k[0], time=m[1], place=m[2], reason=m[3], officer=m[4], clause=k[1],
                            points=int(p[2]), remark=note.get(r) or s.cell(r, 7).value or ''))
    if bad: die('這些列不是標準格式，先人工處理：\n' + '\n'.join(bad))
    json.dump(out, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'匯出 {len({e["id"] for e in out})} 員、{len(out)} 項')

def rooms(a):
    """寢室表 → 每個姓名的寢室；推定的號碼會標出來。"""
    wb = book(a.dorm); ws = wb['寢室表']; found = collections.defaultdict(list); heads = []
    for row in ws.iter_rows():
        nums = [c for c in row if re.fullmatch(r'\d{3}(\.0)?', str(c.value or '').strip())]
        if len(nums) >= 4: heads.append(row)
    for hi, row in enumerate(heads):
        cells = [c for c in row if c.value]; top = row[0].row
        end = min(heads[hi + 1][0].row if hi + 1 < len(heads) else 10**6, top + 5)
        num = {c.column: int(float(str(c.value))) for c in cells if re.fullmatch(r'\d{3}(\.0)?', str(c.value).strip())}
        for c in cells:
            v = squash(c.value); guess = False
            if c.column in num: no = num[c.column]
            elif v in GROUPS and any(300 < n < 400 for n in num.values()): no, guess = GROUPS[v], True
            elif v == '實習班長':
                near = {num.get(c.column + 1): -1, num.get(c.column - 1): 1}; no = None; guess = True
                step = {(n2 - n1) for (c1, n1) in num.items() for (c2, n2) in num.items() if c2 == c1 + 1}
                st = step.pop() if len(step) == 1 else None
                if st:
                    if c.column + 1 in num: no = num[c.column + 1] - st
                    elif c.column - 1 in num: no = num[c.column - 1] + st
            else: continue
            for r in range(top + 1, end):
                t = ws.cell(r, c.column).value
                for n in str(t or '').split('\n'):
                    if n.strip(): found[squash(n)].append((no, guess, ws.cell(r, c.column).coordinate))
    date = [str(c.value) for row in ws.iter_rows() for c in row if '資料時間' in str(c.value or '')]
    print('寢室表', date[0] if date else '沒有寫資料時間')
    roster = ids(book(a.book))
    for i in a.ids:
        n = roster.get(int(i)); hit = found.get(squash(n or ''), [])
        if not n: print(i, '學號表查無此人')
        elif len(hit) == 1 and hit[0][0]: print(i, n, hit[0][0], '（推定號碼）' if hit[0][1] else '')
        else:
            close = [f'{k}→{v[0][0]}' for k, v in found.items() if len(k) == len(squash(n)) and sum(x != y for x, y in zip(k, squash(n))) == 1]
            print(i, n, '找不到或不只一間', hit, '；差一字：' + '、'.join(close) if close else '')

def who(a):
    roster = ids(book(a.book))
    for q in a.names:
        same = lambda n: sum(x == y for x, y in zip(squash(n), q))
        hit = [f'{i} {n}' for i, n in roster.items() if squash(n) == q]
        print(q, '＝', hit or '沒有同名；相近：' + '、'.join(f'{i} {n}' for i, n in roster.items() if same(n) >= max(1, len(q) - 1) or squash(n)[:1] == q[:1]))

def ordered(entries):
    seq = {}
    for e in entries: seq.setdefault(int(e['id']), []).append(e)   # 同一人併成一組，加點和扣點不拆開
    for g in seq.values(): g.sort(key=lambda e: e['kind'] != '獎')
    return [seq[k] for k in sorted(seq, key=lambda i: (seq[i][0]['kind'] != '獎', i))]   # 有加點的人最前面，其餘照學號

def plan(a):
    wb = book(a.book); roster, law = ids(wb), clauses(wb); ents = load(a.entries); err = []
    for n, e in enumerate(ents, 1):
        lack = [k for k in ('id', 'kind', 'time', 'place', 'reason', 'officer', 'clause', 'points') if not e.get(k)]
        if lack: err.append(f'第{n}筆缺 {lack}'); continue
        if int(e['id']) not in roster: err.append(f"第{n}筆學號 {e['id']} 不在學號表")
        if e['kind'] not in HEAD or (e['kind'], int(e['clause'])) not in law: err.append(f"第{n}筆款次不存在")
        if '.' in line1(e) or '，' in e['time']: err.append(f"第{n}筆不能有「.」，時間不能有逗號")
        if re.search(r'樓寢室', e['place']): err.append(f"第{n}筆（{roster.get(int(e['id']))}）沒有寢室號碼")
        if not re.search(r'\d{4}時$', e['time']): err.append(f"第{n}筆時間要像「上午0850時」")
        if len(e['reason']) not in (5, 6): err.append(f"第{n}筆原因「{e['reason']}」不是 6 個字：先照 facts.md 的對照改寫，新的寫法要問使用者")
    span = {}
    for n, e in enumerate(ents, 1):
        l1 = line1(e); k = l1.rfind('長') + 1
        span.setdefault(sum(2 if ord(t[0]) < 256 else 1 for t in re.findall(r'[\x21-\xff]+|[^\x00-\xff]', l1[:k])), []).append(n)
    if len(span) > 1: err.append('第一行（排到職稱）格數不一樣，上下會歪：' + '；'.join(f'{c} 格：第{v}筆' for c, v in sorted(span.items())))
    if err: die('\n'.join(err))
    pages = [[]]; used = 0
    for g in ordered(ents):
        if len(g) > MAXROWS: die(f"{g[0]['id']} 超過 {MAXROWS} 項，一頁放不下")
        if used + len(g) > MAXROWS: pages.append([]); used = 0
        pages[-1].append(g); used += len(g)
    out = []
    for pg in pages:
        ppl = []
        for g in pg:
            rows = []
            for e in g:
                l1 = line1(e); head = HEAD[e['kind']]; l2 = law[e['kind'], int(e['clause'])]
                d, dots = spread(l1, f"所{VERB[e['kind']]}。"); w = f'{head}\n{l2}'
                rows.append(dict(d=d, dots=dots, e=w, epad='。' * max(1, len(head) - len(l2)),
                                 f=f"{SIGN[e['kind']]}{int(e['points'])}點", g=e.get('remark') or ''))
            ppl.append(dict(id=int(g[0]['id']), name=roster[int(g[0]['id'])], rows=rows))
        out.append(ppl)
    m = re.fullmatch(r'(\d{3})(\d\d)(\d\d)', a.date) or die('日期要像 1151214')
    doc = dict(title=f'{m[1]}年{m[2]}月{m[3]}日', iso=f'{int(m[1]) + 1911}-{m[2]}-{m[3]}', pages=out)
    json.dump(doc, open(a.out, 'w', encoding='utf-8'), ensure_ascii=False)
    for n, pg in enumerate(out, 1): print(f"第{n}張 {pg[0]['name']}～{pg[-1]['name']} {len(pg)}員 {sum(len(p['rows']) for p in pg)}項")
    print(f"共 {sum(map(len, out))} 員、{len(ents)} 項")

def check(a):
    """用 openpyxl 把成品讀回來，跟輸入逐項比。框線與顏色由 build.ps1 在 Excel 裡檢查。"""
    tmp = a.out + '.readback.json'; export(argparse.Namespace(book=a.out, out=tmp)); got = load(tmp); os.remove(tmp)
    key = lambda e: (int(e['id']), e['kind'], line1(e), int(e['clause']), int(e['points']), e.get('remark') or '')
    want = [key(e) for g in ordered(load(a.entries)) for e in g]; have = [key(e) for e in got]
    if want != have:
        x, y = collections.Counter(want), collections.Counter(have)
        die(f'成品跟輸入不符。少了 {list((x - y))}；多了 {list((y - x))}；內容相同時表示順序不對')
    wb = book(a.out); roster = ids(wb)
    for s in sheets(wb):
        n = 0; seen = None
        for r in range(3, s.max_row + 1):
            v = str(s.cell(r, 1).value or '')
            if v.startswith('共計'):
                if v != f'共計{n}員' or s.print_area.split('!')[-1].replace('$', '') != f'A1:H{r + 3}': die(f'{s.title} 共計或列印範圍不對')
                break
            if s.cell(r, 2).value:
                n += 1
                if int(v) != n or squash(s.cell(r, 3).value) != squash(roster[int(s.cell(r, 2).value)]): die(f'{s.title} 第{r}列項次或姓名不對')
    print('核對通過')

def install(a):
    h = lambda p: hashlib.sha256(open(p, 'rb').read()).hexdigest()
    if os.path.exists(a.dest):
        if not a.snapshot: die('目的檔已存在，要給 --snapshot（開工時複製的那份）')
        if h(a.dest) != h(a.snapshot): die('使用者在這段時間改過檔案。重新複製、匯出、再套用修改')
    for _ in range(12):
        try: shutil.copyfile(a.new, a.dest); break
        except PermissionError: time.sleep(5)
    else: die('檔案被占用（多半是 Excel 開著），請使用者關掉後再存')
    print('已存回', a.dest, h(a.dest) == h(a.new))

def tally(a):
    """對帳：照「原因 → 學號 姓名（寢室）」列出名冊實際記了什麼，存檔前要跟通知原文逐行對。
    同一寢室的共同缺失，該寢每個人都要出現在同一個原因底下。"""
    roster = ids(book(a.book)); g = {}
    for e in load(a.entries):
        room = re.sub(r'.*?(\d{3})寢室$', r'\1', e['place'])
        g.setdefault((e['kind'], e['reason'], e['points']), []).append(f"{e['id']} {roster.get(int(e['id']), '?')}（{room}）")
    for (k, r, pt), v in sorted(g.items(), key=lambda x: (x[0][0] != '獎', x[0][1])):
        print(f"{'加' if k == '獎' else '扣'}{pt} {r}：{len(v)} 人"); print('    ' + '、'.join(v))

P = argparse.ArgumentParser(); sub = P.add_subparsers(required=True)
def cmd(f, *args):
    p = sub.add_parser(f.__name__); p.set_defaults(f=f)
    for x in args: p.add_argument(x, nargs='+') if x in ('ids', 'names') else p.add_argument(x)
    return p
cmd(export, 'book', 'out'); cmd(rooms, 'dorm', 'book', 'ids'); cmd(who, 'book', 'names')
cmd(plan, 'entries', 'book', 'date', 'out'); cmd(tally, 'entries', 'book'); cmd(check, 'entries', 'out'); cmd(install, 'new', 'dest', '--snapshot')
if __name__ == '__main__':
    a = P.parse_args(); a.f(a)
