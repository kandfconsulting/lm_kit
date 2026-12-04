# lmkit kw_db：S7 つながりの判定（悩み・属性・状況のタグが、カテゴリ・ブランドとつながっているか）
# 使い方: python3 -I link.py <命令> 基本DB.xlsx 設定フォルダ 状態フォルダ [引数]
#   plan   基本DB 設定 状態            代表語とカテゴリ・ブランド語のうち、SERPがまだない語 → 状態/link/todo.tsv
#   fetch  基本DB 設定 状態 KW URL [SHA256] [取得日]   serp（download_url）の結果を取って 状態/link/ に足す。取得日は serp が返す collected_at（YYYY-MM-DD）。365日より古いSERPは判定に使わない
#   judge  基本DB 設定 状態 出力.tsv   判定 → 出力（p1/link.tsv）と 状態/確認_S7.md。設定/link_edit.tsv（人の判断）があれば当てる
# 設定/link_conf.tsv（列：項目、値）
#   カテゴリの語          正規表現（例：期間工|派遣|工場）。語・AIOにこれが出たらカテゴリに触れたとみなす
#   カテゴリ・ブランド語  1行1語。純粋なカテゴリ語とブランド語を合わせて10語（④で使う。悩み・属性の語を含まない語）
#   タグの語から外す      1行1語（任意）。④で汎用すぎて誤って当たる語
# ブランド名は基本DBの「ブランド辞書」（名称・表記ゆれ）から読む。
import sys, os, re, json, csv, hashlib, unicodedata, urllib.request
from collections import Counter, defaultdict
import pandas as pd

V = '検索数（直近3ヶ月平均）'
TH = dict(entry=0.5, rep=3, aio_hit=2, before=0.5, value=2, dom=0.5, min_vol=1000, min_share=0.01)
STOP = {'すぐ', '女', '重い', '寝', '眠', '夜', '白', '黒', '肉', '卵', '茶', '粉', '錠', '粒', '氷', 'アイス', 'だる', 'やる気',
        '不安', '安全', '天然', '髪', '肌', '爪', 'くま', 'クマ', '唇', '仕事中', '在宅', '運転', '旅行'}
KUBUN = {(True, True): 'CEP', (True, False): 'CEP（訴求の空き）', (False, True): '価値の言葉', (False, False): '未接続'}
OK_KUBUN = ['CEP', 'CEP（訴求の空き）', '価値の言葉', '未接続', '保留']

def die(m): print('エラー: ' + m); sys.exit(1)
def n(s): return re.sub(r'\s+', '', unicodedata.normalize('NFKC', str(s))).lower()

def load(dbf, conf):
    S = pd.read_excel(dbf, sheet_name=['基本DB', 'KW分類表', '経路_RAW', 'ブランド辞書'])
    cf = os.path.join(conf, 'link_conf.tsv')
    if not os.path.exists(cf): die(f'{cf} がありません（項目：カテゴリの語／カテゴリ・ブランド語）')
    C = pd.read_csv(cf, sep='\t', dtype=str).fillna('')
    cat = '|'.join(x for x in C.loc[C['項目'] == 'カテゴリの語', '値'] if x.strip())
    cat10 = [x.strip() for x in C.loc[C['項目'] == 'カテゴリ・ブランド語', '値'] if x.strip()]
    stop = STOP | {x.strip() for x in C.loc[C['項目'] == 'タグの語から外す', '値'] if x.strip()}
    if not cat: die('link_conf.tsv に「カテゴリの語」がありません')
    if len(cat10) < 5: die('link_conf.tsv の「カテゴリ・ブランド語」は5語以上（既定10語）')
    brands = set()
    for _, r in S['ブランド辞書'].iterrows():
        for x in [r.get('名称')] + str(r.get('表記ゆれ') or '').split('／'):
            if isinstance(x, str) and x != 'nan' and len(n(x)) >= 2: brands.add(n(x))
    return S, re.compile(cat.lower()), cat10, stop, brands

MAXAGE = 365
def serp_map(st, stale=None):
    """KW → 取得ファイル。取得日が MAXAGE 日より古いものは入れず、stale（dict）に入れる"""
    import datetime
    d = os.path.join(st, 'link'); m = {}
    p = os.path.join(d, 'map.tsv'); today = datetime.date.today()
    if os.path.exists(p):
        for l in open(p, encoding='utf-8'):
            x = l.rstrip('\n').split('\t'); i, kw = x[:2]; dt = x[2] if len(x) > 2 else ''
            if dt:
                try:
                    if (today - datetime.date.fromisoformat(dt[:10])).days > MAXAGE:
                        if stale is not None: stale[n(kw)] = dt[:10]
                        continue
                except ValueError: pass
            m[n(kw)] = os.path.join(d, 'raw', f'{i}.json')
    return m

def walk(o, out):
    if isinstance(o, dict):
        for k, v in o.items():
            if k in ('snippet', 'title', 'question', 'query', 'text') and isinstance(v, str): out.append(v)
            elif not isinstance(v, str): walk(v, out)
    elif isinstance(o, list):
        for v in o: walk(v, out)

def parts(path):
    P = defaultdict(list); d = json.load(open(path, encoding='utf-8'))
    if isinstance(d, dict): d = d.get('data', [])
    for b in d:
        t = b.get('type')
        if t == 'ai_overview': walk(b.get('text_blocks'), P['AIO'])
        elif t == 'people_also_ask_for': walk(b.get('items'), P['他の質問'])
        elif t in ('people_also_search_for', 'related_searches'): walk(b.get('items'), P['関連検索'])
    return P

def analyze(dbf, conf, st):
    S, catre, cat10, stop, brands = load(dbf, conf)
    db, kb, pr = S['基本DB'], S['KW分類表'], S['経路_RAW']
    db[V] = pd.to_numeric(db[V], errors='coerce').fillna(0)
    ok = db[db['⑤ 対象外'].isna() & (db['①-a 目的'] != '利用中')]
    link = lambda k: bool(catre.search(n(k))) or any(b in n(k) for b in brands)
    terms = {}
    for _, r in kb.iterrows():
        if r['区分'] in ('悩み', '属性・状況'):
            terms[r['タグ']] = [x for x in str(r['判定語']).split('／') if len(x) >= 2 and x not in stop and not re.search(r'[\\.*()?\[\]]', x)]
    steps = [c for c in pr.columns if str(c).startswith('ステップ')]
    pidx = defaultdict(list)
    for _, r in pr.iterrows():
        p = [n(r[c]) for c in steps if pd.notna(r[c])]
        for j, k in enumerate(p): pidx[k].append((p, j))
    def pcls(kw):
        if link(kw): return 'A'
        occ = pidx.get(n(kw))
        if not occ: return 'E'
        if any(link(x) for p, j in occ for x in p[j + 1:]): return 'B'
        if any(link(x) for p, j in occ for x in p[:j]): return 'C'
        return 'D'
    tagkw = defaultdict(list); ntag = {}
    for _, r in ok.iterrows():
        ts = [t.strip() for c in ('①-b 悩み', '①-b 属性・状況') for t in str(r.get(c) or '').split('／') if t.strip() in terms]
        ntag[r['KW']] = len(ts)
        for t in ts: tagkw[t].append((r['KW'], r[V], pcls(r['KW'])))
    total = sum(v for t in tagkw for _, v, _ in tagkw[t]) or 1
    stale = {}; sm = serp_map(st, stale)
    cat10P = {kw: parts(sm[n(kw)]) for kw in cat10 if n(kw) in sm}
    res = []; todo = [(kw, '④', '') for kw in cat10 if n(kw) not in sm and n(kw) not in stale]
    for t, kws in sorted(tagkw.items(), key=lambda x: (-sum(v for _, v, _ in x[1]), x[0])):
        vol = sum(v for _, v, _ in kws); small = vol < TH['min_vol'] or vol / total < TH['min_share']
        bycount = max(v for _, v, _ in kws) / max(vol, 1) >= TH['dom']
        W = sum(1 if bycount else v for _, v, _ in kws) or 1
        sh = Counter()
        for _, v, cl in kws: sh[cl] += (1 if bycount else v) / W
        groups = {}
        for k, v, cl in kws:
            if cl == 'A': continue
            key = ''.join(sorted(n(k)))
            if key not in groups or v > groups[key][1] or (v == groups[key][1] and k < groups[key][0]): groups[key] = (k, v)
        cands = [g[0] for g in sorted(groups.values(), key=lambda g: (ntag.get(g[0], 1) > 1, -g[1], g[0]))]
        reps = []; ev = []
        for k in cands:   # 取得日が古いSERPの語は飛ばして次の語を代表語にする（保存されたSERPは取り直しても同じため）
            if n(k) in stale: ev.append(f'{k}：SERPが古い（{stale[n(k)]}）のため次の語へ'); continue
            reps.append(k)
            if len(reps) == TH['rep']: break
        hits = got = 0
        for k in reps:
            if n(k) not in sm:
                if not small: todo.append((k, '③', t))
                continue
            txt = ' '.join(parts(sm[n(k)])['AIO'])
            if not txt: ev.append(f'{k}：AIOなし'); continue
            got += 1; h = bool(catre.search(txt.lower())) or any(b in n(txt) for b in brands); hits += h
            ev.append(f'{k}：{"触れる" if h else "触れない"}')
        pat = '|'.join(map(re.escape, terms[t])) or '(?!)'
        vhit = [kw for kw, P in cat10P.items() if any(re.search(pat, x.lower()) for p in ('AIO', '他の質問', '関連検索') for x in P[p])]
        if sh['A'] + sh['B'] >= TH['entry'] or not reps: entry = 'あり'
        elif got >= 2 and hits >= min(TH['aio_hit'], got): entry = 'あり（AIO）'
        elif sh['C'] >= TH['before'] and hits >= 1: entry = 'あり（前＋AIO）'
        elif got < 2: entry = '保留（小さい）' if small else '保留'
        else: entry = 'なし'
        value = len(vhit) >= TH['value']
        kubun = '保留' if entry.startswith('保留') else KUBUN[(entry.startswith('あり'), value)]
        res.append({'タグ': t, '区分（自動）': kubun, '入口': entry, '価値の言葉': 'あり' if value else 'なし',
                    '検索数': int(vol), '割合': round(vol / total, 4), '数え方': '語数' if bycount else '検索数加重',
                    '①②つながる割合': round(sh['A'] + sh['B'], 3), '前にだけ': round(sh['C'], 3), '届かない': round(sh['D'], 3), '経路なし': round(sh['E'], 3),
                    '③AIO': f'{hits}/{got}', '③代表語': ' ／ '.join(ev) or '（代表語なし：全語がカテゴリ・ブランドを含む）',
                    '④カテゴリ・ブランド語': f'{len(vhit)}/{len(cat10P)}', '④当たった語': ' ／ '.join(vhit)})
    return res, todo

def cmd_plan(dbf, conf, st):
    _, todo = analyze(dbf, conf, st)
    os.makedirs(os.path.join(st, 'link'), exist_ok=True)
    seen = set(); rows = []
    for kw, kind, t in todo:
        if n(kw) in seen: continue
        seen.add(n(kw)); rows.append((kw, kind, t))
    with open(os.path.join(st, 'link', 'todo.tsv'), 'w', encoding='utf-8') as f:
        f.write('KW\t種類\tタグ\n'); [f.write('\t'.join(r) + '\n') for r in rows]
    print(f'SERPがまだない語 {len(rows)}語（④カテゴリ・ブランド語 {sum(1 for r in rows if r[1]=="④")}、③代表語 {sum(1 for r in rows if r[1]=="③")}）→ {st}/link/todo.tsv')

def cmd_fetch(dbf, conf, st, kw, url, sha=None, date=''):
    d = os.path.join(st, 'link'); os.makedirs(os.path.join(d, 'raw'), exist_ok=True)
    data = urllib.request.urlopen(url, timeout=120).read() if url.startswith('http') else open(url, 'rb').read()
    if sha and hashlib.sha256(data).hexdigest() != sha: die('sha256が一致しません（取り直す）')
    json.loads(data)
    mp = os.path.join(d, 'map.tsv'); lines = []
    if os.path.exists(mp): lines = [l.rstrip('\n').split('\t') for l in open(mp, encoding='utf-8') if l.strip()]
    hit = [x for x in lines if n(x[1]) == n(kw)]
    i = hit[0][0] if hit else str(max([int(x[0]) for x in lines], default=0) + 1)
    open(os.path.join(d, 'raw', f'{i}.json'), 'wb').write(data)
    lines = [x for x in lines if n(x[1]) != n(kw)] + [[i, kw, (date or '')[:10]]]
    with open(mp, 'w', encoding='utf-8') as f: f.write(''.join('\t'.join((x + [''])[:3]) + '\n' for x in lines))
    print(f'取得 {kw} → link/raw/{i}.json')

def cmd_judge(dbf, conf, st, out):
    res, todo = analyze(dbf, conf, st)
    if todo: print(f'注意：SERPがまだない語が {len(todo)}語あります（plan → serp → fetch）。その語は判定に入っていません')
    ef = os.path.join(conf, 'link_edit.tsv'); edits = {}
    if os.path.exists(ef):
        E = pd.read_csv(ef, sep='\t', dtype=str).fillna('')
        tags = {r['タグ'] for r in res}
        for i, r in E.iterrows():
            if r['タグ'] not in tags: die(f'link_edit.tsv {i+2}行目：タグ「{r["タグ"]}」がありません')
            if r['区分'] not in OK_KUBUN: die(f'link_edit.tsv {i+2}行目：区分は {"／".join(OK_KUBUN)} のどれか')
            if not r.get('理由', '').strip(): die(f'link_edit.tsv {i+2}行目：理由が空です')
            edits[r['タグ']] = (r['区分'], r['理由'])
    for r in res:
        e = edits.get(r['タグ'])
        r['区分'] = e[0] if e else r['区分（自動）']; r['人の判断'] = f'{e[0]}（{e[1]}）' if e else ''
    cols = ['タグ', '区分', '区分（自動）', '人の判断'] + [c for c in res[0] if c not in ('タグ', '区分', '区分（自動）', '人の判断')]
    pd.DataFrame(res)[cols].to_csv(out, sep='\t', index=False)
    L = ['# 確認_S7 つながりの判定', '',
         '区分：CEP＝入口あり・価値の言葉あり／CEP（訴求の空き）＝入口あり・価値の言葉なし／価値の言葉＝入口なし・価値の言葉あり（CEP・ペルソナにしない）／未接続／保留（データ不足）', '',
         '| タグ | 検索数 | ①② | 前にだけ | ③AIO | ④ | 区分 |', '|---|---|---|---|---|---|---|']
    for r in res:
        L.append(f"| {r['タグ']} | {r['検索数']:,} | {r['①②つながる割合']:.0%} | {r['前にだけ']:.0%} | {r['③AIO']} | {r['④カテゴリ・ブランド語']} | {r['区分']}{'（人）' if r['人の判断'] else ''} |")
    L += ['', '確認すること：区分が「価値の言葉」「未接続」「保留」になったタグ（CEP・ペルソナから外れる）。直すときは 設定/link_edit.tsv（列：タグ、区分、理由）に書いて judge をやり直す']
    open(os.path.join(st, '確認_S7.md'), 'w', encoding='utf-8').write('\n'.join(L) + '\n')
    c = Counter(r['区分'] for r in res)
    print(f'タグ {len(res)}：' + '・'.join(f'{k}{v}' for k, v in c.items()) + f' → {out}・{st}/確認_S7.md')

if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) < 4: print(__doc__ or open(__file__, encoding='utf-8').read().split('import')[0]); sys.exit(1)
    cmd, dbf, conf, st = a[:4]
    if cmd == 'plan': cmd_plan(dbf, conf, st)
    elif cmd == 'fetch': cmd_fetch(dbf, conf, st, a[4], a[5], *(x or None if j == 0 else x for j, x in enumerate(a[6:8])))
    elif cmd == 'judge':
        if len(a) < 5: die('judge には出力のパス（例：p1/link.tsv）が要ります')
        cmd_judge(dbf, conf, st, a[4])
    else: die(f'命令 {cmd} はありません（plan／fetch／judge）')
