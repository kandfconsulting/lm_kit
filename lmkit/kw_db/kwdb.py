# lmkit kw_db：lm-search-kw-database（基本DB）の処理一式
# 使い方: python3 kwdb.py <命令> 設定フォルダ 状態フォルダ [引数]
#   fetch  設定 状態 種類 段階 起点 URL [SHA256]   LMの結果ファイルを取得して台帳に足す（種類: intent/intent0/kwinfo/path/tool。kwinfoの起点はtodoのファイル名）
#   seeds  設定 状態        S2でintent_finderに渡すシード（他のシードを含む語を除き、自社は下限10・他はintent下限）→ 状態/intent_seeds.json
#   s2     設定 状態        収集した語の整理・取得前の除外・keyword_infoの依頼リスト（状態/todo_XX.json）
#   s3     設定 状態        経路の整理・新出語・取り直し候補・keyword_infoの依頼リスト
#   flags  設定 状態        ⑤①②③④を付け、確認の表（状態/確認_S4.md S5 S6）を出す
#   build  設定 状態 出力.xlsx   基本DBを書き出す
#   apply  設定 状態 直した基本DB.xlsx [--check]   完成した基本DBをExcelで直した値（⑤対象外・①-a 目的・② ジャーニー・③ キャンペーン区分）を manual.tsv に取り込む（--check は書かずに違いだけ出す）。そのあと flags → build で保存し直す
#   どの命令も末尾に --case 案件フォルダ を付けられる（規模の設定 scale.tsv を読む。なければ設定フォルダが <案件>/p1/conf ならその案件、どちらでもなければ「標準」）
# 入力はすべて設定フォルダ（TSV）と状態フォルダのraw（取得したJSON）。毎回ここから作り直すので再実行してよい。
# NOは状態/no.tsvに一度振ったら固定（版を重ねても変えない）。
import sys, os, re, json, csv, hashlib, unicodedata, urllib.request
import pandas as pd
from collections import Counter, defaultdict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE)); import scale
CASE = None   # 案件フォルダ（規模の設定を読む）。__main__ で決める
NARROW = '絞り込み表現'   # ①-b の絞り込み表現（〜でも使える・〜なし・不使用・対応 など）。tags.tsv に区分「絞り込み表現」の行がなければ kit の narrow.tsv を使う

def sc(item):
    """規模の設定の値（lmkit/scale.py）。案件がわからないときは「標準」"""
    return scale.get(CASE or os.path.join(HERE, '（案件なし）'), item)

def sc_changed():
    """標準と違う規模の設定（R1・P1の項目）。[(項目, 値, 元)]"""
    rs = scale.report(CASE or os.path.join(HERE, '（案件なし）'))
    return [(r['項目'], r['値'], r['元']) for r in rs if r['工程'] == 'P1' and r['値'] != r['標準']]
PRIO = ['利用中', '試したい', '買いたい', '比べたい', '確かめたい', '解決したい', '知りたい']
JOURNEY = ['課題認知', '情報探索', '比較検討', '購入', '利用・継続']
CAMP = ['指名', '競合', '一般単体', 'その他一般']
MANUAL_COLS = ['KW', '判定', '目的', 'ジャーニー', 'キャンペーン区分', '理由', '段階']   # manual.tsv の列（ジャーニー・キャンペーン区分は 2026.12.02 から。なくてよい）
POS = ['自社直前', '自社の前', '自社の後', '競合の直前', '競合の前', '競合の後ろ']
STAGES = ['S1', 'S2', 'S3', 'S4', 'S5', 'S6']

def die(msg):
    print('エラー: ' + msg); sys.exit(1)

def norm(s):
    s = unicodedata.normalize('NFKC', str(s)).lower()
    return re.sub(r'\s+', ' ', s).strip()

def key(s):
    return norm(s).replace(' ', '')

def tsv(conf, name, need=None, opt=False):
    p = os.path.join(conf, name)
    if not os.path.exists(p):
        if opt: return pd.DataFrame(columns=need or [])
        die(f'{name} がありません（{conf}）')
    d = pd.read_csv(p, sep='\t', dtype=str, keep_default_na=False, quoting=csv.QUOTE_NONE)
    d.columns = [c.strip() for c in d.columns]
    for c in (need or []):
        if c not in d.columns: die(f'{name} に列「{c}」がありません')
    return d

def split_terms(s):
    """「／」で区切る。かっこの中の「／」は正規表現の「|」として扱う（例：フェリチン.*(低い／不足)）"""
    if not s: return []
    out, cur, depth = [], '', 0
    for ch in str(s):
        if ch in '(（': depth += 1
        if ch in ')）': depth -= 1
        if ch in '／/' and depth == 0: out.append(cur); cur = ''
        else: cur += ('|' if ch in '／/' else ch)
    out.append(cur)
    return [t.strip() for t in out if t.strip()]

def stage_no(s):
    m = re.search(r'S(\d)', str(s)); return int(m.group(1)) if m else 9

# ---------- 判定語の照合 ----------
class Term:
    """判定語1つ。ふつうは文字どおりに含むかを見る。半角の「.*」「?」「\\」「[ ]」「( )」「|」を含むか「re:」で始まるときは正規表現。「A＋B」はすべて含む。「=A」は語全体がAと同じとき（スペース違いは同じ）。
    正規表現として、正規化した語とスペースを除いた語の両方に当てる"""
    def __init__(self, raw):
        self.raw = raw; self.exact = key(raw[1:]) if raw.startswith(('=', '＝')) else None
        parts = [p for p in re.split(r'[＋+]', raw) if p.strip()] if not raw.startswith('re:') else [raw[3:]]
        self.pats = []
        for p in parts:
            q = norm(p)
            rx = raw.startswith('re:') or bool(re.search(r'\.\*|\\|[\[\]|?]|\(.*\)', p))  # 全角の？（）は文字どおり
            if rx:
                try: self.pats.append(re.compile(q)); continue
                except re.error: pass
            self.pats.append(re.compile(re.escape(q)))
    def hit(self, n, k):
        if self.exact is not None: return k == self.exact
        return all(p.search(n) or p.search(k) for p in self.pats)

def terms(s): return [Term(t) for t in split_terms(s)]

def first_hit(ts, n, k):
    n = norm(n); k = key(k)
    for t in ts:
        if t.hit(n, k): return t.raw
    return None

# ---------- 設定の読み込み ----------
def load_conf(conf):
    C = {}
    case = tsv(conf, 'case.tsv', ['項目', '内容'])
    C['case'] = dict(zip(case['項目'], case['内容']))
    C['info'] = tsv(conf, 'info.tsv', ['分類', '項目', '内容', '確定した段階'], opt=True)
    C['brands'] = tsv(conf, 'brands.tsv', ['区分', '名称', '種類', '表記ゆれ'])
    C['seeds'] = tsv(conf, 'seeds.tsv', ['区分', '軸', 'KW'])
    C['rules'] = tsv(conf, 'rules.tsv', ['判定', 'ルール', '判定語'])
    for c in ['かつ', '例外', '追加した段階']:
        if c not in C['rules'].columns: C['rules'][c] = ''
    C['manual'] = tsv(conf, 'manual.tsv', ['KW', '判定', '理由', '段階'], opt=True)
    for c in ['目的', 'ジャーニー', 'キャンペーン区分']:
        if c not in C['manual'].columns: C['manual'][c] = ''
    for v in C['manual']['判定']:
        if v not in ('対象外', '有効', ''): die(f'manual.tsvの判定「{v}」は 対象外／有効／空欄（⑤はルールどおり）のどれか')
    for v in C['manual']['目的']:
        if v and v not in PRIO: die(f'manual.tsvの目的「{v}」は {"／".join(PRIO)} のどれか')
    for v in C['manual']['ジャーニー']:
        if v and v not in JOURNEY: die(f'manual.tsvのジャーニー「{v}」は {"／".join(JOURNEY)} のどれか')
    for v in C['manual']['キャンペーン区分']:
        if v and v not in CAMP: die(f'manual.tsvのキャンペーン区分「{v}」は {"／".join(CAMP)} のどれか')
    C['tags'] = tsv(conf, 'tags.tsv', ['区分', 'タグ', '判定語'], opt=True)
    for c in ['例外', '除いて照合']:
        if c not in C['tags'].columns: C['tags'][c] = ''
    if not (C['tags']['区分'] == NARROW).any():   # 絞り込み表現の既定（案件で書けばそちらを使う）
        nt = pd.read_csv(os.path.join(HERE, 'narrow.tsv'), sep='\t', dtype=str, keep_default_na=False, quoting=csv.QUOTE_NONE)
        if '追加した段階' not in C['tags'].columns and len(C['tags']): C['tags']['追加した段階'] = 'S5'
        C['tags'] = pd.concat([C['tags'], nt], ignore_index=True).fillna('')
    pp = os.path.join(conf, 'purpose.tsv')
    C['purpose'] = tsv(conf if os.path.exists(pp) else HERE, 'purpose.tsv', ['目的', '判定語'])
    for v in C['rules']['判定']:
        if v not in ('対象外', '要確認', '要確認→対象外', '要確認→有効'): die(f'rules.tsvの判定「{v}」は 対象外／要確認／要確認→対象外／要確認→有効 のどれかにする')
    for v in C['purpose']['目的']:
        if v not in PRIO: die(f'purpose.tsvの目的「{v}」は {"／".join(PRIO)} のどれか')
    # ブランドの表記ゆれ
    own, oth, comp = [], [], []
    for _, r in C['brands'].iterrows():
        vs = [key(x) for x in split_terms(r['表記ゆれ'])] + [key(re.sub(r'（.*?）', '', r['名称']))]
        vs = sorted(set(v for v in vs if v), key=lambda v: (-len(v), v))
        if r['区分'] == '自社': own += vs
        elif r['区分'] == '自社他商品': oth += vs
        elif r['区分'] == '競合': comp += [(v, r['名称']) for v in vs]
        else: die(f'brands.tsvの区分「{r["区分"]}」は 自社／自社他商品／競合 のどれか')
    C['own'] = sorted(set(own), key=lambda v: (-len(v), v))
    C['comp'] = sorted(set(comp), key=lambda x: (-len(x[0]), x))
    C['prod'] = terms(C['case'].get('商品語', ''))
    C['cat'] = C['prod'] + terms(C['case'].get('カテゴリ語', ''))
    C['goal'] = terms(C['case'].get('目的語', ''))
    C['prodrel'] = C['cat'] + terms(C['case'].get('商品に関わる語', ''))   # 商品に関わる検索の判定語＝商品語・カテゴリ語＋「商品に関わる語」（商品の種類・形状など）
    C['leak'] = terms(C['case'].get('漏れ点検語', '薬／病院／医師／治療／検査／症候群／病気'))
    # ルール（@ルール名で他のルールの判定語を使える）
    byname = {r['ルール']: r['判定語'] for _, r in C['rules'].iterrows()}
    def expand(s):
        out = []
        for t in split_terms(s):
            if t.startswith('@'):
                if t[1:] not in byname: die(f'rules.tsvの「{t}」：そのルール名がありません')
                out += split_terms(byname[t[1:]])
            else: out.append(t)
        return [Term(x) for x in out]
    C['R'] = [dict(判定=r['判定'], ルール=r['ルール'], 語=expand(r['判定語']), かつ=expand(r['かつ']),
                   例外=expand(r['例外']), 段階=stage_no(r['追加した段階'] or 'S4')) for _, r in C['rules'].iterrows()]
    C['M'] = {norm(r['KW']): r for _, r in C['manual'].iterrows()}
    C['Mk'] = {key(r['KW']): r for _, r in C['manual'].iterrows()}
    C['P'] = {p: [Term(t) for t in sum((split_terms(x) for x in C['purpose'].loc[C['purpose']['目的'] == p, '判定語']), [])] for p in PRIO}
    C['T'] = [dict(区分=r['区分'], タグ=r['タグ'], 語=terms(r['判定語']), 例外=terms(r['例外']), 除く=terms(r['除いて照合'])) for _, r in C['tags'].iterrows()]
    return C

def brand_of(C, k):
    k = k.replace(' ', '')
    o = [v for v in C['own'] if v in k]
    c = [(v, n) for v, n in C['comp'] if v in k]
    return o, c

def strip_brands(C, n):
    s = norm(n)
    for v in C['own'] + [v for v, _ in C['comp']]:
        s = re.sub(r'\s*'.join(map(re.escape, v)), ' ', s)
    return norm(s)

PROD_NOJ = '（商品語＋判定語なし）'
def prod_only(C, n):
    """商品語（case.tsv）と空白を除くと何も残らない語か（例：ウォーターサーバー）"""
    k = key(n)
    for p in sorted([key(x) for x in split_terms(C['case'].get('商品語', ''))], key=len, reverse=True):
        if p: k = k.replace(p, '')
    return k == ''

def strip_own(C, n):
    """自社のブランド・商品名を除く（①-bの誤判定よけ。例：レピール「オーガニック」ス）"""
    s = norm(n)
    for v in C['own']: s = re.sub(r'\s*'.join(map(re.escape, v)), ' ', s)
    return norm(s)

def tag_hits(C, s):
    """①-bのタグ。「除いて照合」の語は、その語を取り除いてから当てる（例：ヘム鉄のタグで非ヘム鉄を除く）"""
    out = []
    for T in C['T']:
        x = norm(s)
        for t in T['除く']:
            for p in t.pats: x = p.sub(' ', x)
        x = norm(x); k = key(x)
        if T['例外'] and first_hit(T['例外'], x, k): continue
        if first_hit(T['語'], x, k): out.append((T, None))
    return out

def judge5(C, n, k, upto=9):
    """⑤ルールを上から当て、最初に当たったものを返す（判定, ルール, 判定語）。upto＝その段階までに足したルールだけ"""
    m = C['M'].get(norm(n), C['Mk'].get(key(n)))
    if m is not None and m['判定']: return m['判定'], m['理由'], '（個別判定）'
    for r in C['R']:
        if r['段階'] > upto: continue
        t = first_hit(r['語'], n, k)
        if not t: continue
        if r['かつ'] and not first_hit(r['かつ'], n, k): continue
        if r['例外'] and first_hit(r['例外'], n, k): continue
        return r['判定'], r['ルール'], t
    return None

# ---------- 取得ファイル ----------
def manifest(st):
    p = os.path.join(st, 'raw', 'manifest.tsv')
    if not os.path.exists(p): return pd.DataFrame(columns=['種類', '段階', '起点', 'ファイル'])
    return pd.read_csv(p, sep='\t', dtype=str, keep_default_na=False)

def cmd_fetch(conf, st, kind, stage, origin, url, sha=None):
    if kind not in ('intent', 'intent0', 'kwinfo', 'path', 'tool'): die('種類は intent／intent0／kwinfo／path／tool（intent0＝volume_threshold=0の2回目。10未満として足す）')
    os.makedirs(os.path.join(st, 'raw'), exist_ok=True)
    if os.path.exists(url): data = open(url, 'rb').read(); name = os.path.basename(url)
    else:
        data = urllib.request.urlopen(url, timeout=120).read(); name = url.rstrip('/').split('/')[-1]
    if sha and hashlib.sha256(data).hexdigest() != sha: die('sha256が一致しません（取り直す）')
    fp = os.path.join(st, 'raw', name)
    open(fp, 'wb').write(data)
    if kind == 'kwinfo':  # 依頼した語を残す（返り値のない語＝10未満、依頼していない語＝未取得、を見分けるため）
        tp = os.path.join(st, origin) if origin else ''
        req = json.load(open(tp, encoding='utf-8')) if tp and os.path.exists(tp) else [x.get('keyword') for x in json.loads(data)]
        json.dump(req, open(os.path.join(st, 'raw', 'req_' + name), 'w', encoding='utf-8'), ensure_ascii=False)
    m = manifest(st)
    m = m[m['ファイル'] != name]
    m = pd.concat([m, pd.DataFrame([dict(種類=kind, 段階=stage, 起点=origin, ファイル=name)])])
    m.to_csv(os.path.join(st, 'raw', 'manifest.tsv'), sep='\t', index=False)
    n = len(json.loads(data)) if kind != 'tool' else sum(1 for _ in data.decode('utf-8-sig').splitlines()) - 1
    print(f'取得: {name}（{kind} {stage} 起点={origin}）件数 {n}')

def load_raw(st):
    m = manifest(st); R = defaultdict(list)
    for _, r in m.iterrows():
        fp = os.path.join(st, 'raw', r['ファイル'])
        if r['種類'] == 'tool':
            d = pd.read_csv(fp, dtype=str, keep_default_na=False, encoding='utf-8-sig', sep=None, engine='python')
            R['tool'].append((r, [x for x in d.iloc[:, 0] if str(x).strip()]))
        else:
            R[r['種類']].append((r, json.load(open(fp, encoding='utf-8'))))
    return R

def kwinfo_map(R):
    K = {}
    for _, d in R['kwinfo']:
        for x in d: K[norm(x['keyword'])] = x
    return K

def vol(x):
    if not x: return None
    return (x.get('ads_metrics') or {}).get('volume_avg')

# ---------- 語の一覧を作る ----------
def collect(C, st):
    """全KW一覧の元になる表。1行1語（スペース違いも別の語。LMでは別の検索語のため）。取得元・起点・収集した段階"""
    R = load_raw(st); K = kwinfo_map(R)
    seeds = C['seeds']; seedtok = [(s, norm(s).split()) for s in seeds['KW']]
    rows = {}
    def add(w, src, org, stg):
        k = norm(w)
        if not k or k in rows: return
        rows[k] = dict(KW=re.sub(r'\s+', ' ', str(w)).strip(), key=k, 取得元=src, 起点KW=org, 段階=stg)
    for r, d in R['intent']:
        src = 'intent_finder' if r['段階'] == 'S2' else '取り直し'
        cand = [(s, t) for s, t in seedtok] if r['起点'] in ('', '全KW') else [(s, norm(s).split()) for s in split_terms(r['起点'])]
        for w in d:
            n = norm(w); hit = [s for s, t in cand if all(x in n or x.replace(' ', '') in key(w) for x in t)]
            org = max(hit, key=lambda s: len(key(s))) if hit else '（推定できず）'
            add(w, src, org, r['段階'])
    for r, d in R['intent0']:  # 下限0の2回目：下限10で出なかった語＝10未満（keyword_infoは取らない）
        for w in d: add(w, '10未満', r['起点'], r['段階'])
    for r, lst in R['tool']:
        for w in lst: add(w, f'他ツール（{r["起点"]}）', '', 'S3')
    for r, d in R['path']:
        for p in d:
            for w in p: add(w, '経路', r['起点'], 'S3')
    if '必須KW' in seeds.columns:   # 必須KWは検索数が下限より少なくても残す（intent_finderで返らないことがあるため）
        for w in seeds.loc[seeds['必須KW'].astype(str).str.strip() != '', 'KW']: add(w, 'シード（必須）', w, 'S2')
    df = pd.DataFrame(list(rows.values()))
    if df.empty: die('収集した語がありません（fetchで取得したか確認）')
    df['検索数'] = [vol(K.get(k)) for k in df['key']]
    df['取得済み'] = [k in K for k in df['key']]
    return df, R, K

# ---------- S2で渡すシード ----------
def cmd_seeds(conf, st):
    """A4：他のシードの語をすべて含むシードはintent_finderに渡さない（含む側の結果に必ず入るため）。
    自社は下限10、それ以外はcase.tsvの「intent下限」（既定20）で、100語ずつに分ける"""
    C = load_conf(conf); s = C['seeds'].copy()
    lo = int(C['case'].get('intent下限') or 20)
    tok = {w: set(norm(w).split()) for w in s['KW']}
    order = list(s['KW'])
    def covered(w):   # wの語をすべて含む別のシード（語の集合が同じなら先に書いた方を残す）
        return next((o for o in order if o != w and (tok[o] < tok[w] or (tok[o] == tok[w] and order.index(o) < order.index(w)))), None)
    s['含むシード'] = [covered(w) for w in s['KW']]
    use = s[s['含むシード'].isna()]
    out = {}
    for name, d, th in (('自社', use[use['区分'] == '自社'], 10), ('自社以外', use[use['区分'] != '自社'], lo)):
        ws = list(dict.fromkeys(d['KW']))
        out[name] = dict(volume_threshold=th, 呼び出し=[ws[i:i + 100] for i in range(0, len(ws), 100)])
    json.dump(out, open(os.path.join(st, 'intent_seeds.json'), 'w'), ensure_ascii=False, indent=1)
    L = [f'# S2で渡すシード（全{len(s)}語 → 渡す{len(use)}語）', '',
         f'- 自社：{sum(map(len, out["自社"]["呼び出し"]))}語（volume_threshold=10）',
         f'- 自社以外：{sum(map(len, out["自社以外"]["呼び出し"]))}語（volume_threshold={lo}）。呼び出し{len(out["自社以外"]["呼び出し"])}回', '',
         '## 渡さないシード（他のシードの語をすべて含む。必須KW・経路の起点の候補には残る）', '| KW | 含むシード |', '|---|---|']
    L += [f'| {w} | {o} |' for w, o in zip(s['KW'], s['含むシード']) if isinstance(o, str)]
    open(os.path.join(st, '確認_シード.md'), 'w').write('\n'.join(L) + '\n'); print('\n'.join(L))

def prefilter(C, df):
    """取得前の判定：収集した段階までに足したルールで判定"""
    out = []
    for _, r in df.iterrows():
        j = judge5(C, r['KW'], r['key'], upto=stage_no(r['段階']))
        out.append(j)
    df['判定5'] = out
    return df

def no_registry(st, df_db, df_ex):
    p = os.path.join(st, 'no.tsv')
    reg = pd.read_csv(p, sep='\t', dtype=str, keep_default_na=False) if os.path.exists(p) else pd.DataFrame(columns=['NO', 'key'])
    have = dict(zip(reg['key'], reg['NO']))
    def nxt(prefix):
        ns = [int(v[len(prefix):]) for v in reg['NO'] if v.startswith(prefix)]
        return max(ns) + 1 if ns else 1
    new = []
    for prefix, d in (('KW_', df_db), ('EX_', df_ex)):
        i = nxt(prefix)
        d = d.assign(_v=pd.to_numeric(d['検索数'], errors='coerce').fillna(-1)).sort_values(['_stg', '_v', 'KW'], ascending=[True, False, True])
        for k in d['key']:
            if k in have:
                if not have[k].startswith(prefix):  # 取得前に外した語を後で取得した等：新しい番号を振る
                    pass
                else: continue
            have[k] = f'{prefix}{i:05d}'; new.append((have[k], k)); i += 1
    if new:
        reg = pd.concat([reg[~reg['key'].isin([k for _, k in new])], pd.DataFrame(new, columns=['NO', 'key'])])
        reg.to_csv(p, sep='\t', index=False)
    return have

def req_keys(st):
    """keyword_infoを依頼済みの語（req_*.json）"""
    rd = os.path.join(st, 'raw'); out = set()
    if os.path.isdir(rd):
        for f in os.listdir(rd):
            if f.startswith('req_'): out |= {norm(w) for w in json.load(open(os.path.join(rd, f), encoding='utf-8'))}
    return out

def over_cap(st):
    p = os.path.join(st, 'over_cap.json')
    return set(json.load(open(p, encoding='utf-8'))) if os.path.exists(p) else set()

def todo(st, words, tag):
    for f in os.listdir(st):
        if f.startswith('todo_'): os.remove(os.path.join(st, f))
    files = []
    for i in range(0, len(words), 1000):
        fp = os.path.join(st, f'todo_{i // 1000 + 1:02d}.json')
        json.dump(words[i:i + 1000], open(fp, 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        files.append(os.path.basename(fp))
    return files

def ex_table(df, label, n=3):
    lines = []
    g = df.groupby(df['判定5'].map(lambda j: j[1]))
    for rule, d in sorted(g, key=lambda x: -len(x[1])):
        ex = '、'.join(f'{w}［{j[2]}］' for w, j in zip(d['KW'][:n], d['判定5'][:n]))
        lines.append(f'| {rule} | {len(d)} | {ex} |')
    return [f'| {label}のルール | 語数 | 例（当たった判定語） |', '|---|---|---|'] + lines

def cmd_s23(conf, st, stage):
    C = load_conf(conf); df, R, K = collect(C, st); df = prefilter(C, df)
    cur = df[df['段階'].map(stage_no) <= stage_no(stage)] if stage == 'S2' else df
    j = cur['判定5']
    ex = cur[j.map(lambda x: bool(x) and x[0] in ('対象外', '要確認→対象外')) & ~cur['取得済み']]
    pend = cur[j.map(lambda x: bool(x) and x[0] == '要確認')]
    need = cur[~cur['key'].isin(ex['key']) & ~cur['key'].isin(pend['key']) & ~cur['取得済み'] & (cur['取得元'] != '10未満')]
    capinfo = None
    lim = str(C['case'].get('検索数を取る上限', '')).strip()
    slim = sc('KWの上限（語）')   # 規模の設定：数なら case.tsv の上限と小さい方。「上限なし」は case.tsv のまま
    if isinstance(slim, int): lim = str(min(int(lim), slim) if lim else slim)
    if lim:  # 取得の上限：依頼済みの語数を差し引いた残りだけ依頼する。上限の例外区分（自社など）は上限を超えても依頼する
        lim = int(lim); done = req_keys(st)
        exc = set(split_terms(C['case'].get('上限の例外区分', '')))
        kb = pd.Series([('自社' if o else '競合' if c else 'カテゴリ') for o, c in (brand_of(C, k) for k in need['key'])], index=need.index)
        must = need[kb.isin(exc)]; rest = need[~kb.isin(exc)]
        room = max(lim - len(done), 0)
        take = pd.concat([must, rest.iloc[:room]]); over = rest.iloc[room:]
        prev = set(json.load(open(os.path.join(st, 'over_cap.json'), encoding='utf-8'))) if os.path.exists(os.path.join(st, 'over_cap.json')) else set()
        json.dump(sorted(prev | set(over['key'])), open(os.path.join(st, 'over_cap.json'), 'w', encoding='utf-8'), ensure_ascii=False)
        capinfo = (lim, len(done), len(must), len(take) - len(must), len(over), over['取得元'].value_counts().to_dict())
        if isinstance(slim, int): capinfo += (f'規模の設定「KWの上限（語）」{slim}語',)
        need = take
    files = todo(st, list(need['KW']), stage)
    L = [f'# 確認_{stage}（{C["case"].get("商材名", "")}）', '',
         f'- 収集した語（スペース違いも別の語）：{len(cur)}語（' + '・'.join(f'{k} {v}' for k, v in cur['取得元'].value_counts().items()) + '）',
         f'- 取得前に外す：{len(ex)}語／要確認：{len(pend)}語／keyword_info済み：{int(cur["取得済み"].sum())}語',
         f'- keyword_infoの依頼：{len(need)}語 → ' + ('、'.join(files) if files else 'なし'), '']
    if capinfo:
        lim, nd, nm, nt, no_, src = capinfo[:6]
        L += [f'## 検索数を取る上限：{lim:,}語（依頼済み {nd:,}語）' + (f'（{capinfo[6]}）' if len(capinfo) > 6 else ''),
              f'- 今回の依頼：例外区分 {nm:,}語＋上位から {nt:,}語。上限外（検索数を取らず語だけ残す）：{no_:,}語（' + '・'.join(f'{k} {v}' for k, v in src.items()) + '）', '']
    cap = int(C['case'].get('依頼の上限') or 5000)
    if len(need) > cap:
        # 判断材料：取得元の内訳と、依頼語によく出る語（カテゴリ語・商品語を除く）
        stopw = set(x for k_ in ('商品語', 'カテゴリ語') for x in str(C['case'].get(k_, '')).split('／') if x)
        tc = Counter(t for w in need['KW'] for t in set(norm(w).split()) if t not in stopw and len(t) > 1)
        L += [f'## ⚠ 依頼が上限（{cap:,}語）を超えています：{len(need):,}語',
              '- keyword_infoを取る前に、そのまま進めるか、⑤のルールを足して減らすかを決める。',
              '- 取得元の内訳：' + '・'.join(f'{k} {v}' for k, v in need['取得元'].value_counts().items()),
              '- 依頼語によく出る語（上位20。⑤の候補を探す手がかり）：' + '、'.join(f'{t}（{n}）' for t, n in tc.most_common(20)), '']
        print(f'STOP：依頼 {len(need)}語 > 上限 {cap}語。ユーザーに判断を求める')
    if stage == 'S2':
        un = cur[cur['起点KW'] == '（推定できず）']
        if len(un): L.append(f'- 起点を推定できない語：{len(un)}語（例：{"、".join(un["KW"][:5])}）')
    if len(ex): L += ex_table(ex, '外した語') + ['']
    if len(pend): L += ex_table(pend, '要確認', 5) + ['']
    if stage == 'S3':
        # 経路の整理
        P = paths_table(C, R)
        L.append(f'- 経路：{P["起点KW"].nunique()}起点・{len(P)}本。0件の起点：' + ('、'.join(s for s, d in zip([r["起点"] for r, _ in R["path"]], [d for _, d in R["path"]]) if not d) or 'なし'))
        L.append(f'- 経路の新出語：{int((df["取得元"] == "経路").sum())}語')
        # 起点の候補：区分ごとの検索数上位20（⑤を通過・keyword_info済み）
        v = df[df['判定5'].isna() & df['取得済み']].copy(); v['_v'] = pd.to_numeric(v['検索数'], errors='coerce')
        br = [brand_of(C, k) for k in v['key']]
        v['区分'] = ['自社' if o else '競合' if c_ else 'カテゴリ' for o, c_ in br]
        v['ブランド'] = [c_[0][1] if c_ and not o else '' for o, c_ in br]
        ps = {key(r['起点']) for r, _ in R['path']}
        L += ['', '## 経路の起点の候補（区分ごとの検索数上位20。○＝経路を取得済み）', '| 区分 | 順位 | KW | 検索数 | 競合ブランド | 取得済み |', '|---|---|---|---|---|---|']
        for kb in ['自社', '競合', 'カテゴリ']:
            d = v[v['区分'] == kb].sort_values(['_v', 'KW'], ascending=[False, True]).head(20)
            L += [f'| {kb} | {i} | {w} | {int(x) if x == x else ""} | {b} | {"○" if key(w) in ps else ""} |' for i, (w, x, b) in enumerate(zip(d['KW'], d['_v'], d['ブランド']), 1)]
        if kb: L.append('')
        plan, warn = start_plan(C, v)
        plan.to_csv(os.path.join(st, '起点案.tsv'), sep='\t', index=False)
        L += ['## 経路の起点の案（定義C1〜C5。競合は既定で起点にしない）', '| 区分 | 軸 | KW | 検索数 | まとめた語 | 理由 |', '|---|---|---|---|---|---|']
        L += [f'| {r.区分} | {r.軸} | {r.KW} | {int(r.検索数) if r.検索数 == r.検索数 and r.検索数 is not None else ""} | {r.まとめた語 or ""} | {r.理由} |' for r in plan.itertuples()]
        L += [f'- ⚠ {w}' for w in warn] + ['']
        npath = sc('経路の本数'); nst = len(plan)
        L.append(f'- 経路の本数（規模の設定）：{npath}本 → path_finder の limit は起点1語あたり {max(npath // max(nst, 1), 1)}（{npath}÷起点{nst}語）')
        sp = os.path.join(st, '規模で外した起点.tsv')
        if C.get('scale_out_start'):
            L.append('- 規模で外した起点の候補（「経路の起点の語数」を戻せば起点になる語）：' + '、'.join(C['scale_out_start']))
            pd.DataFrame({'KW': C['scale_out_start']}).to_csv(sp, sep='\t', index=False)
        elif os.path.exists(sp): os.remove(sp)
        L.append('')
        # 取り直し候補
        st_ = [norm(s).split() for s in C['seeds']['KW']]
        c = df[df['取得元'].isin(['経路']) | df['取得元'].str.startswith('他ツール')]
        c = c[c['判定5'].isna() & (pd.to_numeric(c['検索数'], errors='coerce') >= 100)]
        c = c[pd.Series([not any(all(t in norm(n) for t in s) for s in st_) for n in c['KW']], index=c.index, dtype=bool)]
        c = c.sort_values('検索数', ascending=False)
        L.append(f'- 起点外の語での取り直しの候補（検索数100以上・⑤を通過）：{len(c)}語' + ('：' + '、'.join(f'{w}（{int(v)}）' for w, v in zip(c['KW'][:15], c['検索数'][:15])) if len(c) else ''))
    open(os.path.join(st, f'確認_{stage}.md'), 'w').write('\n'.join(L) + '\n')
    print('\n'.join(L))

# ---------- 経路の起点の案（S3） ----------
AXES1 = ['中心', '悩み', '手段', '種類・成分', '選び方']   # 先に1語ずつ取る軸（この順）
def topic_key(C, w):
    """同じ話題の見分け：商品語（case.tsv）と空白を除いた語"""
    k = key(w)
    for p in sorted([key(x) for x in split_terms(C['case'].get('商品語', ''))], key=len, reverse=True):
        if p: k = k.replace(p, '')
    return k or key(w)

def start_plan(C, v):
    """v：⑤を通り検索数のある語（KW・key・区分・_v）。返り値：(案の表, 警告のリスト)
    C1 候補＝S2までに集めたカテゴリ語（intent_finder・他ツール・必須KW）で検索数が下限以上（下限＝case.tsvの「intent下限」、既定20）
    C2 軸＝その語が含むカテゴリのシードのうち最も長いものの軸（中心は話題が同じときだけ）。「手段の語」を含めば手段。どれも含まなければ未分類
    C3 同じ話題＝商品語と空白を除いて同じ。代表は検索数が最大（同数なら短い方→文字順）
    C4 選ぶ順＝AXES1の各軸の1位を先に取り、残りを中心・未分類以外の軸から検索数の多い順に足す（カテゴリの起点の数、既定9）
    C5 自社＝自社の語で検索数が最大の1語（case.tsvの「自社の起点」があればそれ）"""
    lo = int(C['case'].get('intent下限') or 20); n = int(C['case'].get('起点の数') or 9)
    sn = sc('経路の起点の語数')
    if any(k == '経路の起点の語数' for k, _, _ in sc_changed()): n = min(n, sn)   # 規模の設定が標準と違うときだけ、case.tsv の数と小さい方
    shudan = [key(x) for x in split_terms(C['case'].get('手段の語', ''))]
    s = C['seeds']; s = s[s['区分'] == 'カテゴリ']
    sk = sorted([(topic_key(C, w), a) for w, a in zip(s['KW'], s['軸']) if a], key=lambda x: (-len(x[0]), x[0]))
    def axis(w):
        k = key(w)
        if any(x and x in k for x in shudan): return '手段'
        t = topic_key(C, w)
        for x, a in sk:   # 中心は話題が同じときだけ（中心の語は短く、多くの語に含まれるため）
            if x and (x == t if a == '中心' else x in t): return a
        return '未分類'
    pool = v['取得元'].isin(['intent_finder', 'シード（必須）']) | v['取得元'].str.startswith('他ツール') if '取得元' in v.columns else True
    c = v[pool & (v['区分'] == 'カテゴリ') & (v['_v'] >= lo)].copy()   # 経路・取り直しの語は候補にしない（起点を選ぶのは経路を取る前）
    c['話題'] = [topic_key(C, w) for w in c['KW']]
    c = c.assign(_l=c['KW'].map(lambda w: len(key(w)))).sort_values(['_v', '_l', 'KW'], ascending=[False, True, True])
    rep = c.drop_duplicates('話題').copy()
    same = c.groupby('話題')['KW'].apply(lambda x: '／'.join(x.iloc[1:6])).to_dict()
    rep['軸'] = [axis(w) for w in rep['KW']]; rep['まとめた語'] = rep['話題'].map(same)
    pick, why = [], {}
    for a in AXES1:
        d = rep[(rep['軸'] == a) & ~rep['KW'].isin(pick)]
        if len(d): pick.append(d['KW'].iloc[0]); why[d['KW'].iloc[0]] = f'{a}の1位'
    for w, a in zip(rep['KW'], rep['軸']):   # 中心の軸は1語だけ（中心の語どうしは同じカテゴリの言い換えのため）。未分類は足さない（軸の検査ができないため）
        if len(pick) >= n: break
        if w not in pick and a not in ('中心', '未分類'): pick.append(w); why[w] = '検索数の順'
    out = rep[rep['KW'].isin(pick)].copy(); out['理由'] = out['KW'].map(why); out['区分'] = 'カテゴリ'
    if n < int(C['case'].get('起点の数') or 9):   # 規模で外した起点の候補（数を戻せば入る語）
        full = int(C['case'].get('起点の数') or 9); more = []
        for w, a in zip(rep['KW'], rep['軸']):
            if len(pick) + len(more) >= full: break
            if w not in pick and a not in ('中心', '未分類'): more.append(w)
        C['scale_out_start'] = more
    own = C['case'].get('自社の起点', '').strip()
    o = v[v['区分'] == '自社'].sort_values(['_v', 'KW'], ascending=[False, True])
    if own: o = v[v['key'] == norm(own)] if (v['key'] == norm(own)).any() else pd.DataFrame([dict(KW=own, _v=None)])
    if len(o): out = pd.concat([out, pd.DataFrame([dict(区分='自社', KW=o['KW'].iloc[0], _v=o['_v'].iloc[0], 軸='', 理由='自社の起点' if own else '自社で検索数が最大', まとめた語='')])])
    warn = [f'{a}の軸に候補がない' for a in AXES1 if not (rep['軸'] == a).any()]
    lowest = out[out['区分'] == 'カテゴリ']['_v'].min()
    big = rep[(rep['軸'] == '未分類') & (rep['_v'] >= lowest)]['KW'].tolist() if len(out) else []
    if big: warn.append(f'起点に入る検索数なのに軸が未分類の話題 {len(big)}件：{"、".join(big[:8])}（中心の言い換えならそのまま。別の軸ならシードに足して軸を書く）')
    return out[['区分', '軸', 'KW', '_v', 'まとめた語', '理由']].rename(columns={'_v': '検索数'}), warn

# ---------- 経路 ----------
def seed_kubun(C, w):
    s = C['seeds']; m = s[s['KW'].map(key) == key(w)]
    if len(m): return m['区分'].iloc[0]
    o, c = brand_of(C, key(w))
    return '自社' if o else '競合' if c else 'カテゴリ'

def paths_table(C, R):
    rows = []
    for r, d in R['path']:
        kb = seed_kubun(C, r['起点'])
        for i, p in enumerate(d, 1):
            ow = any(brand_of(C, key(w))[0] for w in p); cw = any(brand_of(C, key(w))[1] for w in p)
            b = '自社・他社含む' if ow and cw else '自社のみ' if ow else '他社のみ' if cw else 'なし'
            rows.append(dict(起点KW=r['起点'], 起点区分=kb, 経路No=i, ブランド=b, steps=[norm(w) for w in p]))
    return pd.DataFrame(rows, columns=['起点KW', '起点区分', '経路No', 'ブランド', 'steps'])

def position_info(C, P, keys, skip=frozenset()):
    """skip＝⑤対象外・取得前に外した語。直前・次の語には数えない。経路との照合はスペースを無視する"""
    skip = frozenset(key(x) for x in skip)
    pos = defaultdict(set); cnt = Counter(); prv = defaultdict(Counter); nxt = defaultdict(Counter); prv_all = defaultdict(Counter); nxt_all = defaultdict(Counter)
    for _, r in P.iterrows():
        ks = [key(w) for w in r['steps']]
        isown = [bool(brand_of(C, k)[0]) for k in ks]; iscomp = [bool(brand_of(C, k)[1]) and not isown[i] for i, k in enumerate(ks)]
        for k in set(ks): cnt[k] += 1
        for i, k in enumerate(ks):
            for j, k2 in enumerate(ks):
                if k2 == k: continue
                if isown[j]:
                    pos[k].add('自社直前' if j == i + 1 else '自社の前' if j > i else '自社の後')
                if iscomp[j] and not iscomp[i]:
                    pos[k].add('競合の直前' if j == i + 1 else '競合の前' if j > i else '競合の後ろ')
            for P_, N_ in ((prv, nxt), (prv_all, nxt_all)) if r['起点区分'] == 'カテゴリ' else ((prv_all, nxt_all),):
                if i > 0 and ks[i - 1] != k and ks[i - 1] not in skip: P_[k][r['steps'][i - 1]] += 1
                if i + 1 < len(ks) and ks[i + 1] != k and ks[i + 1] not in skip: N_[k][r['steps'][i + 1]] += 1
    top = lambda c: ' / '.join(f'{w}（{n}）' for w, n in sorted(c.items(), key=lambda x: (-x[1], x[0]))[:3]) or None
    out = {}
    for k0 in keys:
        k = key(k0)
        p = [x for x in POS if x in pos[k]]
        # カテゴリ起点の経路を主にし、そこに出ない語だけ全経路で数える
        out[k0] = (' / '.join(p) if p else '該当なし', top(prv[k] or prv_all[k]), top(nxt[k] or nxt_all[k]), cnt[k])
    return out

# ---------- フラグ ----------
def flags(C, st):
    df, R, K = collect(C, st); df = prefilter(C, df)
    pre = df['判定5'].map(lambda x: bool(x) and x[0] in ('対象外', '要確認→対象外'))
    ex = df[pre & ~df['取得済み']].copy()
    db = df[~df['key'].isin(ex['key'])].copy()
    keep10 = C['case'].get('10未満を残す', 'はい') == 'はい'
    if not keep10: db = db[db['取得済み']]
    db['_stg'] = db['段階'].map(stage_no); ex['_stg'] = ex['段階'].map(stage_no)
    NO = no_registry(st, db, ex)
    db['NO'] = db['key'].map(NO); ex['NO'] = ex['key'].map(NO)
    db = db.sort_values('NO').reset_index(drop=True)
    # ⑤（全ルール）
    db['判定5'] = [judge5(C, n, k) for n, k in zip(db['KW'], db['key'])]
    pend = db[db['判定5'].map(lambda x: bool(x) and x[0] == '要確認')]
    out5 = db['判定5'].map(lambda x: bool(x) and x[0] in ('対象外', '要確認→対象外'))
    db['⑤ 対象外'] = out5.map(lambda b: '対象外' if b else None)
    db['⑤ 理由'] = [None if not o else (j[1] + ('（要確認→ユーザー判断で除外）' if j[0] == '要確認→対象外' else '')) for o, j in zip(out5, db['判定5'])]
    # 区分・競合ブランド
    br = [brand_of(C, k) for k in db['key']]
    db['区分'] = ['自社' if o else '競合' if c else 'カテゴリ' for o, c in br]
    db['競合ブランド'] = ['／'.join(dict.fromkeys(n for _, n in c)) or None if not o else None for o, c in br]
    # ①-a
    A, Aw = [], []
    for (o, c), n, k, x in zip(br, db['KW'], db['key'], out5):
        if x: A.append(None); Aw.append(None); continue
        s = strip_brands(C, n)
        hascat = bool(first_hit(C['cat'], n, k)); hasb = bool(o or c)
        hits = []
        for p in PRIO:
            if p == '確かめたい' and not (hascat or hasb): continue
            if p == '利用中' and not hasb: continue
            t = first_hit(C['P'][p], s, key(s))
            if t: hits.append((p, t))
        got = hits[0] if hits else None
        for p, t in hits[1:]:  # 優先順の上の判定語を含む長い判定語なら、そちらを使う（例：解約できない＞解約）
            if got and key(got[1]) in key(t) and len(key(t)) > len(key(got[1])): got = (p, t)
        if not got:
            if hasb: got = ('買いたい', 'ブランド名のみ')
            # 判定語がないとき（2026.12.02）：目的語を含めば解決したい（商品語より優先）。商品語だけの語は比べたい。商品語＋判定語でない語は知りたい
            elif first_hit(C['goal'], n, k): got = ('解決したい', '（商材の目的語）' + first_hit(C['goal'], n, k))
            elif first_hit(C['prod'], n, k): got = ('比べたい', '商品カテゴリ語のみ') if prod_only(C, n) else ('知りたい', PROD_NOJ)
            else: got = ('知りたい', '（判定語なし）')
        m = C['M'].get(k, C['Mk'].get(key(k)))
        if m is not None and m['目的']: got = (m['目的'], '（個別判定）' + (m['理由'] or ''))
        A.append(got[0]); Aw.append(got[1])
    db['①-a 目的'] = A; db['①-a 根拠語'] = Aw
    # ①-b
    for g in ['悩み', '属性・状況', 'こだわり条件', NARROW]: db['①-b ' + g] = None
    tagcnt = Counter()
    for i, (n, x) in enumerate(zip(db['KW'], out5)):
        if x: continue
        s = strip_own(C, n)
        got = defaultdict(list)
        for T, sp in tag_hits(C, s):
            if T['タグ'] not in got[T['区分']]: got[T['区分']].append(T['タグ']); tagcnt[T['タグ']] += 1
        for g, v in got.items(): db.at[i, '①-b ' + g] = '／'.join(v)
    # ④
    P = paths_table(C, R)
    PI = position_info(C, P, db['key'], frozenset(db.loc[out5, 'key']) | frozenset(ex['key']))
    db['④ 位置情報'] = [None if x else PI[k][0] for k, x in zip(db['key'], out5)]
    db['直前に検索される語（上位3）'] = [PI[k][1] for k in db['key']]
    db['次に検索される語（上位3）'] = [PI[k][2] for k in db['key']]
    db['経路本数'] = [PI[k][3] for k in db['key']]
    # ②
    J, Jw = [], []
    for (o, c), a, n, k, x, nay, pos, np_ in zip(br, db['①-a 目的'], db['KW'], db['key'], out5, db['①-b 悩み'], db['④ 位置情報'], db['経路本数']):
        if x: J.append(None); Jw.append(None); continue
        hascat = bool(first_hit(C['cat'], n, k))
        if a == '利用中': r = ('利用・継続', '利用中' if o else '利用中（競合）')
        elif o: r = ('比較検討', a) if a in ('比べたい', '確かめたい') else ('購入', '指名語')
        elif c: r = ('比較検討', '競合語')
        elif a in ('買いたい', '試したい') and hascat: r = ('購入', a)
        elif a in ('比べたい', '確かめたい'): r = ('比較検討', a)
        elif nay and not hascat: r = ('課題認知', '悩みの語のみ')
        elif hascat and a in ('知りたい', '解決したい'): r = ('情報探索', 'カテゴリ語＋' + a)
        else:
            ps = [] if pos == '該当なし' else pos.split(' / ')
            if np_ == 0: r = ('情報探索', '未確定→経路なし')
            elif ps and all(p in ('自社の後', '競合の後ろ') for p in ps): r = ('比較検討', '未確定→④ブランドの後')
            elif not ps: r = ('情報探索', '未確定→④前後なし')
            else: r = ('情報探索', '未確定→④' + ps[0])
        m = C['M'].get(k, C['Mk'].get(key(k)))
        if m is not None and m['ジャーニー']: r = (m['ジャーニー'], '（個別判定）' + (m['理由'] or ''))
        J.append(r[0]); Jw.append(r[1])
    db['② ジャーニー'] = J; db['② 根拠'] = Jw
    # ③
    v = pd.to_numeric(db['検索数'], errors='coerce')
    catonly = (db['①-a 根拠語'] == '商品カテゴリ語のみ')
    base = v[catonly].max() if catonly.any() else None
    db['③ キャンペーン区分'] = [None if x else '指名' if o else '競合' if c else ('一般単体' if base and co and vv >= base * 0.5 else 'その他一般')
                          for (o, c), x, co, vv in zip(br, out5, catonly, v)]
    for i, (k, x) in enumerate(zip(db['key'], out5)):   # 個別判定（manual.tsv のキャンペーン区分）
        m = C['M'].get(k, C['Mk'].get(key(k)))
        if not x and m is not None and m['キャンペーン区分']: db.at[i, '③ キャンペーン区分'] = m['キャンペーン区分']
    # 商品に関わる検索（購買セグメント・選び方のタイプの規模の分母）：商品カテゴリ・商品の種類・形状・ブランドの語を含む、またはジャーニーが比較検討・購入
    db['商品に関わる検索'] = [None if x else ('○' if (o or c or first_hit(C['prodrel'], n, k) or j in ('比較検討', '購入')) else None)
                         for (o, c), x, n, k, j in zip(br, out5, db['KW'], db['key'], db['② ジャーニー'])]
    return dict(df=df, db=db, ex=ex, pend=pend, R=R, K=K, P=P, tagcnt=tagcnt, NO=NO)

def vsum(s): return int(pd.to_numeric(s, errors='coerce').fillna(0).sum())

def mdtab(rows, head):
    return ['| ' + ' | '.join(head) + ' |', '|' + '---|' * len(head)] + ['| ' + ' | '.join(map(str, r)) + ' |' for r in rows]

def cmd_flags(conf, st):
    C = load_conf(conf); F = flags(C, st); db = F['db']
    v = pd.to_numeric(db['検索数'], errors='coerce').fillna(0)
    valid = db['⑤ 対象外'].isna() & ~db['key'].isin(F['pend']['key'])
    vt = v[valid].sum()
    top = lambda d, n=5: '、'.join(d.assign(_v=pd.to_numeric(d['検索数'], errors='coerce')).sort_values('_v', ascending=False)['KW'][:n]) if len(d) else ''
    # S4
    L = [f'# 確認_S4（⑤）', '', f'- 基本DB {len(db)}語：対象内 {int(valid.sum())}・⑤対象外 {int(db["⑤ 対象外"].notna().sum())}・要確認 {len(F["pend"])}。取得前に外した語 {len(F["ex"])}', '']
    rows = []
    for r in C['R']:
        d = db[db['判定5'].map(lambda j: bool(j) and j[1] == r['ルール'])]
        d = d.assign(_v=v.reindex(d.index)).sort_values('_v', ascending=False)
        ex = '、'.join(f'{w}［{j[2]}］' for w, j in zip(d['KW'][:5], d['判定5'][:5]))
        rows.append((r['判定'], r['ルール'], len(d), vsum(d['検索数']), ex))
    L += mdtab(rows, ['判定', 'ルール', '語数', '検索数', '上位（当たった判定語）']) + ['']
    lk = db[valid & pd.Series([bool(first_hit(C['leak'], n, k)) for n, k in zip(db['KW'], db['key'])], index=db.index)]
    L.append(f'- 漏れの点検（有効のまま、点検語を含む語）：{len(lk)}語・検索数{vsum(lk["検索数"])}。上位：{top(lk, 10)}')
    open(os.path.join(st, '確認_S4.md'), 'w').write('\n'.join(L) + '\n')
    # S5
    M = ['# 確認_S5（①-a・①-b）', '']
    rows = [(p, int((db['①-a 目的'] == p).sum()), vsum(db.loc[db['①-a 目的'] == p, '検索数']), top(db[db['①-a 目的'] == p])) for p in PRIO]
    M += mdtab(rows, ['①-a', '語数', '検索数', '上位']) + ['']
    M.append('- 判定語なし（知りたい）：' + str(int((db['①-a 根拠語'] == '（判定語なし）').sum())) + '語。上位：' + top(db[db['①-a 根拠語'] == '（判定語なし）'], 10))
    M.append('- 商品語＋判定語なし（知りたい）：' + str(int((db['①-a 根拠語'] == PROD_NOJ).sum())) + '語。上位：' + top(db[db['①-a 根拠語'] == PROD_NOJ], 10))
    # タグの出どころ：カテゴリ辞書（dictionary-jp）から書き出したタグは確認済みなので、案件で足したタグと分けて見せる（2026.12.04）
    stg = dict(zip(C['tags']['タグ'], C['tags']['追加した段階'])) if '追加した段階' in C['tags'].columns else {}
    fromdict = [t for t in C['T'] if str(stg.get(t['タグ'], '')).startswith('辞書')]
    if fromdict:
        z = [t['タグ'] for t in fromdict if F['tagcnt'][t['タグ']] == 0]
        M.append(f'- カテゴリ辞書から来たタグ：{len(fromdict)}（確認済み。該当0は{len(z)}：' + ('、'.join(z) or 'なし') + '）')
        M.append('- 案件で足したタグ：' + ('、'.join(f"{t['タグ']}（{F['tagcnt'][t['タグ']]}語）" for t in C['T'] if t not in fromdict and t['区分'] != NARROW) or 'なし'))
    M.append('- 該当0のタグ' + ('（案件で足したもの）' if fromdict else '') + '：' + ('、'.join(t['タグ'] for t in C['T'] if F['tagcnt'][t['タグ']] == 0 and t not in fromdict) or 'なし'))
    blank = db[valid & db[['①-b 悩み', '①-b 属性・状況', '①-b こだわり条件']].isna().all(axis=1)]
    rows = []
    for p in PRIO:
        d = blank[blank['①-a 目的'] == p]; s = vsum(d['検索数'])
        rows.append((p, len(d), s, f'{s / vt:.0%}' if vt else '-', ('★' if vt and s / vt >= 0.2 else '') + top(d)))
    M += ['', '①-bが空欄の語（★＝有効な検索数の20%以上）'] + mdtab(rows, ['①-a', '語数', '検索数', '割合', '代表語'])
    open(os.path.join(st, '確認_S5.md'), 'w').write('\n'.join(M) + '\n')
    # S6
    N = ['# 確認_S6（④②③）', '']
    for col in ['② ジャーニー', '③ キャンペーン区分']:
        g = db[valid].groupby(col)
        N += mdtab([(k, len(d), vsum(d['検索数']), top(d)) for k, d in g], [col, '語数', '検索数', '上位']) + ['']
    pc = Counter(p for s in db.loc[valid, '④ 位置情報'] for p in str(s).split(' / '))
    N.append('- ④：' + '、'.join(f'{k} {pc[k]}' for k in POS + ['該当なし']))
    N.append('- ②の根拠（未確定の内訳）：' + '、'.join(f'{k} {v}' for k, v in db.loc[valid, '② 根拠'].value_counts().items() if str(k).startswith('未確定')))
    open(os.path.join(st, '確認_S6.md'), 'w').write('\n'.join(N) + '\n')
    print('\n'.join(L + [''] + M + [''] + N))
    if len(F['pend']): print(f'\n※ 要確認が{len(F["pend"])}語あります。rules.tsvの判定を「要確認→対象外」か「要確認→有効」に直してから build する')

# ---------- 書き出し ----------
def cmd_build(conf, st, out):
    C = load_conf(conf); F = flags(C, st); db = F['db']; K = F['K']
    if len(F['pend']): die(f'要確認が{len(F["pend"])}語残っています（flagsの表を見て rules.tsv を直す）')
    req = set()
    for f in os.listdir(os.path.join(st, 'raw')):
        if f.startswith('req_'): req |= {norm(w) for w in json.load(open(os.path.join(st, 'raw', f), encoding='utf-8'))}
    oc = over_cap(st) - set(K)
    miss = db[~db['key'].isin(K) & ~db['key'].isin(req) & (db['取得元'] != '10未満') & ~db['key'].isin(oc)]
    vmin = None
    if oc:  # 上限外の語の目安：検索数を取ったintent_finderの語の最小値（intent_finderは検索数の多い順に返すため、上限外の語はこれ未満）
        exc = set(split_terms(C['case'].get('上限の例外区分', '')))  # 例外区分（自社など）は上位からではなく取ったので目安から除く
        vs = [vol(K.get(k)) for k, s_, b_ in zip(db['key'], db['取得元'], db['区分']) if k in K and s_ in ('intent_finder', '取り直し') and b_ not in exc]
        vs = [v for v in vs if v]
        vmin = min(vs) if vs else None
    def vlabel(k, src):
        if k in oc: return (f'{vmin}未満（上限外）' if vmin and src in ('intent_finder', '取り直し') else '未取得（上限外）')
        return '10未満'
    if len(miss) and '--force' not in sys.argv:
        die(f'keyword_infoを依頼していない語が{len(miss)}語あります（例：{"、".join(miss["KW"][:5])}）。s2／s3が出したtodoを取得し、fetchの起点にtodoのファイル名を書く。検索数10未満として進めるなら --force')
    import xlsxwriter
    wb = xlsxwriter.Workbook(out, {'strings_to_numbers': False, 'strings_to_formulas': False})
    H = wb.add_format({'bold': True, 'bg_color': '#DDEBF7', 'border': 1, 'text_wrap': True, 'valign': 'top'})
    PCT = wb.add_format({'num_format': '0%'})
    def sheet(name, df, widths=None, fmts=None):
        ws = wb.add_worksheet(name)
        for j, c in enumerate(df.columns): ws.write(0, j, c, H)
        for i, row in enumerate(df.itertuples(index=False), 1):
            for j, x in enumerate(row):
                if x is None or (isinstance(x, float) and pd.isna(x)): continue
                if isinstance(x, tuple): ws.write_formula(i, j, x[0], None, x[1])
                elif fmts and df.columns[j] in fmts: ws.write(i, j, x, fmts[df.columns[j]])
                else: ws.write(i, j, x)
        ws.freeze_panes(1, 0); ws.autofilter(0, 0, len(df), max(len(df.columns) - 1, 0))
        for j, c in enumerate(df.columns): ws.set_column(j, j, (widths or {}).get(c, 14))
        return ws
    n = len(db); NOref = lambda r: (f'=IFERROR(INDEX(基本DB!$A$2:$A${n + 1},MATCH(B{r},基本DB!$B$2:$B${n + 1},0)),"")', None)
    am = lambda k, f: (K.get(k) or {}).get('ads_metrics', {}).get(f)
    out_db = pd.DataFrame({
        'NO': db['NO'], 'KW': db['KW'], '区分': db['区分'], '競合ブランド': db['競合ブランド'],
        '検索数（直近3ヶ月平均）': [am(k, 'volume_avg') if k in K else vlabel(k, s_) for k, s_ in zip(db['key'], db['取得元'])],
        '年間': [am(k, 'volume_total') for k in db['key']], 'トレンド': [am(k, 'volume_trend') for k in db['key']],
        '競合度': [am(k, 'competition') for k in db['key']], 'CPC（USD）': [am(k, 'cpc') for k in db['key']]})
    for c in ['①-a 目的', '①-a 根拠語', '①-b 悩み', '①-b 属性・状況', '①-b こだわり条件', '② ジャーニー', '② 根拠', '③ キャンペーン区分', '④ 位置情報',
              '直前に検索される語（上位3）', '次に検索される語（上位3）', '経路本数', '⑤ 対象外', '⑤ 理由', '①-b ' + NARROW, '商品に関わる検索']:   # 版2で足した2列は末尾（前の版の列の位置を変えない）
        out_db[c] = db[c].values
    sheet('基本DB', out_db, {'KW': 30, '直前に検索される語（上位3）': 40, '次に検索される語（上位3）': 40, '⑤ 理由': 30}, {'トレンド': PCT})
    # 基本情報
    info = C['info'].copy()
    cnt = (f'{n}語（' + '・'.join(f'{k} {v}' for k, v in db['取得元'].map(lambda s: '他ツール' if s.startswith('他ツール') else s).value_counts().items()) +
           f'）。対象内 {int(db["⑤ 対象外"].isna().sum())}・⑤対象外 {int(db["⑤ 対象外"].notna().sum())}。取得前に外した語 {len(F["ex"])}（全KW一覧）')
    info = pd.concat([info, pd.DataFrame([dict(分類='件数', 項目='基本DBの語数', 内容=cnt, 確定した段階='S6')])])
    chg = sc_changed()
    if chg:   # 規模の設定が標準と違うときだけ書く（標準なら前の版と同じ出力）
        info = pd.concat([info, pd.DataFrame([dict(分類='規模の設定', 項目=f'規模の設定（{scale.preset(CASE) if CASE else "標準"}）',
                                                  内容='／'.join(f'{k}＝{v}（{src}）' for k, v, src in chg) + '。外したものは「規模で外したもの」シート', 確定した段階='S6')])])
    sheet('基本情報', info, {'項目': 22, '内容': 90})
    # ブランド辞書
    b = C['brands'].copy(); mx, mv = [], []
    vv = pd.to_numeric(out_db['検索数（直近3ヶ月平均）'], errors='coerce')
    for _, r in b.iterrows():
        vs = [key(x) for x in split_terms(r['表記ゆれ'])] + [key(re.sub(r'（.*?）', '', r['名称']))]
        m = db['key'].map(lambda k: any(v and v in k.replace(' ', '') for v in vs)) & vv.notna()
        if m.any(): i = vv[m].idxmax(); mx.append(db.at[i, 'KW']); mv.append(int(vv[i]))
        else: mx.append(None); mv.append(None)
    for c in ['競合の種別', '備考']:
        if c not in b.columns: b[c] = ''
    b = b[['区分', '名称', '種類', '表記ゆれ', '競合の種別']].assign(最大語=mx, 最大語の検索数=mv, 備考=b['備考'])
    sheet('ブランド辞書', b.replace('', None), {'名称': 26, '表記ゆれ': 30, '備考': 30})
    s = C['seeds'].copy()
    for c in ['必須KW', '経路の起点', '備考']:
        if c not in s.columns: s[c] = ''
    ps = set(key(r['起点']) for r, _ in F['R']['path'])
    s['経路の起点'] = ['○' if key(w) in ps else x for w, x in zip(s['KW'], s['経路の起点'])]
    sheet('シードKW', s[['区分', '軸', 'KW', '必須KW', '経路の起点', '備考']].replace('', None), {'KW': 26, '備考': 40})
    # KW_RAW
    desc = pd.read_csv(os.path.join(HERE, 'kwraw_desc.tsv'), sep='\t', dtype=str, keep_default_na=False)
    jp = dict(zip(desc['元の項目名'], desc['日本語の見出し']))
    months = sorted({m['month'] for k in db['key'] if k in K for m in K[k].get('monthly_volume', [])})
    rows = []; cols = None
    for i, k in enumerate(db['key']):
        x = K.get(k)
        if not x: continue
        r = {'NO': (NOref(len(rows) + 2)[0], db.at[i, 'NO']), 'KW': db.at[i, 'KW']}
        mv_ = {m['month']: m.get('total') for m in x.get('monthly_volume', [])}
        for m in months: r[f'検索数_{m}'] = mv_.get(m)
        for f in ['g_volume', 'unique_keyword']: r[f] = x.get(f)
        for grp in ['ads_metrics', 'intents', 'features']:
            for f, val in (x.get(grp) or {}).items():
                if grp == 'features' and f in ('json', 'keyword'): continue  # 内部のURLと重複のKW
                r[f] = '／'.join(map(str, val)) if isinstance(val, list) else val
        for f in ['search_query', 'index_keywords']:
            val = x.get(f); r[f] = '／'.join(val) if isinstance(val, list) else val
        r['r_keyword'] = (x.get('rep_info') or {}).get('r_keyword')
        val = x.get('candidate_keywords'); r['candidate_keywords'] = '／'.join(val) if isinstance(val, list) else val
        rows.append(r)
    kr = pd.DataFrame(rows)
    rawcols = [c for c in kr.columns if c not in ('NO', 'KW') and not c.startswith('検索数_')]
    kr = kr.rename(columns={c: jp.get(c, c) for c in rawcols})
    sheet('KW_RAW', kr, {'KW': 30})
    # 経路_RAW
    P = F['P']; mxs = max([len(s) for s in P['steps']] or [1])
    pr = pd.DataFrame({'起点NO': [NOref(i + 2) for i in range(len(P))], '起点KW': P['起点KW'], '起点区分': P['起点区分'], '経路No': P['経路No'], 'ブランド': P['ブランド']})
    pr['起点NO'] = [(f'=IFERROR(INDEX(基本DB!$A$2:$A${n + 1},MATCH(B{i + 2},基本DB!$B$2:$B${n + 1},0)),"")', F['NO'].get(norm(w), '')) for i, w in enumerate(P['起点KW'])]
    for j in range(mxs): pr[f'ステップ{j + 1}'] = [s[j] if j < len(s) else None for s in P['steps']]
    sheet('経路_RAW', pr, {'起点KW': 22})
    # KW分類表・対象外ルール
    t = C['tags'][['区分', 'タグ', '判定語']].copy(); t['該当KW数'] = [F['tagcnt'][x] for x in t['タグ']]
    t['追加した段階'] = C['tags']['追加した段階'] if '追加した段階' in C['tags'].columns else 'S5'
    sheet('KW分類表', t, {'判定語': 60})
    rr = C['rules'][['判定', 'ルール', '判定語', '例外', '追加した段階']].copy()
    if (C['rules']['かつ'] != '').any(): rr.insert(3, 'かつ（どれかを含む）', C['rules']['かつ'])
    allj = pd.concat([db['判定5'], F['ex']['判定5']])
    rr['該当KW数'] = [int(sum(1 for j in allj if j and j[1] == r)) for r in rr['ルール']]
    sheet('対象外ルール', rr.replace('', None), {'ルール': 30, '判定語': 60, '例外': 30})
    # 全KW一覧
    st5 = {}
    for _, r in db.iterrows(): st5[r['key']] = ('対象外（⑤）', r['⑤ 理由'], 'S4') if r['⑤ 対象外'] else ('有効', None, 'S4')
    for _, r in F['ex'].iterrows(): st5[r['key']] = ('除外（取得前）', r['判定5'][1], r['段階'])
    al = pd.concat([db, F['ex']]); al = al.assign(_o=al['NO'].str.startswith('EX_')).sort_values(['_o', 'NO'])
    sheet('全KW一覧', pd.DataFrame({'NO': al['NO'], 'KW': al['KW'], '取得元': al['取得元'], '起点KW': al['起点KW'].replace('', None),
                                 '状態': [st5[k][0] for k in al['key']], '理由': [st5[k][1] for k in al['key']], '判定した段階': [st5[k][2] for k in al['key']]}), {'KW': 30, '理由': 30})
    # KW_RAW説明
    d = desc.set_index('日本語の見出し')
    rows = [('NO', '', '', '基本DBの同じKWのNO（INDEX/MATCHの数式で参照）', ''), ('KW', 'keyword', '', 'keyword_infoに渡したKW', '')]
    if months: rows.append((f'検索数_{months[0]}〜検索数_{months[-1]}', 'monthly_volume[].total', 'monthly_volume', f'月別検索数（1列1か月。{len(months)}か月）', ''))
    for c in rawcols:
        h = jp.get(c, c)
        if h in d.index: rows.append((h, c, d.at[h, '階層'], d.at[h, '説明'], ''))
        else: rows.append((h, c, '', '（項目名のみ。説明なし）', ''))
    kd = pd.DataFrame(rows, columns=['日本語の見出し', '元の項目名', '階層', '説明', '例']); kd.insert(0, '列', range(1, len(kd) + 1))
    sheet('KW_RAW説明', kd.replace('', None), {'説明': 60})
    if chg:   # 規模で外したもの（あとで足せるように）：上限外の語（検索数を取らなかった）と、外した経路の起点の候補
        rows = [('KWの上限（語）', r['KW'], r['取得元'], '検索数を取らず語だけ残した（基本DBの検索数は「上限外」）') for _, r in db[db['key'].isin(oc)].iterrows()]
        sp = os.path.join(st, '規模で外した起点.tsv')
        if os.path.exists(sp):
            rows += [('経路の起点の語数', w, '起点の候補', '経路を取らなかった（起点の数を戻せば起点の案に入る）') for w in pd.read_csv(sp, sep='\t', dtype=str)['KW']]
        sheet('規模で外したもの', pd.DataFrame(rows, columns=['項目', 'KW', '取得元', '扱い']), {'KW': 30, '扱い': 50})
    wb.close()
    print(f'書き出し: {out}（基本DB {n}語・KW_RAW {len(kr)}行・経路_RAW {len(P)}本・全KW一覧 {len(al)}語）')

# ---------- 完成した基本DBの直し（apply） ----------
FIX = [('⑤ 対象外', '判定'), ('①-a 目的', '目的'), ('② ジャーニー', 'ジャーニー'), ('③ キャンペーン区分', 'キャンペーン区分')]   # 取り込む列（基本DBの列, manual.tsv の列）
INFO_COLS = ['①-a 根拠語', '①-b 悩み', '①-b 属性・状況', '①-b こだわり条件', '② 根拠', '⑤ 理由', '①-b ' + NARROW, '商品に関わる検索']   # 取り込まない列（違いは知らせるだけ）

def cell(x):
    if x is None or (isinstance(x, float) and pd.isna(x)): return ''
    return str(x).strip()

def cmd_apply(conf, st, xlsx, check=False):
    """完成した基本DB（Excel）で直した値を manual.tsv に取り込む。今の設定で flags した値と比べ、違う語だけを個別判定にする"""
    if not os.path.exists(xlsx): die(f'直した基本DBがありません：{xlsx}')
    try: E = pd.read_excel(xlsx, sheet_name='基本DB', dtype=str)
    except ValueError: die(f'「基本DB」シートがありません：{xlsx}')
    for c in ['KW'] + [c for c, _ in FIX]:
        if c not in E.columns: die(f'基本DBシートに列「{c}」がありません（列名は変えずに値だけ直す）')
    C = load_conf(conf); db = flags(C, st)['db']
    cur = {norm(r['KW']): r for _, r in db.iterrows()}
    ch, warn, info, errs = [], [], Counter(), []
    allowed = {'判定': ('対象外', ''), '目的': PRIO, 'ジャーニー': JOURNEY, 'キャンペーン区分': CAMP}
    for _, e in E.iterrows():
        w = cell(e['KW'])
        if not w: continue
        r = cur.get(norm(w))
        if r is None: warn.append(f'基本DBにない語（取り込まない）：{w}'); continue
        new = {}
        for col, mc in FIX:
            a, b = cell(r[col]), cell(e[col])
            if a == b: continue
            if mc == '判定':
                if b and b != '対象外': errs.append(f'{w}：⑤ 対象外「{b}」は「対象外」か空欄'); continue
                new['判定'] = '対象外' if b else '有効'
            elif not b: warn.append(f'{w}：{col} を空欄にした（取り込まない。⑤を対象外にするときは ⑤ 対象外 に「対象外」）')
            elif b not in allowed[mc]: errs.append(f'{w}：{col}「{b}」は {"／".join(allowed[mc])} のどれか')
            else: new[mc] = b
        for col in INFO_COLS:
            if col in E.columns and cell(r[col]) != cell(e[col]): info[col] += 1
        if new: ch.append((w, {col: (cell(r[col]), cell(e[col])) for col, mc in FIX if mc in new}, new))
    if errs: die('直した値に誤りがあります（manual.tsv は書いていません）\n- ' + '\n- '.join(errs))
    L = [f'# 確認_直し（{os.path.basename(xlsx)} から取り込む値）', '', f'- 取り込む語：{len(ch)}語' + ('（--check：manual.tsv は書いていない）' if check else '')]
    L += mdtab([(w, '／'.join(f'{c}：{a or "（空欄）"}→{b or "（空欄）"}' for c, (a, b) in d.items())) for w, d, _ in ch], ['KW', '直した値（今の判定→直した値）'])
    if warn: L += ['', '注意'] + ['- ' + x for x in warn]
    if info: L += ['', '取り込まない列の違い（判定の根拠や①-bは設定で直す：①-bは tags.tsv、⑤の理由は rules.tsv）'] + [f'- {c}：{v}語' for c, v in info.items()]
    if ch and not check:
        p = os.path.join(conf, 'manual.tsv')
        Mt = tsv(conf, 'manual.tsv', ['KW'], opt=True).fillna('')
        for c in MANUAL_COLS:
            if c not in Mt.columns: Mt[c] = ''
        Mt = Mt[MANUAL_COLS + [c for c in Mt.columns if c not in MANUAL_COLS]]
        tag = f'基本DBで直した（{os.path.basename(xlsx)}）'
        for w, _, new in ch:
            hit = Mt.index[Mt['KW'].map(lambda x: key(x) == key(w))]
            if len(hit):
                i = hit[0]
                for mc, v in new.items(): Mt.at[i, mc] = v
                old = Mt.at[i, '理由']
                if '判定' in new: Mt.at[i, '理由'] = f'{tag}（前の理由：{old}）' if old and tag not in old else (old or tag)   # ⑤の理由に出るので、前の判定の理由のままにしない
                elif tag not in old: Mt.at[i, '理由'] = '／'.join(x for x in (old, tag) if x)
            else:
                Mt = pd.concat([Mt, pd.DataFrame([dict(KW=w, 理由=tag, 段階='完成後', **new)])], ignore_index=True).fillna('')
        with open(p, 'w', encoding='utf-8') as f:   # 読むときと同じく引用符を使わない
            f.write('\n'.join('\t'.join(str(x).replace('\t', ' ').replace('\n', ' ') for x in row) for row in [list(Mt.columns)] + Mt.values.tolist()) + '\n')
        # 取り込んだあとの判定：⑤・①-a を直すと ②・③ も決まり直すので、直したExcelと違う値になる語を知らせる
        db2 = flags(load_conf(conf), st)['db']; c2 = {norm(r['KW']): r for _, r in db2.iterrows()}
        Ed = {norm(cell(e['KW'])): e for _, e in E.iterrows() if cell(e['KW'])}
        dd = [(w, '／'.join(f'{col}：{cell(c2[norm(w)][col]) or "（空欄）"}' for col, _ in FIX if cell(c2[norm(w)][col]) != cell(Ed[norm(w)][col])))
              for w in [x for x, _, _ in ch] if norm(w) in c2]
        dd = [x for x in dd if x[1]]
        L += ['', f'- manual.tsv に書いた：{len(ch)}語（理由「{tag}」・段階「完成後」）']
        if dd: L += ['', '取り込んだあと、直したExcelと違う値になる語（ほかの判定から決まり直した。必要ならその列も直してもう一度 apply）'] + mdtab(dd, ['KW', '取り込んだあとの値'])
        L += ['', '- 次に flags → build で基本DBを保存し直す（出力のファイル名は新しい日付か末尾 b, c …）']
    open(os.path.join(st, '確認_直し.md'), 'w').write('\n'.join(L) + '\n')
    print('\n'.join(L))

if __name__ == '__main__':
    a = sys.argv[1:]
    if len(a) < 3: print(__doc__ or open(__file__).read().split('\nimport')[0]); sys.exit(1)
    if '--case' in a: i = a.index('--case'); CASE = a[i + 1]; del a[i:i + 2]
    cmd, conf, st = a[0], a[1], a[2]; os.makedirs(st, exist_ok=True)
    if CASE is None and os.path.basename(os.path.dirname(os.path.abspath(conf))) == 'p1': CASE = os.path.dirname(os.path.dirname(os.path.abspath(conf)))
    if cmd == 'fetch': cmd_fetch(conf, st, *a[3:])
    elif cmd in ('s2', 's3'): cmd_s23(conf, st, cmd.upper())
    elif cmd == 'seeds': cmd_seeds(conf, st)
    elif cmd == 'flags': cmd_flags(conf, st)
    elif cmd == 'build': cmd_build(conf, st, a[3])
    elif cmd == 'apply': cmd_apply(conf, st, a[3], '--check' in a)
    else: die('命令は seeds／fetch／s2／s3／flags／build／apply')
