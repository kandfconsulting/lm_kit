# 工程07 検索広告（SEM）後段（新規アカウント用）：前段の広告グループ候補 → 入稿できる設計
# 使い方:
#   python sem_post.py sheet SEM前段.xlsx 設定フォルダ 出力.md      ← 記入用（ad_text.tsv・test_text.tsv を書く前）
#   python sem_post.py check SEM前段.xlsx 設定フォルダ             ← 広告文の検査だけ（画面に出す）
#   python sem_post.py build SEM前段.xlsx 設定フォルダ 出力.xlsx    ← 設計のxlsxと入稿用CSV（出力.xlsx と同じフォルダの upload/）
#   どのモードも [--case 案件フォルダ] を付けると strategy/add の tone（LPのトーン、SEM の行）を読み、広告文・アセットを検査する（2026.11.30p〜）
# 設定フォルダ（雛形は conf_template）：post_rules.tsv／business.tsv／lp.tsv／brands.tsv（p2/conf の写し）
#   ／negatives.tsv（共通の除外語。Claudeが案を書く）／ad_text.tsv・test_text.tsv（Claudeが書く）
# 既存アカウントの改善は扱わない（別の仕様）。仕様：docs/07_sem_後段_仕様.md
# 版2：前段の広告グループ候補に「主軸の条件（優先）」の列があるとき（区分・タイプがわかる案件）だけ、見出しの検査（主軸の条件の訴求が1本以上・
#   必須だけを根拠にした見出しは「守る」として post_rules の「守るの見出しの上限」まで・タイプで分けたグループはそのタイプの訴求の見出し）と、
#   弱みだけの競合のテスト計画を足す。列がなければ前の版と同じ
import sys, os, re, csv, unicodedata, pandas as pd

ARGV = sys.argv[:]
CASE = None
if '--case' in ARGV:
    i = ARGV.index('--case'); CASE = ARGV[i + 1]; del ARGV[i:i + 2]
sys.argv = ARGV
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import tone as TONE
mode = sys.argv[1]; PRE, CONF = sys.argv[2:4]; OUT = sys.argv[4] if len(sys.argv) > 4 else ''
s = lambda v: '' if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()
sp = lambda v: [w for w in re.split('[／/]', s(v)) if w]
def rd(name, req=True):
    p = os.path.join(CONF, name)
    if not os.path.exists(p):
        if req: sys.exit(f'設定がない：{p}')
        return pd.DataFrame()
    return pd.read_csv(p, sep='\t', dtype=str).fillna('')
def num(x):
    try: return float(str(x).replace(',', ''))
    except: return None

# ---------- 設定 ----------
RU = rd('post_rules.tsv'); RU = dict(zip(RU['項目'], RU['値']))
MINV = int(RU.get('登録の検索数の下限', '10') or 10)
GMIN = int(RU.get('広告グループの検索数の下限', '100') or 100)
TOPX = int(RU.get('完全一致を足す上位語数', '3') or 3)
HOLDN = int(RU.get('保留中の除外の語数', '3') or 3)
H_MIN, H_MAX = [int(x) for x in sp(RU.get('見出しの本数', '8／15'))]
D_MIN, D_MAX = [int(x) for x in sp(RU.get('説明文の本数', '2／4'))]
H_LEN = int(RU.get('見出しの文字数', '30')); D_LEN = int(RU.get('説明文の文字数', '90')); P_LEN = int(RU.get('パスの文字数', '15'))
BAN = sp(RU.get('禁止語', '')) + sp(RU.get('禁止語（案件）', '')); WARN = sp(RU.get('注意語', ''))
NEED_T = sp(RU.get('時点が要る語', '累計／万枚')); NOTE_G = sp(RU.get('注記が要るテーマ', '')); NOTE_W = RU.get('注記の語', '補整')
FX = float(RU.get('為替（円/USD）', '150') or 150); CVR = float(RU.get('想定CVR', '0.01') or 0.01)
W = {k: float(v) for k, v in (x.split('=') for x in sp(RU.get('採否の重み', '採用候補=1／慎重（テスト）=0.3')))}
CSH = {k: float(v) for k, v in (x.split('=') for x in sp(RU.get('キャンペーンの予算比率', '指名=0.2／一般_比較検討・購入=0.6／一般_課題認知テスト=0.2／競合=0')))}
TEST_W = int(RU.get('テストの期間（週）', '4') or 4); BROAD_CV = int(RU.get('部分一致を試す月間CV', '20') or 20)
BID0 = RU.get('入札（開始時）', 'コンバージョン数の最大化（目標なし）')
POSTREQ = [x.split('＝', 1) + [''] if '＝' not in x else x.split('＝', 1) for x in sp(RU.get('後段の入力依頼', ''))]
BIZ = rd('business.tsv', False); bv = dict(zip(BIZ['項目'], BIZ['値'])) if len(BIZ) else {}
CPA = num(bv.get('目標CPA', '')); BUDGET = num(bv.get('月間予算', '')); KPOL = s(bv.get('競合名での出稿の方針', ''))
LPT = rd('lp.tsv'); LPU = dict(zip(LPT['LP'], LPT['URL']))
BR = rd('brands.tsv'); NEG = rd('negatives.tsv', False)
AT = rd('ad_text.tsv', False); TT = rd('test_text.tsv', False); AS = rd('asset_text.tsv', False)
TAXOK = sp(RU.get('税込の語', '税込')); TAXNG = sp(RU.get('税抜の語', '税別／税抜'))
KEEP_H = int(RU.get('守るの見出しの上限', '3') or 3)   # 版2：必須の条件だけを根拠にした見出しの本数の上限
SNIP_H = sp(RU.get('構造化スニペットのヘッダー', 'タイプ／スタイル／モデル／ブランド／サービス／コース／設備'))

norm = lambda x: re.sub(r'[\s　]', '', unicodedata.normalize('NFKC', str(x))).lower()
def variants(rows):
    out = []
    for _, r in rows.iterrows():
        out += [s(r['名称'])] + sp(r['表記ゆれ'])
    return list(dict.fromkeys(v for v in out if v))
OWN = variants(BR[BR['区分'] == '自社']); COMP = variants(BR[BR['区分'] == '競合'])

# ---------- 読み込み（前段） ----------
G = pd.read_excel(PRE, sheet_name='広告グループ候補').fillna('')
K = pd.read_excel(PRE, sheet_name='KW割当').fillna('')
EX = pd.read_excel(PRE, sheet_name='除外候補KW').fillna('')
RQ = pd.read_excel(PRE, sheet_name='事業者への入力依頼').fillna('')
K['検索数'] = pd.to_numeric(K['検索数'], errors='coerce').fillna(0)
V2 = '主軸の条件（優先）' in G.columns   # 版2：前段が区分・タイプを出したとき
K['CPC（USD）'] = pd.to_numeric(K['CPC（USD）'], errors='coerce')

# ---------- 07-6 キャンペーンと広告グループ ----------
CAMP = {'指名（自社）': '指名', '競合': '競合'}
def camp_of(r):
    if r['キャンペーン'] in CAMP: return CAMP[r['キャンペーン']]
    return '一般_比較検討・購入' if r['採否'] == '採用候補' else '一般_課題認知テスト'
T = G[G['採否'].isin(['採用候補', '慎重（テスト）'])].copy()
T['キャンペーン名'] = T.apply(camp_of, axis=1)
def grp_state(r):
    if int(r['施策対象規模（検索数）']) == 0: return '見送り', '検索数0'
    if r['キャンペーン名'] == '競合':
        if KPOL == '': return '方針待ち', '競合名での出稿の方針が未回答（設計は出す・予算配分から外す）'
        if re.search('不可|しない|NG', KPOL): return '見送り', f'競合名での出稿の方針：{KPOL}'
    return '配信候補', ''
T[['状態', '状態の理由']] = T.apply(lambda r: pd.Series(grp_state(r)), axis=1)
T['広告グループ名'] = T.apply(lambda r: s(r['名前']) or r['広告グループ候補ID'], axis=1)
GID = T['広告グループ候補ID'].tolist()
GROW = T.set_index('広告グループ候補ID')

# ---------- 07-7 KWとマッチタイプ ----------
KK = K[K['広告グループ候補ID'].isin(GID)].copy().sort_values(['広告グループ候補ID', '検索数', 'NO'], ascending=[True, False, True])
KK['キャンペーン名'] = KK['広告グループ候補ID'].map(GROW['キャンペーン名'])
KK['_n'] = KK['KW'].map(norm)
# negatives.tsv の除外語は登録KWより優先する（範囲の中で、その語を含むKWは登録しない）。範囲：アカウント／キャンペーン名／その先頭（例：一般＝一般_〜の両方）
in_scope = lambda sc, c: s(sc) in ('', 'アカウント') or c == s(sc) or c.startswith(s(sc) + '_')
NEG_RULES = [(s(w), s(sc)) for w, sc in zip(NEG.get('除外語', []), NEG.get('範囲', []))] if len(NEG) else []
BADCH = re.compile(r'[!@%^()={};~`<>?\\|,]')
reg, skip = [], []
seen = {}
rank_in_g = {}
for _, r in KK.iterrows():
    g = r['広告グループ候補ID']; c = r['キャンペーン名']
    why = ''
    if r['採否'] not in ('採用候補', '慎重（テスト）'): why = f"KWの採否が{r['採否']}（{r['採否の理由']}）"
    elif r['検索数'] < MINV: why = f'検索数{int(r["検索数"])}（下限{MINV}未満。フレーズ一致の他の語で拾う）'
    elif BADCH.search(str(r['KW'])): why = '使えない記号を含む'
    elif len(str(r['KW'])) > 80 or len(str(r['KW']).split()) > 10: why = '長すぎる（80文字・10語まで）'
    elif r['_n'] in seen: why = f"表記の重複（{seen[r['_n']]} と同じ語）"
    elif any(norm(w) in r['_n'] and in_scope(sc, c) for w, sc in NEG_RULES): why = '除外語（negatives.tsv）を含む（' + '・'.join(w for w, sc in NEG_RULES if norm(w) in r['_n'] and in_scope(sc, c)) + '）'
    if why:
        skip.append({'NO': r['NO'], 'KW': r['KW'], 'キャンペーン': c, '広告グループ候補ID': g, '検索数': int(r['検索数']), '登録しない理由': why}); continue
    seen[r['_n']] = r['KW']
    rank_in_g[g] = rank_in_g.get(g, 0) + 1; rk = rank_in_g[g]
    if c == '指名': mts = ['完全一致', 'フレーズ一致']
    elif c == '一般_課題認知テスト': mts = ['フレーズ一致']
    else: mts = ['完全一致', 'フレーズ一致'] if rk <= TOPX else ['フレーズ一致']
    for mt in mts:
        reg.append({'NO': r['NO'], 'KW': r['KW'], 'マッチタイプ': mt, 'キャンペーン': c, '広告グループ候補ID': g,
                    '広告グループ名': GROW.at[g, '広告グループ名'], '検索数': int(r['検索数']), 'CPC（USD）': r['CPC（USD）'],
                    '上限CPCの目安（円）': None, '状態': GROW.at[g, '状態'], 'グループ内の順位': rk})
R = pd.DataFrame(reg)
for g in GID:
    v = int(R[R['広告グループ候補ID'] == g].drop_duplicates('NO')['検索数'].sum()) if len(R) else 0
    if GROW.at[g, '状態'] != '見送り' and v < GMIN:
        T.loc[T['広告グループ候補ID'] == g, ['状態', '状態の理由']] = ['見送り', f'登録KWの検索数{v}（広告グループの下限{GMIN}未満。データが散るため作らない）']
        for _, r in R[R['広告グループ候補ID'] == g].drop_duplicates('NO').iterrows():
            skip.append({'NO': r['NO'], 'KW': r['KW'], 'キャンペーン': r['キャンペーン'], '広告グループ候補ID': g, '検索数': r['検索数'], '登録しない理由': '広告グループを見送り（検索数が少ない）'})
        R = R[R['広告グループ候補ID'] != g]
GROW = T.set_index('広告グループ候補ID')
if len(R): R['状態'] = R['広告グループ候補ID'].map(GROW['状態'])
SK = pd.DataFrame(skip, columns=['NO', 'KW', 'キャンペーン', '広告グループ候補ID', '検索数', '登録しない理由'])

# ---------- 07-10 予算と入札（仮） ----------
def gcpc(g):
    h = R[(R['広告グループ候補ID'] == g) & R['CPC（USD）'].notna()].drop_duplicates('NO')
    return (h['CPC（USD）'] * h['検索数']).sum() / h['検索数'].sum() if len(h) and h['検索数'].sum() else None
CC = {}
for c, h in R[R['CPC（USD）'].notna()].drop_duplicates('NO').groupby('キャンペーン'):
    CC[c] = (h['CPC（USD）'] * h['検索数']).sum() / h['検索数'].sum() if h['検索数'].sum() else None
T['登録KW数'] = T['広告グループ候補ID'].map(lambda g: R[R['広告グループ候補ID'] == g]['NO'].nunique() if len(R) else 0)
T['登録KWの検索数'] = T['広告グループ候補ID'].map(lambda g: int(R[R['広告グループ候補ID'] == g].drop_duplicates('NO')['検索数'].sum()) if len(R) else 0)
T['CPC（USD・登録KW加重）'] = T['広告グループ候補ID'].map(gcpc)
def cap(r):
    cpc = r['CPC（USD・登録KW加重）']; sub = ''
    if cpc is None or pd.isna(cpc): cpc = CC.get(r['キャンペーン名']); sub = '（キャンペーン平均で代替）'
    if cpc is None or pd.isna(cpc): return None, 'CPCなし'
    yen = round(cpc * FX)
    if CPA is not None: return min(yen, round(CPA * CVR)), f'目標CPA×想定CVR（{CVR:g}）を上限' + sub
    return yen, f'LMのCPC×{FX:g}円（仮）' + sub
T[['上限CPCの目安（円）', '上限CPCの根拠']] = T.apply(lambda r: pd.Series(cap(r)), axis=1)
def wt(r):
    if r['状態'] != '配信候補' or r['上限CPCの目安（円）'] is None: return 0.0
    return r['登録KWの検索数'] * float(r['上限CPCの目安（円）']) * W.get(r['採否'], 0)
T['配分の重み'] = T.apply(wt, axis=1)
# キャンペーンの比率を先に決め（配信候補がないキャンペーンの分は他に比率で配り直す）、中は重みで分ける
live = {c: T.loc[(T['キャンペーン名'] == c), '配分の重み'].sum() for c in T['キャンペーン名'].unique()}
csh = {c: CSH.get(c, 0.0) for c, v in live.items() if v > 0}
cs_tot = sum(csh.values())
CAMP_SHARE = {c: (v / cs_tot if cs_tot else 0.0) for c, v in csh.items()}
def share(r):
    c = r['キャンペーン名']; v = live.get(c, 0)
    return round(CAMP_SHARE.get(c, 0.0) * r['配分の重み'] / v, 4) if v else 0.0
T['配分の比率'] = T.apply(share, axis=1)
tot = T['配分の比率'].sum()
T['月の予算（円）'] = (T['配分の比率'] * BUDGET).round(-2) if BUDGET else '（月間予算の入力待ち）'
T['予算・入札の状態'] = '目標CPAあり' if CPA is not None else '仮（目標CPAの入力なし）'
if len(R):
    R['上限CPCの目安（円）'] = R['広告グループ候補ID'].map(GROW.index.to_series().map(lambda g: T.set_index('広告グループ候補ID').at[g, '上限CPCの目安（円）']))

# ---------- 07-8 除外KW ----------
camps = sorted(T['キャンペーン名'].unique())
gen = [c for c in camps if c.startswith('一般')]
NG = []
def addn(w, mt, scope, kind, why):
    NG.append({'除外語': w, 'マッチタイプ': mt, '範囲': scope, '種類': kind, '理由': why})
for _, r in EX[EX['他の候補への割当'] == 'なし'].drop_duplicates('KW').iterrows():
    for c in gen: addn(r['KW'], '完全一致', c, '前段の除外候補', s(r['除外の理由']))
for v in OWN:
    for c in [c for c in camps if c != '指名']: addn(v, 'フレーズ一致', c, '交差除外（自社）', '自社名の検索は指名キャンペーンで受ける')
for v in COMP:
    for c in [c for c in camps if c != '競合']: addn(v, 'フレーズ一致', c, '交差除外（競合）', '競合名の検索は競合キャンペーンで受ける')
HOLD = G[G['採否'] == '保留']
for _, h in HOLD.iterrows():
    kws = K[K['広告グループ候補ID'] == h['広告グループ候補ID']].sort_values(['検索数', 'NO'], ascending=[False, True]).head(HOLDN)
    for _, r in kws.iterrows():
        if r['検索数'] <= 0: continue
        for c in gen: addn(r['KW'], 'フレーズ一致', c, '保留中の除外', f"保留：{h['広告グループ候補ID']}（{h['採否の理由']}）。LP施策・回答のあとで外す")
for _, r in NEG.iterrows():
    sc = s(r.get('範囲', '')) or 'アカウント'
    for c in (['アカウント'] if sc == 'アカウント' else [c for c in camps if in_scope(sc, c)]):
        addn(r['除外語'], r.get('マッチタイプ', 'フレーズ一致') or 'フレーズ一致', c, '共通の除外' if c == 'アカウント' else '案件の除外', r.get('理由', ''))
N = pd.DataFrame(NG, columns=['除外語', 'マッチタイプ', '範囲', '種類', '理由']).drop_duplicates(['除外語', 'マッチタイプ', '範囲'])
# 除外語が登録KWを止めないか（日本語は語の区切りが分からないので、文字の並びで保守的に判定）
def blocks(neg, mt, kw):
    n, k = norm(neg), norm(kw)
    if mt == '完全一致': return n == k
    if mt == 'フレーズ一致': return n in k
    return all(norm(t) in k for t in str(neg).split())
conf_log = []
regkw = R.drop_duplicates(['KW', 'キャンペーン'])[['KW', 'キャンペーン']].values.tolist() if len(R) else []
keep = []
for _, n in N.iterrows():
    tg = [kw for kw, c in regkw if (n['範囲'] == 'アカウント' or c == n['範囲']) and blocks(n['除外語'], n['マッチタイプ'], kw)]
    if not tg: keep.append(dict(n)); continue
    if n['マッチタイプ'] != '完全一致':
        tg2 = [kw for kw, c in regkw if (n['範囲'] == 'アカウント' or c == n['範囲']) and blocks(n['除外語'], '完全一致', kw)]
        if not tg2:
            m = dict(n); m['マッチタイプ'] = '完全一致'; m['理由'] = s(m['理由']) + f"／フレーズ一致だと登録KWを止めるため完全一致に変更（{'・'.join(tg[:3])}）"
            keep.append(m); conf_log.append((n['除外語'], n['範囲'], '完全一致に変更', '・'.join(tg[:3]))); continue
    conf_log.append((n['除外語'], n['範囲'], '除外しない', '・'.join(tg[:3])))
N = pd.DataFrame(keep, columns=['除外語', 'マッチタイプ', '範囲', '種類', '理由'])
CONF_LOG = pd.DataFrame(conf_log, columns=['除外語', '範囲', '扱い', '止めてしまう登録KW'])

# ---------- 07-9 広告文 ----------
def width(t): return sum(2 if unicodedata.east_asian_width(ch) in ('F', 'W', 'A') else 1 for ch in str(t))
appeal_ids = set(x for v in G['訴求の番号'] for x in sp(v))
def chk_ads(g):
    a = AT[AT['広告グループID'] == g] if len(AT) else pd.DataFrame(columns=['種類', '文', '根拠'])
    hs = a[a['種類'] == '見出し']; ds = a[a['種類'] == '説明文']; ps = a[a['種類'].str.startswith('パス')]
    out = []
    def add(item, res, ok): out.append({'広告グループID': g, '検査': item, '結果': res, '判定': ok})
    add('見出しの本数', len(hs), 'OK' if H_MIN <= len(hs) <= H_MAX else 'NG')
    add('説明文の本数', len(ds), 'OK' if D_MIN <= len(ds) <= D_MAX else 'NG')
    for kind, df, lim in (('見出し', hs, H_LEN), ('説明文', ds, D_LEN), ('パス', ps, P_LEN)):
        over = [f"{t}（{width(t)}）" for t in df['文'] if width(t) > lim]
        add(f'{kind}の文字数（半角{lim}）', '／'.join(over) or 'すべて以内', 'OK' if not over else 'NG')
    slash = [t for t in ps['文'] if '/' in t]; add('パスの記号', '／'.join(slash) or 'なし', 'OK' if not slash else 'NG')
    dup = a[a['種類'].isin(['見出し', '説明文'])]['文'].map(norm); dd = dup[dup.duplicated()].tolist()
    add('同じ文の重複', '／'.join(dd) or 'なし', 'OK' if not dd else 'NG')
    allt = ' '.join(a['文'])
    ban = [w for w in BAN if norm(w) in norm(allt)]; add('禁止語', '／'.join(ban) or 'なし', 'OK' if not ban else 'NG')
    warn = [w for w in WARN if norm(w) in norm(allt)]; add('注意語（人が確認）', '／'.join(warn) or 'なし', '注意' if warn else 'OK')
    tx = [t for t in a['文'] if re.search(r'\d[\d,]*円', t) and not any(w in t for w in TAXOK)]
    add('価格の総額表示（税込）', '／'.join(tx) or 'OK', 'OK' if not tx else 'NG')
    nt = [t for t in a['文'] if any(w in t for w in NEED_T) and '時点' not in t]
    add('時点の併記（累計など）', '／'.join(nt) or 'OK', 'OK' if not nt else 'NG')
    if any(t in s(GROW.at[g, 'テーマID']) for t in NOTE_G):
        has = any(NOTE_W in t and '着用中' in t for t in ds['文'])
        add('注記（着用中の補整）', 'あり' if has else '説明文に「着用中の補整」の注記がない', 'OK' if has else 'NG')
    comp = [v for v in COMP if norm(v) in norm(allt)]; add('他社名', '／'.join(comp) or 'なし', 'OK' if not comp else 'NG')
    top = R[R['広告グループ候補ID'] == g].drop_duplicates('NO').head(5)['KW'].tolist() if len(R) else []
    hit = [k for k in top if any(norm(k) in norm(h) for h in hs['文'])]
    if hit: add('代表KWを含む見出し', '／'.join(hit), 'OK')
    elif GROW.at[g, 'キャンペーン名'] == '競合': add('代表KWを含む見出し', '対象外（他社名は入れない）', 'OK')
    else:
        bk = [k for k in top if any(norm(b) in norm(k) for b in BAN)]
        add('代表KWを含む見出し', 'なし' + ('（代表KWに禁止語を含むため入れない：' + '・'.join(bk) + '）' if bk else '（推奨。必須ではない）'), '注意')
    bad = [f"{t}（{b}）" for t, b in zip(a['文'], a['根拠']) if not (b in appeal_ids or re.fullmatch(r'LP:\d+(／LP:\d+)*', b) or b == '定型')]
    add('根拠', '／'.join(bad) or 'すべてあり', 'OK' if not bad else 'NG')
    if V2 and GROW.at[g, 'キャンペーン名'].startswith('一般'):   # 版2：見出しの根拠と区分
        mains = set(sp(GROW.at[g, '主軸の訴求'])); keeps = set(sp(GROW.at[g, '守るの訴求']))
        hb = [sp(b) for b in hs['根拠']]
        if s(GROW.at[g, '主軸の条件（優先）']):
            n = sum(1 for b in hb if set(b) & mains)
            add('主軸の条件（優先）の訴求の見出し', f"{n}本（主軸の訴求：{'／'.join(sorted(mains)) or 'なし'}）", 'OK' if n >= 1 else 'NG')
        else: add('主軸の条件（優先）の訴求の見出し', 'この広告グループに主軸の条件がない（優先寄りで自社○の条件なし）', '注意')
        nk = [t for t, b in zip(hs['文'], hb) if b and set(b) <= keeps]
        add(f'守る（必須の条件だけ）の見出し（上限{KEEP_H}本）', f"{len(nk)}本" + ('：' + '／'.join(nk) if nk else ''), 'OK' if len(nk) <= KEEP_H else 'NG')
        ty = [t for t in s(GROW.at[g, 'タイプ']).split('・') if t]
        if ty:
            tmap = {}
            for x in sp(GROW.at[g, 'タイプの訴求']):
                if ':' in x: t_, k_ = x.split(':', 1); tmap.setdefault(t_, set()).add(k_)
            miss = [t for t in ty if not any(set(b) & tmap.get(t, set()) for b in hb)]
            add('タイプの優先の条件の見出し', 'すべてのタイプにあり' if not miss else 'ない：' + '・'.join(miss), 'OK' if not miss else 'NG')
    return out
ADCHK = pd.DataFrame([x for g in T.loc[T['状態'] != '見送り', '広告グループ候補ID'] for x in chk_ads(g)], columns=['広告グループID', '検査', '結果', '判定'])

# ---------- 07-9c アセット ----------
ALIM = {'サイトリンク': (25, 35), 'コールアウト': (25, None), '構造化スニペット': (25, None), 'ビジネス名': (25, None), '価格': (25, 25)}
AMIN = {'サイトリンク': 2, 'コールアウト': 2, '構造化スニペット': 3, '価格': 3}
def chk_assets():
    out = []
    def add(kind, item, res, ok): out.append({'種類': kind, '検査': item, '結果': res, '判定': ok})
    if not len(AS):
        add('全体', 'asset_text.tsv', 'なし', '要記入'); return out
    for kind in ['サイトリンク', 'コールアウト', '構造化スニペット', 'ビジネス名', '価格']:
        a = AS[AS['種類'] == kind]
        if kind in AMIN: add(kind, '本数', f'{len(a)}（最少 {AMIN[kind]}）', 'OK' if len(a) >= AMIN[kind] else ('見送り' if len(a) == 0 else 'NG'))
        if a.empty: continue
        t_lim, d_lim = ALIM[kind]
        over = [f"{t}（{width(t)}）" for t in a['文'] if width(t) > t_lim]
        if d_lim: over += [f"{t}（{width(t)}）" for c in ('説明1', '説明2') for t in a.get(c, []) if s(t) and width(t) > d_lim]
        add(kind, f'文字数（半角{t_lim}' + (f'・説明{d_lim}' if d_lim else '') + '）', '／'.join(over) or 'すべて以内', 'OK' if not over else 'NG')
        allt = ' '.join(' '.join(s(x) for x in r) for _, r in a.iterrows())
        ban = [w for w in BAN if norm(w) in norm(allt)]; add(kind, '禁止語', '／'.join(ban) or 'なし', 'OK' if not ban else 'NG')
        comp = [v for v in COMP if norm(v) in norm(allt)]; add(kind, '他社名', '／'.join(comp) or 'なし', 'OK' if not comp else 'NG')
        tx = [t for t in a['文'].tolist() + a.get('説明1', pd.Series(dtype=str)).tolist() if re.search(r'\d[\d,]*円', s(t)) and not any(w in s(t) for w in TAXOK)]
        add(kind, '価格の総額表示（税込）', '／'.join(tx) or 'OK', 'OK' if not tx else 'NG')
        bad = [t for t, b in zip(a['文'], a['根拠']) if not (b in appeal_ids or re.fullmatch(r'(LP|URL):\S+(／(LP|URL):\S+)*', b) or b == '定型')]
        add(kind, '根拠', '／'.join(bad) or 'すべてあり', 'OK' if not bad else 'NG')
        if kind == 'サイトリンク':
            nu = [t for t, u in zip(a['文'], a.get('URL', [''] * len(a))) if not s(u).startswith('http')]
            du = a.get('URL', pd.Series(dtype=str)); dd = du[du.duplicated()].tolist()
            add(kind, 'リンク先URL', '／'.join(nu) or ('重複：' + '／'.join(dd) if dd else 'すべて別のURL'), 'OK' if not nu and not dd else 'NG')
        if kind == '構造化スニペット':
            hs = sorted(set(a['ヘッダー'])) if 'ヘッダー' in a else []
            badh = [h for h in hs if h not in SNIP_H]
            add(kind, 'ヘッダー', '／'.join(hs) + ('（使えないヘッダー：' + '／'.join(badh) + '）' if badh else ''), 'OK' if not badh else 'NG')
    return out
ASCHK = pd.DataFrame(chk_assets(), columns=['種類', '検査', '結果', '判定'])

# ---------- 07-9d トーン（strategy/add の tone、SEM の行） ----------
TN, TN_WARN = TONE.load(CASE, 'SEM') if CASE else ([], [])
live_g = set(T.loc[T['状態'] != '見送り', '広告グループ候補ID'])
TXT = [(f"{r['広告グループID']} {r['種類']}「{r['文']}」", r['種類'], r['文']) for _, r in AT.iterrows() if r['広告グループID'] in live_g] if len(AT) else []
if len(AS):
    for _, r in AS.iterrows():
        for c in ('文', '説明1', '説明2'):
            if s(r.get(c, '')): TXT.append((f"アセット {r['種類']}「{s(r[c])}」", f"アセット {r['種類']}", s(r[c])))
TNCHK = pd.DataFrame(TONE.check(TXT, TN), columns=['検査', '判定', '結果'])

if mode == 'check':
    ng = ADCHK[ADCHK['判定'] == 'NG']
    print(ng.to_string() if len(ng) else '広告文の検査：NGなし')
    na = ASCHK[ASCHK['判定'] == 'NG']
    print(na.to_string() if len(na) else 'アセットの検査：NGなし')
    if CASE:
        nt = TNCHK[TNCHK['判定'].isin(['NG', '注意'])]
        print(f"トーンの検査（{len(TN)}行）：" + ('NG・注意なし' if not len(nt) else '\n' + nt.to_string()))
        for w_ in TN_WARN: print('警告：' + w_)
    sys.exit()

if mode == 'sheet':
    out = ['# 記入：ad_text.tsv（広告文）と test_text.tsv（テストの仮説）', '',
           f'見出し{H_MIN}〜{H_MAX}本（半角{H_LEN}＝全角{H_LEN//2}）・説明文{D_MIN}〜{D_MAX}本（全角{D_LEN//2}）・パス2つ（全角{P_LEN//2}）。根拠は訴求の番号（例 S01#1）か LP:パーツ番号 か 定型。',
           '禁止語：' + '・'.join(BAN), '他社名は全キャンペーンで使わない。No.1は使わない。', '']
    if TN:
        out += ['## LPのトーン（strategy/add の tone。広告文はこの調子で書く）', '']
        out += [f"- {t['ID']} {t['項目']}（{t['扱い']}）：{t['トーン']}" + (f"｜LPの例：{t['LPの例']}" if t['LPの例'] else '') + (f"｜検査語：{'・'.join(t['検査語'])}" + (f"（範囲：{t['範囲']}）" if t['範囲'] else '') if t['検査語'] else '') for t in TN]
        out += ['']
    for _, r in T.iterrows():
        top = R[R['広告グループ候補ID'] == r['広告グループ候補ID']].drop_duplicates('NO').head(5)['KW'].tolist() if len(R) else []
        out += [f"## {r['広告グループ候補ID']}｜{r['広告グループ名']}（{r['キャンペーン名']}・{r['状態']}）",
                f"- 登録KW {r['登録KW数']}語・検索数 {r['登録KWの検索数']:,}｜上位：{' / '.join(top)}",
                f"- 訴求の番号：{r['訴求の番号'] or '—'}｜使うLP：{r['使うLP']}",
                f"- 訴求ポイント：{s(r['訴求ポイント']).replace(chr(10), ' ／ ')}",
                f"- 表現の注意：{s(r['表現の注意']).replace(chr(10), ' ／ ') or '—'}", '']
    open(OUT, 'w').write('\n'.join(out) + '\n'); print(OUT, len(T), '件'); sys.exit()

# ---------- キャンペーンの設定 ----------
CS = []
for c in camps:
    t = T[T['キャンペーン名'] == c]
    st = '方針待ち' if (t['状態'] == '方針待ち').all() else '配信候補' if (t['状態'] == '配信候補').any() else '見送り'
    brand = 'ブランドの指定：自社' if c == '指名' else 'ブランドの除外：自社'
    CS.append({'キャンペーン': c, '状態（入稿時）': '一時停止で入稿', '設計の状態': st, '広告グループ数': len(t),
               '配信候補の広告グループ': int((t['状態'] == '配信候補').sum()), '配分の比率': round(t['配分の比率'].sum(), 4) if tot else 0,
               '月の予算（円）': round(float(BUDGET) * t['配分の比率'].sum(), -2) if BUDGET else '（月間予算の入力待ち）',
               '入札（開始時）': BID0, 'その後の入札': f'CVが溜まったら目標CPA（広告グループで月30CVが目安）。最初の2週間は変えない',
               'ネットワーク': '検索のみ（検索パートナー・ディスプレイはオフ）', '地域・言語': '日本・日本語',
               'AI Max': 'オン（ブランド設定を使うため）', '検索語句のマッチング': f'広告グループ単位でオフ（月{BROAD_CV}CVを超えたら試す）',
               'テキストのカスタマイズ': 'オフ（自動生成の文が表現の注意に触れるのを防ぐ。最終ページURLの拡張も止まる）', 'ブランド設定': brand,
               '共通の除外': 'アカウント単位の除外リスト（negatives.tsv）'})
CS = pd.DataFrame(CS)

# ---------- 07-11 テスト計画 ----------
TP = []
TTD = TT.set_index('広告グループID') if len(TT) else pd.DataFrame(columns=['仮説', '補足'])
for _, r in T[(T['キャンペーン名'] == '一般_課題認知テスト') & (T['状態'] != '見送り')].iterrows():
    o2 = 'O2' in r['変化の型']
    TP.append({'広告グループID': r['広告グループ候補ID'], '広告グループ名': r['広告グループ名'], '変化の型': r['変化の型'],
               '仮説': s(TTD.at[r['広告グループ候補ID'], '仮説']) if r['広告グループ候補ID'] in TTD.index else '',
               '見る指標': 'CTR・LPの読了・CVR' if o2 else 'CTR', '期間': f'{TEST_W}週（最初の2週は学習期間として判断しない）',
               '続ける条件': 'CVRが一般_比較検討・購入の1/2以上' + ('' if CPA is None else f'、CPAが目標（{int(CPA):,}円）の1.5倍以内'),
               '止める条件': 'CVRが一般_比較検討・購入の1/2未満' + ('' if CPA is None else f'、またはCPAが目標の1.5倍超'),
               '状態': '仮（目標CPAの入力なし）' if CPA is None else '目標CPAあり',
               '補足': s(TTD.at[r['広告グループ候補ID'], '補足']) if r['広告グループ候補ID'] in TTD.index else ''})
if '弱みだけの競合' in T.columns:   # 弱みだけの競合（その競合に差別化がなく弱みがある）はテストで確かめる
    for _, r in T[(T['キャンペーン名'] == '競合') & (T.get('弱みだけの競合', pd.Series('', index=T.index)) == '○')].iterrows():
        TP.append({'広告グループID': r['広告グループ候補ID'], '広告グループ名': r['広告グループ名'], '変化の型': '競合（弱みだけ）',
                   '仮説': s(TTD.at[r['広告グループ候補ID'], '仮説']) if r['広告グループ候補ID'] in TTD.index else '',
                   '見る指標': 'CTR・CVR・CPA', '期間': f'{TEST_W}週（最初の2週は学習期間として判断しない）',
                   '続ける条件': 'CVRが一般_比較検討・購入の1/2以上', '止める条件': 'CVRが一般_比較検討・購入の1/2未満（弱みを訴求で補わない）',
                   '状態': '仮（目標CPAの入力なし）' if CPA is None else '目標CPAあり', '補足': s(r.get('この競合への差別化・弱み', ''))})
TP.append({'広告グループID': '（全体）', '広告グループ名': '部分一致のテスト', '変化の型': '', '仮説': f'月{BROAD_CV}CVを超えた広告グループは、部分一致を足すとCVが増える',
           '見る指標': 'CV・CPA・検索語句', '期間': f'{TEST_W}週（テスト機能で50/50）', '続ける条件': 'CPAが元の1.2倍以内でCVが増える', '止める条件': 'CPAが元の1.2倍超', '状態': '条件待ち（CV実績）', '補足': ''})
TP.append({'広告グループID': '（全体）', '広告グループ名': '2本目のRSA', '変化の型': '', '仮説': '訴求の型を変えた2本目を足すとCVが増える（Googleの推奨は有効性「良」以上を2本以上）',
           '見る指標': 'CV・広告の有効性', '期間': f'{TEST_W}週', '続ける条件': 'CVが増える', '止める条件': '差がない', '状態': '開始後', '補足': ''})
TP = pd.DataFrame(TP)

# ---------- 事業者への入力依頼（前段＋後段） ----------
REQ = RQ.copy()
for item, why in POSTREQ:
    REQ = pd.concat([REQ, pd.DataFrame([{'番号': '', '区分': '後段で追加', '項目': item, 'なぜ要るか': why, '対象': '検索広告の全体', '単位': '', '回答': ''}])], ignore_index=True)
REQ['番号'] = [f"Q{i+1:02d}" for i in range(len(REQ))]

# ---------- 入稿用CSV（Google 広告エディタ） ----------
# 列名は広告エディタのヘルプ「CSV file columns」に合わせる。保存は Unicode（UTF-16・タブ区切り）。キャンペーンは一時停止で入稿する
CSVS = {}
cam_rows = []
for c, r in CS.set_index('キャンペーン').iterrows():
    row = {'Campaign': c, 'Campaign type': 'Search', 'Networks': 'Google Search', 'Bid strategy type': 'Maximize conversions',
           'Campaign status': 'Paused', 'Language': 'ja', 'Location': 'Japan', 'Location ID': '2392'}
    if isinstance(r['月の予算（円）'], float) and r['月の予算（円）'] > 0: row['Campaign daily budget'] = round(r['月の予算（円）'] / 30.4)
    cam_rows.append(row)
CSVS['1_campaigns.csv'] = pd.DataFrame(cam_rows)
act = T[T['状態'] != '見送り']
CSVS['2_ad_groups.csv'] = pd.DataFrame([{'Campaign': r['キャンペーン名'], 'Ad group': r['広告グループ名'], 'Ad group status': 'Enabled' if r['状態'] == '配信候補' else 'Paused'} for _, r in act.iterrows()])
MT = {'完全一致': 'Exact', 'フレーズ一致': 'Phrase', '部分一致': 'Broad'}
kwr = R[R['広告グループ候補ID'].isin(act['広告グループ候補ID'])] if len(R) else R
CSVS['3_keywords.csv'] = pd.DataFrame([{'Campaign': r['キャンペーン'], 'Ad group': r['広告グループ名'], 'Keyword': r['KW'], 'Criterion type': MT[r['マッチタイプ']], 'Status': 'Enabled'} for _, r in kwr.iterrows()])
# 除外：アカウント単位の共通の除外も、確実に取り込めるよう全キャンペーンのキャンペーン除外として出す（アカウントの除外リストにするのは管理画面で）
neg_rows = []
for _, r in N.iterrows():
    for c in (camps if r['範囲'] == 'アカウント' else [r['範囲']]):
        neg_rows.append({'Campaign': c, 'Keyword': r['除外語'], 'Criterion type': 'Campaign negative ' + MT.get(r['マッチタイプ'], 'Phrase').lower()})
CSVS['4_negatives.csv'] = pd.DataFrame(neg_rows).drop_duplicates()
rsa = []
for _, r in act.iterrows():
    a = AT[AT['広告グループID'] == r['広告グループ候補ID']] if len(AT) else pd.DataFrame(columns=['種類', '文'])
    if a.empty: continue
    row = {'Campaign': r['キャンペーン名'], 'Ad group': r['広告グループ名'], 'Ad type': 'Responsive search ad', 'Status': 'Enabled',
           'Final URL': LPU.get(next((x for x in sp(r['使うLP']) if x in LPU), ''), '')}
    for i, t in enumerate(a[a['種類'] == '見出し']['文'], 1): row[f'Headline {i}'] = t
    for i, t in enumerate(a[a['種類'] == '説明文']['文'], 1): row[f'Description {i}'] = t
    p = a[a['種類'].str.startswith('パス')]['文'].tolist()
    row['Path 1'] = p[0] if p else ''; row['Path 2'] = p[1] if len(p) > 1 else ''
    rsa.append(row)
RC = ['Campaign', 'Ad group', 'Ad type', 'Status', 'Final URL'] + [f'Headline {i}' for i in range(1, H_MAX + 1)] + [f'Description {i}' for i in range(1, D_MAX + 1)] + ['Path 1', 'Path 2']
CSVS['5_rsa.csv'] = pd.DataFrame(rsa).reindex(columns=RC)
SNIP_EN = {'タイプ': 'Types', 'スタイル': 'Styles', 'モデル': 'Models', 'ブランド': 'Brands', 'サービス': 'Service catalog', 'コース': 'Courses', '設備': 'Amenities'}
def lvl(sc): return '<Account-level>' if s(sc) in ('', 'アカウント') else s(sc)
if len(AS):
    sl = AS[AS['種類'] == 'サイトリンク']
    CSVS['6_sitelinks.csv'] = pd.DataFrame([{'Campaign': lvl(r['範囲']), 'Link text': r['文'], 'Description line 1': r['説明1'], 'Description line 2': r['説明2'], 'Final URL': r['URL']} for _, r in sl.iterrows()])
    co = AS[AS['種類'] == 'コールアウト']
    CSVS['7_callouts.csv'] = pd.DataFrame([{'Campaign': lvl(r['範囲']), 'Callout text': r['文']} for _, r in co.iterrows()])
    sn = AS[AS['種類'] == '構造化スニペット']
    CSVS['8_snippets.csv'] = pd.DataFrame([{'Campaign': lvl(sc), 'Header': SNIP_EN.get(h, h), 'Snippet values': ';'.join(g['文'])} for (sc, h), g in sn.groupby(['範囲', 'ヘッダー'], sort=False)])
    bn = AS[AS['種類'] == 'ビジネス名']
    CSVS['9_business_name.csv'] = pd.DataFrame([{'Campaign': lvl(r['範囲']), 'Business name': r['文']} for _, r in bn.iterrows()])
README_UP = """広告エディタへの取り込み（Google 広告エディタ → アカウント → インポート → ファイルから）
- 番号の順に取り込む：1 キャンペーン → 2 広告グループ → 3 キーワード → 4 除外 → 5 RSA → 6〜9 アセット
- 形式：Unicode（UTF-16・タブ区切り）。列名は英語（ヘルプ「CSV file columns」に合わせた）。取り込み画面で列名が「インポートしない」になった列は、ドロップダウンで正しい列を選ぶ
- キャンペーンは一時停止（Paused）で入る。予算が入っていないときは取り込み後に入れる（1日の予算は0より大きくする）
- 共通の除外は、全キャンペーンのキャンペーン除外として入れている。アカウント単位の除外リストにする場合は管理画面で作り、キャンペーン除外を消す
- アセットの <Account-level> はアカウント単位の意味
- ヘルプで確かめられなかった値（取り込み時に要確認）：Location ID 2392（日本）、Bid strategy type の Maximize conversions、Ad type の Responsive search ad、構造化スニペットのヘッダー（Types）と値の区切り（;）、Criterion type の Campaign negative phrase/exact
- AI Max・ブランド設定・テキストのカスタマイズのオフは、取り込み後に管理画面（またはエディタのキャンペーン設定）で行う（xlsx の「キャンペーン」シート）
"""

# ---------- 検査 ----------
chk = []
d = R.drop_duplicates('NO')['NO'].duplicated().sum() if len(R) else 0
dk = R.drop_duplicates(['NO', '広告グループ候補ID']).groupby('NO').size().gt(1).sum() if len(R) else 0
chk.append(('KWの重複（1語＝1広告グループ）', str(dk), 'OK' if dk == 0 else 'NG'))
cov = set(T['広告グループ候補ID']); need = set(G[G['採否'].isin(['採用候補', '慎重（テスト）'])]['広告グループ候補ID'])
chk.append(('採用候補・慎重の広告グループの行き先', f"対象 {len(need)}／配信候補 {(T.状態=='配信候補').sum()}・方針待ち {(T.状態=='方針待ち').sum()}・見送り {(T.状態=='見送り').sum()}", 'OK' if need == cov else 'NG'))
stop = sum(1 for _, n in N.iterrows() for kw, c in regkw if (n['範囲'] == 'アカウント' or c == n['範囲']) and blocks(n['除外語'], n['マッチタイプ'], kw))
chk.append(('除外語が登録KWを止めない', f'{stop}件（調整：{len(CONF_LOG)}件は「除外の調整」）', 'OK' if stop == 0 else 'NG'))
ng_ad = ADCHK[ADCHK['判定'] == 'NG']
chk.append(('広告文の検査', f"NG {len(ng_ad)}件・注意 {(ADCHK['判定']=='注意').sum()}件", 'OK' if len(ng_ad) == 0 else 'NG'))
ng_as = ASCHK[ASCHK['判定'] == 'NG']
if CASE:
    tn_ng = (TNCHK['判定'] == 'NG').sum()
    chk.append(('トーンの検査（strategy/add の tone）', f"読んだ行 {len(TN)}・NG {tn_ng}件・注意 {(TNCHK['判定']=='注意').sum()}件・人が確認 {(TNCHK['判定']=='人が確認').sum()}件" + ('｜' + '／'.join(TN_WARN) if TN_WARN else ''), 'OK' if tn_ng == 0 and TN else ('NG' if tn_ng else '注意')))
chk.append(('アセットの検査', f"NG {len(ng_as)}件・見送り {(ASCHK['判定']=='見送り').sum()}件", 'OK' if len(ng_as) == 0 and len(AS) else ('要記入' if not len(AS) else 'NG')))
noad = [g for g in act['広告グループ候補ID'] if len(AT) == 0 or (AT['広告グループID'] == g).sum() == 0]
chk.append(('広告文のない広告グループ', '／'.join(noad) or 'なし', 'OK' if not noad else 'NG'))
nourl = [r['Ad group'] for r in rsa if not r['Final URL']]
chk.append(('最終ページURL', '／'.join(nourl) or 'すべてあり', 'OK' if not nourl else 'NG'))
chk.append(('予算・入札が「仮」', '目標CPA ' + ('なし→仮' if CPA is None else 'あり'), 'OK' if (CPA is not None or (T['予算・入札の状態'].str.startswith('仮')).all()) else 'NG'))
notp = [x for x in TP['広告グループID'] if x != '（全体）' and not s(TP.set_index('広告グループID').at[x, '仮説'])] if len(TP) else []
chk.append(('テストの仮説', '未記入：' + '／'.join(notp) if notp else 'すべてあり', 'OK' if not notp else '要記入'))
extra = sorted(set(AT['広告グループID']) - set(act['広告グループ候補ID'])) if len(AT) else []
chk.append(('ad_text.tsv の余分なID', '／'.join(extra) or 'なし', 'OK' if not extra else '要確認'))
chk.append(('登録KW', f"{R['NO'].nunique() if len(R) else 0}語・{len(R)}行（マッチタイプ込み）／登録しない {len(SK)}語", '注意'))
chk.append(('除外KW', f"{len(N)}行（" + '・'.join(f"{k} {v}" for k, v in N['種類'].value_counts().items()) + '）', '注意'))

# ---------- 出力 ----------
hand = pd.DataFrame([
    ('ファイルの種類', '工程07 検索広告（SEM）後段（新規アカウント）：キャンペーン・広告グループ・KW・除外・広告文・予算と入札（仮）・テスト計画'),
    ('元のファイル', os.path.basename(PRE)),
    ('前提', '新規のアカウント（CV実績なし）。既存アカウントの改善は別の仕様。保留の候補は設計しない（前段の作り直しを待つ）'),
    ('件数', f"キャンペーン {len(CS)}・広告グループ {len(T)}（配信候補 {(T.状態=='配信候補').sum()}・方針待ち {(T.状態=='方針待ち').sum()}・見送り {(T.状態=='見送り').sum()}）・登録KW {R['NO'].nunique() if len(R) else 0}語・除外 {len(N)}"),
    ('状態', '案。入稿は一時停止で行い、事業者の確認（表現・予算・CV計測）のあとで開始。予算・入札は' + ('仮（目標CPAの入力なし）' if CPA is None else '目標CPAあり')),
    ('入稿用CSV', 'upload/（Google 広告エディタで番号の順に取り込む。Unicode・タブ区切り。手順と要確認の値は upload/README.txt）')], columns=['項目', '内容'])
defs = pd.DataFrame([
    ('キャンペーン', '指名／競合／一般_比較検討・購入（前段の採用候補）／一般_課題認知テスト（前段の慎重）。分ける理由は予算・入札・指名の別だけ'),
    ('広告グループの状態', f'配信候補／方針待ち（競合名での出稿の方針が未回答）／見送り（検索数0・登録KWの検索数{GMIN}未満・方針で不可）'),
    ('マッチタイプ', f"指名＝完全一致＋フレーズ一致。競合・比較検討＝上位{TOPX}語は完全一致＋フレーズ一致、他はフレーズ一致。テスト＝フレーズ一致。部分一致は使わない（月{BROAD_CV}CVを超えた広告グループで試す）"),
    ('登録しない語', f"検索数{MINV}未満・KWの採否が保留/除外・記号・長さ・表記の重複（空白と全角半角を除いて同じ語）・negatives.tsv の除外語を含む語（範囲の中で。negatives.tsv は登録KWより優先）"),
    ('除外KW', '前段の除外候補（完全一致）／交差除外（自社名・競合名、フレーズ一致）／保留中の除外（保留の候補の上位語、フレーズ一致。LP施策のあとで外す）／共通の除外（アカウント単位）。除外は表記ゆれに広がらないため、ブランド辞書の表記ゆれをすべて出す'),
    ('除外の調整', '除外語が登録KWを止めるとき、フレーズ一致→完全一致に変える。完全一致でも止めるときは除外しない（判定は文字の並びで保守的に行う）'),
    ('広告文の検査', f"本数（見出し{H_MIN}〜{H_MAX}・説明文{D_MIN}〜{D_MAX}）、文字数（半角換算。全角は2）、禁止語、他社名、同じ文の重複、代表KWを含む見出し、根拠（訴求の番号・LP:パーツ番号・定型）"),
    ('上限CPCの目安', f"登録KWのCPC（USD）を検索数で加重平均し×{FX:g}円。目標CPAがあれば 目標CPA×想定CVR（{CVR:g}）を上限。自動入札では上限として使わず、配分と見積もりの参考"),
    ('配分の比率', 'キャンペーンの比率（' + '／'.join(f"{k}={v:g}" for k, v in CSH.items()) + '）を先に決め、配信候補がないキャンペーンの分は他に比率で配り直す。キャンペーンの中は 登録KWの検索数×上限CPCの目安×採否の重み（' + '／'.join(f"{k}={v:g}" for k, v in W.items()) + '）で分ける。方針待ち・見送りは0'),
    ('AI Max', 'ブランド設定を使うためオン。検索語句のマッチングは広告グループでオフ、テキストのカスタマイズはオフ（初期）'),
    ('アセット', 'サイトリンク（文 半角25・説明 半角35、リンク先は別のURL、最少2）／コールアウト（半角25、最少2）／構造化スニペット（ヘッダーはGoogleの決まった一覧から、値 半角25・最少3）／ビジネス名（半角25）／価格（最少3。足りなければ見送り）。画像・ロゴは事業者の元データを使う（LPの切り出しは使わない）'),
    ('価格の総額表示', '広告文・アセットで円の金額を書く文には「税込」を入れる（消費税法の総額表示義務。インターネット広告も対象）'),
    ('事実と仮説', 'KW・検索数・CPC＝観測（LM）／マッチタイプ・除外・配分＝ルールの判定（案）／広告文＝Claudeの案（事業者の確認待ち）／効果＝配信しないと分からない')], columns=['項目', '内容'])
AD = AT.copy()
if len(AD):
    AD['文字数（半角換算）'] = AD['文'].map(width)
    AD['キャンペーン'] = AD['広告グループID'].map(GROW['キャンペーン名'])
GOUT = T[['広告グループ候補ID', '広告グループ名', 'キャンペーン名', '状態', '状態の理由', 'テーマ名', '変化の型', '採否', '登録KW数', '登録KWの検索数',
          'CPC（USD・登録KW加重）', '上限CPCの目安（円）', '上限CPCの根拠', '配分の比率', '月の予算（円）', '予算・入札の状態', '使うLP', '訴求の番号', '表現の注意', '補足']].copy()
GOUT['最終ページURL'] = GOUT['使うLP'].map(lambda v: LPU.get(next((x for x in sp(v) if x in LPU), ''), ''))
CO = {'指名': 0, '競合': 1, '一般_比較検討・購入': 2, '一般_課題認知テスト': 3}
GOUT = GOUT.sort_values(['キャンペーン名', '登録KWの検索数', '広告グループ候補ID'], key=lambda c: c.map(CO) if c.name == 'キャンペーン名' else c, ascending=[True, False, True])
ROUT = R.drop(columns=['グループ内の順位']).sort_values(['キャンペーン', '広告グループ候補ID', '検索数', 'NO', 'マッチタイプ'], ascending=[True, True, False, True, True]) if len(R) else R
with pd.ExcelWriter(OUT, engine='openpyxl') as w:
    hand.to_excel(w, '引き継ぎ情報', index=False)
    CS.to_excel(w, 'キャンペーン', index=False)
    GOUT.to_excel(w, '広告グループ', index=False)
    ROUT.to_excel(w, 'キーワード（入稿用）', index=False)
    SK.sort_values(['広告グループ候補ID', '検索数'], ascending=[True, False]).to_excel(w, '登録しない語', index=False)
    N.to_excel(w, '除外キーワード', index=False)
    CONF_LOG.to_excel(w, '除外の調整', index=False)
    AD.to_excel(w, '広告文（RSA）', index=False)
    ADCHK.to_excel(w, '広告文の検査', index=False)
    (AS.assign(**{'文字数（半角換算）': AS['文'].map(width)}) if len(AS) else AS).to_excel(w, 'アセット', index=False)
    ASCHK.to_excel(w, 'アセットの検査', index=False)
    if CASE:
        tc, tr = TONE.sheet_rows(TN)
        pd.DataFrame(tr, columns=tc).to_excel(w, 'トーン', index=False)
        TNCHK.to_excel(w, 'トーンの検査', index=False)
    TP.to_excel(w, 'テスト計画', index=False)
    REQ.to_excel(w, '事業者への入力依頼', index=False)
    pd.DataFrame([(k, v) for k, v in RU.items()], columns=['項目', '値']).to_excel(w, '後段のルール', index=False)
    defs.to_excel(w, '定義', index=False)
    pd.DataFrame(chk, columns=['検査', '結果', '判定']).to_excel(w, '検査', index=False)
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
wb = load_workbook(OUT)
for ws in wb.worksheets:
    ws.freeze_panes = 'B2'
    for c in ws[1]: c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F3A5F')
    for col in ws.columns:
        Lw = max(len(str(c.value or '')) for c in col[:50]); ws.column_dimensions[col[0].column_letter].width = min(max(8, Lw * 1.6), 50)
        for c in col[1:]: c.alignment = Alignment(wrap_text=True, vertical='top')
wb.save(OUT)
up = os.path.join(os.path.dirname(os.path.abspath(OUT)), 'upload'); os.makedirs(up, exist_ok=True)
for f in os.listdir(up):
    if f.endswith('.csv'): os.remove(os.path.join(up, f))
for name, df in CSVS.items():
    df.to_csv(os.path.join(up, name), index=False, sep='\t', encoding='utf-16', quoting=csv.QUOTE_MINIMAL)
open(os.path.join(up, 'README.txt'), 'w', encoding='utf-8').write(README_UP)
print(OUT); [print('  ', *x) for x in chk]
# 次の会話で読む短い要約（xlsx を開かずに続きを始めるため）
md = os.path.splitext(OUT)[0] + '_要約.md'
L = [f"# {os.path.basename(os.path.splitext(OUT)[0])} の要約", '',
     '次の会話はこの要約と進捗.md だけを読む。直す広告文は `tone.py texts <conf> --channel SEM --ids <広告グループID>` で出し、直したら `sem_post.py check … --case <案件>` で確かめる（xlsx は開かない）。', '',
     '## 検査'] + [f"- {a_}：{b_}（{c_}）" for a_, b_, c_ in chk]
L += ['', '## 広告グループ'] + [f"- {r['広告グループ候補ID']} {r['広告グループ名']}（{r['キャンペーン名']}・{r['状態']}）登録KW {r['登録KW数']}" for _, r in GOUT.iterrows()]
for title, df in (('広告文の検査で NG・注意', ADCHK), ('アセットの検査で NG', ASCHK)):
    x = df[df['判定'].isin(['NG', '注意'] if 'NG・注意' in title else ['NG'])]
    if len(x): L += ['', f'## {title}（{len(x)}）'] + [f"- {' '.join(str(v)[:60] for v in r.values)}" for _, r in x.iterrows()]
if CASE:
    x = TNCHK[TNCHK['判定'] != 'OK']
    L += ['', f'## トーン（{len(TN)}行）'] + [f"- {r['検査']}：{r['判定']}" + (f"（{str(r['結果'])[:60]}）" if r['判定'] in ('NG', '注意') else '') for _, r in x.iterrows()]
L += ['', '## 事業者への入力依頼'] + [f"- {' '.join(str(v)[:50] for v in r.values)}" for _, r in REQ.iterrows()]
open(md, 'w', encoding='utf-8').write('\n'.join(L) + '\n'); print(md)
