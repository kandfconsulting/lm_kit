# 工程07 検索広告（SEM）前段：施策機会DB → 広告グループ候補・充足判定・追加調査・事業者への入力依頼
# 使い方:
#   python sem_pre.py sheet 施策機会DB.xlsx 基本DB.xlsx 照合_訴求.xlsx 設定フォルダ 出力.md     ← 記入用（group_text.tsv を書く前）
#   python sem_pre.py build 施策機会DB.xlsx 基本DB.xlsx 照合_訴求.xlsx 設定フォルダ 出力.xlsx
#   どちらも末尾に --strategy strategy_channel_*.tsv を付けると、戦略判断の割当（施策＝SEM の行）で採否と分け方を直す（2026.11.29j）。
#   付けないときは06から作り、検査に警告を出す。
# 設定フォルダ（雛形は conf_template）：sem_rules.tsv（採否のルール）／business.tsv（事業者の入力。空でよい）
#   ／group_text.tsv（Claudeが書く：広告グループ候補の名前と補足だけ。採否・分類・優先度はスクリプトが決める）
# 仕様：docs/07_sem_前段_仕様.md（07-1 対象の抽出／07-2 組み替え／07-3 充足判定／07-4 追加調査・確認／07-5 対応方針）
# 版2（購買セグメントと選び方のタイプ）：区分・タイプ・主軸の条件は属性表（lmkit/attrs.py の cond・opp・seg）から読む（なければ施策機会DB・照合の列）。
#   案件フォルダは末尾の --case、なければ施策機会DBが p4/ にあればその上。区分・主軸の条件・タイプの情報があるとき（V2）だけ：
#   必須で自社×の条件がある施策機会は保留（商品課題（必須））、共通（SEG00）以外のセグメントの施策機会は対象にしない（受け身の施策）、
#   候補に「主軸の条件（優先）」「タイプ」ほかの列、sem_rules の「タイプで分ける」＝はい ならタイプで広告グループを分ける、
#   主軸の条件（優先寄りで自社○）がある施策機会は表現の注意が強い語で保留にしない（後段の広告文の検査で管理）、
#   競合キャンペーンにその競合への差別化・弱みの件数、弱みだけなら慎重（テスト）。なければ出力は前の版と同じ
import sys, os, re, math, pandas as pd
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import gap

ARGV = sys.argv[1:]; STRAT = ''; CASE = None
if '--strategy' in ARGV:
    i = ARGV.index('--strategy'); STRAT = ARGV[i + 1]; ARGV = ARGV[:i] + ARGV[i + 2:]
if '--case' in ARGV:
    i = ARGV.index('--case'); CASE = ARGV[i + 1]; ARGV = ARGV[:i] + ARGV[i + 2:]
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..')); import attrs
mode = ARGV[0]; OPP, KDB, USP, CONF, OUT = ARGV[1:6]
s = lambda v: '' if pd.isna(v) else str(v).strip()
sp = lambda v: [w for w in re.split('[／/]', s(v)) if w]

# ---------- 設定 ----------
RU = pd.read_csv(os.path.join(CONF, 'sem_rules.tsv'), sep='\t', dtype=str).fillna('')
RU = dict(zip(RU['項目'], RU['値']))
TGT_FIT = sp(RU.get('対象の初期適性', '◎／○／△'))
OK_FIT = sp(RU.get('対象の適合性', '高／中'))
CAMP_N = RU.get('指名のキャンペーン区分', '指名'); CAMP_K = RU.get('競合のキャンペーン区分', '競合')
TYPE_ORD = sp(RU.get('重複の型の順', 'O3／O4／O2／O1'))
SMALL = int(RU.get('小さい候補の検索数', '1000') or 1000)
CV_J = sp(RU.get('別に残すジャーニー', '比較検討／購入'))
ADOPT_REL = sp(RU.get('採用のKWの関連性', '直接')); ADOPT_J = sp(RU.get('採用のジャーニー', '比較検討／購入'))
CARE_T = sp(RU.get('慎重の変化の型', 'O1／O2'))
STRONG = sp(RU.get('表現の注意が強い語', '痩身／医療／妊娠'))
HOLD_FIT = RU.get('保留の自社適合性', '未確定')
SERP_N = int(RU.get('SERPを取る候補数', '10') or 10)
KI_N = int(RU.get('keyword_infoの1回の語数', '500') or 500)
ST_CH = RU.get('戦略判断の施策名', 'SEM')
ST_KEEP = sp(RU.get('戦略で分けて残す役割', '主／補助'))
ST_HOLD = sp(RU.get('戦略で保留にする遷移先', '新しい情報ページ／LPを使わない'))
ST_NONE = RU.get('戦略の割当がない施策機会の採否', '慎重（テスト）')
ST_FREE = sp(RU.get('戦略の主で外す保留', '表現の注意'))
BY_TYPE = RU.get('タイプで分ける', 'いいえ') == 'はい'   # 版2：タイプ（主軸の条件の対象のタイプ）で広告グループを分ける
W = {k: float(v) for k, v in (x.split('=') for x in sp(RU.get('採否の重み', '採用候補=1／慎重（テスト）=0.3／保留=0／除外候補=0')))}
BIZ = pd.read_csv(os.path.join(CONF, 'business.tsv'), sep='\t', dtype=str).fillna('') if os.path.exists(os.path.join(CONF, 'business.tsv')) else pd.DataFrame(columns=['項目', '値', '単位', '説明'])
gp = os.path.join(CONF, 'group_text.tsv')
GT = pd.read_csv(gp, sep='\t', dtype=str).fillna('').set_index('広告グループ候補ID') if os.path.exists(gp) else pd.DataFrame(columns=['名前', '補足'])
biz_v = dict(zip(BIZ['項目'], BIZ['値']))
def num(x):
    try: return float(str(x).replace(',', ''))
    except: return None
CPA = num(biz_v.get('目標CPA', ''))

# ---------- 読み込み ----------
O = pd.read_excel(OPP, sheet_name='施策機会一覧').fillna('')
KL = pd.read_excel(OPP, sheet_name='施策機会_KW対応').fillna('')
CL = pd.read_excel(OPP, sheet_name='施策機会_条件対応').fillna('')
UN = pd.read_excel(OPP, sheet_name='未対応ニーズ').fillna('')
DB = pd.read_excel(KDB, sheet_name='基本DB').fillna('')
BD = pd.read_excel(KDB, sheet_name='ブランド辞書').fillna('')
AP = pd.read_excel(USP, sheet_name='訴求').fillna('')
for c in ['検索数（直近3ヶ月平均）', 'CPC（USD）']:
    DB[c] = pd.to_numeric(DB[c], errors='coerce')
DB = DB.set_index('NO')
O['型'] = O['変化の型'].str[:2]
OD = O.set_index('施策機会ID')

# ---------- 版2：区分・タイプ・主軸の条件（属性表。なければ施策機会DB・照合の列） ----------
CASE = CASE or attrs.case_of(OPP)
AT = attrs.load(CASE) if CASE and attrs.has(CASE) else None
SEG0 = 'SEG00'
CA = AT.get('cond', {}) if AT else {}; OA = AT.get('opp', {}) if AT else {}; SA = AT.get('seg', {}) if AT else {}
def ckub(cid, r=None):   # 条件の区分・対象のタイプ（属性表 cond＞条件対応の列）
    a = CA.get(str(cid), {})
    return (a.get('区分') or (s(r.get('区分')) if r is not None else '') or '不明', a.get('対象のタイプ', ''))
def oseg(oid):
    a = OA.get(oid, {})
    if a.get('セグメント'): return a['セグメント']
    if s(OD.at[oid, 'セグメント']) if 'セグメント' in OD.columns and oid in OD.index else '': return s(OD.at[oid, 'セグメント'])
    m = re.search(r'-(SEG\d+)-', oid); return m.group(1) if m else SEG0
def omain(oid):   # 主軸の条件（優先寄りで自社○）：属性表 opp＞条件対応から求める
    if OA.get(oid, {}).get('主軸の条件'): return [x for x in OA[oid]['主軸の条件'].split('・') if x]
    cs = CL[CL['施策機会ID'] == oid]
    return [r['条件ID'] for _, r in cs.iterrows() if ckub(r['条件ID'], r)[0] == '優先寄り' and s(r['自社']) == '○']
CLK = {(r['施策機会ID'], r['条件ID']): ckub(r['条件ID'], r) for _, r in CL.iterrows()}
V2 = any(k[0] != '不明' for k in CLK.values()) or any(OA.get(o, {}).get('主軸の条件') for o in OA) or any(v.get('層') == 'タイプ' for v in SA.values())
def must_x(oid):   # 必須で自社×の条件
    return [r['条件ID'] for _, r in CL[CL['施策機会ID'] == oid].iterrows() if CLK[(oid, r['条件ID'])][0] == '必須寄り' and s(r['自社']) == '×']
def otype(oid):   # 施策機会のタイプ＝主軸の条件の対象のタイプ
    return list(dict.fromkeys(t for c in omain(oid) for t in ckub(c)[1].split('・') if t))

# ---------- 戦略判断の割当（任意） ----------
SR = {}   # 施策機会ID → {役割, 遷移先, 戦略番号, 言い方}
if STRAT:
    SC = pd.read_csv(STRAT, sep='\t', dtype=str).fillna('')
    SC = SC[SC['施策'] == ST_CH]
    for oid, g in SC.groupby('施策機会ID', sort=False):
        SR[oid] = {k: '／'.join(dict.fromkeys(x for x in g[c] if x)) for k, c in
                   (('役割', '役割'), ('遷移先', '遷移先'), ('戦略番号', '戦略番号'), ('言い方', '言い方'))}
def st_keep(oid): return oid in SR and any(r in SR[oid]['役割'] for r in ST_KEEP)

# ---------- 07-1 対象の抽出 ----------
T = O[O['初期適性_SEM'].isin(TGT_FIT)].copy()
SEGX = sorted(o for o in T['施策機会ID'] if oseg(o) != SEG0) if V2 else []   # 受け身の施策なので、セグメントは共通（SEG00）の行を使う
T = T[~T['施策機会ID'].isin(SEGX)]
TID = set(T['施策機会ID'])
L = KL[KL['施策機会ID'].isin(TID)].copy()
L['型'] = L['施策機会ID'].map(OD['型'])
L['施策機会規模'] = L['施策機会ID'].map(OD['施策機会規模（紐づくKWの検索数）']).astype(float)

def camp_of(no):
    c = s(DB.at[no, '③ キャンペーン区分']) if no in DB.index else ''
    return '指名（自社）' if c == CAMP_N else '競合' if c == CAMP_K else '一般'

def excluded(no): return no in DB.index and s(DB.at[no, '⑤ 対象外']) != ''

# 指名・競合の語（06に紐づかなくても足す）
brand_nos = [no for no in DB.index if s(DB.at[no, '③ キャンペーン区分']) in (CAMP_N, CAMP_K)]
cand_nos = sorted(set(L['NO']) | set(brand_nos))
fit_rank = {f: i for i, f in enumerate(OK_FIT)}; type_rank = {t: i for i, t in enumerate(TYPE_ORD)}

# 自社ブランド名（指名のグループ分け）
own = []
for _, r in BD[BD['区分'] == '自社'].iterrows():
    own.append((s(r['名称']), [s(r['名称'])] + sp(r['表記ゆれ'])))
norm = lambda x: re.sub(r'[\s\-ー・]', '', str(x)).lower()
def own_brand(kw):
    n = norm(kw)
    for name, vs in own:
        if any(norm(v) and norm(v) in n for v in vs): return name
    return own[0][0] if own else '自社'

# ---------- 07-2 組み替え ----------
assign, excl = [], []
for no in cand_nos:
    links = L[L['NO'] == no]
    kw = s(DB.at[no, 'KW']) if no in DB.index else s(links['KW'].iloc[0])
    if excluded(no):
        for _, l in links.iterrows():
            excl.append({'NO': no, 'KW': kw, '施策機会ID': l['施策機会ID'], '施策機会との適合性': l['施策機会との適合性'], 'KWの役割': l['KWの役割'], '除外の理由': f"⑤ 対象外（{s(DB.at[no, '⑤ 理由'])}）", '他の候補への割当': 'なし'})
        if links.empty:
            excl.append({'NO': no, 'KW': kw, '施策機会ID': '', '施策機会との適合性': '', 'KWの役割': '', '除外の理由': f"⑤ 対象外（{s(DB.at[no, '⑤ 理由'])}）", '他の候補への割当': 'なし'})
        continue
    camp = camp_of(no)
    ok = links[links['施策機会との適合性'].isin(OK_FIT)].copy()
    low = links[~links['施策機会との適合性'].isin(OK_FIT)]
    best = None
    if len(ok):
        ok['_f'] = ok['施策機会との適合性'].map(fit_rank); ok['_t'] = ok['型'].map(lambda t: type_rank.get(t, 9))
        best = ok.sort_values(['_f', '_t', '施策機会規模', '施策機会ID'], ascending=[True, True, False, True]).iloc[0]
    for _, l in low.iterrows():
        excl.append({'NO': no, 'KW': kw, '施策機会ID': l['施策機会ID'], '施策機会との適合性': l['施策機会との適合性'], 'KWの役割': l['KWの役割'],
                     '除外の理由': '適合性が低い（' + (s(l['KWの役割']) or '－') + '）' + ('／商品課題（O5）' if l['型'] == 'O5' else ''),
                     '他の候補への割当': 'あり' if (best is not None or camp != '一般') else 'なし'})
    if camp == '一般' and best is None:
        continue   # 適合性が低い紐づけしかない語は除外候補KWだけに残る
    d = DB.loc[no] if no in DB.index else None
    a = {'NO': no, 'KW': kw, 'キャンペーン': camp,
         '検索数': float(d['検索数（直近3ヶ月平均）']) if d is not None and not pd.isna(d['検索数（直近3ヶ月平均）']) else float(links['検索数'].max() if len(links) else 0),
         'CPC（USD）': d['CPC（USD）'] if d is not None else None, '競合度': s(d['競合度']) if d is not None else '',
         'ジャーニー': s(d['② ジャーニー']) if d is not None else '', '区分': s(d['区分']) if d is not None else '',
         '競合ブランド': s(d['競合ブランド']) if d is not None else '',
         '施策機会ID': best['施策機会ID'] if best is not None else '', 'GID': best['GID'] if best is not None else '',
         'KWの関連性': best['KWの関連性'] if best is not None else '直接', '施策機会との適合性': best['施策機会との適合性'] if best is not None else '',
         '紐づく施策機会（すべて）': '／'.join(sorted(links['施策機会ID'])), '割当の理由': ''}
    if camp == '指名（自社）':
        a['候補キー'] = f"N-{own_brand(kw)}"
        a['割当の理由'] = '③ 指名'
    elif camp == '競合':
        b = sp(a['競合ブランド'])[0] if a['競合ブランド'] else 'その他'
        a['候補キー'] = f"K-{b}"; a['割当の理由'] = '③ 競合'
    else:
        a['候補キー'] = f"{best['施策機会ID']}-{best['GID']}"
        if V2 and BY_TYPE and otype(best['施策機会ID']): a['候補キー'] += '-' + '・'.join(otype(best['施策機会ID']))   # タイプで分ける
        a['割当の理由'] = '紐づき1つ' if len(ok) == 1 else f"重複{len(ok)}件から：適合性{best['施策機会との適合性']}・{best['型']}"
    a['候補キー_元'] = a['候補キー']
    assign.append(a)
A = pd.DataFrame(assign)
EX = pd.DataFrame(excl, columns=['NO', 'KW', '施策機会ID', '施策機会との適合性', 'KWの役割', '除外の理由', '他の候補への割当'])

# 小さい候補を「その他」にまとめる
vol = A.groupby('候補キー')['検索数'].sum()
def theme_of(oid): return oid.split('-')[0] if oid else ''
for i, r in A.iterrows():
    if vol[r['候補キー']] >= SMALL: continue
    if r['キャンペーン'] == '一般' and STRAT and st_keep(r['施策機会ID']):
        A.at[i, '候補キー'] = f"{r['施策機会ID']}-ETC"   # 戦略の主・補助は他の型と混ぜない
        A.at[i, '割当の理由'] += '／小さい候補をまとめた（戦略の' + SR[r['施策機会ID']]['役割'] + 'のため施策機会ごと）'
    elif r['キャンペーン'] == '一般':
        th = theme_of(r['施策機会ID'])
        cv = any(j in r['ジャーニー'] for j in CV_J)
        A.at[i, '候補キー'] = f"{th}-ETC-CV" if cv else f"{th}-ETC"
        if V2 and BY_TYPE and otype(r['施策機会ID']): A.at[i, '候補キー'] += '-' + '・'.join(otype(r['施策機会ID']))   # タイプを混ぜない
        A.at[i, '割当の理由'] += '／小さい候補をまとめた'
    elif r['キャンペーン'] == '競合':
        A.at[i, '候補キー'] = 'K-その他'; A.at[i, '割当の理由'] += '／小さい候補をまとめた'
A = A.rename(columns={'候補キー': '広告グループ候補ID'})

# ---------- LP・訴求（施策機会ごと） ----------
AP['key'] = AP['テーマID'].astype(str) + '#' + AP['番号'].astype(str)
APD = AP.set_index('key')
def opp_lp(oid):
    """訴求があればその使うLP（L01を含めばL01）、なければ条件のLP対応（今のLPで受けられる・一部・訴求を足せばはL01）。"""
    cs = CL[CL['施策機会ID'] == oid]
    refs = [k for v in cs['訴求（テーマ#番号）'] for k in sp(v) if k in APD.index]
    lp_corr = '／'.join(dict.fromkeys(x for v in cs['LP対応'] for x in sp(v))) or '（紐づく条件なし）'
    if refs:
        lps = list(dict.fromkeys(s(APD.at[k, '使うLP']) for k in refs))
        lp = next((x for x in lps if x.startswith('L')), lps[0])
        return lp, lp_corr, '／'.join(refs)
    corr = list(cs['LP対応'])
    if any(x in ('今のLPで受けられる', '一部を受けている', '訴求を足せば受けられる') for v in corr for x in sp(v)): return 'L01', lp_corr, ''
    if any('ページが要る' in v for v in corr): return '新しいLP', lp_corr, ''
    if len(cs) and all('応えられない' in v for v in corr): return '—', lp_corr, ''
    return 'L01', lp_corr + '（今のLPで受ける前提）', ''
LP = {oid: opp_lp(oid) for oid in TID}

def strong(txt): return [w for w in STRONG if w in txt]

# ---------- 07-5 対応方針（KWごと） ----------
def judge_kw(r, skip_strong=False):
    if r['キャンペーン'] == '指名（自社）': return '採用候補', '指名（自社）'
    if r['キャンペーン'] == '競合': return '採用候補', '競合（表現の注意：他社名の使用）'
    o = OD.loc[r['施策機会ID']]
    if o['型'] == 'O5': return '除外候補', '商品課題（O5）'
    mx = must_x(r['施策機会ID']) if V2 else []   # 必須の条件を満たさないのに広告で集めない（方針4・6）
    if mx:
        kinds = set(CL.loc[(CL['施策機会ID'] == r['施策機会ID']) & CL['条件ID'].isin(mx), '種類'])
        return ('保留', '商品課題（必須）：' + '・'.join(mx)) if kinds - {'情報'} else ('保留', '必須の条件の情報がない（情報を足すまで）：' + '・'.join(mx))
    lp = LP[r['施策機会ID']][0]
    if lp in ('新しいLP', '—'): return '保留', '遷移先が新しいLP（LP施策の待ち）' if lp == '新しいLP' else '遷移先LPなし'
    st = [] if skip_strong else strong(s(o['表現の注意']))
    if st and V2 and omain(r['施策機会ID']): st = []   # 主軸の条件（優先寄りで自社○）があれば表現の注意では保留にしない（後段の広告文の検査で管理）
    if st: return '保留', '表現の注意が強い（' + '・'.join(st) + '）'
    if s(o['自社適合性']).startswith(HOLD_FIT): return '保留', '自社が不明の条件がある'
    if r['KWの関連性'] in ADOPT_REL and any(j in r['ジャーニー'] for j in ADOPT_J): return '採用候補', 'KWの関連性が直接×比較検討・購入×今のLP'
    if o['型'] in CARE_T: return '慎重（テスト）', f"一般の語で課題認知（{o['型']}）"
    why = []
    if r['KWの関連性'] not in ADOPT_REL: why.append(f"関連性が{r['KWの関連性']}")
    if not any(j in r['ジャーニー'] for j in ADOPT_J): why.append(f"ジャーニーが{r['ジャーニー'] or '－'}")
    return '慎重（テスト）', '採用の条件を満たさない（' + '・'.join(why) + '）'
def intent_fit(r):
    cv = any(j in r['ジャーニー'] for j in ADOPT_J); d = r['KWの関連性'] in ADOPT_REL or r['キャンペーン'] != '一般'
    return '高' if cv and d else '中' if (cv or d) else '低'
def judge_st(r):
    a, why = judge_kw(r)
    if not STRAT or r['キャンペーン'] != '一般' or a == '除外候補': return a, why
    oid = r['施策機会ID']
    if a == '保留' and '表現の注意' in ST_FREE and why.startswith('表現の注意が強い') and st_keep(oid):
        a2, why2 = judge_kw(r, skip_strong=True)   # 戦略の主・補助は表現の注意で止めず、後段の広告文の検査で管理する
        if a2 != '保留': return a2, why2 + f"（戦略の{SR[oid]['役割']}のため表現の注意（{why[9:-1]}）では保留にしない。後段の広告文で管理）"
        return a2, why2
    if a in ('保留', '除外候補'): return a, why
    if oid not in SR:
        return (ST_NONE, f"戦略判断で検索広告の割当なし（{a}から下げた）") if RANK0[a] < RANK0[ST_NONE] else (a, why)
    dest = SR[oid]['遷移先']
    if any(d in dest for d in ST_HOLD): return '保留', f"戦略判断：遷移先が{dest}（LP施策の待ち）"
    return a, why
RANK0 = {'採用候補': 0, '慎重（テスト）': 1, '保留': 2, '除外候補': 3}
# 版2：競合キャンペーン：その競合への差別化（自社が上）・弱み（競合が上）の件数（照合の比較シート）。弱みだけなら慎重（テスト）
GR3 = {'○': 3, '△': 2, '×': 1}
CMPX = pd.read_excel(USP, sheet_name='比較').fillna('')   # 方針6。区分によらない（2026-12-01 波2のまとめで決定）
def rival(b):
    hit = [c for c in CMPX.columns if c not in ('自社',) and norm(c) and (norm(c) in norm(b) or norm(b) in norm(c))] if len(CMPX) and b else []
    if not hit: return None
    d = CMPX[CMPX['自社'].isin(GR3) & CMPX[hit[0]].isin(GR3)]
    return int((d['自社'].map(GR3) > d[hit[0]].map(GR3)).sum()), int((d['自社'].map(GR3) < d[hit[0]].map(GR3)).sum()), hit[0]
RIV = {}
def judge_v2(r):
    a, why = judge_st(r)
    if r['キャンペーン'] == '競合':
        b = sp(r['競合ブランド'])[0] if r['競合ブランド'] else ''
        if b not in RIV: RIV[b] = rival(b)
        x = RIV[b]
        if x and x[0] == 0 and x[1] > 0: return '慎重（テスト）', f'競合（{b}）への弱みだけ（差別化0・弱み{x[1]}）。テストで確かめる'
    return a, why
A[['採否', '採否の理由']] = A.apply(lambda r: pd.Series(judge_v2(r)), axis=1)
A['購入意図との適合'] = A.apply(intent_fit, axis=1)
A['テーマID'] = A['施策機会ID'].map(theme_of)
A['CPCあり'] = A['CPC（USD）'].notna()

# ---------- 広告グループ候補 ----------
RANK = {'採用候補': 0, '慎重（テスト）': 1, '保留': 2, '除外候補': 3}
def wavg(g):
    h = g[g['CPCあり']]
    return round((h['CPC（USD）'] * h['検索数']).sum() / h['検索数'].sum(), 2) if len(h) and h['検索数'].sum() > 0 else (round(h['CPC（USD）'].mean(), 2) if len(h) else None)
def wmode(g, col):
    v = g.groupby(col)['検索数'].sum()
    v = v[v.index != '']
    return v.sort_values(ascending=False).index[0] if len(v) else ''
camp_cpc = {c: wavg(g) for c, g in A.groupby('キャンペーン')}
G = []
for gid, g in A.groupby('広告グループ候補ID'):
    g = g.sort_values(['検索数', 'NO'], ascending=[False, True])
    camp = g['キャンペーン'].iloc[0]
    oids = [x for x in dict.fromkeys(g.groupby('施策機会ID')['検索数'].sum().sort_values(ascending=False).index) if x]
    rel = sorted(set(x for v in g['紐づく施策機会（すべて）'] for x in sp(v)))
    th = list(dict.fromkeys(theme_of(x) for x in oids))
    lps = list(dict.fromkeys(LP[x][0] for x in oids)) if oids else ['L01']
    lpc = list(dict.fromkeys(LP[x][1] for x in oids)) if oids else ['指名・競合（今のLP）']
    vsum = g['検索数'].sum()
    av = g.groupby('採否')['検索数'].sum()
    adopt = sorted(av.index, key=lambda k: (-av[k], RANK[k]))[0]
    cpc = wavg(g)
    caution = list(dict.fromkeys(s(OD.at[x, '表現の注意']) for x in oids)) if oids else []
    if camp == '競合': caution = ['広告文に他社名・他社の商標を使わない。他社を下げる比較をしない'] + caution
    G.append({'広告グループ候補ID': gid, '名前': '', '補足': '', 'キャンペーン': camp,
              'テーマID': '／'.join(th), 'テーマ名': '／'.join(dict.fromkeys(s(OD.at[x, 'テーマ名']) for x in oids)),
              '施策機会ID': '／'.join(oids), '関連する施策機会（重複で統合）': '／'.join(x for x in rel if x not in oids),
              '変化の型': '／'.join(dict.fromkeys(s(OD.at[x, '変化の型']) for x in oids)) if oids else '—（指名・競合）',
              'GID': '／'.join(dict.fromkeys(x for x in g['GID'] if x)),
              '代表KW': ' / '.join(g['KW'].head(3)), 'KW数': len(g), '施策対象規模（検索数）': int(vsum),
              'CPC（USD・加重平均）': cpc, 'CPCがない語': int((~g['CPCあり']).sum()), '競合度': wmode(g, '競合度'),
              '購入意図との適合': wmode(g, '購入意図との適合'),
              '採否': adopt, '採否の内訳（検索数）': '／'.join(f"{k} {int(av[k])}" for k in sorted(av.index, key=lambda k: RANK[k])),
              '採否の理由': wmode(g[g['採否'] == adopt], '採否の理由'),
              '訴求ポイント': '\n'.join(dict.fromkeys(s(OD.at[x, '提供情報（訴求ポイント）']) for x in oids)) if oids else '（後段で決める：指名・競合）',
              '訴求の番号': '／'.join(x for x in dict.fromkeys(LP[o][2] for o in oids) if x),
              '使うLP': '／'.join(lps), 'LP対応': '／'.join(lpc), '表現の注意': '\n'.join(c for c in caution if c),
              '消費者側の阻害要因': '\n'.join(dict.fromkeys(s(OD.at[x, '消費者側の阻害要因']) for x in oids)) if oids else '',
              '確度': '／'.join(dict.fromkeys(s(OD.at[x, '確度']) for x in oids)) if oids else '観測（指名・競合の検索数）'})
    if V2:   # 版2：主軸の条件（優先）・タイプ・必須の条件・訴求（後段の検査で使う）・競合への差別化と弱み
        mains = list(dict.fromkeys(c for x in oids for c in omain(x)))
        musts = list(dict.fromkeys(cid for x in oids for (o_, cid), k in CLK.items() if o_ == x and k[0] == '必須寄り'))
        refs = [k for x in oids for v in CL.loc[CL['施策機会ID'] == x, '訴求（テーマ#番号）'] for k in sp(v) if k in APD.index]
        def kubs(k): return [CLK.get((x, c), ckub(c))[0] for x in oids for c in sp(APD.at[k, '根拠の条件ID'])]
        G[-1]['主軸の条件（優先）'] = '・'.join(mains)
        G[-1]['タイプ'] = '・'.join(dict.fromkeys(t for x in oids for t in otype(x)))
        G[-1]['必須の条件'] = '・'.join(musts)
        G[-1]['主軸の訴求'] = '／'.join(dict.fromkeys(k for k in refs if any(c in mains for c in sp(APD.at[k, '根拠の条件ID']))))
        G[-1]['守るの訴求'] = '／'.join(dict.fromkeys(k for k in refs if kubs(k) and all(v == '必須寄り' for v in kubs(k))))
        G[-1]['タイプの訴求'] = '／'.join(dict.fromkeys(f"{t}:{k}" for k in refs for c in sp(APD.at[k, '根拠の条件ID']) for t in ckub(c)[1].split('・') if t))
    bb = sp(g['競合ブランド'].iloc[0])[0] if camp == '競合' and g['競合ブランド'].iloc[0] else ''   # 競合への差別化・弱み（方針6。区分によらない）
    x_ = RIV.get(bb) if bb else None
    G[-1]['この競合への差別化・弱み'] = (f"差別化 {x_[0]}・弱み {x_[1]}（照合の{x_[2]}）" if x_ else '照合にない競合') if camp == '競合' and bb else ''
    G[-1]['弱みだけの競合'] = '○' if x_ and x_[0] == 0 and x_[1] > 0 else ''
    if STRAT:
        G[-1]['戦略番号'] = '／'.join(dict.fromkeys(SR[x]['戦略番号'] for x in oids if x in SR))
        G[-1]['戦略の役割'] = '／'.join(f"{x}：{SR[x]['役割']}" for x in oids if x in SR) or ('—（指名・競合）' if camp != '一般' else '割当なし')
        G[-1]['言い方（戦略）'] = '\n'.join(dict.fromkeys(SR[x]['言い方'] for x in oids if x in SR and SR[x]['言い方']))
G = pd.DataFrame(G)
# 実行の優先度（仮）
def prio(r):
    cpc = r['CPC（USD・加重平均）']; sub = ''
    if cpc is None or pd.isna(cpc): cpc = camp_cpc.get(r['キャンペーン']) or 0; sub = '（CPCはキャンペーンの平均で代替）'
    v = r['施策対象規模（検索数）'] * cpc * W.get(r['採否'], 0)
    return round(v, 1), sub
G[['優先度の値', '_sub']] = G.apply(lambda r: pd.Series(prio(r)), axis=1)
G['優先度の状態'] = ('仮（目標CPAの入力なし）' if CPA is None else '目標CPAあり') + G['_sub']
G = G.drop(columns='_sub')
G['実行の優先度'] = G['優先度の値'].rank(ascending=False, method='min').astype(int).astype(object)
G.loc[G['優先度の値'] == 0, '実行の優先度'] = '—（重み0）'
CO = {'指名（自社）': 0, '競合': 1, '一般': 2}
G = G.sort_values(['キャンペーン', '優先度の値', '施策対象規模（検索数）', '広告グループ候補ID'], key=lambda c: c.map(CO) if c.name == 'キャンペーン' else c, ascending=[True, False, False, True]).reset_index(drop=True)
for i, r in G.iterrows():
    if r['広告グループ候補ID'] in GT.index:
        G.at[i, '名前'] = s(GT.at[r['広告グループ候補ID'], '名前']); G.at[i, '補足'] = s(GT.at[r['広告グループ候補ID'], '補足'])

# ---------- 記入用 ----------
if mode == 'sheet':
    out = ['# 記入：group_text.tsv（広告グループ候補の名前と補足）', '', '名前は短く（広告グループ名に使える長さ）。補足は1行。採否・分類・優先度はスクリプトが決めるので書かない。', '',
           f'候補 {len(G)}（指名 {(G.キャンペーン=="指名（自社）").sum()}・競合 {(G.キャンペーン=="競合").sum()}・一般 {(G.キャンペーン=="一般").sum()}）', '']
    for _, r in G.iterrows():
        out += [f"## {r['広告グループ候補ID']}（{r['キャンペーン']}・{r['採否']}）",
                f"- テーマ：{r['テーマ名'] or '—'}｜変化の型：{r['変化の型']}｜GID：{r['GID'] or '—'}",
                f"- 代表KW：{r['代表KW']}｜KW {r['KW数']}語・検索数 {r['施策対象規模（検索数）']:,}",
                f"- 採否の理由：{r['採否の理由']}｜使うLP：{r['使うLP']}", '']
    open(OUT, 'w').write('\n'.join(out) + '\n'); print(OUT, len(G), '件'); sys.exit()

# ---------- 07-3 充足判定（gap.py） ----------
top = G[G['採否'].isin(['採用候補', '慎重（テスト）'])].sort_values(['施策対象規模（検索数）', '広告グループ候補ID'], ascending=[False, True]).head(SERP_N)['広告グループ候補ID'].tolist()
biz_blank = [r['項目'] for _, r in BIZ.iterrows() if s(r['値']) == '']
UQ = UN[UN['区分'] == '要確認']
units = [dict(r, ID=r['広告グループ候補ID']) for _, r in G.iterrows()]
def j_kw(u):
    n = u['CPCがない語']
    return ('不足', f"CPCがない語 {n}（LM keyword_info で取る）") if n else ('充足', '基本DBに検索数・CPC・競合度あり')
def j_intent(u): return ('充足', f"ジャーニーは基本DB、施策機会は06（{u['変化の型']}）")
def j_appeal(u):
    if u['キャンペーン'] != '一般': return ('充足', '指名・競合は後段で広告文を決める')
    if u['訴求ポイント'] and u['訴求ポイント'] not in ('－', '—'): return ('充足', '照合_訴求・06の提供情報（案）')
    return ('不足', '訴求がない（仮説で出す）')
def j_effect(u): return ('不足', 'クリック率・購入率は配信しないと分からない（テスト計画にする）')
def j_lp(u):
    if '新しいLP' in u['使うLP'] and not re.search(r'L\d', u['使うLP']): return ('保留', '新しいLP（LP施策の待ち）', '')
    if u['使うLP'] in ('—', ''): return ('見送り', '遷移先LPなし（商品では応えられない）')
    return ('充足', u['使うLP'] + '（' + u['LP対応'] + '）')
def j_fit(u): return ('充足', f"ルール判定：{u['購入意図との適合']}")
def j_serp(u):
    if u['広告グループ候補ID'] in top: return ('不足', f"上位{SERP_N}候補（検索数順）：代表KWの SERP を取る（任意）")
    if u['採否'] in ('保留', '除外候補'): return ('見送り', f"{u['採否']}のため今は取らない")
    return ('見送り', f"上位{SERP_N}候補の外")
def j_biz(u): return ('不足', '未入力：' + '／'.join(biz_blank)) if biz_blank else ('充足', 'business.tsv に入力あり')
def j_unc(u):
    th = sp(u['テーマID']); q = UQ[UQ['テーマID'].isin(th)]
    if len(q): return ('不足', '／'.join(f"{r['条件ID']} {r['内容']}" for _, r in q.iterrows()))
    return ('充足', '未確定の条件なし' if th else '—（指名・競合）')
ITEMS = [
    {'項目': 'KW・検索数・CPC・競合度', '取得元': '基本DB', 'ないときの分類': '調査で取得可能', '判定': j_kw},
    {'項目': '検索意図・ジャーニー', '取得元': '06・基本DB', 'ないときの分類': '', '判定': j_intent},
    {'項目': '訴求・裏付け・表現の注意', '取得元': '照合_訴求', 'ないときの分類': '実行しないと分からない', '判定': j_appeal},
    {'項目': '訴求の効果（クリック率・購入率）', '取得元': '配信の実績', 'ないときの分類': '実行しないと分からない', '判定': j_effect},
    {'項目': '遷移先LP', '取得元': '照合_訴求（使うLP）', 'ないときの分類': '', '判定': j_lp},
    {'項目': '購入意図との適合', '取得元': 'ルール（ジャーニー×KWの関連性）', 'ないときの分類': '', '判定': j_fit},
    {'項目': '競合の広告文・SERP', '取得元': 'LM serp／ai_overview', 'ないときの分類': '調査で取得可能', '判定': j_serp},
    {'項目': '目標CPA・予算・CV実績・粗利', '取得元': 'business.tsv', 'ないときの分類': '事業者の保有情報が必要', '判定': j_biz},
    {'項目': '価格・保証など未確定の条件', '取得元': '06の未対応ニーズ（要確認）', 'ないときの分類': '事業者の保有情報が必要', '判定': j_unc},
]
GAP = gap.evaluate(units, ITEMS).rename(columns={'ID': '広告グループ候補ID'})
GS = gap.summary(GAP)

# ---------- 07-4 追加調査・事業者への入力依頼 ----------
noc = A[(~A['CPCあり']) & (A['採否'] != '除外候補')]
res = [{'調査': 'CPC・競合度の取得', 'ツール': 'LM keyword_info', '対象': f"割当KWのうちCPCがない語 {len(noc)}（指名 {(noc.キャンペーン=='指名（自社）').sum()}・競合 {(noc.キャンペーン=='競合').sum()}・一般 {(noc.キャンペーン=='一般').sum()}）",
        '件数': len(noc), '呼び出し回数（見積もり）': math.ceil(len(noc) / KI_N) if len(noc) else 0, '必須・任意': '必須（優先度の計算に使う）', '状態': '未実施',
        '備考': f"{KI_N}語ずつ依頼。検索数が小さくCPCが返らない語は残る"}]
tg = G[G['広告グループ候補ID'].isin(top)]
res.append({'調査': '競合の広告文・SERP', 'ツール': 'LM serp（必要なら ai_overview）', '対象': '上位候補の代表KW1語：' + ' / '.join(tg['代表KW'].str.split(' / ').str[0]),
            '件数': len(tg), '呼び出し回数（見積もり）': len(tg), '必須・任意': '任意（後段の広告文の参考）', '状態': '未実施', '備考': f"採用候補・慎重（テスト）の検索数の上位{SERP_N}候補だけ"})
RES = pd.DataFrame(res)
req = []
for _, r in BIZ.iterrows():
    if s(r['値']) == '':
        req.append({'番号': '', '区分': 'business.tsv', '項目': r['項目'], 'なぜ要るか': s(r['説明']), '対象': '検索広告の全体', '単位': s(r['単位']), '回答': ''})
for cont, q in UQ.groupby('内容', sort=False):
    req.append({'番号': '', '区分': '未確定の条件（06）', '項目': cont, 'なぜ要るか': '値が不明で、照合・訴求が「仮」のまま（自社の単品価格・他社の価格の確認を含む）。' + '／'.join(dict.fromkeys(q['扱い'])),
                '対象': '／'.join(f"{a}（{b}）" for a, b in zip(q['テーマID'], q['テーマ名'])), '単位': '', '回答': ''})
REQ = pd.DataFrame(req, columns=['番号', '区分', '項目', 'なぜ要るか', '対象', '単位', '回答'])
REQ['番号'] = [f"Q{i+1:02d}" for i in range(len(REQ))]

# ---------- 検査 ----------
chk = []
dup = A['NO'].duplicated().sum(); chk.append(('KWの重複割当', str(dup), 'OK' if dup == 0 else 'NG'))
cov = set(x for v in G['施策機会ID'] for x in sp(v)) | set(x for v in G['関連する施策機会（重複で統合）'] for x in sp(v)) | set(EX['施策機会ID'])
miss = sorted(TID - cov); chk.append(('SEM対象の施策機会の網羅', f"対象 {len(TID)}／候補か除外に入る {len(TID & cov)}" + (f"（入らない：{'／'.join(miss)}）" if miss else ''), 'OK' if not miss else 'NG'))
nolp = G[(G['採否'] == '採用候補') & ~G['使うLP'].str.contains(r'L\d')]['広告グループ候補ID'].tolist()
chk.append(('採用候補の遷移先LP', '／'.join(nolp) or 'すべてあり', 'OK' if not nolp else 'NG'))
kari = (G['優先度の状態'].str.startswith('仮')).sum()
chk.append(('未確定は「仮」のまま', f"目標CPA {'なし' if CPA is None else 'あり'}／優先度が仮の候補 {kari}／{len(G)}", 'OK' if (CPA is not None or kari == len(G)) else 'NG'))
allkw = set(A['NO']) | set(EX['NO']); tgt_all = set(cand_nos)
chk.append(('対象KWの行き先', f"対象 {len(tgt_all)}／割当 {len(A)}・除外だけ {len(set(EX['NO']) - set(A['NO']))}", 'OK' if allkw == tgt_all else 'NG'))
nm = (G['名前'] == '').sum(); chk.append(('group_text.tsv の名前', f"未記入 {nm}", 'OK' if nm == 0 else '要記入'))
extra = sorted(set(GT.index) - set(G['広告グループ候補ID'])); chk.append(('group_text.tsv の余分なID', '／'.join(extra) or 'なし', 'OK' if not extra else '要確認'))
if STRAT:
    nt = sorted(x for x in SR if x not in TID)
    chk.append(('戦略判断の割当', f"{os.path.basename(STRAT)}（{ST_CH} の施策機会 {len(SR)}）" + (f"／SEMの対象外：{'／'.join(nt)}" if nt else ''), 'OK' if not nt else '注意'))
else:
    chk.append(('戦略判断の割当', 'なし（06から作った。--strategy で strategy_channel_*.tsv を渡す）', '注意'))
if V2:
    chk.append(('共通以外のセグメントの施策機会（受け身の施策では使わない）', '／'.join(SEGX) or 'なし', '注意' if SEGX else 'OK'))
    hm = A[A['採否の理由'].str.startswith(('商品課題（必須）', '必須の条件の情報がない'))]['施策機会ID'].unique().tolist()
    chk.append(('保留（必須で自社×：商品課題（必須）・必須の条件の情報がない）', '／'.join(hm) or 'なし', '注意' if hm else 'OK'))
    nm_ = G[(G['キャンペーン'] == '一般') & (G['採否'] == '採用候補') & (G['主軸の条件（優先）'] == '')]['広告グループ候補ID'].tolist()
    chk.append(('主軸の条件（優先）がない採用候補', '／'.join(nm_) or 'なし', '注意' if nm_ else 'OK'))
chk.append(('採否の内訳（候補）', '・'.join(f"{k} {v}" for k, v in G['採否'].value_counts().reindex(list(RANK)).dropna().astype(int).items()), '注意'))
chk.append(('採否の内訳（KWの検索数）', '・'.join(f"{k} {int(v):,}" for k, v in A.groupby('採否')['検索数'].sum().reindex(list(RANK)).dropna().items()), '注意'))
chk.append(('事業者への入力依頼', f"{len(REQ)} 件（前段はここで区切ってよい）", '注意' if len(REQ) else 'OK'))

# ---------- 出力 ----------
hand = pd.DataFrame([('ファイルの種類', '工程07 検索広告（SEM）前段：広告グループ候補・充足判定・追加調査・事業者への入力依頼（後段＝設計は別の会話）'),
    ('元のファイル', ' ／ '.join(os.path.basename(p) for p in (OPP, KDB, USP))),
    ('照合キー', '広告グループ候補ID（一般＝施策機会ID-GID、まとめ＝テーマID-ETC／ETC-CV、指名＝N-ブランド、競合＝K-ブランド）。KWは基本DBのNO、施策機会は06の施策機会ID'),
    ('件数', f"広告グループ候補 {len(G)}（指名 {(G.キャンペーン=='指名（自社）').sum()}・競合 {(G.キャンペーン=='競合').sum()}・一般 {(G.キャンペーン=='一般').sum()}）・割当KW {len(A)}・除外候補KW {len(EX)}（{EX['NO'].nunique()}語）・入力依頼 {len(REQ)}"),
    ('戦略判断', (f"{os.path.basename(STRAT)} の {ST_CH} の行で直した（主・補助は他の型と混ぜない／遷移先が{'・'.join(ST_HOLD)}は保留／割当なしは{ST_NONE}まで）") if STRAT else 'なし（06から作った）'),
    ('状態', '案（ルールで生成。名前と補足だけ Claude が記入。優先度は' + ('仮：目標CPAの入力なし' if CPA is None else '目標CPAあり') + '）'),
    ('後段で読むシート', '広告グループ候補（採否が採用候補・慎重（テスト））→ KW割当。保留は LP施策・事業者の回答を待って前段を作り直す')], columns=['項目', '内容'])
defs = pd.DataFrame([
    ('対象', f"施策機会一覧の 初期適性_SEM が {'・'.join(TGT_FIT)}（△も対象）の施策機会と、その KW対応のうち適合性 {'・'.join(OK_FIT)} の語。基本DBの ③ が {CAMP_N}・{CAMP_K} の語は06に紐づかなくても足す。⑤ 対象外は除く"),
    ('キャンペーン', '指名（自社）／競合／一般（カテゴリ）。自社と競合は別のキャンペーン'),
    ('広告グループ候補', f"一般＝GID×施策機会。指名＝自社ブランドごと。競合＝競合ブランドごと。検索数{SMALL:,}未満は一般はテーマの「その他」（{'・'.join(CV_J)}の語は「その他（比較検討・購入）」）、競合は「競合-その他」にまとめる"),
    ('1つのKWは1つの候補', f"重複は適合性（{'＞'.join(OK_FIT)}）→ 変化の型（{'＞'.join(TYPE_ORD)}）→ 施策機会規模の順で1つに決める。他の紐づけは「関連する施策機会（重複で統合）」に残す"),
    ('施策対象規模', '候補に入れたKWの検索数の合計（07で初めて出す）。06の施策機会規模・テーマ規模とは別。KWは重複しないので足し合わせられる'),
    ('CPC・競合度', 'CPCは基本DBの値（USD）を検索数で加重平均。競合度は検索数が最も多い値'),
    ('使うLP', '施策機会に紐づく訴求があればその使うLP（L01を含めばL01）、なければ条件のLP対応（今のLPで受けられる・一部・訴求を足せば→L01、ページが要るだけ→新しいLP、条件なし→今のLPで受ける前提）'),
    ('購入意図との適合', f"高＝関連性 {'・'.join(ADOPT_REL)}（または指名・競合）かつジャーニーが {'・'.join(ADOPT_J)}／中＝どちらか一方／低＝どちらもない"),
    ('採否（KWごと）', f"上から順に当てはめる：指名・競合→採用候補／O5→除外候補／遷移先が新しいLP→保留／表現の注意に「{'・'.join(STRONG)}」→保留／自社適合性が「{HOLD_FIT}」→保留／関連性 直接×比較検討・購入×今のLP→採用候補／{'・'.join(CARE_T)}→慎重（テスト）／それ以外→慎重（テスト）"),
    ('戦略判断（--strategy）', f"strategy_channel の施策＝{ST_CH} の行を読む。役割が{'・'.join(ST_KEEP)}の施策機会は小さくても他の型と混ぜず「施策機会ID-ETC」にまとめる。一般のKWは、遷移先が{'・'.join(ST_HOLD)}なら保留、割当のない施策機会は採用候補を{ST_NONE}に下げる（保留・除外はそのまま）。主・補助の施策機会は「' + '・'.join(ST_FREE) + '」による保留をかけない（後段の広告文で管理）。指名・競合は変えない"),
    ('採否（候補）', 'KWの採否のうち検索数が最も多いもの。内訳は「採否の内訳（検索数）」'),
    ('除外候補KW', '適合性が低い紐づけ（競合手段の理解など）と⑤ 対象外。消さずに残す。「他の候補への割当：あり」の語は別の施策機会で候補に入っている'),
    ('実行の優先度', '施策対象規模×CPC×採否の重み（' + '／'.join(f"{k}={v:g}" for k, v in W.items()) + '）の順位。目標CPAの入力がない間は「仮」。CPCがない候補はキャンペーンの平均CPCで代替'),
    ('充足判定の状態', '充足／不足（4分類のどれか）／保留（LP施策の待ち）／見送り（対応する価値が低い・実現困難。理由を記録）'),
    ('4分類', '調査で取得可能／事業者の保有情報が必要／実行しないと分からない（テスト計画にする）／対応する価値が低い・実現困難（見送り）'),
    *([('版2：区分・タイプ', f"属性表（cond・opp・seg）の区分・主軸の条件・対象のタイプを読む。必須で自社×の条件がある施策機会は保留を O5 の次に当てる（理由：商品・価格・オファーの条件なら商品課題（必須）、情報の条件なら必須の条件の情報がない）。共通以外のセグメントの施策機会は対象にしない（受け身の施策）。主軸の条件（優先寄りで自社○）がある施策機会は表現の注意が強い語で保留にしない（後段の広告文で管理）。タイプ＝主軸の条件の対象のタイプ（タイプで分ける：{'はい' if BY_TYPE else 'いいえ'}。はいなら広告グループ候補IDの末尾にタイプ）。競合キャンペーンは、照合の比較でその競合に自社が上（差別化）・下（弱み）の条件の数。弱みだけなら慎重（テスト）。主軸の訴求・守るの訴求・タイプの訴求は後段の見出しの検査で使う")] if V2 else []),
    ('事実と仮説', 'KW・検索数・CPC＝観測／採否・優先度＝ルールの判定（案）／訴求＝照合の案／訴求の効果＝配信しないと分からない')], columns=['項目', '内容'])
KWOUT = A[['NO', 'KW', 'キャンペーン', '広告グループ候補ID', '施策機会ID', 'GID', 'テーマID', '検索数', 'CPC（USD）', '競合度', 'ジャーニー', 'KWの関連性', '施策機会との適合性', '購入意図との適合', '採否', '採否の理由', '割当の理由', '紐づく施策機会（すべて）']].sort_values(['広告グループ候補ID', '検索数', 'NO'], ascending=[True, False, True])
KWOUT['検索数'] = KWOUT['検索数'].astype(int)
GOUT = G.drop(columns=['優先度の値'])
with pd.ExcelWriter(OUT, engine='openpyxl') as w:
    hand.to_excel(w, '引き継ぎ情報', index=False)
    GOUT.to_excel(w, '広告グループ候補', index=False)
    KWOUT.to_excel(w, 'KW割当', index=False)
    EX.sort_values(['NO', '施策機会ID']).to_excel(w, '除外候補KW', index=False)
    GAP.to_excel(w, '充足判定', index=False)
    GS.to_excel(w, '充足判定の集計', index=False)
    RES.to_excel(w, '追加調査要件', index=False)
    REQ.to_excel(w, '事業者への入力依頼', index=False)
    pd.DataFrame([(k, v) for k, v in RU.items()], columns=['項目', '値']).to_excel(w, '対応方針のルール', index=False)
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
print(OUT); [print('  ', *x) for x in chk]
