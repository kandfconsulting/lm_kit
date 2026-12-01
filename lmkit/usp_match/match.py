# CEP・選び方ごとの照合とUSP・訴求（訴求の型＝一般的な訴求軸と、訴求ポイント）（lm-usp-match）
# 使い方: python3 match.py 商品DB.xlsx 共通ブリーフ.xlsx 記入フォルダ 出力.xlsx [--case 案件フォルダ]
# 記入フォルダ: conditions.tsv（条件）／judgments.tsv（判定）／axes.tsv（訴求：訴求の型と訴求ポイント）。axes.tsvが無ければ判定までで止めて集計だけ出す
# 版2（購買セグメントと選び方のタイプ）：conditions.tsv の任意の列「区分の元」（共通ブリーフ13の区分ID）と「セグメント」（空＝共通 SEG00）。
#   区分・確度は属性表 crit_p2（lmkit/attrs.py）から引く。axes.tsv の任意の列「対象のタイプ」（TYPのIDを「・」区切り。属性表 seg_p2 にあるもの）。
#   どちらの列もなければ（区分がすべて不明・共通）、出力は前の版と同じ。案件フォルダは --case、なければ出力が p3/ にあればその上
import sys, os, re, datetime
import pandas as pd, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

ARGV = sys.argv[1:]; CASE = None
if '--case' in ARGV: _i = ARGV.index('--case'); CASE = ARGV[_i + 1]; del ARGV[_i:_i + 2]
dbf, brf, wd, outf = ARGV[0:4]
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')); import attrs, scale
CASE = CASE or attrs.case_of(outf)
AT = attrs.load(CASE) if CASE and attrs.has(CASE) else None
SEG0 = 'SEG00'
X = pd.read_excel(dbf, sheet_name=None)
for k in ['提供単位', '特徴', 'LP', '訴求コピー', '価格', '表現の制約', '比較項目辞書', '引き継ぎ情報']:
    if k not in X: sys.exit(f'商品DBに「{k}」シートがない')
B = pd.read_excel(brf, sheet_name='ブリーフ一覧')
rd = lambda f: pd.read_csv(f'{wd}/{f}', sep='\t', dtype=str).fillna('') if os.path.exists(f'{wd}/{f}') else None
K, J, A = rd('conditions.tsv'), rd('judgments.tsv'), rd('axes.tsv')
if K is None or J is None: sys.exit('conditions.tsv と judgments.tsv が必要')

U = X['提供単位']; F = X['特徴']; L = X['LP']; P = X['価格']; C = X['訴求コピー']; items = X['比較項目辞書']
side_u = dict(zip(U['提供単位ID'], U['区分'])); prod_u = dict(zip(U['提供単位ID'], U['商品ID']))
brand_p = U.groupby('商品ID')['ブランド'].first().to_dict(); side_p = U.groupby('商品ID')['区分'].first().to_dict()
units_p = U.groupby('商品ID')['提供単位ID'].apply(list).to_dict()
lp_p = dict(zip(L['LP_ID'], L['商品ID']))
own_lps = [l for l in L['LP_ID'] if side_p.get(lp_p[l]) == '自社']
tname = dict(zip(B['ID'], B['名前'])); tsize = dict(zip(B['ID'], B['規模（月の検索回数の推計）']))
feat = {(r['対象ID'], r['項目ID']): r for _, r in F.iterrows()}
GR = {'○': 3, '△': 2, '×': 1}
errs, warns = [], []

# ---------- 条件の検査 ----------
for c in ['テーマID', '条件ID', '条件', '種類', '項目ID', '根拠']:
    if c not in K: sys.exit(f'conditions.tsv に列「{c}」がない')
if K['条件ID'].duplicated().any(): errs.append(f"条件IDの重複：{K.loc[K['条件ID'].duplicated(),'条件ID'].tolist()}")
for _, k in K.iterrows():
    if k['テーマID'] not in tname: errs.append(f"{k['条件ID']}：テーマID {k['テーマID']} が共通ブリーフにない")
    if k['種類'] not in ('商品', '情報'): errs.append(f"{k['条件ID']}：種類は商品か情報")
    if k['種類'] == '商品' and k['項目ID'] not in set(items['項目ID']): errs.append(f"{k['条件ID']}：項目ID {k['項目ID']} が比較項目辞書にない")
    if not re.fullmatch(r'(0[5-9]|1[0-2])(／(0[5-9]|1[0-2]))*', k['根拠']): errs.append(f"{k['条件ID']}：根拠はブリーフの項目番号（05〜12、「／」区切り）")
    if any(b in k['条件'] for b in brand_p.values() if isinstance(b, str)): errs.append(f"{k['条件ID']}：条件にブランド名がある")
themes = list(dict.fromkeys(K['テーマID']))
# ---------- 版2：区分（共通ブリーフ13＝属性表 crit_p2）とセグメント ----------
HASK = '区分の元' in K.columns or 'セグメント' in K.columns   # 版2の列があるときだけ比較・条件に区分の列を出す
for c in ['区分の元', 'セグメント']:
    if c not in K: K[c] = ''
CRIT = AT.get('crit', {}) if AT else {}; SEGS = AT.get('seg', {}) if AT else {}
# 区分の元の自動の案（2026-12-01 ユーザー判断）：crit の条件の言葉（①-b のタグ）の判定語（基本DB の KW分類表）が条件の文に含まれれば、その区分ID。
#   人が書いた区分の元が優先。「－」は付けない。候補が2つ以上なら付けずに警告（U2 で確かめる）。案を付けたら比較・条件に区分の列を出す
K['区分の元の付け方'] = ['手書き' if x and x not in ('－', '-') else ('付けない' if x in ('－', '-') else '') for x in K['区分の元']]
K.loc[K['区分の元'].isin(['－', '-']), '区分の元'] = ''
AUTO = []
if CRIT:
    import glob, unicodedata
    nz = lambda x: re.sub(r'\s+', '', unicodedata.normalize('NFKC', str(x)).lower())
    dbs = sorted(glob.glob(os.path.join(CASE, 'p1', '基本データベース_*.xlsx'))) if CASE else []
    TT = {}
    if dbs:
        kb_ = pd.read_excel(dbs[-1], sheet_name='KW分類表').fillna('')
        for _, r in kb_.iterrows():
            nm = ('絞り込み：' if r['区分'] == '絞り込み表現' else '') + str(r['タグ'])
            TT[nm] = [nz(t) for t in re.split('[／/]', str(r['判定語'])) if len(nz(t)) >= 2] + [nz(x) for x in re.split('[・（）()]', str(r['タグ'])) if len(nz(x)) >= 2]
    else: warns.append('区分の元の自動の案：基本DB（p1/基本データベース_*.xlsx）が見つからないので、条件の言葉だけで当てた')
    for i, k in K.iterrows():
        if k['区分の元'] or k['区分の元の付け方'] == '付けない': continue
        want = k['セグメント'] or SEG0
        cand = [cid for cid, c in CRIT.items() if c.get('theme_id') == k['テーマID'] and (c.get('セグメント') or SEG0) == want
                and any(t and t in nz(k['条件']) for t in TT.get(c.get('条件の言葉', ''), [nz(c.get('条件の言葉', ''))]))]
        if len(cand) == 1: K.at[i, '区分の元'] = cand[0]; K.at[i, '区分の元の付け方'] = '自動'; AUTO.append((k['条件ID'], cand[0]))
        elif len(cand) > 1: warns.append(f"{k['条件ID']}：区分の元の候補が2つ以上（{'・'.join(sorted(cand))}）。conditions.tsv の区分の元に書く（付けないなら「－」）")
    if AUTO: HASK = True
for _, k in K.iterrows():
    if k['区分の元']:
        if not CRIT: errs.append(f"{k['条件ID']}：区分の元 {k['区分の元']} を引く属性表 crit_p2 がない（プロセス2を版2で作り直す）")
        elif k['区分の元'] not in CRIT: errs.append(f"{k['条件ID']}：区分の元 {k['区分の元']} が属性表 crit_p2 にない")
        elif CRIT[k['区分の元']].get('theme_id') != k['テーマID']: errs.append(f"{k['条件ID']}：区分の元 {k['区分の元']} は別のテーマ（{CRIT[k['区分の元']].get('theme_id')}）の区分")
    sg = k['セグメント'] or (CRIT.get(k['区分の元'], {}).get('セグメント', '') if k['区分の元'] else '')
    if sg and sg != SEG0:
        if sg not in SEGS or SEGS[sg].get('層') != 'セグメント': errs.append(f"{k['条件ID']}：セグメント {sg} が属性表 seg_p2 の購買セグメントにない")
        elif SEGS[sg].get('下限未満') == '○': warns.append(f"{k['条件ID']}：セグメント {sg} は下限未満（共通の中の印）。分けて照合するかを確かめる")
def kubun(k):
    r = CRIT.get(k.get('区分の元', '')) if k.get('区分の元') else None
    sg = k.get('セグメント') or (r.get('セグメント', '') if r else '') or SEG0
    return (r.get('区分') or '不明', r.get('確度', ''), sg) if r else ('不明', '', sg)

# ---------- 共通の条件（価格・実績・オファー）：比較検討の多いテーマに自動で足し、判定もスクリプトで付ける ----------
CMP_MIN = float(os.environ.get('CMP_MIN', 40))   # ② ジャーニーの比較検討の割合（%）がこれ以上のテーマに足す
def cmp_share(t):
    txt = str(B.loc[B['ID'] == t, '03 検索段階・意図'].iloc[0]) if (B['ID'] == t).any() else ''
    m = re.search(r'比較検討 (\d+)%', txt)
    return int(m.group(1)) if m else 0
common = [t for t in themes if cmp_share(t) >= CMP_MIN]
auto_k = []
for t in common:
    auto_k.append(dict(テーマID=t, 条件ID=f'{t}_P', 条件='続けたときの1日あたりの価格が手ごろ（他社との相対比較）', 種類='価格', 項目ID='価格', 根拠=f'03（比較検討 {cmp_share(t)}%）・共通'))
    auto_k.append(dict(テーマID=t, 条件ID=f'{t}_R', 条件='選ばれている実績・第三者の裏付け（レビュー・受賞・認証・掲載など）がある', 種類='実績', 項目ID='第三者', 根拠=f'03（比較検討 {cmp_share(t)}%）・共通'))
    auto_k.append(dict(テーマID=t, 条件ID=f'{t}_O', 条件='初めてでも試しやすい（返金・返品保証、お試し、解約・回数の縛りなし）', 種類='オファー', 項目ID='オファー', 根拠=f'03（比較検討 {cmp_share(t)}%）・共通'))
COMMON = ('価格', '実績', 'オファー')


# ---------- 判定の検査 ----------
K = pd.concat([K, pd.DataFrame(auto_k)], ignore_index=True).fillna('') if auto_k else K
kmap = K.set_index('条件ID').to_dict('index')
def has_feat(u, i):
    return (u, i) in feat or (prod_u.get(u), i) in feat
rows = []
for _, j in J.iterrows():
    cid, t, g, ev = j['条件ID'], j['対象ID'], j['判定'], j['根拠']
    if cid not in kmap: errs.append(f"判定：条件ID {cid} がない"); continue
    k = kmap[cid]
    if g not in ('○', '△', '×', '不明'): errs.append(f"{cid}×{t}：判定は○／△／×／不明"); continue
    if t in lp_p:      # LPの判定
        kind = 'LP'; pid = lp_p[t]
        if g != '不明' and ev not in (t,) and not ev.startswith(t): errs.append(f"{cid}×{t}：LPの判定の根拠はそのLP_ID")
    elif t in prod_u:  # 提供単位の判定
        kind = '提供単位'; pid = prod_u[t]
        if k['種類'] != '商品': errs.append(f"{cid}×{t}：情報の条件は提供単位ではなくLPで判定する")
        exist = has_feat(t, k['項目ID'])
        if not exist and g != '不明': errs.append(f"{cid}×{t}：{k['項目ID']} の値が商品DBにないので「不明」にする")
        if exist and g == '不明': warns.append(f"{cid}×{t}：値があるのに不明")
        if g != '不明':
            ok = [e for e in ev.split('／') if re.fullmatch(r'[PU]\d+:F\d+', e) and tuple(e.split(':')) in feat]
            if not ok: errs.append(f"{cid}×{t}：根拠は商品DBの特徴（例 U01:F03）")
            elif any(e.split(':')[0] not in (t, pid) for e in ok): errs.append(f"{cid}×{t}：根拠が別の商品の特徴")
    else:
        errs.append(f"{cid}×{t}：対象IDが提供単位にもLPにもない"); continue
    rows.append(dict(テーマID=k['テーマID'], 条件ID=cid, 条件=k['条件'], 種類=k['種類'], 項目ID=k['項目ID'], 判定の対象=kind,
                     対象ID=t, 商品ID=pid, 区分=side_p.get(pid), ブランド=brand_p.get(pid), 判定=g, 根拠=ev, 理由=j.get('理由', '')))
# 価格：続けたときの1日あたり（定期2回目以降、なければ単品）。最安との比 1.2倍以内○・2倍以内△・それ以上×
daycol = next((c for c in P.columns if c.endswith('あたりの価格')), None)
def cont_price(u):
    q = P[(P['提供単位ID'] == u) & P[daycol].notna()] if daycol else P.iloc[0:0]
    for form in ('定期（2回目以降）', '単品'):
        r = q[q['購入形態'] == form]
        if not r.empty: return float(r[daycol].min()), form
    return None, ''
cp = {u: cont_price(u) for u in U['提供単位ID']}
cmin = min([v for v, _ in cp.values() if v is not None], default=None)
def first_price(u):   # 初回の1日あたり（定期初回か単品の安いほう）。判定には使わず参考として並べる
    q = P[(P['提供単位ID'] == u) & P[daycol].notna() & P['購入形態'].isin(['定期（初回）', '単品'])] if daycol else P.iloc[0:0]
    if q.empty: return None, ''
    r = q.loc[q[daycol].idxmin()]; return float(r[daycol]), r['購入形態']
fp = {u: first_price(u) for u in U['提供単位ID']}
fmin = min([v for v, _ in fp.values() if v is not None], default=None)
G3 = lambda r: '○' if r <= 1.2 else ('△' if r <= 2 else '×')
OFF_RISK = re.compile('返金|返品|保証|お試し|トライアル|縛りなし|縛り無し|いつでも解約|解約可|解約OK|スキップ')
OFF_GAIN = re.compile('割引|OFF|オフ|%|％|送料無料|特典|プレゼント|ポイント')
thirds = F[F['情報の性質'] == '第三者']
REC = re.compile('受賞|金賞|レビュー|No\\.1|認証|万個|掲載|ランキング')
for t in common:
    for u in U['提供単位ID']:
        v, form = cp[u]; pid = prod_u[u]
        if v is None: g, ev, why = '不明', '', '1日あたりの価格が出せない'
        else:
            r = v / cmin; g = '○' if r <= 1.2 else ('△' if r <= 2 else '×')
            ev, why = f'価格:{u}', f'{form} 1日{v:.0f}円（最安の{r:.1f}倍）'
        fv, ff = fp[u]
        ref = f'{ff} 1日{fv:.0f}円（初回の最安の{fv / fmin:.1f}倍・参考{G3(fv / fmin)}）' if fv else ''
        rows.append(dict(テーマID=t, 条件ID=f'{t}_P', 条件=kmap[f'{t}_P']['条件'], 種類='価格', 項目ID='価格', 判定の対象='提供単位', 対象ID=u, 商品ID=pid, 区分=side_p.get(pid), ブランド=brand_p.get(pid), 判定=g, 根拠=ev, 理由=why, **{'初回の比較（参考）': ref}))
        th = thirds[thirds['対象ID'].isin([u, pid])]
        g2 = '○' if not th.empty else ('不明' if F[F['対象ID'].isin([u, pid])].empty else '×')
        rows.append(dict(テーマID=t, 条件ID=f'{t}_R', 条件=kmap[f'{t}_R']['条件'], 種類='実績', 項目ID='第三者', 判定の対象='提供単位', 対象ID=u, 商品ID=pid, 区分=side_p.get(pid), ブランド=brand_p.get(pid), 判定=g2,
                         根拠='／'.join(f"{a}:{b}" for a, b in zip(th['対象ID'], th['項目ID'])), 理由='／'.join(th['値'].astype(str))[:120]))
    for _, l in L.iterrows():
        pid = l['商品ID']
        off = str(l.get('オファー', '')) if pd.notna(l.get('オファー')) else ''
        gp = '○' if re.search(r'\d[\d,]*円', off) and '表示なし' not in off else '×'
        rows.append(dict(テーマID=t, 条件ID=f'{t}_P', 条件=kmap[f'{t}_P']['条件'], 種類='価格', 項目ID='価格', 判定の対象='LP', 対象ID=l['LP_ID'], 商品ID=pid, 区分=side_p.get(pid), ブランド=brand_p.get(pid), 判定=gp, 根拠=l['LP_ID'], 理由=off[:80] or 'オファーの記載なし'))
        txt = ' '.join(C.loc[C['LP_ID'] == l['LP_ID'], 'コピー'].astype(str)) + ' ' + str(l.get('訴求の並び', ''))
        gr = '○' if REC.search(txt) else '×'
        rows.append(dict(テーマID=t, 条件ID=f'{t}_R', 条件=kmap[f'{t}_R']['条件'], 種類='実績', 項目ID='第三者', 判定の対象='LP', 対象ID=l['LP_ID'], 商品ID=pid, 区分=side_p.get(pid), ブランド=brand_p.get(pid), 判定=gr, 根拠=l['LP_ID'], 理由=('、'.join(sorted(set(REC.findall(txt)))) or '実績の訴求なし')))
        # オファー：LPのオファー欄の文で判定（リスクを減らすもの○・お得さだけ△・どちらもない×・文がない不明）
        if not off.strip() or off.strip().lower() == 'nan': go, wo = '不明', 'オファーの記載なし'
        elif OFF_RISK.search(off): go, wo = '○', '、'.join(dict.fromkeys(OFF_RISK.findall(off)))
        elif OFF_GAIN.search(off): go, wo = '△', 'お得さのみ：' + '、'.join(dict.fromkeys(OFF_GAIN.findall(off)))
        else: go, wo = '×', 'リスクを減らすオファー・お得さの記載なし'
        rows.append(dict(テーマID=t, 条件ID=f'{t}_O', 条件=kmap[f'{t}_O']['条件'], 種類='オファー', 項目ID='オファー', 判定の対象='LP', 対象ID=l['LP_ID'], 商品ID=pid, 区分=side_p.get(pid), ブランド=brand_p.get(pid), 判定=go, 根拠=l['LP_ID'], 理由=f'{wo}｜{off[:60]}' if off.strip() else wo))
JD = pd.DataFrame(rows)
# 漏れ：商品の条件は全提供単位、情報の条件は全LP
for _, k in K[~K['種類'].isin(COMMON)].iterrows():
    need = list(U['提供単位ID']) if k['種類'] == '商品' else list(L['LP_ID'])
    have = set(J.loc[J['条件ID'] == k['条件ID'], '対象ID'])
    miss = [x for x in need if x not in have]
    if miss: errs.append(f"{k['条件ID']}：判定がない {('提供単位' if k['種類']=='商品' else 'LP')}：{'・'.join(miss)}")
    if k['種類'] == '商品':
        lm = [l for l in own_lps if l not in have]
        if lm: errs.append(f"{k['条件ID']}：自社LPでの扱い（訴求に出ているか）の判定がない：{'・'.join(lm)}")
if errs:
    print('止めました（直して再実行）：'); [print(' -', e) for e in errs]; sys.exit(1)

# ---------- 比較（商品ごとの最良） ----------
def best(g):
    v = [x for x in g if x != '不明']
    return max(v, key=lambda x: GR[x]) if v else '不明'
comp = []
prods = list(dict.fromkeys(U['商品ID']))
own = [p for p in prods if side_p[p] == '自社']; rivals = [p for p in prods if side_p[p] != '自社']
for cid, k in kmap.items():
    d = JD[JD['条件ID'] == cid]
    base = d[d['判定の対象'] == ('LP' if k['種類'] in ('情報', 'オファー') else '提供単位')]
    pb = {p: best(base[base['商品ID'] == p]['判定']) for p in prods}
    o = max((pb[p] for p in own), key=lambda x: GR.get(x, 0)); r = [pb[p] for p in rivals]
    rk = {p: pb[p] for p in rivals if pb[p] != '不明'}
    below = [brand_p[p] for p, x in rk.items() if GR[x] < GR.get(o, 0)]
    above = [brand_p[p] for p, x in rk.items() if GR[x] > GR.get(o, 0)]
    if o == '不明': cls = '自社が不明'
    elif o == '○' and rk and not any(x == '○' for x in rk.values()): cls = '差別化の候補'
    elif o == '○' and not rk: cls = '差別化の候補（競合は不明）'
    elif o == '○' and below: cls = '一部と差'
    elif o == '○': cls = '同質'
    elif above: cls = '弱み'
    elif o == '×' and all(x == '×' for x in rk.values()): cls = '共通の空白'
    else: cls = '差なし（△）'
    # 自社LPでの扱い
    lpj = d[(d['判定の対象'] == 'LP') & (d['区分'] == '自社')]
    lpbest = best(lpj['判定']) if not lpj.empty else '不明'
    lpok = '・'.join(lpj.loc[lpj['判定'] == '○', '対象ID'])
    if k['種類'] == 'オファー':
        lpfit = '今のLPで受けられる' if lpbest == '○' else ('一部を受けている' if lpbest == '△' else 'オファーを足す（販売条件の変更が要る）')
    elif k['種類'] != '情報':
        lpfit = ('今のLPで受けられる' if lpbest == '○' else '訴求を足せば受けられる') if o in ('○', '△') else '商品では応えられない'
    else:
        lpfit = '今のLPで受けられる' if lpbest == '○' else ('一部を受けている' if lpbest == '△' else '情報を足すページが要る')
    row = dict(テーマID=k['テーマID'], テーマ名=tname[k['テーマID']], 条件ID=cid, 条件=k['条件'], 種類=k['種類'], 項目ID=k['項目ID'], 自社=o)
    for p in rivals: row[brand_p[p]] = pb[p]
    row.update(比較の区分=cls, 差がつく相手='・'.join(below) if o != '不明' else '', 上回る相手='・'.join(above), 不明の相手='・'.join(brand_p[p] for p in rivals if pb[p] == '不明'), 自社LPの扱い=lpbest, 受けているLP=lpok, LP対応=lpfit)
    if HASK:   # 版2：区分（必須寄り／優先寄り／不明）・確度・区分の元・セグメント
        kb_, kc_, ks_ = kubun(k); row.update(区分=kb_, 区分の確度=kc_, 区分の元=k.get('区分の元', ''), セグメント=ks_, 区分の元の付け方=k.get('区分の元の付け方', ''))
    comp.append(row)
CP = pd.DataFrame(comp)

# ---------- 訴求軸の検査と集計 ----------
TYPES = ['手軽さ・続けやすさ', '安心・安全', '成分・機能', '価格・お得', '権威・実績', '試しやすさ・保証', '情報提供', '見送り']
NG_WORDS = ['治る', '治す', '効く', '効果がある', '改善', '予防', '即効', '防ぐ', '解消', '完治']
STR = {'第三者': 3, '仕様表示': 2, '公称': 1}
AX = None
if A is not None:
    aerr = []
    for c in ['テーマID', '番号', '訴求の型', '訴求ポイント', '根拠の条件ID', '使うLP', '表現の注意']:
        if c not in A: sys.exit(f'axes.tsv に列「{c}」がない')
    out = []
    HAST = '対象のタイプ' in A.columns
    for _, a in A.iterrows():
        t = a['テーマID']; a = dict(a); a['軸番号'] = a['番号']; a['訴求軸'] = a['訴求ポイント']
        if a['訴求の型'] not in TYPES: aerr.append(f"{t}-{a['番号']}：訴求の型は {'／'.join(TYPES)} のどれか")
        cids = [x for x in a['根拠の条件ID'].split('／') if x]
        if t not in themes: aerr.append(f"{t}-{a['軸番号']}：テーマが条件にない")
        bad = [c for c in cids if c not in kmap or kmap[c]['テーマID'] != t]
        if not cids or bad: aerr.append(f"{t}-{a['軸番号']}：根拠の条件IDがこのテーマの条件でない {bad}")
        lps = [x for x in a['使うLP'].split('／') if x and x != '新しいLP']
        if any(l not in own_lps for l in lps): aerr.append(f"{t}-{a['軸番号']}：使うLPは自社のLP_IDか「新しいLP」")
        if any(w in a['訴求軸'] for w in NG_WORDS): warns.append(f"{t}-{a['軸番号']}：訴求ポイントに効果を断定する語（{','.join(w for w in NG_WORDS if w in a['訴求軸'])}）")
        if any(isinstance(b, str) and b in a['訴求軸'] for p, b in brand_p.items() if side_p[p] != '自社'): aerr.append(f"{t}-{a['軸番号']}：訴求ポイントに競合のブランド名")
        if not a['表現の注意']: aerr.append(f"{t}-{a['軸番号']}：表現の注意が空")
        sub = CP[CP['条件ID'].isin(cids)]
        cls = '／'.join(dict.fromkeys(sub['比較の区分']))
        # 裏付けの強さ：根拠の条件で自社が○△の判定の根拠（特徴）の情報の性質の最大
        ev = JD[(JD['条件ID'].isin(cids)) & (JD['区分'] == '自社') & (JD['判定の対象'] == '提供単位') & (JD['判定'].isin(['○', '△']))]['根拠']
        nat = [feat[tuple(e.split(':'))]['情報の性質'] for s in ev for e in s.split('／') if tuple(e.split(':')) in feat]
        strength = max(nat, key=lambda x: STR.get(x, 0)) if nat else '—（情報の条件）'
        lpfit = '／'.join(dict.fromkeys(sub['LP対応']))
        x2 = {}
        if HAST:
            ty = [x for x in re.split('[・／]', a.get('対象のタイプ', '') or '') if x]
            bad = [x for x in ty if x not in SEGS or SEGS[x].get('層') != 'タイプ']
            if bad: aerr.append(f"{t}-{a['軸番号']}：対象のタイプ {bad} が属性表 seg_p2 の選び方のタイプにない")
            x2['対象のタイプ'] = '・'.join(ty)
        if HASK and a['訴求の型'] not in ('見送り', '情報提供'):   # 訴求の主軸は優先の条件に限る（必須だけを根拠にした訴求は「守る」）
            kbs = [kubun(kmap[c])[0] for c in cids if c in kmap]
            x2['主軸'] = '主軸（優先の条件）' if '優先寄り' in kbs else ('守る（必須の条件だけ）' if kbs and all(v == '必須寄り' for v in kbs) else '')
            if x2['主軸'].startswith('守る'): warns.append(f"{t}-{a['軸番号']}：根拠が必須の条件だけ。訴求の主軸にせず「守る」（出場条件として伝える）にする")
        out.append(dict(テーマID=t, テーマ名=tname.get(t), 規模=tsize.get(t), 番号=a['番号'], 訴求の型=a['訴求の型'], 訴求ポイント=a['訴求ポイント'], 根拠の条件ID=a['根拠の条件ID'],
                        比較の区分=cls, 裏付けの強さ=strength, LP対応=lpfit, 使うLP=a['使うLP'], 表現の注意=a['表現の注意'], 状態=a.get('状態', '') or '案', **x2))
    if aerr:
        print('止めました（訴求軸）：'); [print(' -', e) for e in aerr]; sys.exit(1)
    AX = pd.DataFrame(out)
    nax = [t for t in themes if t not in set(AX['テーマID'])]
    if nax: warns.append(f"訴求ポイントがないテーマ：{'・'.join(nax)}")
    # 弱みがあり、後押し（オファー・実績）で応えられるのに、試しやすさ・保証／権威・実績の訴求がないテーマ
    for t in themes:
        s = CP[CP['テーマID'] == t]; at = set(AX.loc[AX['テーマID'] == t, '訴求の型'])
        wk = s[s['比較の区分'] == '弱み']
        if HASK: wk = wk[wk['区分'] != '必須寄り']   # 必須の弱みには後押しの警告を出さない（商品課題（必須）として事業側に返す）
        if wk.empty or not at or at <= {'見送り'}: continue
        ok = s[s['条件ID'].isin([f'{t}_O', f'{t}_R']) & s['比較の区分'].isin(['差別化の候補', '差別化の候補（競合は不明）', '一部と差', '同質'])]
        if not ok.empty and not (at & {'試しやすさ・保証', '権威・実績'}):
            warns.append(f"{t}：弱みがあり、後押し（{'・'.join(ok['条件ID'])}）で比較の不安を減らせるのに、試しやすさ・保証／権威・実績の訴求がない（後押しは補助で、弱みそのものは解決しない。実体の弱みは基本フローの分類の「商品課題（弱み）」で事業側に返す）")

# ---------- テーマ一覧 ----------
TL = []
for t in themes:
    s = CP[CP['テーマID'] == t]
    vc = s['比較の区分'].value_counts()
    bk = lambda c: (s.loc[s['条件ID'] == c, '比較の区分'].iloc[0] if (s['条件ID'] == c).any() else '')
    TL.append(dict(テーマID=t, テーマ名=tname[t], 規模=tsize[t], 条件数=len(s),
                   差別化の候補=int(vc.filter(like='差別化').sum()), 一部と差=int(vc.get('一部と差', 0)), 同質=int(vc.get('同質', 0)), 弱み=int(vc.get('弱み', 0)),
                   共通の空白=int(vc.get('共通の空白', 0)), 不明=int(vc.filter(like='不明').sum()),
                   今のLPで受けられる条件=int((s['LP対応'] == '今のLPで受けられる').sum()),
                   後押し=('オファー：' + bk(f'{t}_O') + '／実績：' + bk(f'{t}_R')) if t in common else '',
                   訴求の型=('／'.join(dict.fromkeys(AX[AX['テーマID'] == t]['訴求の型'])) if AX is not None else ''),
                   訴求ポイント=('／'.join(AX[AX['テーマID'] == t]['訴求ポイント']) if AX is not None else '')))
TL = pd.DataFrame(TL).sort_values('規模', ascending=False)

# 価格の参考（1日あたり）
day = [c for c in P.columns if c.endswith('あたりの価格')]
PR = P[['提供単位ID', 'LP_ID', '購入形態', '税込価格'] + day].copy()
PR.insert(1, 'ブランド', PR['提供単位ID'].map(lambda u: brand_p.get(prod_u.get(u))))
if daycol:
    PR['続けたときの比（判定）'] = [f'{cp[u][1]} 最安の{cp[u][0] / cmin:.1f}倍・{G3(cp[u][0] / cmin)}' if cp[u][0] else '' for u in PR['提供単位ID']]
    PR['初回の比（参考）'] = [f'{fp[u][1]} 初回の最安の{fp[u][0] / fmin:.1f}倍・{G3(fp[u][0] / fmin)}' if fp[u][0] else '' for u in PR['提供単位ID']]

# ---------- 検査・定義・引き継ぎ ----------
# 規模の設定（lmkit/scale.py）：テーマあたりの条件の上限（共通の条件を除く）、照合するテーマ数（外したテーマは標準と違うときだけ出す）
SC = CASE or os.path.join(os.path.dirname(os.path.abspath(__file__)), '（案件なし）')
lim = scale.get(SC, 'テーマあたりの条件の上限'); nk = K[~K['種類'].isin(COMMON)].groupby('テーマID')['条件ID'].count()
for t_, n_ in nk.items():
    if isinstance(lim, int) and n_ > lim: warns.append(f"{t_}：条件 {n_}個が規模の設定「テーマあたりの条件の上限」{lim}を超える")
scrow = []
if any(r['工程'] == 'P3' and r['値'] != r['標準'] for r in scale.report(SC)):
    out_t = [f"{r['ID']} {r['名前']}" for _, r in B.sort_values('規模（月の検索回数の推計）', ascending=False).iterrows() if r['ID'] not in themes]
    scrow = [('規模で外したもの', f"照合していないテーマ {len(out_t)}：{'・'.join(out_t) or 'なし'}（規模の設定「照合するテーマ数」{scale.get(SC, '照合するテーマ数')}）", '注意')]
chk = pd.DataFrame([
 ('テーマ数', f"{len(themes)}（{'・'.join(themes)}）", 'OK'),
 ('条件数', f"{len(K)}（商品 {int((K['種類']=='商品').sum())}・情報 {int((K['種類']=='情報').sum())}・共通（価格・実績・オファー） {int(K['種類'].isin(COMMON).sum())}）", 'OK'),
 ('判定数', f"{len(JD)}（不明 {int((JD['判定']=='不明').sum())}）", 'OK'),
 ('共通の条件', f"{'・'.join(common) or 'なし'}（比較検討{int(CMP_MIN)}%以上）に価格・実績・オファーを自動で追加", 'OK'),
 ('判定の根拠', '○△×の提供単位の判定はすべて商品DBの特徴を根拠に持つ。値がない項目は不明', 'OK'),
 ('訴求ポイント', f"{0 if AX is None else len(AX)}本" + ('' if AX is None else '（型：' + '・'.join(f'{k} {v}' for k, v in AX['訴求の型'].value_counts().items()) + '）'), 'OK' if AX is not None else '未記入'),
] + scrow + ([('区分の元の自動の案', f"{len(AUTO)}件：" + '・'.join(f'{a}→{b}' for a, b in AUTO) + '（U2 で確かめる。違えば conditions.tsv に書く、付けないなら「－」）', '要確認')] if AUTO else [])
  + [('警告', w, '要確認') for w in warns], columns=['検査', '結果', '判定'])
defs = pd.DataFrame([
 ('テーマ', '共通ブリーフのID（CEP＝C、選び方・手段＝S）'),
 ('条件', 'そのテーマで求められること。種類「商品」＝商品の特徴で応える（比較項目に対応）／「情報」＝LPなどで伝える情報で応える。根拠はブリーフの項目番号'),
 ('共通の条件（価格・実績・オファー）', f'② ジャーニーの比較検討が{int(CMP_MIN)}%以上のテーマに自動で足す（ブリーフに出ていなくても比べられる軸）。価格＝続けたときの1日あたり（定期2回目以降、なければ単品）を全提供単位の最安と比べ、1.2倍以内○・2倍以内△・それ以上×。初回の1日あたり（定期初回か単品の安いほう）は判定に使わず、判定シートの「初回の比較（参考）」列と価格の参考シートに並べる。実績＝商品DBの特徴に第三者（レビュー・受賞・認証・掲載など）があれば○。LPの判定は、オファーに価格があるか、訴求に実績の語があるか。オファー＝LPのオファー欄の文で判定し、リスクを減らすオファー（返金・返品保証、お試し、解約・回数の縛りなし）があれば○、お得さだけ（割引・送料無料・特典）なら△、どちらもなければ×、文がなければ不明。LP対応は自社LPが○なら「今のLPで受けられる」、△なら「一部を受けている」、それ以外は「オファーを足す（販売条件の変更が要る）」'),
 ('後押し', '実績（_R）・オファー（_O）の訴求で、比較検討中の人の不安を減らす補助。弱み（競合が自社より上）のあるテーマに置くが、弱みそのものの解決ではない。実体（商品・価格・実績・オファー）の弱みは、後押しを置いても基本フローの分類（flow4.py）の「商品課題（弱み）」に残し、事業側に返す'),
 ('判定', '○＝応えている／△＝一部・条件つき／×＝応えていない／不明＝商品DBに値がない（×にしない）。提供単位の判定は商品DBの特徴、LPの判定はLPの訴求コピー・訴求の並び'),
 ('商品の判定', '同じ商品の提供単位のうち最もよい判定（○＞△＞×）。不明は除く'),
 ('比較の区分', '差別化の候補＝自社○・競合は○なし／一部と差＝自社○で、○でない競合がいる（差がつく相手の列）／同質＝自社も全競合も○（そのテーマに出る最低条件）／弱み＝競合○・自社×△／共通の空白＝全社×（先に応えれば差になりうる）／差なし（△）／自社が不明'),
 ('LP対応', '商品の条件：自社LPの訴求に出ていれば「今のLPで受けられる」、商品は応えるがLPに出ていなければ「訴求を足せば受けられる」、商品が応えなければ「商品では応えられない」。情報の条件：自社LPが○なら「今のLPで受けられる」、なければ「情報を足すページが要る」'),
 ('訴求の型（一般的な訴求軸）', '何の価値で選ばせるかの型。固定の選択肢：手軽さ・続けやすさ／安心・安全／成分・機能／価格・お得／権威・実績／試しやすさ・保証（リスクを減らすオファーで後押しする）／情報提供（先に知りたいことに答える）／見送り（このテーマでは訴求しない）'),
 ('裏付けの強さ', '訴求ポイントの根拠にした自社の特徴の情報の性質のうち最も強いもの（第三者＞仕様表示＞公称）'),
 ('訴求ポイント', '訴求の型の中で、そのテーマで具体的に言う中身（1テーマ1〜2本）。コピーではない。キャンペーン設計と広告（コピー）は広告チャネル別の分科先スキルで作る'),
 *([('区分（版2）', '条件の区分（必須寄り／優先寄り／不明）と確度は、conditions.tsv の「区分の元」（共通ブリーフ13の区分ID）で属性表 crit_p2 から引く。推定で判定ではない。セグメント＝その条件が当てはまる購買セグメント（空・SEG00＝共通）。区分がセグメントで変わるテーマだけ、セグメントごとに条件の行を分けて照合する'),
    ('主軸（版2）', '訴求の主軸は優先の条件に限る。根拠が必須の条件だけの訴求は「守る（必須の条件だけ）」で、出場条件として伝える（主軸にしない）。必須の弱みには後押しの警告を出さない（商品課題（必須）として事業側に返す）')] if HASK else []),
 ('条件と訴求の違い', '条件＝消費者が求めること（物差し。商品名を入れず全社に当てる）。訴求ポイント＝物差しで比べた結果から、自社が選んで言う中身。訴求の型＝その中身がどの価値に当たるかの分類'),
], columns=['項目', '内容'])
meta = pd.DataFrame([
 ('ファイルの種類', 'lm-usp-matchの出力（照合・USP・訴求軸）。広告チャネル別の分科先スキル（キャンペーン設計と広告）への引き継ぎ用'),
 ('作成日', datetime.date.today().isoformat()),
 ('元のファイル', f'{os.path.basename(dbf)} ／ {os.path.basename(brf)}'),
 ('件数', f"テーマ {len(themes)}・条件 {len(K)}・判定 {len(JD)}・訴求ポイント {0 if AX is None else len(AX)}"),
 ('対象の商品', '・'.join(f"{p}（{brand_p[p]}・{side_p[p]}）" for p in prods)),
 ('分科先で読むシート', '訴求（1行＝1訴求ポイント。訴求の型・使うLP・LP対応・表現の注意つき）／比較（条件ごとの自社と競合）。根拠は判定シートから商品DBの特徴・LPへたどる'),
], columns=['項目', '内容'])

wb = openpyxl.Workbook(); wb.remove(wb.active); HF = PatternFill('solid', fgColor='1F3A5F')
COL = {'一部と差': 'EAF4E4', '差別化の候補': 'D9EAD3', '差別化の候補（競合は不明）': 'D9EAD3', '弱み': 'F4CCCC', '共通の空白': 'FFF2CC', '同質': 'EFEFEF'}
def sheet(name, df, widths):
    ws = wb.create_sheet(name); ws.append(list(df.columns))
    for r in df.itertuples(index=False): ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in r])
    for c in ws[1]: c.font = Font(bold=True, color='FFFFFF'); c.fill = HF; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i in range(len(df.columns)): ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = widths[i] if i < len(widths) else 14
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical='top')
            if isinstance(c.value, str) and c.value in COL: c.fill = PatternFill('solid', fgColor=COL[c.value])
    ws.freeze_panes = 'A2'
sheet('引き継ぎ情報', meta, [20, 110])
if AX is not None: sheet('訴求', AX, [7, 12, 9, 5, 14, 44, 18, 20, 12, 24, 14, 44, 6])
sheet('テーマ一覧', TL, [7, 12, 9, 6, 8, 7, 6, 6, 8, 6, 10, 24, 24, 60])
sheet('比較', CP, [7, 12, 9, 40, 6, 6, 8] + [12] * len(rivals) + [14, 16, 16, 12, 10, 12, 18])
sheet('判定', JD, [7, 9, 36, 6, 6, 8, 7, 7, 6, 18, 6, 18, 40, 36])
sheet('条件', K if HASK else K.drop(columns=['区分の元', 'セグメント', '区分の元の付け方']), [7, 9, 44, 6, 6, 10])
sheet('価格の参考', PR, [8, 20, 6, 14, 9, 12, 26, 30])
sheet('検査', chk, [16, 90, 8]); sheet('定義', defs, [14, 110])
wb.save(outf)
print(TL.to_string(index=False)); print(chk.to_string(index=False)); print('saved', outf)
