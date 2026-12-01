# P5 購買セグメントと選び方のタイプ（ルール版。定義は lm_kit の docs/定義_購買セグメントと選び方のタイプ.md）
# 使い方: python segment.py 基本DB.xlsx 出力.xlsx 設定フォルダ
#   設定フォルダ（p2/conf）で読むもの（どれもなければないで動く）：shudan_tags.tsv（手段のタグは条件にしない）、chiebukuro.tsv（知恵袋の言い方）、
#   seg_names.tsv（ID 名前 人物像。Claudeが書く名前と人物像。なければ機械の名前）
# 構造：購買セグメント → CEP → 条件 → 区分（必須寄り／優先寄り／不明）。セグメントの中に選び方のタイプ（優先の条件の組）
# S1 条件：①-b こだわり条件のタグ（手段のタグを除く）と、①-b 絞り込み表現のタグ（「絞り込み：」を付ける）
# S2 区分の推定：材料ごとに「必須寄り」「優先寄り」の票を数える。票の多い方、同じなら不明（既定は不明）。材料が足りなければ不明
#    語の形＝その条件の語の検索数のうち絞り込み表現を含む割合 20%以上で必須の票／比べる言葉（①-a 比べたい）20%以上で優先の票
#    経路上の位置＝比べる語（①-a 比べたい）より前に出る経路が3本以上かつ後の2倍以上で必須の票、逆なら優先の票
#    知恵袋の言い方＝条件の語を含む投稿で「〜でないと・無理・やめた」が多ければ必須の票、「〜ならこっち・どっち・比べ」が多ければ優先の票（2件以上）
#    属性への偏り＝区分には入れず、必須寄りの条件の検索数の半分以上が1つの属性の語にあるとき、その属性のセグメントだけの必須とする
#    確度＝票の差が2以上で反対の票なし＝高、反対の票なし＝中、それ以外＝低（不明は低）
# S3 購買セグメント：属性に偏る必須の条件の組が同じ属性をまとめる。規模＝商品に関わる検索の割合。5%未満は「下限未満」の印を付けて共通の中に残す
# S4 選び方のタイプ：共通で優先寄りの条件を、経路で一緒に出る倍率2以上（3本以上）でまとめる。規模の下限は同じく5%（未満は印）
# S5 肉付け：属性は人物像に、状況はセグメント→CEPの割合（購買セグメント×CEP）。セグメントの中に書き込まない
# 規模の分母＝基本DBの「商品に関わる検索」（なければ ブランドの語・商品カテゴリ語のみ・ジャーニーが比較検討か購入 で代える）。⑤対象外・利用中・確認①で除いた語は数えない
import pandas as pd, re, unicodedata, sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from collections import Counter, defaultdict
dbf, agf = sys.argv[1], sys.argv[2]; C = sys.argv[3] if len(sys.argv) > 3 else ''
N = lambda s: re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(s)).lower()).strip()
V = '検索数（直近3ヶ月平均）'; MINSHARE = 0.05; MINV = 100; FORM = 0.2; POSN = 3; LIFT = 2.0; CONC = 0.5; NAR = '絞り込み：'
SEG0 = 'SEG00'
def rd(n):
    p = os.path.join(C, n) if C else ''
    return pd.read_csv(p, sep='\t', dtype=str).fillna('') if p and os.path.exists(p) else None
D = read_db(dbf, sheet_name=None); db, p, kb = D['基本DB'], D['経路_RAW'], D['KW分類表']
db[V] = pd.to_numeric(db[V], errors='coerce').fillna(0)
A = pd.read_excel(agf, sheet_name=['CEP', '選び方・手段の入口', 'グループ_KW対応'])
units = pd.concat([A['CEP'].assign(種別='CEP'), A['選び方・手段の入口']], ignore_index=True)
g2u = {g: r['ID'] for _, r in units.iterrows() for g in str(r['根拠グループ']).split('／')}
uname = dict(zip(units['ID'], units['名前'])); ukind = dict(zip(units['ID'], units['種別']))
km = A['グループ_KW対応']; k2u = {N(k): g2u.get(g) for k, g in zip(km['KW'], km['GID'])}
sh = rd('shudan_tags.tsv'); SHUDAN = set(sh['タグ']) if sh is not None else set()
t2k = dict(zip(kb['タグ'], kb['区分'])); tterms = dict(zip(kb['タグ'], kb['判定語'].astype(str)))
ok = db[db['⑤ 対象外'].isna() & (db['①-a 目的'] != '利用中')].copy(); ok['k'] = ok['KW'].map(N)
# 確認①で除いたグループの語（カテゴリの語でグループ_KW対応にない語）はセグメントでも数えない
gk = set(km['KW'].map(N)); drop = ok[(ok['区分'] == 'カテゴリ') & ~ok['k'].isin(gk)]
ok = ok[~ok.index.isin(drop.index)].copy()
tl = lambda v: [t for t in str(v).split('／') if t and t != 'nan'] if isinstance(v, str) else []
NC = '①-b 絞り込み表現'
ok['attr'] = ok['①-b 属性・状況'].map(tl)
ok['cond'] = [[t for t in tl(a) if t not in SHUDAN] + [NAR + t for t in tl(b)] for a, b in zip(ok['①-b こだわり条件'], ok[NC] if NC in ok else [None] * len(ok))]
ok['narrow'] = (ok[NC].map(lambda v: bool(tl(v))) if NC in ok else pd.Series(False, index=ok.index))
ok['cmp'] = ok['①-a 目的'] == '比べたい'
if '商品に関わる検索' in ok:
    ok['prod'] = ok['商品に関わる検索'].astype(str) == '○'; DEN = '基本DBの「商品に関わる検索」'
else:
    ok['prod'] = ok['区分'].isin(['自社', '競合']) | (ok['①-a 根拠語'] == '商品カテゴリ語のみ') | ok['② ジャーニー'].isin(['比較検討', '購入'])
    DEN = '代わりの判定（基本DBに「商品に関わる検索」の列がない：ブランドの語・商品カテゴリ語のみ・ジャーニーが比較検討か購入）'
TOT = float(ok[V].sum()); PT = float(ok.loc[ok['prod'], V].sum())
conds = sorted({c for cs in ok['cond'] for c in cs})
attrs = sorted({a for x in ok['attr'] for a in x})
has = lambda col, x: ok[col].map(lambda v: x in v)
# ---------- 経路：条件の語と、比べる語（比べたい・ブランド）の前後 ----------
steps = [c for c in p.columns if c.startswith('ステップ')]
kc = dict(zip(ok['k'], ok['cond'])); kcmp = set(ok.loc[ok['cmp'], 'k'])   # 比べる語＝①-a 比べたい（定義：比較の語より前に付く条件は足切り寄り、後は比べる軸寄り）
before, after, npath, pair = Counter(), Counter(), Counter(), Counter()
NP = 0
for _, r in p.iterrows():
    seq = [N(r[c]) for c in steps if pd.notna(r[c])]; NP += 1
    ci = [i for i, k in enumerate(seq) if k in kcmp]
    pos = defaultdict(list)
    for i, k in enumerate(seq):
        for c in kc.get(k, []): pos[c].append(i)
    for c, ix in pos.items():
        npath[c] += 1
        if ci and min(ix) < min(ci): before[c] += 1
        if ci and max(ix) > max(ci): after[c] += 1
    cs = sorted(pos)
    for i in range(len(cs)):
        for j in range(i + 1, len(cs)): pair[(cs[i], cs[j])] += 1
# ---------- 知恵袋の言い方 ----------
CH = rd('chiebukuro.tsv'); MUST = re.compile(r'でないと|じゃないと|無理|やめた|やめました|使えない|避けたい|だめ|ダメ'); PREF = re.compile(r'ならこっち|ならなお|なお良い|どっち|どちらが|比べ|比較|一番|おすすめ')
posts = []
if CH is not None:
    for _, r in CH.drop_duplicates('質問ID').iterrows():
        posts.append((r['質問ID'], N(' '.join(str(r.get(c, '')) for c in ['タイトル', '質問の要点', '短い引用']))))
def cterms(c):
    t = c[len(NAR):] if c.startswith(NAR) else c
    return [N(x) for x in re.split(r'[／/]', tterms.get(t, t)) if len(N(x)) >= 2]
# ---------- S2 区分の推定 ----------
EST = {}
for c in conds:
    m = has('cond', c); d = ok[m]; vc = d[V].sum(); vp = d.loc[d['prod'], V].sum()
    fn = d.loc[d['narrow'], V].sum() / vc if vc else 0; fc = d.loc[d['cmp'], V].sum() / vc if vc else 0
    must, pref, why = [], [], []
    if vc >= MINV:
        why.append(f'語の形：絞り込み表現{fn:.0%}・比べる言葉{fc:.0%}（{len(d)}語・月{vc:,.0f}）')
        if fn >= FORM: must.append('語の形')
        if fc >= FORM: pref.append('語の形')
    else: why.append(f'語の形：検索数が少ない（月{vc:,.0f}＜{MINV}）ので使わない')
    b, a_ = before[c], after[c]
    why.append(f'経路の位置：比べる語の前{b}本・後{a_}本（条件の語が出る経路{npath[c]}本）')
    if b >= POSN and b >= 2 * a_: must.append('経路の位置')
    if a_ >= POSN and a_ >= 2 * b: pref.append('経路の位置')
    if posts:
        ts = cterms(c); hit = [(q, t) for q, t in posts if any(x in t for x in ts)]
        nm = sum(1 for _, t in hit if MUST.search(t)); np_ = sum(1 for _, t in hit if PREF.search(t))
        why.append(f'知恵袋：条件の語を含む投稿{len(hit)}件（必須の言い方{nm}・優先の言い方{np_}）')
        if nm > np_ and nm >= 2: must.append('知恵袋')   # 1件だけでは票にしない
        if np_ > nm and np_ >= 2: pref.append('知恵袋')
    else: why.append('知恵袋：なし（取得していない）')
    # 属性への偏り（区分には入れない。必須寄りのときセグメントの材料にする）
    lift = []
    for a in attrs:
        va = ok.loc[has('attr', a), V].sum(); vca = d.loc[d['attr'].map(lambda x: a in x), V].sum()
        if va and vc and TOT and vca >= 1:
            lift.append((a, (vca / va) / (vc / TOT), vca / vc))
    lift.sort(key=lambda x: -x[1])
    top = lift[0] if lift else None
    if top: why.append(f'属性への偏り：{top[0]}で{top[1]:.1f}倍（条件の検索数の{top[2]:.0%}）')
    k = '必須寄り' if len(must) > len(pref) else '優先寄り' if len(pref) > len(must) else '不明'
    opp = len(pref) if k == '必須寄り' else len(must) if k == '優先寄り' else 0
    conf = '低' if k == '不明' else '高' if abs(len(must) - len(pref)) >= 2 and opp == 0 else '中' if opp == 0 else '低'
    seg_attr = top[0] if (k == '必須寄り' and top and top[1] >= LIFT and top[2] >= CONC) else ''
    EST[c] = dict(条件=c, 由来='絞り込み表現' if c.startswith(NAR) else 'こだわり条件', 区分=k, 確度=conf,
                  必須の票='・'.join(must), 優先の票='・'.join(pref), 根拠='。'.join(why), 規模=vc, 商品に関わる検索=vp,
                  属性に偏る必須=seg_attr, 代表KW=' / '.join(d.nlargest(3, V)['KW']))
# ---------- S3 購買セグメント ----------
sa = defaultdict(set)   # 属性 -> その属性だけで必須の条件
for c, e in EST.items():
    if e['属性に偏る必須']: sa[e['属性に偏る必須']].add(c)
combo = defaultdict(set)
for a, cs in sa.items(): combo[frozenset(cs)].add(a)
segs = []
for cs, ats in combo.items():
    m = ok['attr'].map(lambda x: bool(set(x) & ats)); vp = float(ok.loc[m & ok['prod'], V].sum())
    segs.append(dict(attrs=sorted(ats), must=sorted(cs), vp=vp, share=vp / PT if PT else 0))
segs.sort(key=lambda s: (-int(s['share'] >= MINSHARE), -s['vp'], s['attrs']))
for i, s in enumerate(segs, 1): s['ID'] = f'SEG{i:02d}'; s['under'] = s['share'] < MINSHARE
real = [s for s in segs if not s['under']]
def kw_seg(at):
    hit = [s for s in real if set(at) & set(s['attrs'])]
    return min(hit, key=lambda s: s['vp'])['ID'] if hit else SEG0   # 重なりは小さい（特定的な）セグメント
ok['SEG'] = ok['attr'].map(kw_seg)
cm = sorted(c for c, e in EST.items() if e['区分'] == '必須寄り' and not e['属性に偏る必須'])
cp = sorted(c for c, e in EST.items() if e['区分'] == '優先寄り')
# ---------- S4 選び方のタイプ（共通の優先の条件） ----------
par = {c: c for c in cp}
def root(c):
    while par[c] != c: c = par[c]
    return c
for (a, b), n in pair.items():
    if a in par and b in par and n >= POSN and NP and npath[a] and npath[b] and n * NP / (npath[a] * npath[b]) >= LIFT:
        par[root(a)] = root(b)
grp = defaultdict(list)
for c in cp: grp[root(c)].append(c)
types = []
for cs in grp.values():
    m = ok['cond'].map(lambda x: bool(set(x) & set(cs))); vp = float(ok.loc[m & ok['prod'], V].sum())
    types.append(dict(conds=sorted(cs), vp=vp, share=vp / PT if PT else 0, kws=' / '.join(ok[m].nlargest(5, V)['KW'])))
types.sort(key=lambda t: (-int(t['share'] >= MINSHARE), -t['vp'], t['conds']))
for i, t in enumerate(types, 1): t['ID'] = f'TYP{i:02d}'; t['under'] = t['share'] < MINSHARE
ok['TYP'] = ok['cond'].map(lambda x: '・'.join(t['ID'] for t in types if set(x) & set(t['conds'])))
# ---------- 名前（seg_names.tsv があればそちら） ----------
NM = rd('seg_names.tsv'); nmap = {r['ID']: r for _, r in NM.iterrows()} if NM is not None else {}
nm = lambda I, d: (nmap[I]['名前'] or d) if I in nmap else d
pz = lambda I, d: (nmap[I].get('人物像', '') or d) if I in nmap else d
def tagv(s, col, n=4):
    cc = Counter()
    for v, x in zip(s[V], s[col]):
        for t in x: cc[t] += v
    return ' / '.join(f'{t} {v:,.0f}' for t, v in cc.most_common(n) if v > 0) or 'なし'
seg_rows = []
v0 = ok.loc[(ok['SEG'] == SEG0) & ok['prod'], V].sum()
under = [s for s in segs if s['under']]
seg_rows.append(dict(セグメントID=SEG0, 層='セグメント', 名前=nm(SEG0, '共通'), 必須の条件='・'.join(cm), 優先の条件='・'.join(cp), 規模の割合=round(v0 / PT, 4) if PT else 0, 下限未満='',
                     人物像=pz(SEG0, '必須の条件がセグメントで変わらない人（属性で分けない）。' + (f'下限未満の必須の違い：{"／".join(s["ID"] + "（" + "・".join(s["attrs"]) + "）" for s in under)}' if under else ''))))
for s in segs:
    m = ok['attr'].map(lambda x: bool(set(x) & set(s['attrs'])))
    seg_rows.append(dict(セグメントID=s['ID'], 層='セグメント', 名前=nm(s['ID'], '・'.join(s['attrs']) + 'の人'), 必須の条件='・'.join(sorted(set(cm) | set(s['must']))),
                         優先の条件='・'.join(c for c in cp if c not in s['must']), 規模の割合=round(s['share'], 4), 下限未満='○' if s['under'] else '',
                         人物像=pz(s['ID'], f'属性：{"・".join(s["attrs"])}。使う言葉：{" / ".join(ok[m].nlargest(4, V)["KW"])}')))
for t in types:
    seg_rows.append(dict(セグメントID=t['ID'], 層='タイプ', 名前=nm(t['ID'], '・'.join(c.replace(NAR, '') for c in t['conds']) + 'で選ぶ'), 必須の条件='', 優先の条件='・'.join(t['conds']),
                         規模の割合=round(t['share'], 4), 下限未満='○' if t['under'] else '', 人物像=pz(t['ID'], f'使う言葉：{t["kws"]}')))
SG = pd.DataFrame(seg_rows)
# ---------- テーマ×セグメント（主なセグメント・主なタイプ）と購買セグメント×CEP ----------
ok['U'] = ok['k'].map(k2u)
th = []
for _, u in units.iterrows():
    I = u['ID']; d = ok[ok['U'] == I]; vt = d[V].sum()
    sv = d.groupby('SEG')[V].sum().sort_values(ascending=False) if vt else pd.Series(dtype=float)
    ms = '／'.join(f'{k}:{v / vt:.2f}' for k, v in sv.items() if v / vt >= 0.005) if vt else f'{SEG0}:1'   # 0.5%未満は出さない
    tv = Counter()
    for v, x in zip(d[V], d['TYP']):
        for t in [y for y in x.split('・') if y]: tv[t] += v
    mt = '／'.join(f'{k}:{v / vt:.2f}' for k, v in sorted(tv.items(), key=lambda x: (-x[1], x[0])) if v > 0 and v / vt >= 0.005) if vt else ''
    th.append(dict(ID=I, 種別=ukind[I], 名前=uname[I], 規模=vt, 主なセグメント=ms or f'{SEG0}:1', 主なタイプ=mt))
TH = pd.DataFrame(th)
cr = ok[ok['U'].fillna('').str.startswith('C')].pivot_table(index='U', columns='SEG', values=V, aggfunc='sum', fill_value=0)
segcols = [c for c in cr.columns]
for c in segcols: cr[c + 'の割合（セグメントの中）'] = cr[c] / cr[c].sum() if cr[c].sum() else 0
cr.insert(0, '名前', cr.index.map(uname)); cr = cr.reset_index().rename(columns={'U': 'ID'}).sort_values(segcols[0] if segcols else 'ID', ascending=False)
# ---------- 条件の区分（テーマごと）：共通ブリーフ13・属性表 crit の元 ----------
crit = []
for _, u in units.iterrows():
    I = u['ID']; d = ok[ok['U'] == I]; vt = d[V].sum(); cc = Counter()
    for v, x in zip(d[V], d['cond']):
        for c in x: cc[c] += v
    own = [c for c in str(u.get('含むタグ', '')).split('／') if c in EST]
    pick = own + [c for c, v in cc.most_common() if c not in own and vt and v / vt >= 0.01]
    n = 0
    for c in pick[:5]:
        e = EST[c]; n += 1
        crit.append(dict(区分ID=f'{I}-B13-{n:02d}', theme_id=I, 条件の言葉=c, セグメント=SEG0, 区分='不明' if e['属性に偏る必須'] else e['区分'],
                         確度='低' if e['属性に偏る必須'] else e['確度'],
                         根拠=(f'属性（{e["属性に偏る必須"]}）に偏る必須なので共通では不明。' if e['属性に偏る必須'] else '') + e['根拠'] + f'。テーマ内の検索数 月{cc.get(c, 0):,.0f}'))
        for s in real:
            if c in s['must']:
                n += 1
                crit.append(dict(区分ID=f'{I}-B13-{n:02d}', theme_id=I, 条件の言葉=c, セグメント=s['ID'], 区分='必須寄り', 確度=e['確度'], 根拠=e['根拠'] + f'。{s["ID"]}（{"・".join(s["attrs"])}）で必須'))
CR = pd.DataFrame(crit, columns=['区分ID', 'theme_id', '条件の言葉', 'セグメント', '区分', '確度', '根拠'])
ES = pd.DataFrame(list(EST.values()), columns=['条件', '由来', '区分', '確度', '必須の票', '優先の票', '根拠', '規模', '商品に関わる検索', '属性に偏る必須', '代表KW']).sort_values(['規模', '条件'], ascending=[False, True])
cards = []
for _, r in SG[SG['層'] == 'セグメント'].iterrows():
    d = ok[ok['SEG'] == r['セグメントID']] if r['下限未満'] != '○' else ok[ok['attr'].map(lambda x: bool(set(x) & set(next(s['attrs'] for s in segs if s['ID'] == r['セグメントID']))))]
    cs = cr[['ID', '名前', r['セグメントID'] + 'の割合（セグメントの中）']].sort_values(r['セグメントID'] + 'の割合（セグメントの中）', ascending=False).head(3) if r['セグメントID'] + 'の割合（セグメントの中）' in cr else None
    for t in [None] + [t for t in types if not t['under']]:
        dd = d if t is None else d[d['cond'].map(lambda x: bool(set(x) & set(t['conds'])))]
        if t is not None and dd[V].sum() <= 0: continue
        cards.append(dict(セグメント=r['セグメントID'], タイプ='' if t is None else t['ID'], 名前=r['名前'] + ('' if t is None else '×' + nm(t['ID'], '・'.join(t['conds']) + 'で選ぶ')),
                          属性=tagv(dd, 'attr'), 状況=' / '.join(f'{a} {b}（{c:.0%}）' for a, b, c in cs.itertuples(index=False)) if cs is not None else 'なし',
                          必須の条件=r['必須の条件'], 優先の条件=r['優先の条件'] if t is None else '・'.join(t['conds']), 使う言葉=' / '.join(dd.nlargest(6, V)['KW']),
                          規模=dd.loc[dd['prod'], V].sum(), 下限未満=r['下限未満']))
CD = pd.DataFrame(cards)
nu = sum(1 for s in segs if s['under']); tu = sum(1 for t in types if t['under'])
defs = pd.DataFrame([
 ('構造', '購買セグメント → CEP → 条件 → 区分（必須寄り／優先寄り／不明）。セグメントの中に選び方のタイプ。必須・優先を決めるのは消費者で、ここでは推定と根拠付けまで（docs/定義_購買セグメントと選び方のタイプ.md）'),
 ('条件', f'①-b こだわり条件のタグ（手段のタグ {"・".join(sorted(SHUDAN)) or "なし"} を除く）と、①-b 絞り込み表現のタグ（「{NAR}」を付ける）。{len(conds)}件'),
 ('区分の推定', f'材料ごとに必須寄り・優先寄りの票を数え、多い方。同じなら不明（既定）。語の形：絞り込み表現{FORM:.0%}以上で必須・比べる言葉（①-a 比べたい）{FORM:.0%}以上で優先（条件の検索数{MINV}未満は使わない）。経路の位置：比べる語（①-a 比べたい）の前が{POSN}本以上かつ後の2倍以上で必須、逆で優先。知恵袋：条件の語を含む投稿の言い方（必須：でないと・無理・やめた 等／優先：ならこっち・どっち・比べ 等。2件以上で票）'),
 ('確度', '票の差が2以上で反対の票なし＝高、反対の票なし＝中、それ以外＝低。不明は低。どの確度から施策に使うかは人が決める（外のデータ・配信後の反応で確かめる）'),
 ('属性への偏り', f'区分の票には入れない。必須寄りの条件の検索数の{CONC:.0%}以上が1つの属性の語にあり、倍率{LIFT}以上なら、その属性のセグメントだけの必須とする（共通では不明）'),
 ('購買セグメント', f'属性に偏る必須の条件の組が同じ属性を1つにまとめる。規模＝商品に関わる検索に対する割合。{MINSHARE:.0%}未満は「下限未満」の印を付けて共通（{SEG0}）の中に残す（施策の側で使うかを選ぶ）。セグメント{len(real)}（下限未満{nu}）'),
 ('選び方のタイプ', f'共通で優先寄りの条件を、経路で一緒に出る倍率{LIFT}以上（{POSN}本以上）でまとめる。規模の下限は{MINSHARE:.0%}（未満は印）。タイプ{len(types)}（下限未満{tu}）'),
 ('規模の分母', f'{DEN}。月{PT:,.0f}（有効な検索数 月{TOT:,.0f} の{PT / TOT:.0%}）。⑤対象外・利用中・確認①で除いた語（{len(drop)}語）は数えない' if TOT else DEN),
 ('語のセグメント', '属性の語を含む語は、その属性のセグメント（重なりは規模の小さい方）。それ以外は共通'),
 ('肉付け', '属性は人物像（購買セグメントのカード）に、状況はセグメント→CEPの割合（購買セグメント×CEP）として持つ。分ける基準には使わない'),
 ('主なセグメント・主なタイプ', 'テーマの検索数に占めるセグメント・タイプの語の割合（ID:割合、「／」区切り、大きい順）。0.5%以上だけ。テーマの語がなければ SEG00:1'),
 ('旧ペルソナ', '属性で作る旧ペルソナ（ペルソナ一覧ほか）は、下流の工程が購買セグメントに切り替わるまで互換のために残す（判断の単位には使わない）'),
], columns=['項目', '内容'])
kseg = ok[['NO', 'KW', 'SEG', 'TYP']].rename(columns={'SEG': 'セグメント', 'TYP': 'タイプ'})
with pd.ExcelWriter(agf, engine='openpyxl', mode='a', if_sheet_exists='replace') as w:
    SG[SG['層'] == 'セグメント'].to_excel(w, sheet_name='購買セグメント一覧', index=False)
    SG[SG['層'] == 'タイプ'].reindex(columns=SG.columns).to_excel(w, sheet_name='選び方のタイプ', index=False)
    CD.to_excel(w, sheet_name='購買セグメント', index=False)
    cr.to_excel(w, sheet_name='購買セグメント×CEP', index=False)
    TH.to_excel(w, sheet_name='テーマ×セグメント', index=False)
    ES.to_excel(w, sheet_name='条件の区分', index=False)
    CR.to_excel(w, sheet_name='条件の区分_テーマ', index=False)
    defs.to_excel(w, sheet_name='購買セグメントの定義', index=False)
    kseg.to_excel(w, sheet_name='KW_セグメント', index=False)   # handoff.py が KW対応に使う
print(f'条件 {len(conds)}（必須寄り {sum(e["区分"] == "必須寄り" for e in EST.values())}・優先寄り {len(cp)}・不明 {sum(e["区分"] == "不明" for e in EST.values())}）'
      f'／購買セグメント {len(real)}＋共通（下限未満 {nu}）／選び方のタイプ {len(types)}（下限未満 {tu}）')
print(SG.to_string(index=False))
