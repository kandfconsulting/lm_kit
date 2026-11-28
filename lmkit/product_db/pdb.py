# 商品DB（lm-product-db）を作る：入力xlsx（PDFから起こした行・手入力の行。同じ形式）を合わせ、検査して1つのExcelにする
# 使い方: python3 pdb.py 基本DB.xlsx ペルソナCEP.xlsx 設定フォルダ 出力.xlsx 入力1.xlsx [入力2.xlsx ...]
import sys, os, re, datetime
import pandas as pd, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pdb_schema import SHEETS, CHOICES

dbf, cepf, conf, outf, *ins = sys.argv[1:]
case = dict(pd.read_csv(f'{conf}/case.tsv', sep='\t').values)
items = pd.read_csv(f'{conf}/items.tsv', sep='\t').fillna('')
unit_name = case.get('換算単位', '単位')

# ---------- 入力の読み込み（取込元を残す） ----------
T = {k: [] for k in SHEETS}
for f in ins:
    x = pd.read_excel(f, sheet_name=None)
    for k, cols in SHEETS.items():
        if k not in x: continue
        d = x[k].reindex(columns=cols)
        d = d.dropna(how='all')
        d['取込元'] = os.path.basename(f)
        if '取得手段' in d: d['取得手段'] = d['取得手段'].fillna('ファイル')
        T[k].append(d)
T = {k: (pd.concat(v, ignore_index=True) if v else pd.DataFrame(columns=SHEETS[k]+['取込元'])) for k, v in T.items()}
U, L, P, F, C, R, PL = T['提供単位'], T['LP'], T['価格'], T['特徴'], T['訴求コピー'], T['表現の制約'], T['PDF一覧']
PL = PL.drop_duplicates('PDF_ID', keep='last')
purl = dict(zip(PL['PDF_ID'], PL['URL']))

# 提供単位は同じIDが複数の入力にあれば、後の入力で空欄だけ埋める（値の違いは食い違いへ）
conf_rows = []
def merge_units(U):
    out = {}
    for r in U.to_dict('records'):
        i = r['提供単位ID']
        if i not in out: out[i] = dict(r); continue
        for c in [c for c in SHEETS['提供単位'] if c != '備考']:
            a, b = out[i].get(c), r.get(c)
            if pd.isna(a) and not pd.isna(b): out[i][c] = b
            elif not pd.isna(a) and not pd.isna(b) and str(a) != str(b):
                conf_rows.append(('提供単位', i, c, str(a), out[i]['取込元'], str(b), r['取込元']))
    return pd.DataFrame(list(out.values()))
U = merge_units(U).reset_index(drop=True)
U["換算の分母（数量）"] = pd.to_numeric(U["換算の分母（数量）"], errors="coerce")
side = dict(zip(U['提供単位ID'], U['区分']))
prod_units = U.groupby('商品ID')['提供単位ID'].apply(list).to_dict()
prod_side = U.groupby('商品ID')['区分'].first().to_dict()

# 特徴の対象ID（商品ID）を提供単位に展開
def expand(t):
    return prod_units.get(t, [t]) if str(t).startswith('P') else [t]
FE = F.assign(提供単位ID=F['対象ID'].map(expand)).explode('提供単位ID')

# ---------- 価格の換算 ----------
den = dict(zip(U['提供単位ID'], U['換算の分母（数量）']))
P['換算の分母'] = P['提供単位ID'].map(den)
P[f'1{unit_name}あたりの価格'] = (pd.to_numeric(P['税込価格'], errors='coerce') / pd.to_numeric(P['換算の分母'], errors='coerce')).round(1)

# ---------- 食い違い ----------
def pri(r):  # 優先の候補（上書きはしない）
    s = side.get(r['提供単位ID']) or prod_side.get(r.get('対象ID'), '')
    if s == '自社': return 0 if r['取得手段'] == 'ファイル' else (1 if r['出典の種類'] == '公式サイト' else 2)
    return 0 if r['出典の種類'] == '公式サイト' else (1 if str(r['出典の種類']).startswith('公式') else 2)
multi = set(items.loc[items['値の型'].str.contains('複数可'), '項目ID'])
for (t, i), g in F.groupby(['対象ID', '項目ID']):
    if i not in multi and g['値'].astype(str).nunique() > 1:
        g = g.assign(_p=g.apply(lambda r: pri({**r, '提供単位ID': t}), axis=1)).sort_values('_p')
        a = g.iloc[0]
        for _, b in g.iloc[1:].iterrows():
            conf_rows.append(('特徴', t, i, str(a['値']), f"{a['出典の種類']}｜{a['出典']}", str(b['値']), f"{b['出典の種類']}｜{b['出典']}"))
for (u, k), g in P.groupby(['提供単位ID', '購入形態']):
    if g['税込価格'].astype(str).nunique() > 1:
        g = g.assign(_p=g.apply(pri, axis=1)).sort_values('_p'); a = g.iloc[0]
        for _, b in g.iloc[1:].iterrows():
            conf_rows.append(('価格', u, k, str(a['税込価格']), f"{a['出典の種類']}｜{a['出典']}", str(b['税込価格']), f"{b['出典の種類']}｜{b['出典']}"))
CF = pd.DataFrame(conf_rows, columns=['シート','対象ID','項目・購入形態','値A（優先の候補）','出典A','値B','出典B'])
iname = dict(zip(items['項目ID'], items['項目名']))
CF.insert(3, '項目名', CF['項目・購入形態'].map(iname).fillna(''))

# ---------- 一覧（提供単位×項目） ----------
def cell(g):
    v = list(dict.fromkeys(g['値'].astype(str)))
    return ('⚠ ' if len(v) > 1 and g.name[1] not in multi else '') + '／'.join(v)
M = FE.groupby(['提供単位ID', '項目ID']).apply(cell).unstack()
M = M.reindex(columns=items['項目ID']).rename(columns=iname)
best = P.sort_values('税込価格').groupby('提供単位ID').first()
base = U.set_index('提供単位ID')[['区分','競合の種別','ブランド','商品','提供単位名','換算の分母（数量）']]
base['単品価格'] = P[P['購入形態'] == '単品'].groupby('提供単位ID')['税込価格'].first()
base[f'単品の1{unit_name}あたり'] = P[P['購入形態'] == '単品'].groupby('提供単位ID')[f'1{unit_name}あたりの価格'].first()
lpinfo = L.groupby('商品ID').agg(LP=('LP_ID', lambda x: '・'.join(x)), 販売チャネル=('販売チャネル', lambda x: '／'.join(dict.fromkeys(x.astype(str)))))
base = base.join(U.set_index('提供単位ID')['商品ID']).reset_index().merge(lpinfo, left_on='商品ID', right_index=True, how='left').set_index('提供単位ID').drop(columns='商品ID')
first = P[P['購入形態'].astype(str).str.contains('初回')].groupby('提供単位ID')['税込価格'].first()
base['定期初回価格'] = first
LIST = base.join(M).reset_index()

# ---------- 選び方・CEPごとの埋まり具合（照合の判定はしない） ----------
X = pd.read_excel(cepf, sheet_name=['CEP', '選び方・手段の入口'])
ids = pd.concat([X['CEP'][['ID','名前']].assign(種別='CEP'), X['選び方・手段の入口'][['ID','名前','種別']]])
ids = ids.set_index('ID')
cov = []
nU = len(U)
for _, it in items.iterrows():
    for sid in re.split('[／/]', it['対応する選び方・CEP']):
        sid = sid.strip()
        if sid in ('', '—'): continue
        have = FE[FE['項目ID'] == it['項目ID']]['提供単位ID'].nunique()
        cov.append((sid, ids['名前'].get(sid, '（ペルソナCEPに無いID）'), ids['種別'].get(sid, ''), it['項目ID'], it['項目名'], have, nU, round(have / nU, 2)))
COV = pd.DataFrame(cov, columns=['選び方・CEPのID','名前','種別','項目ID','項目名','値がある提供単位','提供単位の数','埋まり率']).sort_values(['選び方・CEPのID','項目ID'])

# ---------- 検査 ----------
chk = []
D = pd.read_excel(dbf, sheet_name='ブランド辞書')
comp = D[(D['区分'] == '競合') & (D['競合の種別'] == '直接競合')]['名称'].tolist()
miss = [b for b in comp if b not in set(U['ブランド'])]
chk.append(('直接競合のうち対象にした社（参考）', f"{len(comp)-len(miss)}／{len(comp)}社" + (f"。対象外：{'、'.join(miss)}" if miss else ''), '参考'))
nolp = sorted(set(U['商品ID']) - set(L['商品ID']))
chk.append(('LPがある商品', f"{U['商品ID'].nunique()-len(nolp)}／{U['商品ID'].nunique()}" + (f"。無い：{'、'.join(nolp)}" if nolp else ''), 'OK' if not nolp else '要確認'))
nocp = sorted(set(L['LP_ID']) - set(C['LP_ID']))
chk.append(('訴求コピーがあるLP', f"{L['LP_ID'].nunique()-len(nocp)}／{L['LP_ID'].nunique()}" + (f"。無い：{'、'.join(nocp)}" if nocp else ''), 'OK' if not nocp else '要確認'))
badl = P[P['LP_ID'].notna() & ~P['LP_ID'].isin(L['LP_ID'])]
chk.append(('価格のLP_IDがLPシートにある', f"無いID {len(badl)}行", 'OK' if badl.empty else 'NG'))
pids = set(PL['PDF_ID'])
nou = PL[PL['URL'].isna()]['PDF_ID'].tolist()
chk.append(('PDFのURL（PDF一覧）', f"{len(PL)-len(nou)}／{len(PL)}" + (f"。URLが無い：{'、'.join(nou)}" if nou else ''), 'OK' if not nou else 'NG'))
used = set(pd.concat([d['出典'] for d in (P, F, C, R)]).dropna().astype(str))
used |= set(L['PDF_ID'].dropna().astype(str))
miss_p = sorted(u for u in used if u.startswith('PDF_') and u not in pids)
chk.append(('出典のPDF_IDがPDF一覧にある', '無い：' + '、'.join(miss_p) if miss_p else '0件', 'OK' if not miss_p else 'NG'))
unused = sorted(pids - used)
chk.append(('読んだが使っていないPDF', '、'.join(unused) if unused else '0件', 'OK' if not unused else '要確認'))
bad = F[~F['項目ID'].isin(items['項目ID'])]
chk.append(('項目IDが辞書にある', f"辞書に無い項目ID {len(bad)}行", 'OK' if bad.empty else 'NG'))
badt = F[~F['対象ID'].isin(set(U['提供単位ID']) | set(U['商品ID']))]
chk.append(('特徴の対象IDが提供単位・商品にある', f"無いID {len(badt)}行", 'OK' if badt.empty else 'NG'))
for k, d in [('価格', P), ('特徴', F), ('訴求コピー', C), ('表現の制約', R)]:
    n = d['出典'].isna().sum()
    chk.append((f'{k}：出典の記入', f"出典なし {n}／{len(d)}行", 'OK' if n == 0 else '要確認'))
for col, ok in [('情報の性質', CHOICES['情報の性質']), ('出典の種類', CHOICES['出典の種類']), ('取得手段', CHOICES['取得手段'])]:
    n = (~F[col].isin(ok)).sum()
    chk.append((f'特徴：{col}の値', f"選択肢外 {n}行", 'OK' if n == 0 else 'NG'))
pu = P['提供単位ID'].nunique()
chk.append(('価格が1つ以上ある提供単位', f"{pu}／{nU}", 'OK' if pu == nU else '要確認'))
nd = U['換算の分母（数量）'].isna().sum()
chk.append((f'換算の分母（何{unit_name}分）', f"空欄 {nd}／{nU}（1{unit_name}あたりを計算できない）", 'OK' if nd == 0 else '要確認'))
pp = P.dropna(subset=['税込価格', '換算の分母'])
err = (abs(pp['税込価格'] / pp['換算の分母'] - pp[f'1{unit_name}あたりの価格']) > 0.06).sum()
chk.append((f'1{unit_name}あたりの価格の検算', f"ずれ {err}行（{len(pp)}行を再計算）", 'OK' if err == 0 else 'NG'))
for _, it in items.iterrows():
    have = FE[FE['項目ID'] == it['項目ID']]['提供単位ID'].nunique()
    if have / nU < 0.5:
        chk.append((f"項目の空欄：{it['項目ID']} {it['項目名']}", f"値あり {have}／{nU}", '要確認'))
chk.append(('食い違い', f"{len(CF)}件（上書きせず食い違いシートに並べた）", '要確認' if len(CF) else 'OK'))
CHK = pd.DataFrame(chk, columns=['検査','結果','判定'])

# ---------- 取得ログ ----------
src = pd.concat([d[['出典','出典の種類','取得手段','取込元']].assign(シート=k) for k, d in [('価格',P),('特徴',F),('訴求コピー',C)] if not d.empty])
LOG = src.groupby(['出典','出典の種類','取得手段','取込元']).agg(行数=('シート','size'), シート=('シート', lambda s: '・'.join(sorted(set(s))))).reset_index()
LOG.insert(1, 'URL', LOG['出典'].map(lambda x: purl.get(x, x if str(x).startswith('http') else '')))
how = src.drop_duplicates('出典')['取得手段'].value_counts().to_dict()
kind = src.drop_duplicates('出典')['出典の種類'].value_counts().to_dict()

# ---------- 引き継ぎ・定義 ----------
meta = pd.DataFrame([
 ('ファイルの種類', 'lm-product-dbの出力（商品DB）。CEP・選び方ごとの照合とUSPを出す分科先スキルへの引き継ぎ用'),
 ('案件', case.get('案件','')), ('カテゴリ', case.get('カテゴリ','')),
 ('作成日', datetime.date.today().isoformat()),
 ('元のファイル', f'{os.path.basename(dbf)} ／ {os.path.basename(cepf)}'),
 ('入力', '・'.join(os.path.basename(f) for f in ins)),
 ('件数', f"商品 {U['商品ID'].nunique()}・提供単位 {nU}・LP {len(L)}・価格 {len(P)}行・特徴 {len(F)}行・訴求コピー {len(C)}行・食い違い {len(CF)}件"),
 ('出典の内訳（URL数）', '・'.join(f'{k} {v}' for k, v in kind.items())),
 ('取得手段の内訳（URL数）', '・'.join(f'{k} {v}' for k, v in how.items())),
 ('対象の決め方', case.get('対象の決め方','')), ('取得の順番', case.get('取得の順番','')),
 ('食い違いの優先', case.get('食い違いの優先','')), ('換算', case.get('換算の説明','')),
 ('分科先で読むシート', '一覧＝1行1提供単位（照合の入口）／LP・訴求コピー＝訴求とリンク先のセット（広告の照合はここ）／特徴＝根拠の行／選び方・CEPの埋まり具合＝どの軸で比べられるか'),
], columns=['項目','内容'])
defs = pd.DataFrame([
 ('LP', '広告のリンク先になるページ。広告の訴求はLPとセットでしか使えないため、訴求コピー・オファーはLP_IDにひも付ける。商品の事実（特徴）はLPに縛られない共通の層'),
 ('提供単位', '比べる最小単位。物はSKU（中身が違う：内容量・形状・味）、BtoBはプラン・エディション。購入形態（単品・定期など）は価格シートの行で持つ'),
 ('情報の性質', '公称＝メーカーの主張／仕様表示＝成分表示・仕様表など表示義務や規格の記載／第三者＝認証・受賞・レビューなどメーカー以外の評価'),
 ('出典の種類', '情報がどこに載っていたか。販売店・比較メディアの行はメーカー情報の転載を含むため、公式サイトで確かめるまで「公式」と扱わない'),
 ('取得手段', 'PDF（ユーザーが保存したページのPDF。出典はPDF_ID、URLはPDF一覧）／手入力（テンプレートのExcelに人が記入）／Web検索・Chrome（例外的に補った行）／ファイル（クライアント提供資料など）'),
 ('比較項目辞書', '選び方・CEPのIDから作った比べる項目。カテゴリごとに設定フォルダのitems.tsvで変える。区分「選び方外」は経路・選び方に出ない特徴（潜在USPの候補）'),
 ('一覧の⚠', '同じ提供単位・項目に出典ごとに違う値がある。食い違いシートで確かめる。値の型が「複数可」の項目（対象と注意・裏付けなど）は並べるだけで食い違いにしない'),
 ('選び方・CEPの埋まり具合', '項目に値がある提供単位の割合。合うか合わないかの判定は分科先のスキルで行う'),
 (f'1{unit_name}あたりの価格', f'税込価格÷換算の分母。{case.get("換算の説明","")}'),
], columns=['項目','内容'])

# ---------- 書き出し ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
HF = PatternFill('solid', fgColor='1F3A5F')
def sheet(name, df, widths=None, wrap=True):
    ws = wb.create_sheet(name); df = df.copy()
    ws.append(list(df.columns))
    for r in df.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in r])
    for c in ws[1]: c.font = Font(bold=True, color='FFFFFF'); c.fill = HF; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i in range(len(df.columns)):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i+1)].width = (widths[i] if widths and i < len(widths) else 16)
    if wrap:
        for row in ws.iter_rows(min_row=2):
            for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.freeze_panes = 'B2' if name == '一覧' else 'A2'
    return ws
sheet('引き継ぎ情報', meta, [22, 110])
ws = sheet('一覧', LIST, [8,6,8,16,22,22,8,9,9,10,18,9] + [24]*len(items))
for row in ws.iter_rows(min_row=2):
    for c in row:
        if isinstance(c.value, str) and c.value.startswith('⚠'): c.fill = PatternFill('solid', fgColor='FFF2CC')
sheet('提供単位', U[SHEETS['提供単位'] + ['取込元']], [8,6,8,18,20,7,26,26,8,9,22,30,30,16])
sheet('価格', P[SHEETS['価格'][:4] + ['換算の分母', f'1{unit_name}あたりの価格'] + SHEETS['価格'][4:] + ['取込元']], [8,14,9,26,8,10,34,14,9,11,16])
FF = F.copy(); FF.insert(2, '項目名', FF['項目ID'].map(iname))
sheet('特徴', FF[['対象ID','項目ID','項目名'] + SHEETS['特徴'][2:] + ['取込元']], [7,6,16,30,7,9,34,16,26,9,11,16])
sheet('LP', L, [6,7,8,30,16,16,40,70,40,24,12,8,11,16])
sheet('訴求コピー', C, [6,7,10,40,34,12,8,11,16])
sheet('表現の制約', R, [7,26,50,34,16])
sheet('食い違い', CF, [10,8,10,18,26,40,26,40])
sheet('選び方・CEPの埋まり具合', COV, [10,14,8,7,18,10,10,8])
sheet('比較項目辞書', items, [7,20,12,22,9,60])
sheet('検査', CHK, [36, 60, 8])
sheet('PDF一覧', PL[SHEETS['PDF一覧'] + ['取込元']], [9,40,50,6,18,7,16,11,30,16])
sheet('取得ログ', LOG, [14,50,18,9,16,6,20])
sheet('定義', defs, [22, 110])
wb.save(outf)
print(CHK.to_string(index=False)); print('saved', outf)
