# 照合の記入用シート（md）を作る：選んだテーマのブリーフ（06・07・11・12・注意）と、商品DBの特徴・LP・訴求コピーを短くまとめる
# 使い方: python3 match_sheet.py 商品DB.xlsx 共通ブリーフ.xlsx 出力.md [テーマ数 | テーマIDを「,」区切り] [--case 案件フォルダ]
#   テーマ数を書かなければ規模の設定「照合するテーマ数」（lmkit/scale.py。標準10・速い5・詳細 全テーマ）。案件フォルダは --case、なければ共通ブリーフが p2/ にあればその上
#   版2：テーマごとに 13 条件の区分・14 主なセグメント・15 選び方のタイプ（共通ブリーフにあれば）と、属性表 crit_p2 の区分ID（conditions.tsv の「区分の元」に書く）を出す
import sys, os, pandas as pd
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..')); import attrs, scale
A_ = sys.argv[1:]; CASE = None
if '--case' in A_: i = A_.index('--case'); CASE = A_[i + 1]; del A_[i:i + 2]
dbf, brf, out = A_[0:3]
CASE = CASE or attrs.case_of(brf)
SC = CASE or os.path.join(os.path.dirname(os.path.abspath(__file__)), '（案件なし）')
sel = A_[3] if len(A_) > 3 else str(scale.get(SC, '照合するテーマ数'))
B = pd.read_excel(brf, sheet_name='ブリーフ一覧'); X = pd.read_excel(dbf, sheet_name=None)
B = B.sort_values('規模（月の検索回数の推計）', ascending=False)
B0 = B
B = B.head(int(sel)) if sel.isdigit() else (B if sel == '全テーマ' else B[B['ID'].isin(sel.split(','))])
CRIT = {}
if CASE and attrs.has(CASE):
    for k, r in attrs.load(CASE).get('crit', {}).items(): CRIT.setdefault(r.get('theme_id'), []).append((k, r))
o = ['# 記入用シート（照合）', '', f'## テーマ（規模の大きい順。{len(B)}テーマ。規模の設定「照合するテーマ数」または指定：{sel}）']
for _, r in B.iterrows():
    o.append(f"### {r['ID']} {r['名前']}（月{int(r['規模（月の検索回数の推計）']):,}）")
    for c in ['03 検索段階・意図', '06 検索ニーズ', '07 インサイト仮説', '11 提供情報の候補', '12 期待する変化', '注意（医療・安全）',
              '13 条件の区分（セグメントごと）', '14 主なセグメント×CEP', '15 選び方のタイプ']:
        v = r.get(c)
        if pd.notna(v): o.append(f"- {c}：{str(v)[:300]}")
    for k, c in CRIT.get(r['ID'], []):
        o.append(f"- 区分ID {k}：{c.get('条件の言葉')}｜{c.get('セグメント')}｜{c.get('区分')}（確度{c.get('確度')}）　← 合う条件の「区分の元」に書く")
drop = B0[~B0['ID'].isin(B['ID'])]
if len(drop):
    o += ['', f'## 照合しないテーマ（{len(drop)}。規模で外したもの。あとで足すときは テーマIDを「,」区切りで指定）', *[f"- {r['ID']} {r['名前']}（月{int(r['規模（月の検索回数の推計）']):,}）" for _, r in drop.iterrows()]]
U = X['提供単位']; o += ['', '## 提供単位', '| 提供単位ID | 区分 | ブランド | 商品ID | 提供単位名 |', '|---|---|---|---|---|']
o += [f"| {r['提供単位ID']} | {r['区分']} | {r['ブランド']} | {r['商品ID']} | {r['提供単位名']} |" for _, r in U.iterrows()]
it = X['比較項目辞書']; o += ['', '## 比較項目', *[f"- {r['項目ID']} {r['項目名']}（{r['対応する選び方・CEP']}）" for _, r in it.iterrows()]]
F = X['特徴']; o += ['', '## 特徴（根拠に使う：対象ID:項目ID）', *[f"- {r['対象ID']}:{r['項目ID']}｜{r['値']}｜{r['情報の性質']}" for _, r in F.iterrows()]]
L = X['LP']; C = X['訴求コピー']; o += ['', '## LP']
for _, l in L.iterrows():
    o.append(f"### {l['LP_ID']}（{l['商品ID']}・{l['販売チャネル']}）")
    o.append(f"- 訴求の並び：{l['訴求の並び']}"); o.append(f"- オファー：{l['オファー']}")
    o += [f"- [{c['位置']}] {c['コピー']}" for _, c in C[C['LP_ID'] == l['LP_ID']].iterrows()]
R = X['表現の制約']; o += ['', '## 表現の制約', *[f"- {r['商品ID']}：{r['区分・届出']}｜{r['注意点']}" for _, r in R.iterrows()]]
open(out, 'w').write('\n'.join(o)); print('saved', out, len(o), 'lines')
