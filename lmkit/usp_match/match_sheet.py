# 照合の記入用シート（md）を作る：選んだテーマのブリーフ（06・07・11・12・注意）と、商品DBの特徴・LP・訴求コピーを短くまとめる
# 使い方: python3 match_sheet.py 商品DB.xlsx 共通ブリーフ.xlsx 出力.md [テーマ数=10 | テーマIDを「,」区切り]
import sys, pandas as pd
dbf, brf, out = sys.argv[1:4]; sel = sys.argv[4] if len(sys.argv) > 4 else '10'
B = pd.read_excel(brf, sheet_name='ブリーフ一覧'); X = pd.read_excel(dbf, sheet_name=None)
B = B.sort_values('規模（月の検索回数の推計）', ascending=False)
B = B.head(int(sel)) if sel.isdigit() else B[B['ID'].isin(sel.split(','))]
o = ['# 記入用シート（照合）', '', '## テーマ（規模の大きい順）']
for _, r in B.iterrows():
    o.append(f"### {r['ID']} {r['名前']}（月{int(r['規模（月の検索回数の推計）']):,}）")
    for c in ['03 検索段階・意図', '06 検索ニーズ', '07 インサイト仮説', '11 提供情報の候補', '12 期待する変化', '注意（医療・安全）']:
        v = r.get(c)
        if pd.notna(v): o.append(f"- {c}：{str(v)[:300]}")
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
