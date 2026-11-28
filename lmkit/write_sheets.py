# 記入用シート：Claudeが書く段で、必要な列だけを短いmdにして出す（Excelを丸ごと読まないため）
# 使い方:
#   python write_sheets.py cep     ペルソナCEP.xlsx 出力.md            ← P4 cep_text.tsv を書く前
#   python write_sheets.py persona ペルソナCEP.xlsx 出力.md            ← P5 persona_names.tsv を書く前
#   python write_sheets.py posts   ペルソナCEP.xlsx 設定フォルダ 出力.md ← P7 check_posts.tsv・revise_*.tsv を書く前
#   python write_sheets.py brief   共通ブリーフ.xlsx 出力.md           ← B2 brief_text.tsv を書く前
import sys, os, pandas as pd
mode=sys.argv[1]; CUT=int(os.environ.get('LMKIT_CUT','260'))   # 1項目の最大文字数
s=lambda v,n=CUT: '' if pd.isna(v) else (str(v) if len(str(v))<=n else str(v)[:n]+'…')
out=[]
if mode=='cep':
    X=pd.read_excel(sys.argv[2],sheet_name=['CEP','選び方・手段の入口']); o=sys.argv[3]
    for sn in X:
        out.append(f'# {sn}（単位ごとに、文・推測・照合（選び方は備考）を書く）')
        for _,r in X[sn].iterrows():
            out.append(f"## {r['ID']} {r['名前']}"+(f"（{r['種別']}）" if '種別' in r else ''))
            for c in ['含むタグ','規模（合計検索数）','KW数','代表KW（上位5）','時期（カテゴリ比の指数1.2以上の月）','経路本数（カテゴリ起点）','直前に多いもの（上位3・割合）','次の行動（上位3・割合）','精度のフラグ']:
                if c in r and s(r[c]): out.append(f'- {c}：{s(r[c])}')
elif mode=='persona':
    X=pd.read_excel(sys.argv[2],sheet_name=['ペルソナ一覧','ペルソナ','ペルソナの定義']); o=sys.argv[3]
    d=X['ペルソナの定義']; out.append('# ペルソナ（事実の列から、名前と推測の列を書く。主タグは実行時に表示されたもの）')
    out.append('- 今回の寄せ方：'+s(d.loc[d['項目']=='今回の寄せ方','内容'].iloc[0] if (d['項目']=='今回の寄せ方').any() else ''))
    for P,g in X['ペルソナ'].groupby('ペルソナ'):
        out.append(f'## {P}')
        for _,r in g.iterrows(): out.append(f"- {r['項目']}：{s(r['事実（データ）'],400)}")
elif mode=='posts':
    X=pd.read_excel(sys.argv[2],sheet_name=['CEP','選び方・手段の入口','ペルソナ']); C=sys.argv[3]; o=sys.argv[4]
    ch=pd.read_csv(os.path.join(C,'chiebukuro.tsv'),sep='\t',dtype=str).fillna('')
    hyp={r['ID']:f"{s(r['文（推測を含む）'])}（推測：{s(r['推測の部分'])}）" for sn in ['CEP','選び方・手段の入口'] for _,r in X[sn].iterrows()}
    p=X['ペルソナ']; pitem={P:[(r['項目'],s(r['推測（根拠）'])) for _,r in g.iterrows() if s(r['推測（根拠）']) and not str(r['推測（根拠）']).startswith('（推測は未記入')] for P,g in p.groupby('ペルソナ')}
    out.append('# 投稿ごとの判定（質問者の要点で判定する。回答者の要点は参考。つながりはすべて判定する）')
    for u,g in ch.groupby('対象ID',sort=False):
        out.append(f'## {u}')
        if u in hyp: out.append(f'- 仮説：{hyp[u]}')
        for it,t in pitem.get(u,[]): out.append(f'- 推測［{it}］：{t}')
        for _,r in g.iterrows(): out.append(f"  - {r['質問ID']}｜質問者：{s(r['質問の要点'],160)}｜回答者：{s(r['回答の要点'],160)}｜引用：{r['短い引用']}")
elif mode=='brief':
    L=pd.read_excel(sys.argv[2],sheet_name='ブリーフ（縦）'); o=sys.argv[3]
    out.append('# ブリーフの記入（06 検索ニーズ・07 インサイト仮説・根拠・11 提供情報の候補・12 期待する変化を書く）')
    for I,g in L.groupby('ID',sort=False):
        d=dict(zip(g['番号'].astype(str),g['内容']))
        out.append(f"## {I} {g['名前'].iloc[0]}")
        for no in ['01','02','03','04','05','08','09','10']:
            if no in d: out.append(f'- {no}：{s(d[no])}')
else: sys.exit('mode は cep / persona / posts / brief')
open(o,'w').write('\n'.join(out)+'\n'); print('ok',o,f'{sum(len(x) for x in out):,}文字')
