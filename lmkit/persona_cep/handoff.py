# P8 引き継ぎの整え（最後に必ず実行）：引き継ぎ情報・KW対応・ID対応のシートを足し、シートを並べる
# 使い方: python handoff.py 出力.xlsx 基本DB.xlsx スキルの版 [--case 案件フォルダ]
# 分科先のスキルは、この出力と基本DBの2ファイルを受け取る。主キー：KW＝NO、CEP・選び方＝ID、グループ＝GID、購買セグメント＝SEG、選び方のタイプ＝TYP、旧ペルソナ＝P
# 規模の設定（案件の scale.tsv）が標準と違えば、引き継ぎ情報に「規模の設定」と「規模で外したもの」シートを足す（案件フォルダは --case、なければ出力が p2/ にあればその上）
import sys, os, re, datetime, pandas as pd, openpyxl
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from openpyxl.styles import Font, Alignment, PatternFill
A_=sys.argv[1:]; CASE=None
if '--case' in A_: i=A_.index('--case'); CASE=A_[i+1]; del A_[i:i+2]
outf,dbf,ver=A_[0:3]
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__))); import attrs, targets
CASE=CASE or attrs.case_of(outf)
V='検索数（直近3ヶ月平均）'
X=pd.read_excel(outf,sheet_name=None); D=read_db(dbf,sheet_name=['基本DB','基本情報'])
db,info=D['基本DB'],D['基本情報']; db[V]=pd.to_numeric(db[V],errors='coerce')
cep,sel,km=X['CEP'],X['選び方・手段の入口'],X['グループ_KW対応']
units=pd.concat([cep.assign(種別='CEP'),sel])
g2u={g:(r['ID'],r['名前']) for _,r in units.iterrows() for g in str(r['根拠グループ']).split('／')}
# KW対応：1行＝1KW。CEP・選び方のIDとペルソナを直接引けるようにする
kp=X['KW_ペルソナ'] if 'KW_ペルソナ' in X else (X['KW対応'][['NO','KW','ペルソナ']].dropna(subset=['ペルソナ']) if 'KW対応' in X else pd.DataFrame(columns=['NO','KW','ペルソナ']))   # 再実行時は前回のKW対応から読む
kw=km[['NO','KW','GID',V]].merge(kp[['NO','ペルソナ']],on='NO',how='outer')
kw['KW']=kw['KW'].fillna(kw['NO'].map(dict(zip(db['NO'],db['KW']))))
kw['区分']=kw['NO'].map(dict(zip(db['NO'],db['区分']))); kw[V]=kw['NO'].map(dict(zip(db['NO'],db[V])))
kw['CEP・選び方のID']=kw['GID'].map(lambda g: g2u.get(g,('',''))[0]); kw['CEP・選び方の名前']=kw['GID'].map(lambda g: g2u.get(g,('',''))[1])
kw=kw[['NO','KW','区分',V,'GID','CEP・選び方のID','CEP・選び方の名前','ペルソナ']].sort_values(V,ascending=False)
# 購買セグメント・選び方のタイプ（segment.py の KW_セグメント。再実行時は前回のKW対応から読む）
ks=X['KW_セグメント'] if 'KW_セグメント' in X else (X['KW対応'][['NO','セグメント','タイプ']] if 'KW対応' in X and 'セグメント' in X['KW対応'] else None)
if ks is not None: kw=kw.merge(ks[['NO','セグメント','タイプ']],on='NO',how='left')
# ID対応：1つのセルに複数入っている値を、1行1件に開く
pat=re.compile(r'(\S+?)（(.+?)）：(\d+)本（(\d+)%）')
rows=[]
for _,r in units.iterrows():
    I=r['ID']
    for g in str(r['根拠グループ']).split('／'): rows.append([I,'根拠グループ',g,'',None])
    for i,k in enumerate(str(r['代表KW（上位5）']).split(' / '),1): rows.append([I,'代表KW',k,f'{i}位',None])
    for col,t in [('直前に多いもの（上位3・割合）','直前'),('次の行動（上位3・割合）','次')]:
        for m in pat.finditer(str(r.get(col,'') or '')): rows.append([I,t,m.group(1),m.group(2),int(m.group(3))])
    for b in str(r.get('AIOでのブランド言及（狙いの語）','') or '').split('\n')[-1].split('／'):
        if b and not b.startswith('（'): rows.append([I,'AIOでの言及ブランド',b,'',None])
if 'ペルソナ×CEP' in X:
    pc=X['ペルソナ×CEP']
    for _,r in pc.iterrows():
        for c in [c for c in pc.columns if re.fullmatch(r'P\d+',str(c))]:
            if r[c]>0: rows.append([c,'関連するCEP',r['ID'],f"{r[c+'の割合']:.0%}（CEPの検索数に占める割合）",int(r[c])])
if '購買セグメント×CEP' in X:   # セグメント→CEPのつながり（肉付けB：状況はCEPの側に置き、割合で持つ）
    sc_=X['購買セグメント×CEP']
    for _,r in sc_.iterrows():
        for c in [c for c in sc_.columns if re.fullmatch(r'SEG\d+',str(c))]:
            if r[c]>0: rows.append([c,'関連するCEP',r['ID'],f"{r[c+'の割合（セグメントの中）']:.0%}（セグメントの検索数に占める割合）",int(r[c])])
idmap=pd.DataFrame(rows,columns=['ID','種類','値','補足','本数・検索数'])
# 引き継ぎ情報
gi=lambda k: info.loc[info['項目']==k,'内容'].astype(str).iloc[0] if (info['項目']==k).any() else ''
ext=[s for s in ('AIO_RAW','知恵袋_RAW') if s in X]
st=''
if '生の声_根拠' in X and '使った部分' in X['生の声_根拠']:
    ev=X['生の声_根拠']
    st=f"投稿ごとの判定 {len(ev)}行（投稿{ev['質問ID'].nunique()}件）："+' / '.join(f'{k} {v}' for k,v in ev['判定'].value_counts().items())+'　状態：'+' / '.join(f'{k} {v}' for k,v in ev['判定の状態'].value_counts().items())
    for s,c in [('CEP','外部確認（判定の内訳）'),('選び方・手段の入口','外部確認（判定の内訳）')]:
        if c in X[s]: st+=f"　{s}の外部未検証：{X[s][c].astype(str).str.startswith('外部未検証').sum()}／{len(X[s])}"
meta=[
 ('ファイルの種類','lm-persona-cepの出力（ペルソナ・CEP・選び方・手段の入口）。分科先のスキルへの引き継ぎ用'),
 ('スキルの版',ver),('作成日',datetime.date.today().isoformat()),
 ('一緒に添付するもの','基本DB（下のファイル名）。基本情報・ブランド辞書・KWのフラグ・経路_RAWは基本DBから読む'),
 ('元の基本DB',os.path.basename(dbf)),
 ('基本DBの照合キー',f"KW数 {len(db)} / 検索数合計 {int(db[V].fillna(0).sum())}（受け取った基本DBで同じ値になるか確かめる）"),
 ('商材名',gi('商材名')),('LPのURL',gi('LPのURL')),('ターゲット',gi('ターゲット')),('ゴール',gi('ゴール（CVの定義）')),('新規・既存・両方',gi('新規・既存・両方')),
 ('件数',(f"購買セグメント {(X['購買セグメント一覧']['下限未満'].fillna('')!='○').sum()}（下限未満 {(X['購買セグメント一覧']['下限未満'].fillna('')=='○').sum()}）/ 選び方のタイプ {len(X['選び方のタイプ'])} / " if '購買セグメント一覧' in X else '')+f"ペルソナ {len(X['ペルソナ一覧'])} / CEP {len(cep)} / 選び方・手段の入口 {len(sel)} / グループ {len(X['集計_グループ'])} / KW対応 {len(kw)}"),
 ('外部データ','、'.join(f"{s}（{len(X[s])}行）" for s in ext) or '未追加'),
 ('生の声の判定の状態',st or '（外部データなし）'),
 ('主キー',('購買セグメント＝SEG（SEG00＝共通）、選び方のタイプ＝TYP。セグメントとCEPは多対多（ID対応の「関連するCEP」）。旧ペルソナ（P）は下流が切り替わるまで互換で残す。' if '購買セグメント一覧' in X else '')+'KW＝NO（基本DBと共通）、CEP・選び方＝ID（C／S）、グループ＝GID、ペルソナ＝P。ペルソナとCEPは多対多（ID対応の「関連するCEP」）'),
 ('事実と推測','「文（推測を含む）」「推測の部分」「推測（根拠）」「改訂した仮説」「改訂した推測」「AIOが答えていないこと」は推測。判定の状態が「案」の行は人の確認前。外部未検証（投稿0件）の対象は、知恵袋で確かめていない'),
 ('分科先で読むシート',('購買セグメント一覧・選び方のタイプ・条件の区分_テーマ・テーマ×セグメント（属性表 seg・crit・theme にも共通ブリーフが書く）／' if '購買セグメント一覧' in X else '')+'KW対応（語の一覧）／ID対応（1行1件の対応）／CEP・選び方・手段の入口・ペルソナ（文と推測）／生の声_根拠・知恵袋_RAW（生の声）／AIO_RAW・AIO_引用元（AIO）'),
]
TP=targets.plan(X,CASE); drop=[]
if TP['changed']:   # 規模の設定が標準と違うときだけ（標準なら前の版と同じ出力）
    meta.append(('規模の設定',f"{targets.scale.preset(CASE) if CASE else '標準'}："+'／'.join(f'{k}＝{v}（{s_}）' for k,v,s_ in TP['changed'])+'。外したものは「規模で外したもの」シート'))
    for name in ['AIO','知恵袋']:
        for I,nm,v in TP[name][1]: drop.append([f'{name}を取るテーマ数',I,nm,v,f'{name}を取らなかった（外部未検証（規模で外した））。数を戻せば取る'])

wb=openpyxl.load_workbook(outf)
for n in ('引き継ぎ情報','KW対応','ID対応','KW_ペルソナ','KW_セグメント','規模で外したもの'):
    if n in wb.sheetnames: del wb[n]
H=Font(name='Arial',bold=True,color='FFFFFF'); F=PatternFill('solid',fgColor='1F4E79'); NF=Font(name='Arial'); W=Alignment(wrap_text=True,vertical='top')
def sheet(name,df,widths):
    ws=wb.create_sheet(name)
    for j,c in enumerate(df.columns,1):
        x=ws.cell(1,j,c); x.font=H; x.fill=F; x.alignment=W; ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width=widths[j-1] if j<=len(widths) else 14
    for i,row in enumerate(df.itertuples(index=False),2):
        for j,v in enumerate(row,1):
            x=ws.cell(i,j,None if (isinstance(v,float) and pd.isna(v)) else v); x.font=NF
    ws.freeze_panes='A2'
sheet('引き継ぎ情報',pd.DataFrame(meta,columns=['項目','内容']),[20,100])
for c in wb['引き継ぎ情報']['B']: c.alignment=W
sheet('KW対応',kw,[11,34,8,12,8,12,18,9,9,12]); sheet('ID対応',idmap,[8,18,34,40,12])
if drop: sheet('規模で外したもの',pd.DataFrame(drop,columns=['項目','ID','名前','規模（合計検索数）','扱い']),[18,8,24,14,50])
EXT=('AIO_RAW','AIO_引用元','知恵袋_RAW','生の声_根拠','取得ログ')
order=['引き継ぎ情報']+[s for s in wb.sheetnames if s not in EXT+('引き継ぎ情報','KW対応','ID対応')]+['KW対応','ID対応']+[s for s in EXT if s in wb.sheetnames]
for i,sn in enumerate(order): wb.move_sheet(sn,offset=i-wb.sheetnames.index(sn))
wb.save(outf); print('引き継ぎ情報 ok','KW対応',len(kw),'ID対応',len(idmap))
