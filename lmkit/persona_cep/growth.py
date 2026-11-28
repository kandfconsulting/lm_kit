# CEPごとの長期の伸び：直近4年を12か月ずつ区切った年間検索数、前年比、3年の年平均成長率、カテゴリ全体との差
import pandas as pd, re, unicodedata, sys
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from openpyxl import load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule
dbf,agf=sys.argv[1],sys.argv[2]
N=lambda s: re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(s)).lower()).strip()
D=read_db(dbf,sheet_name=['基本DB','KW_RAW']); db,raw=D['基本DB'],D['KW_RAW']
A=pd.read_excel(agf,sheet_name=['CEP','選び方・手段の入口','グループ_KW対応'])
g2u={gg:(r['ID'],r['名前']) for k in ['CEP','選び方・手段の入口'] for _,r in A[k].iterrows() for gg in str(r['根拠グループ']).split('／')}
km=A['グループ_KW対応']; km['k']=km['KW'].map(N); km['ID']=km['GID'].map(lambda g:g2u.get(g,(None,))[0])
raw['k']=raw['KW'].map(N); mc=sorted([c for c in raw.columns if str(c).startswith('検索数_')]); last=mc[-48:]
yrs=[last[i*12:(i+1)*12] for i in range(4)]; ylab=[f'{y[0][4:]}〜{y[-1][4:]}' for y in yrs]
rk=raw.drop_duplicates('k').set_index('k')[mc].apply(pd.to_numeric,errors='coerce').fillna(0)
ok=db[db['⑤ 対象外'].isna()&(db['①-a 目的']!='利用中')]; okk=set(ok['KW'].map(N))
def yearly(ks):
    m=rk.reindex([k for k in ks if k in rk.index]).sum(); return [m[y].sum() for y in yrs]
cat=yearly(okk)
rows=[]
def add(kind,I,name,ks):
    y=yearly(ks); yoy=y[3]/y[2]-1 if y[2] else None; cagr=(y[3]/y[0])**(1/3)-1 if y[0] else None
    ccagr=(cat[3]/cat[0])**(1/3)-1
    lab='—' if cagr is None else ('拡大' if cagr-ccagr>=0.05 else '縮小' if cagr-ccagr<=-0.05 else 'カテゴリ並み')
    new=sum(1 for k in ks if k in rk.index and rk.loc[k,yrs[0]].sum()==0 and rk.loc[k,yrs[3]].sum()>0)
    rows.append([kind,I,name]+y+[yoy,cagr,None if cagr is None else cagr-ccagr,lab,new,len(ks)])
add('カテゴリ全体','ALL','有効な語すべて',okk)
for k,kind in [('CEP','CEP'),('選び方・手段の入口','選び方・手段')]:
    for _,r in A[k].iterrows(): add(kind,r['ID'],r['名前'],list(km.loc[km.ID==r['ID'],'k']))
cols=['種別','ID','名前']+[f'年間検索数（{l}）' for l in ylab]+['前年比（直近12か月）','年平均成長率（3年）','カテゴリ全体との差（年平均成長率）','判定','4年前になかった語の数','KW数']
df=pd.DataFrame(rows,columns=cols)
defs=pd.DataFrame([
 ('期間',f'KW_RAWの月別検索数の直近48か月を12か月ずつ4つに区切った：{" / ".join(ylab)}'),
 ('前年比','直近12か月 ÷ その前の12か月 − 1'),
 ('年平均成長率（3年）','（直近12か月 ÷ 3年前の12か月）^(1/3) − 1'),
 ('判定','カテゴリ全体の年平均成長率との差が+5ポイント以上＝拡大、−5ポイント以下＝縮小、その間＝カテゴリ並み'),
 ('4年前になかった語','最初の12か月の検索数が0で、直近12か月に検索がある語の数。多いと、新しい言い方（新成分・新商品）による伸びを含む'),
 ('注意','検索数はGoogleの概数（丸めた値）で、市場の売上ではない。語の範囲は今回収集した語に限る（4年前に別の言い方で検索されていた分は含まない）'),
],columns=['項目','内容'])
with pd.ExcelWriter(agf,engine='openpyxl',mode='a',if_sheet_exists='replace') as w:
    df.to_excel(w,sheet_name='CEPの伸び',index=False); defs.to_excel(w,sheet_name='CEPの伸びの定義',index=False)
wb=load_workbook(agf); ws=wb['CEPの伸び']
for c in ws[1]: c.font=Font(name='Arial',bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F3864'); c.alignment=Alignment(wrap_text=True,vertical='center')
for row in ws.iter_rows(min_row=2):
    for c in row: c.font=Font(name='Arial')
    for c in row[3:7]: c.number_format='#,##0'
    for c in row[7:10]: c.number_format='+0%;-0%;0%'
n=ws.max_row
ws.conditional_formatting.add(f'J2:J{n}',CellIsRule(operator='greaterThanOrEqual',formula=['0.05'],fill=PatternFill('solid',fgColor='C6EFCE')))
ws.conditional_formatting.add(f'J2:J{n}',CellIsRule(operator='lessThanOrEqual',formula=['-0.05'],fill=PatternFill('solid',fgColor='FFC7CE')))
for i,wd in enumerate([12,6,16,14,14,14,14,12,12,14,12,12,8],1): ws.column_dimensions[ws.cell(1,i).column_letter].width=wd
ws.freeze_panes='D2'
# 指数（最初の12か月＝100）の折れ線：カテゴリ全体と、CEPのうち規模の大きい5つ
ws2=wb.create_sheet('CEPの伸び_グラフ') if 'CEPの伸び_グラフ' not in wb.sheetnames else wb['CEPの伸び_グラフ']
ws2.delete_rows(1,ws2.max_row)
top=df[df.種別=='CEP'].sort_values(cols[6],ascending=False).head(5)
sel=pd.concat([df[df.ID=='ALL'],top])
ws2.append(['期間']+[f'{a} {b}' for a,b in zip(sel.ID,sel.名前)])
for j,l in enumerate(ylab):
    ws2.append([l]+[round(r[cols[3+j]]/r[cols[3]]*100,1) if r[cols[3]] else None for _,r in sel.iterrows()])
for row in ws2.iter_rows():
    for c in row: c.font=Font(name='Arial',bold=c.row==1)
ch=LineChart(); ch.title='年間検索数の指数（最初の12か月＝100）'; ch.y_axis.title='指数'; ch.x_axis.title='期間'
ch.add_data(Reference(ws2,min_col=2,max_col=1+len(sel),min_row=1,max_row=5),titles_from_data=True)
ch.set_categories(Reference(ws2,min_col=1,min_row=2,max_row=5)); ch.height=9; ch.width=18
ch.roundedCorners=False; ch.legend.overlay=False; ch.title.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False
ws2.add_chart(ch,'A8')
wb.save(agf)
pd.set_option('display.width',250)
print(df[['種別','ID','名前',cols[3],cols[6],cols[7],cols[8],cols[9],'判定','4年前になかった語の数']].to_string(index=False))
