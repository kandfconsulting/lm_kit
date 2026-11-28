# P7（任意）知恵袋の投稿単位の判定・仮説の改訂・AIOの要点を出力に足す（aio_raw.pyの後に実行）
# 使い方: python ext_cols.py 出力.xlsx 設定フォルダ 取得日
# 設定（すべてTSV・1行目は見出し。ないファイルはその部分を足さない）：
#  chiebukuro.tsv     対象ID 検索語 質問ID タイトル 質問の要点 回答の要点 短い引用   ← 対象と投稿のつながり（1行＝1対象×1投稿）
#  check_posts.tsv    対象ID 項目 質問ID 判定 使った部分 理由 [状態]                ← 投稿ごとの判定（項目はペルソナのときだけ）
#  revise_cep.tsv     ID 改訂した仮説 改訂の理由 生の声の要点 注意                     ← CEP・選び方の改訂
#  revise_persona.tsv ペルソナ 項目 改訂した推測 改訂の理由 生の声の要点 注意           ← ペルソナの推測の改訂
#  phrases.tsv        ペルソナ 言い回し 根拠の質問ID                                   ← 実際に使う言葉（1行＝1言い回し）
#  aio_points.tsv     ID 答えの要点 答えていないこと
# 検査に通らないときは何も書き込まずに止まる（終了コード1）
import sys, os, re, pandas as pd, openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
f,C,day=sys.argv[1:4]; Q='https://detail.chiebukuro.yahoo.co.jp/qa/question_detail/'
LABELS=['支持','部分支持','追加文脈','反例','判断不能']; NEEDREV={'部分支持','追加文脈','反例'}
PARTS={'質問者','回答者','両方'}; STATES={'案','確定'}; NOCHG='変更なし'
R=lambda n: pd.read_csv(os.path.join(C,n),sep='\t',dtype=str).fillna('').apply(lambda s:s.str.strip()) if os.path.exists(os.path.join(C,n)) else None
CH,PO,RC,RP,PH,AP=[R(n) for n in ['chiebukuro.tsv','check_posts.tsv','revise_cep.tsv','revise_persona.tsv','phrases.tsv','aio_points.tsv']]
if PO is None and any(os.path.exists(os.path.join(C,n)) for n in ['check_cep.tsv','check_persona.tsv']):
    sys.exit('旧形式（check_cep.tsv／check_persona.tsv）です。投稿ごとの判定 check_posts.tsv と改訂の revise_*.tsv に書き直してください')
wb=openpyxl.load_workbook(f)
def sheet_ids(sn,col=None):
    if sn not in wb.sheetnames: return set()
    ws=wb[sn]; hd=[c.value for c in ws[1]]; i=hd.index(col or 'ID')
    return {r[i] for r in ws.iter_rows(min_row=2,values_only=True) if r[i]}
CIDS,SIDS,PIDS=sheet_ids('CEP'),sheet_ids('選び方・手段の入口'),sheet_ids('ペルソナ','ペルソナ')
pitems=set()
if 'ペルソナ' in wb.sheetnames:
    ws=wb['ペルソナ']; hd=[c.value for c in ws[1]]
    for r in ws.iter_rows(min_row=2,values_only=True):
        if r[hd.index('推測（根拠）')] and not str(r[hd.index('推測（根拠）')]).startswith('（推測は未記入'): pitems.add((r[0],r[hd.index('項目')]))
qids=lambda s:[i.strip() for i in str(s).split('／') if i.strip()]
kind=lambda u:'CEP' if u in CIDS else '選び方・手段' if u in SIDS else 'ペルソナ' if u in PIDS else None
# ---------- 検査 ----------
err=[]
links=set()
if CH is not None:
    links={(r['対象ID'],r['質問ID']) for _,r in CH.iterrows()}
    for u in sorted({u for u,_ in links}):
        if kind(u) is None: err.append(f'chiebukuro.tsv：対象ID {u} が出力のCEP・選び方・ペルソナにない')
    d=CH[CH.duplicated(['対象ID','質問ID'])]
    for _,r in d.iterrows(): err.append(f'chiebukuro.tsv：{r["対象ID"]}×{r["質問ID"]} が重複')
if PO is not None:
    if CH is None: err.append('check_posts.tsv があるのに chiebukuro.tsv がない')
    if '状態' not in PO: PO['状態']=''
    for i,r in PO.iterrows():
        at=f'check_posts.tsv {i+2}行目（{r["対象ID"]}×{r["質問ID"]}）'
        if r['判定'] not in LABELS: err.append(f'{at}：判定「{r["判定"]}」は使えない（{"／".join(LABELS)}）')
        if r['状態'] not in STATES|{''}: err.append(f'{at}：状態「{r["状態"]}」は使えない（案／確定。AIは案のみ）')
        if r['使った部分'] not in PARTS: err.append(f'{at}：使った部分は 質問者／回答者／両方')
        elif r['使った部分']=='回答者' and r['判定'] not in ('追加文脈','判断不能'): err.append(f'{at}：回答者の発言だけでは「{r["判定"]}」にできない（追加文脈か判断不能）')
        if not r['理由']: err.append(f'{at}：理由が空')
        if (r['対象ID'],r['質問ID']) not in links: err.append(f'{at}：この対象と投稿のつながりが chiebukuro.tsv にない（別の対象で取った質問なら、その対象IDで行を足す）')
        k=kind(r['対象ID'])
        if k=='ペルソナ' and (r['対象ID'],r['項目']) not in pitems: err.append(f'{at}：ペルソナの項目「{r["項目"]}」に推測がない')
        if k in ('CEP','選び方・手段') and r['項目']: err.append(f'{at}：CEP・選び方の行は項目を空にする')
    for _,r in PO[PO.duplicated(['対象ID','項目','質問ID'])].iterrows(): err.append(f'check_posts.tsv：{r["対象ID"]}×{r["項目"]}×{r["質問ID"]} が重複')
    judged={(r['対象ID'],r['質問ID']) for _,r in PO.iterrows()}
    for u,q in sorted(links-judged): err.append(f'判定漏れ：{u}×{q}（つながりのある投稿はすべて判定する）')
    for u,q in judged:
        if kind(u) in ('CEP','選び方・手段') and len(PO[(PO['対象ID']==u)&(PO['質問ID']==q)])>1: err.append(f'{u}×{q}：CEP・選び方は1投稿1判定')
def need(df,keys):   # 対象（と項目）ごとの判定の集まり
    return {k:g for k,g in df.groupby(keys)} if df is not None and len(df) else {}
pc=need(PO[PO['対象ID'].map(lambda u:kind(u)!='ペルソナ')] if PO is not None else None,'対象ID')
pp=need(PO[PO['対象ID'].map(lambda u:kind(u)=='ペルソナ')] if PO is not None else None,['対象ID','項目'])
def chk_rev(tbl,name,keys,groups,col):
    rv={tuple(r[k] for k in keys) if len(keys)>1 else r[keys[0]]:r for _,r in tbl.iterrows()} if tbl is not None else {}
    for k,g in groups.items():
        x=rv.get(k)
        if x is None: err.append(f'{name}：{k} の行がない（判定のある対象はすべて書く）'); continue
        if not x[col]: err.append(f'{name}：{k} の{col}が空（改訂がなければ「{NOCHG}」）')
        if set(g['判定'])&NEEDREV and x[col]==NOCHG: err.append(f'{name}：{k} は部分支持・追加文脈・反例があるので「{NOCHG}」にできない')
        if x[col]!=NOCHG and not x['改訂の理由']: err.append(f'{name}：{k} の改訂の理由が空')
    for k in rv:
        if k not in groups: err.append(f'{name}：{k} には判定した投稿がない（投稿0件は外部未検証のまま。改訂を書かない）')
    return rv
rc=chk_rev(RC,'revise_cep.tsv',['ID'],pc,'改訂した仮説')
rp=chk_rev(RP,'revise_persona.tsv',['ペルソナ','項目'],pp,'改訂した推測')
qt=dict(zip(CH['質問ID'],CH['短い引用'])) if CH is not None else {}
if PH is not None:
    for i,r in PH.iterrows():
        src=''.join(qt.get(q,'') for q in qids(r['根拠の質問ID']))
        if r['ペルソナ'] not in PIDS: err.append(f'phrases.tsv {i+2}行目：ペルソナ {r["ペルソナ"]} がない')
        if not qids(r['根拠の質問ID']): err.append(f'phrases.tsv {i+2}行目：根拠の質問IDが空')
        for q in qids(r['根拠の質問ID']):
            if (r['ペルソナ'],q) not in links: err.append(f'phrases.tsv {i+2}行目：{r["ペルソナ"]}×{q} のつながりが chiebukuro.tsv にない')
        if r['言い回し'] not in src: err.append(f'phrases.tsv {i+2}行目：「{r["言い回し"]}」が根拠の質問の短い引用に原文のまま含まれない')
if err:
    print('検査で止めました（書き込みなし）：'); [print(' -',e) for e in err]; sys.exit(1)
# ---------- 書き込み ----------
H=Font(name='Arial',bold=True,color='FFFFFF'); F=PatternFill('solid',fgColor='1F4E79'); NF=Font(name='Arial'); W=Alignment(wrap_text=True,vertical='top')
def head(ws,col,t,w=44):
    c=ws.cell(1,col,t); c.font=H; c.fill=F; c.alignment=W; ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width=w
def put(ws,r,c,v): x=ws.cell(r,c,v); x.font=NF; x.alignment=W
def drop(ws,names):   # 旧版の列を消す
    for n in names:
        hd=[c.value for c in ws[1]]
        if n in hd: ws.delete_cols(hd.index(n)+1)
def cols(ws,names):   # 再実行しても列が増えないよう、同名の列は上書きする
    hd=[c.value for c in ws[1]]; out=[]
    for n in names:
        if n in hd: out.append(hd.index(n)+1)
        else: hd.append(n); out.append(len(hd)); head(ws,len(hd),n)
    return out
urls=lambda qs:'\n'.join(Q+q for q in qs)
ST=lambda g:'確定' if len(g) and all(s=='確定' for s in g['状態']) else '案'
def summary(g):
    if g is None or not len(g): return '外部未検証（投稿0件）'
    c=g['判定'].value_counts(); return '／'.join(f'{l}{c[l]}' for l in LABELS if l in c)+f'（{len(g)}件）'
if CH is not None:
    if '知恵袋_RAW' in wb.sheetnames: del wb['知恵袋_RAW']
    ws=wb.create_sheet('知恵袋_RAW')
    for i,(c,w) in enumerate([('対象ID',8),('検索語',30),('取得日',11),('質問ID',14),('URL',45),('タイトル（要約）',36),('投稿日',10),('質問の要点（質問者）',40),('回答の要点（回答者・真偽は未確認）',50),('短い引用（原文）',36)],1): head(ws,i,c,w)
    for i,r in enumerate(CH.itertuples(index=False),2):
        for j,v in enumerate([r.対象ID,r.検索語,day,r.質問ID,Q+r.質問ID,r.タイトル,'不明',r.質問の要点,r.回答の要点,r.短い引用],1): put(ws,i,j,v)
    ws.freeze_panes='A2'
    lg=wb['取得ログ'] if '取得ログ' in wb.sheetnames else wb.create_sheet('取得ログ')
    for r in range(lg.max_row,1,-1):   # 再実行で重複しないよう、前回の知恵袋の行を消す
        if lg.cell(r,2).value=='WebSearch（知恵袋に限定）': lg.delete_rows(r)
    for (t,k),n in CH[~CH['検索語'].str.startswith('（')].groupby(['対象ID','検索語']).size().items(): lg.append([day,'WebSearch（知恵袋に限定）',t,k,None,None,int(n)])
br={}; own={}
if 'AIO_RAW' in wb.sheetnames:
    for r in wb['AIO_RAW'].iter_rows(min_row=2,values_only=True):
        if r[1]!='○': continue
        br.setdefault(r[0],set()).update(b for b in str(r[8] or '').split('／') if b)
        if r[11]: own[r[0]]=own.get(r[0],0)+1
def brand(u):
    s=sorted(br.get(u,[])); m='あり' if any('（自社' in b for b in s) else 'なし'
    return f'自社の言及：{m}／自社サイトの引用：{own.get(u,0)}語\n'+('／'.join(s) if s else '（ブランドの言及なし）')
ap=AP.set_index('ID') if AP is not None else None
OLD=['生の声での確認']
VC=['外部確認（判定の内訳）','改訂した仮説','改訂の理由','生の声の要点','注意（医療・安全）','判定の状態','根拠URL']
for sn,idc in [('CEP',1),('選び方・手段の入口',2)]:
    ws=wb[sn]; drop(ws,OLD+VC)   # 外部確認の列は毎回消して、決まった順に足し直す
    if ap is not None:
        cl=cols(ws,['AIOの答えの要点','AIOが答えていないこと','AIOでのブランド言及（狙いの語）'])
        for r in range(2,ws.max_row+1):
            u=ws.cell(r,idc).value
            if u in ap.index: put(ws,r,cl[0],ap.loc[u,'答えの要点']); put(ws,r,cl[1],ap.loc[u,'答えていないこと']); put(ws,r,cl[2],brand(u))
    if PO is None: continue
    cl=cols(ws,VC)
    for r in range(2,ws.max_row+1):
        u=ws.cell(r,idc).value; g=pc.get(u); x=rc.get(u)
        put(ws,r,cl[0],summary(g))
        if g is None:
            for c in cl[1:]: put(ws,r,c,None)
            continue
        put(ws,r,cl[1],x['改訂した仮説']); put(ws,r,cl[2],x['改訂の理由']); put(ws,r,cl[3],x['生の声の要点']); put(ws,r,cl[4],x.get('注意',''))
        put(ws,r,cl[5],ST(g)); put(ws,r,cl[6],urls(list(dict.fromkeys(g['質問ID']))))
if PO is not None and 'ペルソナ' in wb.sheetnames:
    PV=[c.replace('改訂した仮説','改訂した推測') for c in VC]
    ws=wb['ペルソナ']; drop(ws,OLD+PV)
    cl=cols(ws,PV)
    ph={k:g for k,g in PH.groupby('ペルソナ')} if PH is not None else {}
    for r in range(2,ws.max_row+1):
        p,item=ws.cell(r,1).value,ws.cell(r,3).value
        for c in cl: put(ws,r,c,None)
        if item=='実際に使う言葉' and p in ph:
            g=ph[p]; put(ws,r,cl[0],'言い回し（原文から抜き出し）'); put(ws,r,cl[3],''.join(f'「{x}」' for x in g['言い回し']))
            put(ws,r,cl[6],urls(list(dict.fromkeys(q for s in g['根拠の質問ID'] for q in qids(s))))); continue
        if (p,item) not in pitems: continue
        g=pp.get((p,item)); put(ws,r,cl[0],summary(g))
        if g is None: continue
        x=rp[(p,item)]
        put(ws,r,cl[1],x['改訂した推測']); put(ws,r,cl[2],x['改訂の理由']); put(ws,r,cl[3],x['生の声の要点']); put(ws,r,cl[4],x.get('注意',''))
        put(ws,r,cl[5],ST(g)); put(ws,r,cl[6],urls(list(dict.fromkeys(g['質問ID']))))
# 生の声_根拠：1行＝1対象×1投稿の判定（分科先のスキルが読む）
if PO is not None:
    if '生の声_根拠' in wb.sheetnames: del wb['生の声_根拠']
    ws=wb.create_sheet('生の声_根拠')
    for i,(c,w) in enumerate([('種類',10),('対象ID',8),('項目',16),('質問ID',14),('判定',10),('使った部分',10),('理由',60),('判定の状態',10),('URL',45)],1): head(ws,i,c,w)
    for i,r in enumerate(PO.sort_values(['対象ID','項目','質問ID']).itertuples(index=False),2):
        for j,v in enumerate([kind(r.対象ID),r.対象ID,r.項目,r.質問ID,r.判定,r.使った部分,r.理由,r.状態 or '案',Q+r.質問ID],1): put(ws,i,j,v)
    ws.freeze_panes='A2'
d=wb['定義']
DEF=[('外部データ：AIO','AIO_RAWは狙いの語（各CEP・選び方の代表語3〜5語）をListeningMind ai_overviewで取得したRAW。AIOの答えの要点・答えていないことはClaudeの要約（答えていないことは推測）。ブランド言及はブランド辞書で照合'),
     ('外部データ：知恵袋','WebSearch（知恵袋に限定）で取得。要点・短い引用・URLのみで全文は保存しない。投稿日は検索結果に出ないため不明。質問者の要点と回答者の要点は分け、回答者の医療・健康の見解は真偽を確かめていない'),
     ('外部データ：投稿ごとの判定','1つの対象（CEP・選び方・ペルソナの項目）×1つの投稿に、支持／部分支持／追加文脈／反例／判断不能のどれかを付ける。支持＝質問者の状況が仮説に合う。部分支持＝一部は合うが限定・例外がある。追加文脈＝仮説が想定していない状況・段階・疑問。反例＝質問者の状況が仮説の具体的な主張と食い違う。判断不能＝要点だけでは評価できない。回答者の発言だけでは支持・部分支持・反例にしない。件数は相談の件数で、消費者の構成比ではない'),
     ('外部データ：仮説の改訂','元の仮説（文・推測の列）は変えず、改訂した仮説を横に置く。部分支持・追加文脈・反例が1件でもあれば改訂する。投稿0件は「外部未検証（投稿0件）」で、改訂しない'),
     ('外部データ：判定の状態','案＝Claudeの判定（人の確認前）、確定＝人が確認した。Claudeは確定を書かない。対象の状態は、判定がすべて確定のときだけ確定'),
     ('外部データ：生の声_根拠','1行＝1対象×1投稿の判定。別の対象で取った質問を使うときは、chiebukuro.tsvにその対象IDで行を足す（検索語は「（〇〇で取得した質問を流用）」）。同じ質問が複数の対象につながるので、行数は投稿の数ではない')]
old=[r for r in range(2,d.max_row+1) if str(d.cell(r,1).value).startswith('外部データ：')]
for r in reversed(old): d.delete_rows(r)
for t in DEF: d.append(t)
if 'ペルソナの定義' in wb.sheetnames:
    pdf=wb['ペルソナの定義']
    for r in range(2,pdf.max_row+1):
        if pdf.cell(r,1).value=='使っていないデータ': pdf.cell(r,2).value='アンケート・第三者データ。'+'・'.join(x for x,b in [('AIO','AIO_RAW' in wb.sheetnames),('知恵袋',CH is not None)] if b)+'はP7で取得（外部データのシート）'
EXT=('AIO_RAW','AIO_引用元','知恵袋_RAW','生の声_根拠','取得ログ')
order=[s for s in wb.sheetnames if s not in EXT]+[s for s in EXT if s in wb.sheetnames]
for i,sn in enumerate(order): wb.move_sheet(sn,offset=i-wb.sheetnames.index(sn))
wb.save(f)
if PO is not None:
    print('判定の内訳：',' / '.join(f'{l} {n}' for l,n in PO['判定'].value_counts().reindex(LABELS).fillna(0).astype(int).items()),f'（{len(PO)}件・投稿{PO["質問ID"].nunique()}件）')
    for k,ids in [('CEP',CIDS),('選び方・手段',SIDS)]: print(f'{k}：判定あり {len([u for u in ids if u in pc])}／外部未検証 {len([u for u in ids if u not in pc])}')
    print('反例のある対象：','、'.join(sorted({str(r["対象ID"])+(("・"+r["項目"]) if r["項目"] else "") for _,r in PO[PO["判定"]=="反例"].iterrows()})) or 'なし')
print('ok')
