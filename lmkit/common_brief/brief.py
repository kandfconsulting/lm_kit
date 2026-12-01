# 共通企画ブリーフ（12項目）を作る
# 使い方: python brief.py ペルソナCEP.xlsx 基本DB.xlsx 設定フォルダ 出力.xlsx スキルの版 [--case 案件フォルダ]
# テーマの属性表 <案件>/attrs/theme_p2_YYYYMMDD.tsv（theme_id・テーマ名・テーマの種類・規模。lmkit/attrs.py、列は attrs_schema/R1.tsv）も書く。
#   案件フォルダは --case、なければ出力が p2/ にあればその上。どちらでもなければ書かない（下流は Excel から読む）
# 設定：brief_text.tsv（ID 検索ニーズ インサイト仮説 根拠 提供情報の候補 期待する変化 [状態]）。なければClaudeが書く列は「未記入」で出る
# 検査に通らないときは何も書き込まずに止まる（終了コード1）
import sys, os, re, datetime, unicodedata, pandas as pd, openpyxl
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from openpyxl.styles import Font, Alignment, PatternFill
ARGV=sys.argv[1:]; CASE=None
if '--case' in ARGV: i=ARGV.index('--case'); CASE=ARGV[i+1]; del ARGV[i:i+2]
pf,dbf,C,outf,ver=ARGV[0:5]
V='検索数（直近3ヶ月平均）'; MINPATH=10
N=lambda s: re.sub(r'\s+','',unicodedata.normalize('NFKC',str(s)).lower())
X=pd.read_excel(pf,sheet_name=None); D=read_db(dbf,sheet_name=['基本DB','基本情報','ブランド辞書'])
db,info,bd=D['基本DB'],D['基本情報'],D['ブランド辞書']; db[V]=pd.to_numeric(db[V],errors='coerce')
err=[]; warn=[]
need={'引き継ぎ情報':['項目','内容'],'CEP':['ID','名前','文（推測を含む）','推測の部分','根拠グループ','規模（合計検索数）','KW数','代表KW（上位5）','経路本数（カテゴリ起点）','直前に多いもの（上位3・割合）','次の行動（上位3・割合）','精度のフラグ'],
      '選び方・手段の入口':['種別','ID','名前','文（推測を含む）','根拠グループ','規模（合計検索数）'],'KW対応':['NO','KW','GID','CEP・選び方のID','ペルソナ',V],
      '集計_グループ':['GID','② ジャーニー','①-a 目的','①-b 主タグ','合計検索数'],'ペルソナ一覧':['ペルソナ','名前'],'CEPの伸び':['ID','判定','前年比（直近12か月）','年平均成長率（3年）']}
for s,cs in need.items():
    if s not in X: err.append(f'ペルソナCEPに「{s}」シートがない'); continue
    for c in cs:
        if c not in X[s]: err.append(f'「{s}」に列「{c}」がない')
if err: print('入力の検査で止めました：'); [print(' -',e) for e in err]; sys.exit(1)
# 照合キー：引き継ぎ情報の値と、受け取った基本DBの値が同じか
H0=dict(zip(X['引き継ぎ情報']['項目'],X['引き継ぎ情報']['内容'].astype(str)))
key=f"KW数 {len(db)} / 検索数合計 {int(db[V].fillna(0).sum())}"
if key not in H0.get('基本DBの照合キー',''): err.append(f'基本DBの照合キーが合わない（ペルソナCEP：{H0.get("基本DBの照合キー")}／受け取った基本DB：{key}）')
cep,sel,kw,grp,pl,gr=X['CEP'],X['選び方・手段の入口'],X['KW対応'],X['集計_グループ'],X['ペルソナ一覧'],X['CEPの伸び']
cep=cep.assign(種別='CEP')
U=pd.concat([cep,sel],ignore_index=True)
if U['ID'].duplicated().any(): err.append('CEP・選び方のIDが重複している')
if kw['NO'].duplicated().any(): err.append('KW対応でKWのNOが重複している（1語＝1行のはず）')
pname=dict(zip(pl['ペルソナ'],pl['名前'])); gi=grp.set_index('GID'); gw=gr.set_index('ID')
ev=X.get('生の声_根拠'); evq={}
if ev is not None and '使った部分' in ev:
    for _,r in ev.iterrows(): evq.setdefault(r['対象ID'],set()).add(r['質問ID'])
# ---------- 機械で作る項目 ----------
s=lambda v: '' if pd.isna(v) else str(v)
pct=lambda x: f'{x:.0%}'
def mix(g,col,w='合計検索数',n=4):
    t=g.groupby(col)[w].sum().sort_values(ascending=False); tot=t.sum()
    return ' / '.join(f'{k} {v/tot:.0%}' for k,v in t.head(n).items()) if tot else 'なし'
excl=not kw['NO'].duplicated().any()
auto={}; meta={}
for _,u in U.iterrows():
    I=u['ID']; gids=[g for g in s(u['根拠グループ']).split('／') if g]; k=kw[kw['CEP・選び方のID']==I]; vol=k[V].sum()
    g=gi.reindex([x for x in gids if x in gi.index]).reset_index()
    miss=[x for x in gids if x not in gi.index]
    if miss: err.append(f'{I}：根拠グループ {"・".join(miss)} が集計_グループにない')
    if abs(vol-(u['規模（合計検索数）'] or 0))>0.5: err.append(f'{I}：KW対応の検索数合計 {vol:,.0f} とシートの規模 {u["規模（合計検索数）"]:,.0f} が合わない')
    w=gw.loc[I] if I in gw.index else None
    grow=(f"直近12か月の前年比 {w['前年比（直近12か月）']:+.0%}・3年の年平均成長率 {w['年平均成長率（3年）']:+.0%}（{w['判定']}）" if w is not None and pd.notna(w['前年比（直近12か月）']) else '伸びの値なし')
    pv=k.assign(P=k['ペルソナ'].fillna('未割当')).groupby('P')[V].sum().sort_values(ascending=False)
    tgt=' / '.join(f"{p}{('（'+pname[p]+'）') if p in pname else ''} {v/vol:.0%}" for p,v in pv.items() if v/vol>=0.005) if vol else 'なし'
    npath=u.get('経路本数（カテゴリ起点）'); npath=0 if pd.isna(npath) else int(npath)
    route=(f"カテゴリ起点の経路{npath}本（割合の分母。人数・購入率ではない）。直前：{s(u.get('直前に多いもの（上位3・割合）'))}。次：{s(u.get('次の行動（上位3・割合）'))}" if npath>=MINPATH
           else f'カテゴリ起点の経路{npath}本。{MINPATH}本未満のため前後の流れは示さない')
    sit=f"元の仮説：{s(u['文（推測を含む）'])}"
    if s(u.get('改訂した仮説')) and s(u.get('改訂した仮説'))!='変更なし': sit+=f"\n改訂した仮説（知恵袋で照合）：{s(u['改訂した仮説'])}"
    if s(u.get('推測の部分')): sit+=f"\n推測の部分：{s(u['推測の部分'])}"
    if s(u.get('備考')): sit+=f"\n備考：{s(u['備考'])}"
    ext=s(u.get('外部確認（判定の内訳）')) or '外部未検証（知恵袋を取得していない）'
    if not ext.startswith('外部未検証'):
        ext+=f"。状態：{s(u.get('判定の状態'))}。生の声の要点：{s(u.get('生の声の要点'))}。根拠の質問ID：{'／'.join(sorted(evq.get(I,[])))}"
    aio=(f"AIOが出る割合（検索数加重）{u['AIOが出る割合（検索数加重）']:.0%}。" if pd.notna(u.get('AIOが出る割合（検索数加重）')) else '')
    if s(u.get('AIOの答えの要点')): aio+=f"答えの要点：{s(u['AIOの答えの要点'])}。答えていないこと（推測）：{s(u.get('AIOが答えていないこと'))}。{s(u.get('AIOでのブランド言及（狙いの語）')).replace(chr(10),'。')}"
    else: aio+='AIOの本文は取得していない'
    unk=[]
    if ext.startswith('外部未検証'): unk.append('外部未検証（知恵袋の投稿で確かめていない）')
    if s(u.get('精度のフラグ')): unk.append('精度のフラグ：'+s(u['精度のフラグ']))
    if s(u.get('判定の状態'))=='案': unk.append('知恵袋の判定は案（人の確認前）')
    if s(u.get('推測の部分')): unk.append('状況の文に推測を含む')
    unk.append('自社商品・競合商品・施策条件は未接続（商品の効果・優位性・訴求は未確定）')
    auto[I]={'01':f"{I} {u['名前']}（{u['種別']}）。根拠GID {len(gids)}：{'／'.join(gids)}。含むタグ：{s(u.get('含むタグ'))}",
     '02':f"月{vol:,.0f}（直近3か月平均の検索回数の推計。人数・売上ではない）。KW {len(k):,}語。{grow}。"+('1語は1つのテーマにだけ入るため、テーマ間で検索数は重ならない（ペルソナとは重なる）' if excl else 'テーマ間で語が重なるため、テーマの検索数は足し合わせない'),
     '03':f"② ジャーニー：{mix(g,'② ジャーニー')}。①-a 目的：{mix(g,'①-a 目的')}。主なGID："+' / '.join(f"{r.GID}（{r['② ジャーニー']}×{r['①-a 目的']}×{r['①-b 主タグ']}・月{r.合計検索数:,.0f}）" for _,r in g.sort_values('合計検索数',ascending=False).head(3).iterrows())+f"。代表KW：{s(u.get('代表KW（上位5）'))}",
     '04':f"テーマ内の検索数に占めるペルソナの語：{tgt}（検索語の中の割合で、顧客の構成比ではない。未割当＝悩み・属性の語を含まない語）",
     '05':sit,'08':ext,'09':route+(f"。精度のフラグ：{s(u['精度のフラグ'])}" if s(u.get('精度のフラグ')) else ''),'10':aio}
    meta[I]={'種別':u['種別'],'名前':u['名前'],'規模':vol,'未確認事項':'／'.join(unk),'注意':s(u.get('注意（医療・安全）')),'kws':set(k['NO']),'gids':set(gids)}
# ---------- Claudeが書く項目の検査 ----------
TXT=['検索ニーズ','インサイト仮説','根拠','提供情報の候補','期待する変化']
fp=os.path.join(C,'brief_text.tsv')
T=pd.read_csv(fp,sep='\t',dtype=str).fillna('').apply(lambda x:x.str.strip()) if os.path.exists(fp) else None
own=[N(v) for _,r in bd[bd['区分']=='自社'].iterrows() for v in [r['名称']]+str(r['表記ゆれ']).split('／') if str(v)!='nan' and len(N(v))>=2]
comp=[N(v) for _,r in bd[bd['区分']=='競合'].iterrows() for v in [r['名称']]+str(r['表記ゆれ']).split('／') if str(v)!='nan' and len(N(v))>=2]
CV=re.compile(r'購入|申し込|申込|コンバージョン|CV|クリック|登録|問い合わせ')
ASSERT=re.compile(r'治る|治せ|効きます|効果があります|改善します|安全です|予防できます|副作用はありません')
tx={}
if T is not None:
    for c in TXT:
        if c not in T: err.append(f'brief_text.tsv に列「{c}」がない')
    if '状態' not in T: T['状態']=''
    if not err:
        for i,r in T.iterrows():
            I=r['ID']; at=f'brief_text.tsv {i+2}行目（{I}）'
            if I not in meta: err.append(f'{at}：IDが出力のCEP・選び方にない'); continue
            for c in TXT:
                if not r[c]: err.append(f'{at}：{c}が空')
            if r['インサイト仮説'] and not r['インサイト仮説'].startswith('【仮説】'): err.append(f'{at}：インサイト仮説は「【仮説】」で始める')
            if r['状態'] not in ('','案','確定'): err.append(f'{at}：状態「{r["状態"]}」は使えない（案／確定。Claudeは案のみ）')
            for t in [x.strip() for x in r['根拠'].split('／') if x.strip()]:
                if not (t in meta[I]['kws'] or t in meta[I]['gids'] or t in evq.get(I,set())): err.append(f'{at}：根拠「{t}」はこのテーマのKWのNO・GID・判定した質問IDのどれでもない')
            body=N(r['検索ニーズ']+r['インサイト仮説']+r['提供情報の候補']+r['期待する変化'])
            for b in own:
                if b in body: err.append(f'{at}：自社のブランド名（{b}）が入っている（商品情報は未接続）')
            for b in comp:
                if b in N(r['提供情報の候補']+r['期待する変化']): err.append(f'{at}：競合のブランド名（{b}）が提供情報・期待する変化に入っている')
            if CV.search(r['期待する変化']): err.append(f'{at}：期待する変化に購入・申込などの行動目標がある（理解・比較の状態だけを書く）')
            for c in ['検索ニーズ','インサイト仮説','提供情報の候補','期待する変化']:
                for m in ASSERT.findall(r[c]): warn.append(f'{I} {c}：「{m}」は効果・安全の断定に読める')
            tx[I]=r
        for I in meta:
            if I not in tx: err.append(f'brief_text.tsv：{I} の行がない（すべてのテーマを書く）')
        for _,d in T[T['ID'].duplicated()].iterrows(): err.append(f'brief_text.tsv：{d["ID"]} が重複')
if err: print('検査で止めました（書き込みなし）：'); [print(' -',e) for e in err]; sys.exit(1)
# ---------- 出力 ----------
ITEMS=[('01','テーマID・範囲','分類','自動'),('02','検索規模','集計','自動'),('03','検索段階・意図','分類＋集計','自動'),('04','ターゲットの手掛かり','分類＋集計','自動'),
 ('05','課題・検索者状況','推測（元の文の転記）','自動（ペルソナCEPの文）'),('06','検索ニーズ','推測','Claude草案'),('07','インサイト仮説','推測','Claude草案'),
 ('08','外部確認','外部観測＋判定','自動（P7の判定）'),('09','検討行動','集計','自動'),('10','情報接点（AIO）','取得＋要約','自動（P7の要約）'),
 ('11','提供情報の候補','企画判断','Claude草案'),('12','期待する変化','企画判断','Claude草案')]
TX={'06':'検索ニーズ','07':'インサイト仮説','11':'提供情報の候補','12':'期待する変化'}
ST=lambda I: (tx[I]['状態'] or '案') if I in tx else '未記入'
long=[]; wide=[]
for I,m in meta.items():
    row={'ID':I,'種別':m['種別'],'名前':m['名前'],'規模（月の検索回数の推計）':m['規模']}
    for no,name,nat,how in ITEMS:
        v=auto[I].get(no) if no not in TX else (tx[I][TX[no]].replace('／','\n・') if no=='11' and I in tx else tx[I][TX[no]] if I in tx else '（未記入）')
        if no=='11' and I in tx: v='・'+v
        long.append([I,m['名前'],no,name,v,nat,how,(tx[I]['根拠'] if I in tx and no in ('06','07') else '')]); row[f'{no} {name}']=v
    row.update({'根拠（06・07）':tx[I]['根拠'] if I in tx else '','未確認事項':m['未確認事項'],'注意（医療・安全）':m['注意'],'状態':ST(I)})
    long.append([I,m['名前'],'—','未確認事項',m['未確認事項'],'メタ情報','自動',''])
    long.append([I,m['名前'],'—','状態',ST(I),'レビュー状態','人が確定にする',''])
    wide.append(row)
W=pd.DataFrame(wide); L=pd.DataFrame(long,columns=['ID','名前','番号','項目','内容','情報の性質','作り方','根拠'])
tot=kw.loc[kw['CEP・選び方のID'].notna(),V].sum()
chk=pd.DataFrame([
 ('テーマ数',f"{len(W)}（CEP {sum(W['種別']=='CEP')}／選び方・手段 {sum(W['種別']!='CEP')}）"),
 ('テーマの検索数の合計',f"{W['規模（月の検索回数の推計）'].sum():,.0f}（KW対応でテーマに入る語の合計 {tot:,.0f} と一致：{'○' if abs(W['規模（月の検索回数の推計）'].sum()-tot)<0.5 else '×'}）"),
 ('1語＝1テーマ','○（KW対応のNOに重複なし）' if excl else '×（テーマ間で語が重なる。合計しない）'),
 ('テーマに入らない語',f"{kw['CEP・選び方のID'].isna().sum():,}語（自社・競合の語など。ブリーフには入らない）"),
 ('照合キー',f'基本DB：{key}（ペルソナCEPの引き継ぎ情報と一致）'),
 ('外部未検証のテーマ',f"{sum(W['08 外部確認'].str.startswith('外部未検証'))}／{len(W)}"),
 ('Claudeが書く項目',f"記入 {len(tx)}／{len(W)}"),
 ('状態',' / '.join(f'{k} {v}' for k,v in W['状態'].value_counts().items())),
 ('表現の注意（警告）',f'{len(warn)}件'+('：'+'／'.join(warn) if warn else '')),
],columns=['項目','内容'])
gi2=lambda k: info.loc[info['項目']==k,'内容'].astype(str).iloc[0] if (info['項目']==k).any() else ''
meta_sheet=pd.DataFrame([
 ('ファイルの種類','共通企画ブリーフ（検索広告・SEO・クリエイティブに共通する消費者理解のまとめ）。施策別の設計の前段'),
 ('スキルの版',ver),('作成日',datetime.date.today().isoformat()),
 ('元のファイル',f'{os.path.basename(pf)}（ペルソナCEP）／{os.path.basename(dbf)}（基本DB）'),('基本DBの照合キー',key),
 ('商材名',gi2('商材名')),('ターゲット',gi2('ターゲット')),('ゴール',gi2('ゴール（CVの定義）')),
 ('件数',chk.iloc[0,1]),('外部未検証のテーマ',chk.iloc[5,1]),('状態',chk.iloc[7,1]),
 ('主キー','テーマ＝CEP・選び方のID（C／S）。KW＝NO、GID、ペルソナ＝Pは元のファイルと共通'),
 ('事実と推測','05〜07は推測、11・12は企画判断の草案（Claude）。01〜04・09は集計・分類、08は外部の観測と判定、10はAIOの取得と要約。状態が「案」のテーマは人の確認前'),
 ('使えないこと','商品の効果・安全・優位性、競合との比較、購入などの行動目標は入っていない（自社商品・競合商品・施策条件のデータが未接続のため）'),
 ('分科先で読むシート','ブリーフ（縦）＝1行1項目／ブリーフ一覧＝1行1テーマ。根拠をたどるときはペルソナCEPと基本DBを一緒に添付する'),
],columns=['項目','内容'])
defs=pd.DataFrame([(f'{no} {name}',nat+'。'+how+'。'+d) for (no,name,nat,how),d in zip(ITEMS,[
 'C/SのIDと根拠GID。ペルソナCEPの根拠グループをそのまま使い、足さない',
 'KW対応で、そのテーマに入る語の直近3か月平均の検索数を合計する。伸びはCEPの伸び（直近48か月の年間値）から',
 '根拠GIDの② ジャーニーと①-a 目的を検索数の割合で併記する。1つの意図にまとめない',
 'テーマの語を、ペルソナ（KW対応）ごとに検索数の割合で併記する。1つのペルソナに決めない。未割当も出す',
 'ペルソナCEPの文（元の仮説）と、知恵袋で照合した改訂した仮説を並べる',
 '代表KW・目的の構成から、検索者が知りたいこと・解決したいことを短く書く。データにない内容は書かない',
 '「【仮説】」で始め、なぜ探すのかの可能性を書く。根拠にKWのNO・GID・質問IDを付ける。外部未検証のテーマは仮説のまま',
 'P7の投稿ごとの判定の内訳と生の声の要点。投稿0件は外部未検証',
 'カテゴリ起点の経路の前後の流れと本数。10本未満は示さない。経路は個人の追跡ではなく、割合は購入率ではない',
 'AIOが出る割合、答えの要点、答えていないこと（推測）、ブランド言及。狙いの語だけの観測',
 '検索ニーズに答えるために伝えるべき情報の候補。商品の効果・優位性・購入の呼びかけは書かない',
 '情報を見た後に、何を理解・比較・判断できるようになるか。購入・申込などの行動目標（KPI）は施策条件で決める'])],columns=['項目','内容'])
wb=openpyxl.Workbook(); wb.remove(wb.active)
HF=Font(name='Arial',bold=True,color='FFFFFF'); FL=PatternFill('solid',fgColor='1F3864'); NF=Font(name='Arial'); WR=Alignment(wrap_text=True,vertical='top')
def sheet(name,df,widths):
    ws=wb.create_sheet(name)
    for j,c in enumerate(df.columns,1):
        x=ws.cell(1,j,c); x.font=HF; x.fill=FL; x.alignment=WR; ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width=widths[j-1] if j<=len(widths) else 40
    for i,row in enumerate(df.itertuples(index=False),2):
        for j,v in enumerate(row,1):
            x=ws.cell(i,j,None if (isinstance(v,float) and pd.isna(v)) else v); x.font=NF; x.alignment=WR
            if isinstance(v,(int,float)) and not isinstance(v,bool): x.number_format='#,##0'
    ws.freeze_panes='B2' if name=='ブリーフ一覧' else 'A2'
sheet('引き継ぎ情報',meta_sheet,[20,100]); sheet('ブリーフ（縦）',L,[7,14,6,18,90,16,18,24])
sheet('ブリーフ一覧',W,[7,12,14,12]+[50]*12+[24,50,40,8]); sheet('定義',defs,[22,100]); sheet('検算',chk,[22,100])
wb.save(outf)
print(chk.to_string(index=False)); [print('警告：',w) for w in warn]; print('ok',outf)
# テーマの属性表（attrs/theme_p2）：下流（施策機会DB・戦略判断・LINE）はテーマIDで引く
import attrs
case=CASE or attrs.case_of(outf)
if case:
    print('属性表：'+attrs.write(case,'theme','p2',[{'theme_id':r['ID'],'テーマ名':r['名前'],'テーマの種類':r['種別'],'規模':r['規模（月の検索回数の推計）']} for _,r in W.iterrows()]))
else: print('属性表：案件フォルダがわからないので書かない（--case で指定する）')
