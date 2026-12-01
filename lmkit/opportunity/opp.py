# 工程06 施策機会DB（施策に依存しない「何を変化させるか」の単位）
# 使い方:
#   python opp.py sheet ペルソナCEP.xlsx 共通ブリーフ.xlsx 照合_訴求.xlsx 設定フォルダ 出力.md   ← 記入用（opp_text.tsv を書く前）
#   python opp.py build ペルソナCEP.xlsx 共通ブリーフ.xlsx 照合_訴求.xlsx 設定フォルダ 出力.xlsx
# 設定フォルダ：channel_rules.tsv（変化の型×施策の初期適性）／kw_terms.tsv（KWの関連性の語：直接・代替手段）／brands.tsv（任意。p2/conf の写し。ブランド語＝直接）
#   ／opp_text.tsv（Claudeが書く：現在の状態・理想の状態・消費者側の阻害要因・根拠）
#   ／decisions.tsv（任意。手順5の人の判断：ID・判断・理由）。雛形は conf_template
# 属性表（lmkit/attrs.py）：案件の attrs/ に cond_p3・theme_p2 があれば、条件の属性（theme_id・条件・種類・比較の区分・基本フローの分類・
#   差別化の余地・商品課題（弱み））とテーマ名は属性表の値で読む（なければ照合・ペルソナCEPのExcelから）。案件フォルダは末尾の
#   --case、なければ照合ファイルが p3/ にあればその上
# 版2（購買セグメントと選び方のタイプ）：照合の比較・属性表 cond_p3 の「区分」「セグメント」を読む。区分がわかる条件があるとき（V2）だけ：
#   O3 は優先寄りの条件で自社○があるときだけ作り、必須寄りの条件は入れない（必須で自社○は「守る」）。
#   区分によらず（方針6、2026-12-01 波2のまとめで決定）：O4 は自社×の条件を入れない（不明は残す）。O5 は06での順位をほかの型の後ろにし、「商品の改善（O5）」シートに別に示す。
#   自社適合性「高（差別化の候補あり）」は優先寄り（か不明）の条件の差別化に限る。
#   セグメントが共通（SEG00）以外の条件があるテーマだけ、そのセグメントの施策機会ID を {theme_id}-{セグメントID}-{型} に分ける。
#   属性表 seg_p2 があれば「対象者（ペルソナ）」の列を「主なセグメント・タイプ」（theme_p2）にする。属性表 opp_p4（theme_id・変化の型・セグメント・主軸の条件）を書く。
#   区分・セグメントの情報がなければ、出力は前の版と同じ
# 検査にNGがあれば、出力を書いたうえで終了コード1で終わる
# 施策機会＝テーマ×変化の型（O1認知／O2理解・不安の解消／O3比較で選ばれる／O4購入の後押し／O5商品の改善）。ID＝{テーマID}-{型}（作り直しても変わらない）
import sys, os, re, pandas as pd
ARGV=sys.argv[1:]; CASE=None
if '--case' in ARGV: _i=ARGV.index('--case'); CASE=ARGV[_i+1]; del ARGV[_i:_i+2]
mode=ARGV[0]; PC,BR,US,CONF,OUT=ARGV[1:6]
sys.path.insert(0,os.path.join(os.path.dirname(os.path.abspath(__file__)),'..')); import attrs
TH_AWARE=0.5      # O1：課題認知の検索数がテーマの50%以上のCEP
AIO_MIN=0.5       # AIOが出る割合がこれ未満なら、AIOの適性を1段下げる
DEM=[(10000,'A'),(1000,'B'),(0,'C')]   # 需要性（施策機会に紐づくKWの検索数）
s=lambda v: '' if pd.isna(v) else str(v)
def rd(p,sh): return pd.read_excel(p,sheet_name=sh)

# ---------- 読み込み ----------
P=rd(PC,['KW対応','集計_グループ','CEP','選び方・手段の入口','CEPの伸び','CEPの到達率'])
B=rd(BR,'ブリーフ一覧')
U=rd(US,['比較','訴求','引き継ぎ情報'])
rules=pd.read_csv(os.path.join(CONF,'channel_rules.tsv'),sep='\t',dtype=str).fillna('')
CH=[c for c in rules.columns if c not in ('変化の型','名前','対応方針','期待する行動')]
R={r['変化の型']:r for _,r in rules.iterrows()}
def terms(path):
    d={}
    if os.path.exists(path):
        for _,r in pd.read_csv(path,sep='\t',dtype=str).fillna('').iterrows():
            d.setdefault(r['区分'],[]).extend(w for w in re.split('[／/]',r['語']) if w)
    return d
TERMS=terms(os.path.join(CONF,'kw_terms.tsv'))
bp=os.path.join(CONF,'brands.tsv')
if os.path.exists(bp):
    for _,r in pd.read_csv(bp,sep='\t',dtype=str).fillna('').iterrows():
        if r['区分'] in ('自社','競合'): TERMS.setdefault('ブランド',[]).extend([r['名称']]+[w for w in re.split('[／/]',r['表記ゆれ']) if w])
norm=lambda x: re.sub(r'\s','',str(x)).lower()
def relevance(k):
    n=norm(k)
    for lab in ('ブランド','直接'):
        if any(norm(w) in n for w in TERMS.get(lab,[])): return '直接',('ブランド語' if lab=='ブランド' else 'カテゴリ語')
    if any(norm(w) in n for w in TERMS.get('代替手段',[])): return '代替手段','他の解決手段の語'
    return '一般','悩み・方法の語'
FIT={('O1','直接'):'高',('O1','一般'):'高',('O1','代替手段'):'中',('O2','直接'):'高',('O2','一般'):'高',('O2','代替手段'):'中',
     ('O3','直接'):'高',('O3','一般'):'中',('O3','代替手段'):'低',('O4','直接'):'高',('O4','一般'):'中',('O4','代替手段'):'低'}
ROLE={'高':'直接対象','中':'参考情報','低':'競合手段の理解'}
VOICE=rd(PC,'生の声_根拠')
def evidence(t):
    v=VOICE[VOICE['対象ID']==t]['判定'].value_counts()
    if not len(v): return 'KW・検索経路のみ（知恵袋の照合なし）','推定（検索語からの推測）'
    txt='KW・検索経路＋知恵袋（'+'・'.join(f'{k}{int(v.get(k,0))}' for k in ['支持','部分支持','追加文脈','反例'] if v.get(k,0))+'）'
    obs=v.get('支持',0)+v.get('部分支持',0)
    lv='一部観測（知恵袋の個別の投稿）' if obs else '推定（知恵袋は文脈の追加のみ）'
    if v.get('反例',0): lv+='／反例あり'
    return txt,lv
tp=os.path.join(CONF,'opp_text.tsv')
TXT=pd.read_csv(tp,sep='\t',dtype=str).fillna('').rename(columns={'阻害要因の補足':'消費者側の阻害要因'}).set_index('施策機会ID') if os.path.exists(tp) else pd.DataFrame()
if len(TXT) and '根拠' not in TXT.columns: TXT['根拠']=''
# 文の根拠：ブリーフの項目番号（ブリーフ05 など）か、生の声_根拠の質問ID（そのテーマの行）を「／」で並べる
BRIEF_NO={c[:2] for c in pd.read_excel(BR,'ブリーフ一覧',nrows=0).columns if re.match(r'\d\d ',str(c))}
def basis_check(t,txt):
    toks=[w.strip() for w in re.split('[／/]',txt) if w.strip()]
    if not toks: return '空欄'
    bad=[]
    for w in toks:
        m=re.fullmatch(r'ブリーフ(\d\d)',w)
        if m:
            if m.group(1) not in BRIEF_NO: bad.append(f'{w}（ブリーフにない項目）')
        elif w in set(VOICE['質問ID'].astype(str)):
            if not ((VOICE['質問ID'].astype(str)==w)&(VOICE['対象ID']==t)).any(): bad.append(f'{w}（このテーマの生の声ではない）')
        else: bad.append(f'{w}（ブリーフNN・生の声の質問IDのどちらでもない）')
    return '／'.join(bad)
# 手順5の人の判断（任意）：ID＝施策機会ID、または未対応ニーズの条件ID・テーマID（未照合）
DECIDE=('進める','保留','見送り','事業者に確認','照合してから','事業側に返す')
dp=os.path.join(CONF,'decisions.tsv')
DEC=pd.read_csv(dp,sep='\t',dtype=str).fillna('') if os.path.exists(dp) else None
if DEC is not None:
    miss=[c for c in ('ID','判断','理由') if c not in DEC.columns]
    if miss: sys.exit(f'decisions.tsv に列がない：{"・".join(miss)}')
    DEC=DEC[DEC['ID'].str.strip()!=''].copy(); DEC['ID']=DEC['ID'].str.strip()

stage={r['GID']:s(r['② ジャーニー']) for _,r in P['集計_グループ'].iterrows()}
kw=P['KW対応'].dropna(subset=['CEP・選び方のID']).copy()
kw['ジャーニー']=kw['GID'].map(stage).fillna('')
kw['検索数']=pd.to_numeric(kw['検索数（直近3ヶ月平均）'],errors='coerce').fillna(0)
CASE=CASE or attrs.case_of(US)
A=attrs.load(CASE) if attrs.has(CASE) else None   # 属性表があれば条件・テーマの属性はそこから読む
if A:
    attrs.overlay(U['比較'],A,'cond','条件ID',{'theme_id': 'テーマID', '条件': '条件', '種類': '種類', '比較の区分': '比較の区分', '基本フローの分類': '基本フローの分類', '差別化の余地': '差別化の余地', '商品課題（弱み）': '商品課題（弱み）'})
    for sh in ('CEP','選び方・手段の入口'): attrs.overlay(P[sh],A,'theme','ID',{'テーマ名':'名前'})
    print('属性表から読む：'+'・'.join(os.path.basename(f) for f in A.files.values()))
# ---------- 版2：区分とセグメント ----------
SEG0='SEG00'; cmp0=U['比較']
for c_,d_ in (('区分','不明'),('区分の確度',''),('セグメント',SEG0)):
    if c_ not in cmp0.columns: cmp0[c_]=d_
if A: attrs.overlay(cmp0,A,'cond','条件ID',{'区分':'区分','区分の確度':'区分の確度','セグメント':'セグメント'})
cmp0[['区分','区分の確度','セグメント']]=cmp0[['区分','区分の確度','セグメント']].fillna('').astype(str)
cmp0.loc[cmp0['区分']=='','区分']='不明'; cmp0.loc[cmp0['セグメント']=='','セグメント']=SEG0
V2=bool((cmp0['区分']!='不明').any() or (cmp0['セグメント']!=SEG0).any())
SEGA=A.get('seg',{}) if A else {}; THA=A.get('theme',{}) if A else {}
segname=lambda g: f"{g} {SEGA.get(g,{}).get('名前','')}".strip()
def ids_share(v):
    out=[]
    for x in [y for y in str(v).split('／') if ':' in y]:
        i,r=x.split(':',1)
        try: out.append(f"{segname(i)} {float(r):.0%}"+('（下限未満）' if SEGA.get(i,{}).get('下限未満')=='○' else ''))
        except ValueError: out.append(x)
    return ' / '.join(out)
units=pd.concat([P['CEP'].assign(種別='CEP'),P['選び方・手段の入口']])
TH={r['ID']:r for _,r in units.iterrows()}
GROW={r['ID']:s(r['判定']) for _,r in P['CEPの伸び'].iterrows()}
REACH={r['ID']:r for _,r in P['CEPの到達率'].iterrows()}
BRF={r['ID']:r for _,r in B.iterrows()}
cmp_=U['比較']; app=U['訴求']
matched=set(cmp_['テーマID'])

def kws(t,stages,sg=None):
    k=kw[kw['CEP・選び方のID']==t]
    if sg and sg!=SEG0 and 'セグメント' in k.columns: k=k[k['セグメント'].astype(str)==sg]   # セグメントの施策機会はそのセグメントの語（KW対応のセグメント列）
    if stages: k=k[k['ジャーニー'].apply(lambda j: any(x in j for x in stages))]
    return k
def apps_for(cids):
    out=[]
    for _,a in app.iterrows():
        if set(s(a['根拠の条件ID']).split('／'))&set(cids): out.append(a)
    return out

# ---------- 施策機会の生成（ルール） ----------
opps=[]; unmet=[]
for t,u in TH.items():
    name=s(u['名前']); tot=kws(t,None)['検索数'].sum()
    aw=kws(t,['課題認知'])['検索数'].sum()
    if t not in matched:
        unmet.append(dict(テーマID=t,テーマ名=name,条件ID='',区分='未照合',内容='照合していないテーマ（工程05の対象外）',規模=int(tot),扱い='照合してから施策機会にする／見送り（理由を記録）'))
        continue
    c_all=cmp_[cmp_['テーマID']==t]
    for _,r in c_all[c_all['基本フローの分類'].isin(['商品課題','要確認'])].iterrows():
        unmet.append(dict(テーマID=t,テーマ名=name,条件ID=r['条件ID'],区分=r['基本フローの分類'],内容=r['条件'],規模=int(tot),
            扱い='商品・オファーの課題（O5）' if r['基本フローの分類']=='商品課題' else '事業者に確認（値が不明）'))
    sgs=sorted(set(c_all['セグメント']))   # セグメントが共通以外の条件があるテーマだけ、セグメントごとに施策機会を分ける
    for sg in sgs:
      c=c_all[c_all['セグメント']==sg] if len(sgs)>1 else c_all
      pre=t if sg==SEG0 else f'{t}-{sg}'
      tv=V2 and bool((c['区分']!='不明').any())   # このテーマ（セグメント）に区分がわかる条件がある
      info=c[(c['種類']=='情報')&(c['自社'].isin(['×','△']))]
      prod=c[((c['種類'].isin(['商品','実績','情報']))&(c['自社']=='○'))|((c['種類']=='商品')&(c['自社'].isin(['×','△']))&(c['基本フローの分類']!='商品課題'))]
      push=c[c['種類'].isin(['価格','実績','オファー'])]
      issue=c[c['基本フローの分類']=='商品課題']
      push=push[push['自社']!='×']   # O4 は自社×の条件を入れない（方針6。区分によらない：2026-12-01 波2のまとめで決定）（×の後押しは事業側の課題）。不明は残す（未確定＝07で事業者に確認する合図）
      if tv: prod=prod[prod['区分']!='必須寄り']          # 必須の条件は O3（比較で選ばれる）に入れない
      plan=[]
      if sg==SEG0 and t.startswith('C') and tot and aw/tot>=TH_AWARE: plan.append(('O1',pd.DataFrame(columns=c.columns),['課題認知']))
      if len(info): plan.append(('O2',info,None))
      if (prod['種類']!='実績').any() and (not tv or ((prod['区分']=='優先寄り')&(prod['自社']=='○')).any()): plan.append(('O3',prod,['比較検討','情報探索','購入']))   # 実績だけでは作らない。区分がわかるときは優先の条件で自社○があるときだけ
      if len(push): plan.append(('O4',push,['比較検討','購入']))
      if len(issue): plan.append(('O5',issue,None))
      for ty,conds,st in plan:
        k=kws(t,st,sg); v=k['検索数'].sum()
        if ty in ('O3','O4') and v==0: continue          # 比較・購入の検索がないテーマには作らない
        opps.append(dict(id=f'{pre}-{ty}',t=t,name=name,ty=ty,conds=conds,kw=k,vol=int(v),sg=sg,tv=tv))

# ---------- 列の組み立て ----------
def fit(o):
    u=TH[o['t']]; a=pd.to_numeric(u.get('AIOが出る割合（検索数加重）'),errors='coerce')
    row={}; why=[]
    for ch in CH:
        m=R[o['ty']][ch]
        if ch=='AIO' and m in ('◎','○') and (pd.isna(a) or a<AIO_MIN):
            m={'◎':'○','○':'△'}[m]; why.append(f'AIOが出る割合{0 if pd.isna(a) else round(a*100)}%で1段下げ')
        if ch=='SEM' and o['ty'] in ('O1','O2') and m!='－': why.append('SEMは購入意図が弱いので慎重に')
        row[ch]=m
    if o['ty'] in ('O2','O3') and (o['conds'].get('LP対応',pd.Series(dtype=str))=='情報を足すページが要る').any():
        row['LP・LPO']=row['LP・LPO']+'（新しいページ）'; why.append('今のLPにない情報が要る')
    return row,'／'.join(why)
def fitness(o):
    c=o['conds']
    if o['ty']=='O5': return '低（商品では応えられない）'
    if o['ty']=='O1':
        return '中（解決手段の情報で応える。商品の差は別）'
    if (c['自社']=='不明').any(): return '未確定（自社が不明の条件あり）'
    if o['ty']=='O3' and (c[c['区分']!='必須寄り'] if o.get('tv') else c)['比較の区分'].eq('差別化の候補').any(): return '高（差別化の候補あり）'   # 区分がわかるときは優先（か不明）の条件の差別化だけ
    if o['ty']=='O2': return '高（情報を足せば応えられる）'
    return '中（同質・一部）'
rows=[]; link_kw=[]; link_c=[]
for o in opps:
    t=o['t']; br=BRF.get(t,{}); u=TH[t]; rc=REACH.get(t)
    f,why=fit(o)
    c=o['conds']; cids=list(c['条件ID']) if len(c) else []
    ap=apps_for(cids) if cids else []
    block=[f"{r['条件']}（自社{r['自社']}）" for _,r in c.iterrows() if r['自社'] in ('×','△','不明')]
    rel=o['kw']['KW'].apply(lambda k: relevance(k)[0]); dv=int(o['kw'].loc[rel=='直接','検索数'].sum())
    ev,lv=evidence(t)
    tx=TXT.loc[o['id']] if o['id'] in TXT.index else None
    dem=next(g for th,g in DEM if o['vol']>=th)
    rows.append({'施策機会ID':o['id'],'テーマID':t,'テーマ名':o['name'],'種別':s(u.get('種別')),
        '変化の型':f"{o['ty']} {R[o['ty']]['名前']}",
        '対象の段階':'／'.join(x for x in ['課題認知','情報探索','比較検討','購入'] if x in '／'.join(o['kw']['ジャーニー'])) or '－',
        **({'主なセグメント・タイプ':(f"{segname(o['sg'])}（このセグメントの施策機会）" if o['sg']!=SEG0 else ids_share(THA.get(t,{}).get('主なセグメント','')) or f'{SEG0} 共通')+
                ('。タイプ：'+ids_share(THA.get(t,{}).get('主なタイプ','')) if THA.get(t,{}).get('主なタイプ') else '')} if SEGA else
           {'対象者（ペルソナ）':'／'.join(sorted(set('／'.join(o['kw']['ペルソナ'].dropna().astype(str)).split('／'))-{'','nan'})) or '－（ペルソナの語なし）'}),
        'テーマ規模':int(kws(t,None)['検索数'].sum()),'施策機会規模（紐づくKWの検索数）':o['vol'],'うち直接のKWの検索数':dv,'KW数':len(o['kw']),
        '代表KW':' / '.join(o['kw'].sort_values('検索数',ascending=False)['KW'].head(3)),
        '現在の状態':s(tx['現在の状態']) if tx is not None else '（未記入）',
        '理想の状態':s(tx['理想の状態']) if tx is not None else '（未記入）',
        '現在の状態の根拠':ev,'現在の状態の確度':lv,
        '消費者側の阻害要因':(s(tx['消費者側の阻害要因']) if tx is not None else '') or '（未記入）',
        '文の根拠':(s(tx['根拠']) if tx is not None else '') or '（未記入）',
        '事業者側の対応不足':'／'.join(block) or '－',
        '対応方針':R[o['ty']]['対応方針'],
        '提供情報（訴求ポイント）':'／'.join(f"{a['テーマID']}#{a['番号']} {a['訴求ポイント']}" for a in ap) or ('（ブリーフ11）'+s(br.get('11 提供情報の候補')).replace('\n',' ') if o['ty'] in ('O1','O2') else '（照合の訴求なし。07で検討）'),
        '裏付け':'／'.join(sorted(set(s(a['裏付けの強さ']) for a in ap)-{''})) or '－',
        '対応できないこと':'／'.join(f"{r['条件']}" for _,r in c.iterrows() if r['自社'] in ('×','不明') and o['ty']!='O2') or '－',
        '期待する行動':R[o['ty']]['期待する行動'],
        **{f'初期適性_{ch}':f[ch] for ch in CH},'初期適性の補足':why,
        '需要性':f"{dem}（{GROW.get(t,'')}）",'自社適合性':fitness(o),
        '取りこぼし（競合だけに届く割合）':'未計測（到達率の対象外）' if rc is None else rc['競合だけに届く割合（自社の取りこぼし）'],
        '表現の注意':'／'.join(sorted(set(s(a['表現の注意']) for a in (ap or [a for _,a in app[app['テーマID']==t].iterrows()]))-{''}))[:400] or '（テーマに訴求なし。ブリーフの注意を見る）',
        '確度':'案（照合・ブリーフが案）'+('／精度：'+s(u.get('精度のフラグ')) if s(u.get('精度のフラグ')) else '')+('／ブリーフの注意：'+s(br.get('注意（医療・安全）'))[:160] if s(br.get('注意（医療・安全）')) else ''),
        '文の状態':'記入済み' if tx is not None and s(tx['現在の状態']) and s(tx['理想の状態']) else '未記入',
        **({'セグメント':o['sg'],'主軸の条件':'・'.join(c.loc[(c['区分']=='優先寄り')&(c['自社']=='○'),'条件ID']) if len(c) else ''} if V2 else {})})
    for _,k in o['kw'].iterrows():
        rl,why_=relevance(k['KW']); ft=FIT.get((o['ty'],rl),'－')
        link_kw.append({'施策機会ID':o['id'],'NO':k['NO'],'KW':k['KW'],'検索数':int(k['検索数']),'ジャーニー':k['ジャーニー'],'GID':k['GID'],
            'KWの関連性':rl,'施策機会との適合性':ft,'KWの役割':ROLE.get(ft,'－'),'判定理由':f"{why_}×{o['ty']}"})
    for _,r in c.iterrows(): link_c.append({'施策機会ID':o['id'],'条件ID':r['条件ID'],'条件':r['条件'],'種類':r['種類'],'自社':r['自社'],'比較の区分':r['比較の区分'],'LP対応':r['LP対応'],'基本フローの分類':r['基本フローの分類'],
        '訴求（テーマ#番号）':'／'.join(f"{a['テーマID']}#{a['番号']}" for a in apps_for([r['条件ID']])),
        **({'区分':r['区分'],'区分の確度':r['区分の確度'],'セグメント':r['セグメント']} if V2 else {})})   # 区分を条件対応に引き継ぐ（版2）
O=pd.DataFrame(rows)
rank={'A':0,'B':1,'C':2}; fr={'高':0,'中':1,'未':2,'低':3}
O['06での順位']=O.apply(lambda r:((r['変化の型'][:2]=='O5'),rank[r['需要性'][0]],fr[r['自社適合性'][0]],-r['施策機会規模（紐づくKWの検索数）']),axis=1).rank(method='first').astype(int)   # 版2：O5 は順位の並びの後ろ（別に示す）
O=O.sort_values('06での順位')
U_=pd.DataFrame(unmet,columns=['テーマID','テーマ名','条件ID','区分','内容','規模','扱い'])

# ---------- 人の判断（decisions.tsv があるときだけ） ----------
dec_ng=[]; dec_rows=[]
if DEC is not None:
    oid=set(O['施策機会ID']); ucid=set(U_['条件ID'])-{''}; utid=set(U_.loc[U_['区分']=='未照合','テーマID'])
    lab={}
    for _,r in DEC.iterrows():
        i,j,y=r['ID'],r['判断'].strip(),r['理由'].strip()
        tgt='施策機会' if i in oid else '未対応ニーズ（条件）' if i in ucid else '未対応ニーズ（未照合）' if i in utid else ''
        if not tgt: dec_ng.append(f'{i}（施策機会・未対応ニーズにないID）')
        elif j not in DECIDE: dec_ng.append(f'{i}（判断「{j}」は {"・".join(DECIDE)} のどれでもない）')
        elif not y: dec_ng.append(f'{i}（理由が空）')
        elif i in lab: dec_ng.append(f'{i}（2行ある）')
        else: lab[i]=f'{j}：{y}'
        dec_rows.append({'ID':i,'対象':tgt or '（不明）','判断':j,'理由':y})
    O['人の判断']=O['施策機会ID'].map(lab).fillna('')
    U_['人の判断']=U_.apply(lambda r: lab.get(r['条件ID'] if r['条件ID'] else r['テーマID'],''),axis=1)

# ---------- 記入用 ----------
if mode=='sheet':
    out=['# 施策機会の記入（opp_text.tsv：施策機会ID・現在の状態・理想の状態・消費者側の阻害要因・根拠）',
         '- 1行＝1文。現在＝消費者が今知っていること・考えていること。理想＝どう理解・認識・行動を変えるか。商品名で断定しない',
         '- 消費者側の阻害要因＝消費者の不安・疑問・誤解・認知不足（心理）。自社の情報や商品の不足は「事業者側の対応不足」に自動で入るので書かない',
         '- 根拠＝3つの文の元にしたものを「／」で並べる：ブリーフの項目番号（例：ブリーフ05／ブリーフ12）と、下の「生の声」の質問ID。空欄・ほかの書き方は検査でNG']
    for _,r in O.iterrows():
        br=BRF.get(r['テーマID'],{})
        vv=VOICE[VOICE['対象ID']==r['テーマID']]
        out+= [f"## {r['施策機会ID']} {r['テーマ名']}｜{r['変化の型']}",f"- 段階：{r['対象の段階']}｜規模：{r['施策機会規模（紐づくKWの検索数）']}｜代表KW：{r['代表KW']}",
               f"- ブリーフ05：{s(br.get('05 課題・検索者状況'))[:260]}",f"- ブリーフ12：{s(br.get('12 期待する変化'))[:200]}",
               f"- 根拠：{r['現在の状態の根拠']}｜確度：{r['現在の状態の確度']}",
               f"- 生の声：{'／'.join(f'{q}（{j}）' for q,j in zip(vv['質問ID'],vv['判定'])) or 'なし'}",
               f"- 事業者側の対応不足（自動）：{r['事業者側の対応不足'][:260]}",f"- 提供情報：{r['提供情報（訴求ポイント）'][:260]}"]
    open(OUT,'w').write('\n'.join(out)+'\n'); print(OUT,len(O),'件'); sys.exit()

# ---------- 検査 ----------
chk=[]
chk.append(('施策機会の数',f"{len(O)}（"+'・'.join(f"{k} {v}" for k,v in O['変化の型'].str[:2].value_counts().sort_index().items())+'）','OK'))
chk.append(('テーマの網羅',f"照合したテーマ {len(matched)}／施策機会のあるテーマ {O['テーマID'].nunique()}",'OK' if set(O['テーマID'])>=matched else '要確認'))
dup=O['施策機会ID'].duplicated().sum(); chk.append(('IDの重複',str(dup),'OK' if dup==0 else 'NG'))
miss=((O['文の状態']=='未記入')|(O['消費者側の阻害要因']=='（未記入）')).sum(); chk.append(('文の記入',f"未記入 {miss}",'OK' if miss==0 else '要記入'))
extra=sorted(set(TXT.index)-set(O['施策機会ID'])) if len(TXT) else []
bb=[]
for _,r in O.iterrows():
    if r['文の状態']=='未記入': continue          # 文が未記入の行は「文の記入」で数える
    e=basis_check(r['テーマID'],'' if r['文の根拠']=='（未記入）' else r['文の根拠'])
    if e: bb.append(f"{r['施策機会ID']}：{e}")
chk.append(('文の根拠（opp_text.tsv の根拠列）',('／'.join(bb) if bb else 'すべて記入')[:600],'OK' if not bb else 'NG'))
chk.append(('opp_text.tsv の余分なID','／'.join(extra) or 'なし','OK' if not extra else '要確認'))
if len(TXT) and 'セグメント' in TXT.columns:   # opp_text.tsv のセグメントの列（版2）：IDのセグメントと合うか
    def seg_ok(i,g):
        g=str(g).strip()
        return (f'-{g}-' in i) if g not in ('',SEG0) else not re.search(r'-SEG\d+-',i)
    sb=[f"{i}（{g or '空'}）" for i,g in TXT['セグメント'].items() if not seg_ok(i,g)]
    chk.append(('opp_text.tsv のセグメント','／'.join(sb) or 'IDと一致','OK' if not sb else 'NG'))
used=set(c['条件ID'] for c in link_c); allc=set(cmp_['条件ID'])
if V2: used|=set(cmp_.loc[((cmp_['区分']=='必須寄り')&(cmp_['自社']=='○'))|(cmp_['基本フローの分類']=='要確認'),'条件ID'])   # 必須で自社○は「守る」（出場条件。施策機会にしない）。自社が不明は未対応ニーズ（要確認）に出る
left=sorted(allc-used)
chk.append(('どの施策機会にも入らない条件','／'.join(left) or 'なし','OK' if not left else '要確認'))
na=(O['自社適合性'].str.startswith('未確定')).sum(); chk.append(('未確定（自社が不明）',f"{na} 件。07で事業者に確認",'注意' if na else 'OK'))
lc=pd.DataFrame(link_c); dc=lc[lc['種類']!='実績'].groupby('条件ID')['施策機会ID'].nunique(); dd=sorted(dc[dc>1].index)
chk.append(('2つ以上の施策機会に入る条件（実績を除く）','／'.join(dd) or 'なし','OK' if not dd else '要確認'))
nz=O[O['表現の注意'].str.startswith('（テーマに')]['施策機会ID'].tolist(); chk.append(('表現の注意がない施策機会','／'.join(nz) or 'なし','OK' if not nz else '要確認'))
lk=pd.DataFrame(link_kw); lo=lk[lk['施策機会との適合性']=='低']
chk.append(('KWの関連性',('・'.join(f"{k} {v}" for k,v in lk.drop_duplicates('NO')['KWの関連性'].value_counts().items()))+f"（重複を除く語数）。適合性が低い紐づけ {len(lo)} 件",'OK' if TERMS else '要確認（kw_terms.tsvなし）'))
chk.append(('取りこぼしの未計測','／'.join(sorted(O[O['取りこぼし（競合だけに届く割合）'].astype(str).str.startswith('未計測')]['テーマID'].unique())) or 'なし','注意'))
if DEC is not None:
    chk.append(('人の判断（decisions.tsv）',f"{len(DEC)} 行。"+('／'.join(dec_ng) if dec_ng else '誤りなし'),'OK' if not dec_ng else 'NG'))
    und=sorted(set(O.loc[O['自社適合性'].str.startswith('未確定')&(O['人の判断']==''),'施策機会ID'])|{r['条件ID'] or r['テーマID'] for _,r in U_[U_['人の判断']==''].iterrows()})
    chk.append(('判断のない確認対象（未確定・未対応ニーズ）','／'.join(und) or 'なし','OK' if not und else '注意'))
chk.append(('優先度の扱い','06の順位は需要性×自社適合性だけ。投資の優先度は07で費用・実行条件を足して決める','注意'))

# ---------- 出力 ----------
hand=pd.DataFrame([('ファイルの種類','工程06 施策機会DB（施策に依存しない変化の単位。07の各施策スキルが読む）'),
    ('元のファイル',' ／ '.join(os.path.basename(p) for p in (PC,BR,US))),
    ('照合キー','施策機会ID＝テーマID-変化の型。テーマIDは共通ブリーフ・照合と同じ。KW対応はNO、条件対応は条件ID'),
    ('件数',f"施策機会 {len(O)}・KW対応 {len(link_kw)}・条件対応 {len(link_c)}・未対応 {len(U_)}"),
    ('状態','案（ルールで生成。文はClaudeが記入。照合・ブリーフの未確認事項を引き継ぐ）'),
    ('07で読むシート','施策機会一覧（初期適性_{施策}が◎○△の行。△も07で再評価する）→ 施策機会_KW対応（施策機会との適合性）・施策機会_条件対応')],columns=['項目','内容'])
defs=pd.DataFrame([('施策機会','テーマ×変化の型。1テーマから複数できる'),
    ('O1 解決手段の認知',f'CEPで、課題認知の検索数がテーマの{int(TH_AWARE*100)}%以上。KWは課題認知の語'),
    ('O2 理解・不安の解消','種類「情報」の条件で自社が×・△のものがある。KWはテーマのすべての語'),
    ('O3 比較で選ばれる','種類「商品・実績・情報」の条件で自社が○のもの（実績だけのテーマには作らない）（商品で×・△のものも含める。商品課題は除く）があり、比較検討・情報探索・購入の語がある'),
    ('O4 購入の後押し','共通の条件（価格・実績・オファー）があり、比較検討・購入の語がある。実績はO3・O4の両方に入る（07で同じ訴求を重ねない）'),
    ('O5 商品の改善','基本フローの分類が「商品課題」の条件がある'),
    ('初期適性','06のルール判定（channel_rules.tsv の変化の型×施策の表）。実行適性は07でKW・流入意図・LP・媒体・費用を見て個別に決める。AIOはAIOが出る割合50%未満で1段下げ。今のLPにない情報が要るときLPに（新しいページ）'),
    ('需要性',f'紐づくKWの検索数 A＝10,000以上／B＝1,000以上／C＝それ未満。括弧はCEPの伸びの判定'),
    ('自社適合性','照合の判定から：高＝差別化の候補あり・情報を足せば応える／中＝同質・一部／未確定＝自社が不明／低＝商品課題'),
    ('06での順位','需要性→自社適合性→規模の順。投資の優先度ではない'),
    ('規模の3つ','テーマ規模（02）／施策機会規模＝紐づくKWの検索数（06）／施策対象規模＝実際に施策の対象にする量（07で決める）。SNS等では検索数は需要の参考で、リーチ数ではない'),
    ('KWの関連性','直接＝カテゴリ語・ブランド語を含む（kw_terms.tsv・brands.tsv）／代替手段＝他の解決手段の語（kw_terms.tsv）／一般＝それ以外の悩み・方法の語'),
    ('施策機会との適合性','O1・O2：直接・一般＝高、代替手段＝中。O3・O4：直接＝高、一般＝中、代替手段＝低。役割：高＝直接対象／中＝参考情報／低＝競合手段の理解。採用・除外は07'),
    ('事実と仮説','KW・検索数＝観測／商品の判定＝照合の事実（案）／知恵袋＝個別の投稿／現在の状態＝推定／理想の状態＝戦略の設定／期待する行動＝施策の仮説。紐づくKWの検索者すべてが現在の状態にあるとは限らない'),
    ('現在の状態の確度','一部観測＝知恵袋に支持・部分支持の投稿がある／推定＝知恵袋なし、または文脈の追加のみ。変化の検証方法は07で決める'),
    ('阻害要因','消費者側＝不安・疑問・誤解・認知不足（Claudeが記入）／事業者側の対応不足＝照合で自社が×・△・不明の条件（自動）'),
    ('取りこぼし','競合だけに届く経路の割合。0＝経路はあるが届いていない／未計測＝到達率を出していないテーマ'),
    ('規模の重なり','1つのKWは複数の施策機会に入る（O2はテーマの全KW）。施策機会の規模を足し合わせない'),
    ('表現の注意','紐づく訴求の注意。紐づく訴求がない施策機会は、同じテーマの訴求の注意をすべて引き継ぐ'),
    ('文の状態','現在の状態・理想の状態は opp_text.tsv（Claudeが記入）。未記入でも他の列は出る'),
    *([('区分・セグメント（版2）','照合の区分（必須寄り／優先寄り／不明。共通ブリーフ13の推定）とセグメント。O3 は優先寄りの条件で自社○があるときだけ作り必須の条件を入れない（必須で自社○は守る＝出場条件）。O4 は自社×の条件を入れない（不明は残し、自社適合性は未確定のまま）。自社適合性の高は優先（か不明）の条件の差別化。O5 は06での順位をほかの型の後ろにし、「商品の改善（O5）」シートに別に示す。セグメントが共通以外の条件があるテーマだけ、そのセグメントの施策機会IDを {テーマID}-{セグメントID}-{型} に分け、KWはそのセグメントの語（KW対応のセグメント列）。主軸の条件＝優先寄りで自社○の条件')] if V2 else []),
    ('文の根拠','opp_text.tsv の根拠列：現在の状態・理想の状態・消費者側の阻害要因の元にしたブリーフの項目番号（ブリーフNN）と生の声_根拠の質問ID（そのテーマの行）。文を書いた行で空欄・ほかの書き方はNG')]
    +([('人の判断','手順5の確認の判断（p4/conf/decisions.tsv：ID・判断・理由）。IDは施策機会ID、または未対応ニーズの条件ID・テーマID（未照合）。判断は '+'・'.join(DECIDE)+'。理由は必須。ルールの判定・06での順位は変えない')] if DEC is not None else []),columns=['項目','内容'])
with pd.ExcelWriter(OUT,engine='openpyxl') as w:
    hand.to_excel(w,'引き継ぎ情報',index=False)
    O.to_excel(w,'施策機会一覧',index=False)
    O[['施策機会ID','テーマ名','変化の型','施策機会規模（紐づくKWの検索数）']+[f'初期適性_{c}' for c in CH]+['初期適性の補足']].to_excel(w,'初期適性',index=False)
    pd.DataFrame(link_kw).to_excel(w,'施策機会_KW対応',index=False)
    pd.DataFrame(link_c).to_excel(w,'施策機会_条件対応',index=False)
    U_.to_excel(w,'未対応ニーズ',index=False)
    if DEC is not None: pd.DataFrame(dec_rows,columns=['ID','対象','判断','理由']).to_excel(w,'人の判断',index=False)
    if (O['変化の型'].str[:2]=='O5').any(): O[O['変化の型'].str[:2]=='O5'].to_excel(w,'商品の改善（O5）',index=False)   # O5 は順位の並びから外して別に示す（方針6。区分によらない）
    rules.to_excel(w,'初期適性のルール',index=False)
    defs.to_excel(w,'定義',index=False)
    pd.DataFrame(chk,columns=['検査','結果','判定']).to_excel(w,'検査',index=False)
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
wb=load_workbook(OUT)
for ws in wb.worksheets:
    ws.freeze_panes='B2'
    for c in ws[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='1F3A5F')
    for col in ws.columns:
        L=max(len(str(c.value or '')) for c in col[:50]); ws.column_dimensions[col[0].column_letter].width=min(max(8,L*1.6),50)
        for c in col[1:]: c.alignment=Alignment(wrap_text=True,vertical='top')
wb.save(OUT)
print(OUT); [print('  ',*x) for x in chk]
if CASE and mode=='build':   # 施策機会の属性表（attrs/opp_p4）：下流は施策機会IDで引く
    print('属性表：'+attrs.write(CASE,'opp','p4',[{'施策機会ID':o['id'],'theme_id':o['t'],'変化の型':o['ty'],'セグメント':o.get('sg',SEG0),
        '主軸の条件':'・'.join(o['conds'].loc[(o['conds']['区分']=='優先寄り')&(o['conds']['自社']=='○'),'条件ID']) if len(o['conds']) and '区分' in o['conds'] else ''} for o in opps]))
if any(x[2]=='NG' for x in chk): sys.exit('検査にNGがある（出力は書いた）。直して作り直す')
