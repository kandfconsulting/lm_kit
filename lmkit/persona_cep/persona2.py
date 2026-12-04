# P5 ペルソナの生成（ルール版）※旧ペルソナ。判断の単位は購買セグメントと選び方のタイプ（segment.py）。下流が切り替わるまで互換で残す
# 使い方: python persona2.py 基本DB.xlsx 出力.xlsx ペルソナ辞書.tsv ペルソナ推測.tsv（推測.tsvがなければ推測の列は「未記入」で出る）
# R1 人数の決め方：属性・状況のタグに基準（家族／ライフステージ／本人）を付け（ペルソナ辞書、人が確認）、家族・ライフステージのタグを1つずつ候補にする。
#    0.5%未満の候補は同じ基準の一番大きい候補に寄せ、それでも0.5%未満なら本人ペルソナに寄せる
# R2 属性・状況の語がなく悩みのタグがある語、および本人の基準のタグの語は本人ペルソナ（P1）。悩みも属性もない語はどのペルソナにも入れない
# R3 1語が複数のペルソナに当たるときは、合計検索数の小さい（特定的な）ペルソナを優先する
# R4 事実の列はスクリプトで数える。推測の列は事実から言えることだけを書き、根拠を括弧で示す。年代は年齢・ライフステージの語があるときだけ書く
# R5 典型的な経路：カテゴリ起点を優先し、含むペルソナの語が同じ経路は1本にして、ペルソナの語の数が多い順に3本
# R6 精度のフラグ：カテゴリ起点の経路10本未満／経路の半数以上が競合起点／1語が検索数の30%以上
import pandas as pd, re, unicodedata, sys
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from collections import Counter
dbf,agf,dictf,namef=sys.argv[1:5]
N=lambda s: re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(s)).lower()).strip()
V='検索数（直近3ヶ月平均）'; MINSHARE=0.005
D=read_db(dbf,sheet_name=None); db,p=D['基本DB'],D['経路_RAW']; db[V]=pd.to_numeric(db[V],errors='coerce').fillna(0)
cep=pd.read_excel(agf,sheet_name='CEP'); sel=pd.read_excel(agf,sheet_name='選び方・手段の入口'); kmap=pd.read_excel(agf,sheet_name='グループ_KW対応')
g2u={gg:r['ID'] for df in (cep,sel) for _,r in df.iterrows() for gg in str(r['根拠グループ']).split('／')}
uname={r['ID']:r['名前'] for df in (cep,sel) for _,r in df.iterrows()}
tag2s={t:r['ID'] for _,r in sel.iterrows() for t in str(r['含むタグ']).split('／')}
k2u={N(k):g2u.get(g) for k,g in zip(kmap['KW'],kmap['GID'])}
pdict=pd.read_csv(dictf,sep='\t'); t2b=dict(zip(pdict['タグ'],pdict['基準']))
import os
NC=['名前','人物像の推測','状況の推測','重視する点の推測','ジャーニーの推測','比べるブランドの推測','不安の推測']
nm=pd.read_csv(namef,sep='\t').set_index('主タグ') if os.path.exists(namef) else pd.DataFrame(columns=NC)
ok=db[db['⑤ 対象外'].isna()&(db['①-a 目的']!='利用中')].copy(); ok['k']=ok['KW'].map(N)
ok=ok[~((ok['区分']=='カテゴリ')&~ok['k'].isin(set(kmap['KW'].map(N))))].copy()   # 確認①で除いたグループの語（グループ_KW対応にないカテゴリの語）は数えない（購買セグメントと同じ）
tot=ok[V].sum()
# つながりの判定（kw_db/link.py の p1/link.tsv。5番目の引数）があるとき：入口のないタグ（価値の言葉・未接続・保留）はペルソナの材料にしない。
# 基準は 家族／ライフステージ／本人／本人（どこ・いつ） のどれか。本人（どこ・いつ）＝地域・場面・時期はペルソナにしない。本人は有効な検索数の5%以上なら独立させる
LF=sys.argv[5] if len(sys.argv)>5 else ''; LINK=set(); LMODE=bool(LF and os.path.exists(LF)); HONIN_MIN=0.05; WHERE='本人（どこ・いつ）'
if LMODE:
    _L=pd.read_csv(LF,sep='\t',dtype=str).fillna('')
    LINK={r['タグ'] for _,r in _L.iterrows() if r['区分'] in('価値の言葉','未接続','保留')}
    bad=[f'{t}（{b}）' for t,b in t2b.items() if b not in('家族','ライフステージ','本人',WHERE)]
    if bad: sys.exit('ペルソナ辞書の基準は 家族／ライフステージ／本人／本人（どこ・いつ） のどれか（つながりの判定を使うとき）：'+'・'.join(bad))
    pdict=pdict[~pdict['タグ'].isin(LINK)&(pdict['基準']!=WHERE)].copy(); t2b=dict(zip(pdict['タグ'],pdict['基準']))
tl=lambda r,c: [t for t in str(r[c]).split('／') if t not in LINK] if isinstance(r[c],str) else []
ok['attr']=ok.apply(lambda r:tl(r,'①-b 属性・状況'),axis=1); ok['nay']=ok.apply(lambda r:tl(r,'①-b 悩み'),axis=1)
# 手順1：属性・状況のタグを1つずつ候補にする（本人の基準のタグは本人ペルソナの一部として扱う）
tagvol=lambda tags: ok[ok['attr'].map(lambda a: bool(set(a)&set(tags)))][V].sum()
groups={}; log=[]   # 候補名 -> タグの集合
for t in pdict['タグ']:
    if t2b[t]!='本人': groups[t]={t}
    elif LMODE and tagvol({t})/tot>=HONIN_MIN: groups[t]={t}; log.append(f'{t}：本人だが{HONIN_MIN:.0%}以上なので独立')
# 手順2：0.5%未満の候補は、同じ基準の中で一番大きい候補に寄せる（寄せた後も0.5%未満なら手順3）
for b in [x for x in pdict['基準'].unique() if x!='本人']:
    cs=sorted([c for c in groups if t2b[c]==b],key=lambda c:-tagvol(groups[c]))
    if not cs: continue
    head=cs[0]
    for c in cs[1:]:
        if tagvol(groups[c])/tot<MINSHARE:
            groups[head]|=groups.pop(c); log.append(f'{c}→{head}（同じ基準：{b}）')
# 手順3：それでも0.5%未満の候補は本人ペルソナに寄せる
honin={t for t in pdict['タグ'] if t2b[t]=='本人' and t not in groups}
for c in list(groups):
    if tagvol(groups[c])/tot<MINSHARE:
        honin|=groups.pop(c); log.append(f'{c}→本人（同じ基準に寄せる先がない）')
order=sorted(groups,key=lambda c:-tagvol(groups[c]))
pid={'本人':'P1'}; pid.update({c:f'P{i+2}' for i,c in enumerate(order)})
t2p={t:pid[c] for c in groups for t in groups[c]}; t2p.update({t:'P1' for t in honin})
ptag={pid[c]:groups[c] for c in groups}; ptag['P1']=honin; pkey={v:k for k,v in pid.items()}
cand=lambda r: {t2p[t] for t in r['attr'] if t in t2p} or ({'P1'} if r['nay'] else set())
ok['cand']=ok.apply(cand,axis=1)
pv=Counter({x:ok[ok['cand'].map(lambda c:x in c)][V].sum() for x in set().union(*ok['cand'])})
ok['P']=ok['cand'].map(lambda c: min(c,key=lambda x:pv[x]) if c else None)         # 重なりは小さいペルソナを優先
steps=[c for c in p.columns if c.startswith('ステップ')]; pk=dict(zip(ok.k,ok.P))
age=re.compile(r'\d+\s?(歳|才|ヶ月|ヵ月|か月|代)|小学生|中学生|高校生|思春期|新生児|乳児|幼児|離乳食')
pct=lambda s: ' / '.join(f'{k} {v/s.sum():.0%}' for k,v in s.sort_values(ascending=False).head(4).items())
def tagv(s,c,n=5):
    cc=Counter()
    for _,r in s.iterrows():
        for t in tl(r,c): cc[t]+=r[V]
    return ' / '.join(f'{t} {v:,.0f}' for t,v in cc.most_common(n) if v>0) or 'なし'
rows=[]; summ=[]
for P_ in sorted(ok.P.dropna().unique()):
    s=ok[ok.P==P_]; vol=s[V].sum(); n=nm.loc[pkey[P_]] if pkey[P_] in nm.index else pd.Series({c:('（名前は未記入）' if c=='名前' else '（推測は未記入）') for c in NC})
    tags=sorted(ptag[P_])+(['悩みのタグ（属性なし）'] if P_=='P1' else [])
    ps=[]
    for _,r in p.iterrows():
        seq=[x for x in [r[c] for c in steps] if pd.notna(x)]
        h=sum(1 for x in seq if pk.get(N(x))==P_)
        if h: ps.append((r['起点区分']!='カテゴリ',-h,r['起点区分'],r['ブランド'],seq,tuple(sorted({N(x) for x in seq if pk.get(N(x))==P_}))))
    oc=Counter(x[2] for x in ps); bc=Counter(x[3] for x in ps); ps.sort(key=lambda x:(x[0],x[1]))
    rep=[]; seen=set()
    for x in ps:
        key=x[5]
        if key in seen: continue
        seen.add(key); rep.append(f'（{x[2]}起点）'+' → '.join(x[4]))
        if len(rep)==3: break
    uv=Counter(); 
    for _,r in s.iterrows():
        u=k2u.get(r['k'])
        if u: uv[u]+=r[V]
    cv={u:v for u,v in uv.items() if u.startswith('C') and v>0}; cvt=sum(cv.values())
    rel=cep[cep['ID'].isin(cv)].copy(); rel['w']=rel['ID'].map(cv); rel=rel.sort_values('w',ascending=False)
    top=rel.iloc[0] if len(rel) else None
    nx=Counter(); nn=0
    for x in ps:
        seq=[N(y) for y in x[4]]
        for j,k in enumerate(seq[:-1]):
            if pk.get(k)==P_:
                nn+=1
                for k2 in seq[j+1:]:
                    u=k2u.get(k2)
                    if u and u.startswith('S'): nx[u]+=1; break
                break
    ages=Counter(m.group(0) for kw in s['KW'] for m in [age.search(N(kw))] if m)
    nc=oc.get('カテゴリ',0); flags=[f for f,b in [('カテゴリ起点の経路10本未満',nc<10),('経路の半数以上が競合起点',len(ps)>0 and oc.get('競合',0)/len(ps)>=0.5),('1語が検索数の30%以上',s[V].max()/vol>=0.3)] if b]
    items=[
     ('束ね方',f'タグ：{"・".join(tags)}。{len(s):,}語・月{vol:,.0f}（有効な検索数の{vol/tot:.1%}）',''),
     ('人物像',f'属性・状況：{tagv(s,"①-b 属性・状況")}。年齢・時期の語：{" / ".join(f"{k}（{v}語）" for k,v in ages.most_common(6)) or "なし"}',n['人物像の推測']),
     ('状況',f'悩み：{tagv(s,"①-b 悩み")}。② ジャーニー：{pct(s.groupby("② ジャーニー")[V].sum())}',n['状況の推測']),
     ('重視する点',f'こだわり条件：{tagv(s,"①-b こだわり条件")}',n['重視する点の推測']),
     ('ジャーニー',f'①-a 目的：{pct(s.groupby("①-a 目的")[V].sum())}。経路{len(ps)}本（{" / ".join(f"{k}起点{v}" for k,v in oc.most_common())}）。'+(f'最大のCEP（{top["ID"]} {top["名前"]}）の次の行動：{top["次の行動（上位3・割合）"]}' if top is not None and isinstance(top['次の行動（上位3・割合）'],str) else '関連CEPの経路は10本未満'),n['ジャーニーの推測']),
     ('典型的な経路','／'.join(rep) or 'なし',''),
     ('比べるブランド',f'競合ブランドの語：{" / ".join(f"{k} {v:,.0f}" for k,v in s.groupby("競合ブランド")[V].sum().sort_values(ascending=False).head(5).items())}。自社の語：{" / ".join(s[s.区分=="自社"].nlargest(3,V)["KW"]) or "なし"}。他社を含む経路{bc.get("他社のみ",0)+bc.get("自社・他社含む",0)}本／{len(ps)}本',n['比べるブランドの推測']),
     ('不安・確かめたいこと',' / '.join(s[s['①-a 目的']=='確かめたい'].nlargest(6,V)['KW']) or 'なし',n['不安の推測']),
     ('実際に使う言葉',' / '.join(s.nlargest(7,V)['KW']),''),
     ('関連するCEP','、'.join(f'{a} {b}（{w/cvt:.0%}）' for a,b,w in zip(rel['ID'],rel['名前'],rel['w']))+(f'。ブランド名を含む語{s[s.区分!="カテゴリ"][V].sum()/vol:.0%}はCEPに入らない（比べるブランドで扱う）'),''),
     ('重視する点と選び方の入口（タグの線）',' / '.join(f'{t}→{tag2s[t]}（{v:,.0f}）' for t,v in Counter({t:s.loc[s['①-b こだわり条件'].fillna('').str.contains(re.escape(t)),V].sum() for t in {t for _,r in s.iterrows() for t in tl(r,'①-b こだわり条件')}}).most_common(5) if t in tag2s and v>0) or 'なし',''),
     ('次に向かう選び方・手段（経路の線）',(' / '.join(f'{u}（{uname.get(u,u)}）：{v}本（{v/nn:.0%}）' for u,v in nx.most_common(3))+f'。母数＝ペルソナの語の後ろにステップがある経路{nn}本') if nn else 'なし',''),
     ('精度・注意','／'.join(flags) or 'なし',''),
    ]
    rows+= [(P_,n['名前'],a,b,c) for a,b,c in items]
    summ.append((P_,n['名前'],len(s),vol,vol/tot,len(ps),nc,'／'.join(flags)))
out=pd.DataFrame(rows,columns=['ペルソナ','名前','項目','事実（データ）','推測（根拠）'])
sm=pd.DataFrame(summ,columns=['ペルソナ','名前','KW数','合計検索数','有効な検索数に対する割合','経路本数','カテゴリ起点の経路','精度のフラグ'])
none=ok[ok.P.isna()][V].sum()
defs=pd.DataFrame([
 ('R1 人数の決め方（手順）',f'①属性・状況のタグに基準（家族＝検索者以外／ライフステージ＝本人の必要量や使えるものが変わる／本人＝その他の本人属性）を付ける（ペルソナ辞書。人が確認する）。②家族・ライフステージのタグを1つずつ候補にする。③有効な検索数の{MINSHARE:.1%}未満の候補は、同じ基準の中で一番大きい候補に寄せる。④それでも{MINSHARE:.1%}未満なら本人ペルソナに寄せる。⑤本人の基準のタグと、悩みだけの語は本人ペルソナ（P1）。人数に上限・下限は設けない'),
 ('今回の寄せ方','／'.join(log) or 'なし'),
 ('R2 本人ペルソナ','属性・状況の語がなく、悩みのタグがある語は本人ペルソナに入れる。悩みも属性もない語はどのペルソナにも入れない'),
 ('R3 重なり','1語が複数のペルソナに当たるときは、合計検索数の小さい（特定的な）ペルソナを優先する'),
 ('R4 事実と推測','事実はスクリプトで数える。推測は事実から言えることだけを書き、根拠を括弧で示す。年代は年齢・ライフステージの語があるときだけ書き、なければ「不明」'),
 ('R5 典型的な経路','ペルソナの語を含む経路から、カテゴリ起点を優先し、含むペルソナの語が同じ経路は1本にまとめ、ペルソナの語が多い順に3本'),
 ('R6 精度のフラグ','カテゴリ起点の経路10本未満／経路の半数以上が競合起点／1語が検索数の30%以上'),
 ('層のつながり','CEP⊃グループ⊃KWは入れ子。ペルソナ（属性＝誰か）とCEP（悩み優先＝いつ・なぜ）は別の軸で、多対多（ペルソナ×CEPのシート）。選び方・手段の入口はどのペルソナにも共通する層で、タグの線（重視する点のこだわり条件）と経路の線（ペルソナの語の次に出る選び方）でつなぐ'),
 ('対象にならない語',f'有効な検索数の{none/tot:.0%}は悩み・属性の語を含まず、どのペルソナにも入らない'+(f'（つながりの判定で入口のないタグ {"・".join(sorted(LINK))} は数えない）' if LINK else '')),
]+([('つながりの判定（link.tsv）',f'入口のないタグ（価値の言葉・未接続・保留）はペルソナの材料にしない。基準「本人（どこ・いつ）」（地域・場面・時期）はペルソナにせずCEP・選び方の条件として扱う。基準「本人」のタグは有効な検索数の{HONIN_MIN:.0%}以上なら独立したペルソナにする')] if LINK else [])+[
 ('使っていないデータ','AIO原文・知恵袋・アンケート・第三者データ。推測の列は、これらで置き換える前提'),
],columns=['項目','内容'])
pdsheet=pdict.copy(); pdsheet['ペルソナ']=pdsheet['タグ'].map(t2p); pdsheet['該当KW数']=pdsheet['タグ'].map(lambda t:int(ok['attr'].map(lambda a:t in a).sum()))
cr=[]
for _,r in ok[ok.P.notna()].iterrows():
    u=k2u.get(r['k'])
    if u and u.startswith('C') and r[V]>0: cr.append((r['P'],u,r[V]))
cr=pd.DataFrame(cr,columns=['P','ID','v']).pivot_table(index='ID',columns='P',values='v',aggfunc='sum',fill_value=0)
cr.insert(0,'名前',cr.index.map(uname)); cr['合計']=cr[[c for c in cr.columns if c.startswith('P')]].sum(axis=1)
for c in [c for c in cr.columns if str(c).startswith('P')]: cr[c+'の割合']=cr[c]/cr['合計']
cr=cr.reset_index().sort_values('合計',ascending=False)
with pd.ExcelWriter(agf,engine='openpyxl',mode='a',if_sheet_exists='replace') as w:
    cr.to_excel(w,sheet_name='ペルソナ×CEP',index=False)
    sm.to_excel(w,sheet_name='ペルソナ一覧',index=False); out.to_excel(w,sheet_name='ペルソナ',index=False)
    pdsheet.to_excel(w,sheet_name='ペルソナ辞書',index=False); defs.to_excel(w,sheet_name='ペルソナの定義',index=False)
    ok[ok.P.notna()][['NO','KW','P']].rename(columns={'P':'ペルソナ'}).to_excel(w,sheet_name='KW_ペルソナ',index=False)   # handoff.pyがKW対応に使う
print(sm.to_string(index=False)); print('ペルソナの主タグ：',{v:k for k,v in pid.items()})
