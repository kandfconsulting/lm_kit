# P4 CEPの生成（ルール版）
# 使い方: python cep2.py 基本DB.xlsx 出力.xlsx CEP文.tsv ペルソナ辞書.tsv 手段タグ.tsv（CEP文.tsvがなければ文の列は空欄で出る）
# ルール1：主タグの区分が悩み・属性・状況のグループ＝CEP（状況）。こだわり条件・全般＝選び方・手段の入口（別シート）
# ルール2：束ね方は主タグで機械的に決める。1タグ＝1単位。1,000未満の悩み・選び方は「その他」に、属性は同じ基準の一番大きいCEPに寄せる
# ルール3：前後の流れは本数と、その単位の経路本数に対する割合を出す
# ルール5：時期はカテゴリ全体の月別構成比に対する指数で出す（1.2以上の月だけピークとする）
# ルール6：CEPごとに基本情報のターゲットと照合し、合う／要確認と理由を書く
import pandas as pd, re, unicodedata, sys
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from collections import Counter, defaultdict
dbf,agf=sys.argv[1],sys.argv[2]
N=lambda s: re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(s)).lower()).strip()
V='検索数（直近3ヶ月平均）'; MINV=1000; MINPATH=10; PEAK=1.2
SHUDAN=set(pd.read_csv(sys.argv[5],sep='\t')['タグ'])   # 手段タグの設定：こだわり条件のうち解決の手段を表すタグ（人が確認する）
ag=pd.read_excel(agf,sheet_name=None); g=ag['集計_グループ']; km=ag['グループ_KW対応']
D=read_db(dbf,sheet_name=None); db,raw,p,kb,info=D['基本DB'],D['KW_RAW'],D['経路_RAW'],D['KW分類表'],D['基本情報']
target=info.loc[info['項目']=='ターゲット','内容'].iloc[0]
t2k=dict(zip(kb['タグ'],kb['区分']))
g['区分']=g['①-b 主タグ'].map(t2k).fillna('全般')
LINKP=('価値の言葉：','未接続：','保留：')   # p2.py がつながりの判定（link.tsv）で分けたグループ
g['種別']=g.apply(lambda r:r['①-b 主タグ'].split('：')[0] if str(r['①-b 主タグ']).startswith(LINKP) else ('CEP' if r['区分'] in('悩み','属性・状況') else ('手段' if r['①-b 主タグ'] in SHUDAN else ('カテゴリ全般' if r['区分']=='全般' else '選び方'))),axis=1)
tv=g.groupby(['種別','①-b 主タグ'])['合計検索数'].sum()
pdc=pd.read_csv(sys.argv[4],sep='\t'); t2b=dict(zip(pdc['タグ'],pdc['基準']))   # ペルソナ辞書の基準（家族／ライフステージ／本人）
attrv={t:v for (k,t),v in tv.items() if k=='CEP' and t2k.get(t)=='属性・状況'}
def attr_target(t):
    # 小さい属性タグは、同じ基準の属性タグのうち一番大きいCEPに寄せる（ペルソナとは独立）
    if attrv.get(t,0)>=MINV or t not in t2b: return t
    same=[x for x in attrv if t2b.get(x)==t2b[t]]
    big=[x for x in same if attrv[x]>=MINV] or same
    return max(big,key=lambda x:attrv[x])
def unit(r):
    t=r['①-b 主タグ']
    if r['区分']=='属性・状況': return attr_target(t)
    if r['種別'] in('価値の言葉','未接続','保留'): return t
    if r['種別'] in('CEP','選び方') and tv[(r['種別'],t)]<MINV:
        return 'その他の'+('悩み' if r['区分']=='悩み' else '属性・状況' if r['区分']=='属性・状況' else '選び方')
    return 'カテゴリ全般' if r['種別']=='カテゴリ全般' else t
g['単位']=g.apply(unit,axis=1)
uv=g.groupby(['種別','単位'])['合計検索数'].sum().reset_index().sort_values(['種別','合計検索数'],ascending=[True,False])
ids={}; c=s=v_=0
for _,r in uv.iterrows():
    if r['種別']=='CEP': c+=1; ids[r['単位']]=f'C{c:02d}'
    elif r['種別'] in('価値の言葉','未接続','保留'): v_+=1; ids[r['単位']]=f'V{v_:02d}'
    else: s+=1; ids[r['単位']]=f'S{s:02d}'
g['ID']=g['単位'].map(ids); g2u=dict(zip(g['GID'],g['ID']))
km['ID']=km['GID'].map(g2u); db['k']=db['KW'].map(N); km['k']=km['KW'].map(N)
ok=db[db['⑤ 対象外'].isna()&(db['①-a 目的']!='利用中')]
lab={r.k:r.区分 for r in ok.itertuples() if r.区分 in('自社','競合')}
lab.update({r.k:(r.ID if isinstance(r.ID,str) else '未割当') for r in km.itertuples()})
pc=p[p['起点区分']=='カテゴリ']; steps=[c for c in p.columns if c.startswith('ステップ')]
prev=defaultdict(Counter); nxt=defaultdict(Counter); npath=Counter(); orig=Counter()
for _,r in pc.iterrows():
    o=N(r['起点KW']); m=[]
    for k in [N(r[c]) for c in steps if pd.notna(r[c])]:
        if k not in lab: continue
        l=lab[k]
        if m and m[-1][0]==l: m[-1][1]|=(k==o); continue
        m.append([l,k==o])
    seen=set()
    for j,(l,isO) in enumerate(m):
        if l in('自社','競合','未割当') or l in seen: continue
        seen.add(l); npath[l]+=1; orig[l]+=isO
        if j>0: prev[l][m[j-1][0]]+=1
        if j+1<len(m): nxt[l][m[j+1][0]]+=1
raw['k']=raw['KW'].map(N); mc=[c for c in raw.columns if str(c).startswith('検索数_')]
rk=raw.drop_duplicates('k').set_index('k'); M=lambda ks: rk.reindex(ks)[mc].apply(pd.to_numeric,errors='coerce').sum().groupby([x[-2:] for x in mc]).mean()
catm=M(list(ok['k'])); cats=catm/catm.sum()
name={v:k for k,v in ids.items()}
def flow(cn,n): return ' / '.join(f'{x}（{name.get(x,x)}）：{v}本（{v/n:.0%}）' for x,v in cn.most_common(3))
import os
TXT=pd.read_csv(sys.argv[3],sep='\t').set_index('単位') if os.path.exists(sys.argv[3]) else pd.DataFrame(columns=['文','推測','照合'])
rows=[]
for _,u in uv.iterrows():
    I=ids[u['単位']]; kk=km[km.ID==I]; gs=g[g.ID==I]; vol=kk[V].sum()
    m=M(list(kk.k)); idx=(m/m.sum())/cats if m.sum()>0 else None
    peak='、'.join(f'{int(mm)}月（{v:.2f}）' for mm,v in idx[idx>=PEAK].sort_values(ascending=False).items()) if idx is not None else ''
    peak=peak or 'カテゴリ全体と同じ（季節差なし）'
    aio=pd.to_numeric(rk.reindex(kk.k)['SERP_ai_overview'],errors='coerce'); w=kk.set_index('k')[V]
    n=npath[I]
    flags=[f for f,b in [(f'経路なし（{MINPATH}本未満）',n<MINPATH),('起点KWを含む経路が半数以上',n>0 and orig[I]/n>=0.5),('1語に偏る（検索数の50%以上）',vol>0 and kk[V].max()/vol>=0.5)] if b]
    t=TXT.loc[u['単位']] if u['単位'] in TXT.index else None
    rows.append({'種別':u['種別'],'ID':I,'名前':u['単位'],'文（推測を含む）':t['文'] if t is not None else '','推測の部分':t['推測'] if t is not None else '',
     'ターゲットとの照合':t['照合'] if t is not None else '','含むタグ':'／'.join(sorted(gs['①-b 主タグ'].unique())),'規模（合計検索数）':vol,'KW数':len(kk),
     '代表KW（上位5）':' / '.join(kk.nlargest(5,V)['KW']),'時期（カテゴリ比の指数1.2以上の月）':peak,'根拠グループ':'／'.join(gs['GID']),
     '経路本数（カテゴリ起点）':n,'直前に多いもの（上位3・割合）':flow(prev[I],n) if n>=MINPATH else f'（カテゴリ起点の経路{n}本。{MINPATH}本未満のため出さない）','次の行動（上位3・割合）':flow(nxt[I],n) if n>=MINPATH else f'（カテゴリ起点の経路{n}本。{MINPATH}本未満のため出さない）',
     'AIOが出る割合（検索数加重）':(aio*w).sum()/w[aio.notna()].sum() if w[aio.notna()].sum()>0 else None,'精度のフラグ':'／'.join(flags)})
out=pd.DataFrame(rows)
defs=pd.DataFrame([
 ('悩み優先',"グループの主タグは悩み＞属性・状況＞こだわり条件の順に選ぶ。CEPは「いつ・なぜ探し始めるか」で、悩みがあれば悩みのCEPに入る（例：妊娠中 貧血→貧血）。悩みがなく属性だけの語は、属性の状況そのもの（例：妊娠中）をCEPにする。ペルソナ（誰か）は属性で別に作るため、CEPとペルソナは多対多になる"),
 ('CEPと選び方の分け方','主タグの区分が悩み・属性・状況のグループ＝CEP（探し始めるきっかけの状況）。こだわり条件と全般のグループ＝選び方・手段の入口（CEPではない。購買決定要因の候補）'),
 ('手段',f'こだわり条件のうち、解決の手段を表すタグ（{"・".join(sorted(SHUDAN))}）。選び方とは分けて示す'),
 ('束ね方',f'グループの主タグで機械的に束ねる。1タグ＝1単位。合計検索数{MINV:,}未満のタグは、悩み・選び方は「その他の悩み」「その他の選び方」にまとめる。属性・状況は、ペルソナ辞書の基準（家族／ライフステージ／本人）が同じタグのうち一番大きいCEPに寄せる'),
 ('文の書き方','「〇〇な状況で、△△を求めて探し始める」。データ（含むタグ・代表KW・前後の流れ）から組み立て、データにない部分は「推測の部分」に書く'),
 ('前後の流れ',f'カテゴリ起点の経路で、単位の前後に出た単位・自社・競合を数える（続けて並ぶ同じ単位は1回、1本の経路で同じ単位は1回）。割合＝その単位が出る経路本数に対する割合。経路本数{MINPATH}本未満は空欄'),
 ('時期',f'月別検索数（約4年の月平均）の構成比を、カテゴリ全体（有効な語すべて）の構成比で割った指数。{PEAK}以上の月だけ示す'),
 ('ターゲットとの照合',f'基本情報のターゲット（{target}）と照らし、合う／要確認と理由を書く。要確認は人が判断する'),
 ('精度のフラグ',f'経路本数{MINPATH}本未満／起点KWを含む経路が半数以上／1語が検索数の50%以上'),
 ('使っていないデータ','AIO原文・知恵袋・アンケート・第三者データ。推測の部分は、これらで置き換える前提'),
]+([('つながりの判定','link.tsv（kw_db/link.py）で入口のないタグ（価値の言葉・未接続・保留）だけを持つ語は、CEPにせず「価値の言葉・未接続」シートに分ける（ID＝V）。価値の言葉は訴求・共通ブリーフの言葉として使い、未接続は量の順位から外し、保留はデータを足して判定し直す')] if (g['種別'].isin(['価値の言葉','未接続','保留'])).any() else []),columns=['項目','内容'])
with pd.ExcelWriter(agf,engine='openpyxl',mode='a',if_sheet_exists='replace') as w:
    out[out['種別']=='CEP'].drop(columns='種別').to_excel(w,sheet_name='CEP',index=False)
    VK=out['種別'].isin(['価値の言葉','未接続','保留'])
    out[(out['種別']!='CEP')&~VK].rename(columns={'ターゲットとの照合':'備考'}).to_excel(w,sheet_name='選び方・手段の入口',index=False)
    if VK.any(): out[VK].rename(columns={'ターゲットとの照合':'備考'}).to_excel(w,sheet_name='価値の言葉・未接続',index=False)   # つながりの判定（link.tsv）があるときだけ
    defs.to_excel(w,sheet_name='CEPの定義',index=False)
print(out[['種別','ID','名前','含むタグ','規模（合計検索数）','経路本数（カテゴリ起点）','時期（カテゴリ比の指数1.2以上の月）','精度のフラグ']].to_string(index=False))
