# P2 グループ集計（カテゴリ語のグループ＋カテゴリ起点の経路セット）
import pandas as pd, re, unicodedata, sys
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from collections import Counter, defaultdict
f,out=sys.argv[1],sys.argv[2]
S=read_db(f,sheet_name=['基本DB','KW_RAW','経路_RAW'])
db,raw,p=S['基本DB'],S['KW_RAW'],S['経路_RAW']
V='検索数（直近3ヶ月平均）'; MINVOL=100; MINSET=10
N=lambda s: re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(s)).lower()).strip()
db['k']=db['KW'].map(N); db[V]=pd.to_numeric(db[V],errors='coerce').fillna(0)
ok=db[db['⑤ 対象外'].isna()&(db['①-a 目的']!='利用中')].copy()
# つながりの判定（kw_db/link.py の p1/link.tsv。5番目の引数）：区分が 価値の言葉・未接続・保留 のタグはCEPの主タグにしない
LF=sys.argv[4] if len(sys.argv)>4 else ''; LINK={}
if LF and os.path.exists(LF):
    _L=pd.read_csv(LF,sep='\t',dtype=str).fillna('')
    if not {'タグ','区分'}<=set(_L.columns): sys.exit('link.tsv：列 タグ・区分 がありません（kw_db/link.py judge の出力を使う）')
    LINK={r['タグ']:r['区分'] for _,r in _L.iterrows() if r['区分'] in('価値の言葉','未接続','保留')}
def main(r):
    out=[]
    for c in ['①-b 悩み','①-b 属性・状況','①-b こだわり条件']:   # 悩み優先（CEP＝いつ・なぜ探し始めるか）
        if isinstance(r[c],str) and r[c]:
            for t in r[c].split('／'):
                if c=='①-b こだわり条件' or t not in LINK: return t
                out.append(t)
            if not LINK: return r[c].split('／')[0]
    if out: return f'{LINK[out[0]]}：{out[0]}'   # 入口のないタグだけの語（cep2.py で「価値の言葉・未接続」に分ける）
    return '全般'
cat=ok[ok['区分']=='カテゴリ'].copy(); cat['tag']=cat.apply(main,axis=1)
cat['g0']=cat['② ジャーニー']+'×'+cat['①-a 目的']+'×'+cat['tag']
lab0={}
for _,r in ok.iterrows():
    if r['区分']=='自社': lab0[r['k']]='自社'
    elif r['区分']=='競合': lab0[r['k']]='競合'
pc=p[p['起点区分']=='カテゴリ']; steps=[c for c in p.columns if c.startswith('ステップ')]
paths=[((r['起点KW'],r['経路No']),N(r['起点KW']),[N(r[c]) for c in steps if pd.notna(r[c])]) for _,r in pc.iterrows()]
def count(gcol):
    lab=dict(lab0); lab.update(dict(zip(cat['k'],cat[gcol])))
    sets=defaultdict(Counter); orig=defaultdict(Counter); seen=set(); kwpath=defaultdict(set)
    for pid,o,seq in paths:
        m=[]
        for k in seq:
            if k not in lab: continue            # ⑤・DB外・利用中は飛ばす
            l=lab[k]
            if l not in('自社','競合'): kwpath[k].add(pid)
            if m and m[-1][0]==l: m[-1][1]|=(k==o); continue
            m.append([l,k==o])
        for j,(l,isO) in enumerate(m):
            if l in('自社','競合'): continue
            pv=m[j-1][0] if j>0 else '（経路の先頭）'; nx=m[j+1][0] if j+1<len(m) else '（終点）'
            key=(pv,nx)
            if (pid,l,key) in seen: continue
            seen.add((pid,l,key)); sets[l][key]+=1
            if isO: orig[l][key]+=1
    return sets,orig,kwpath
def small_groups(gcol):
    sets,_,_=count(gcol); vol=cat.groupby(gcol)[V].sum()
    return {g for g in vol.index if vol[g]<MINVOL or sum(sets.get(g,Counter()).values())<MINSET}
# 小グループの寄せ方：①-bのタグは残し、まず①-aを、次に②をまとめる（全般は②×①-aの全般のまま）
cat['g']=cat['g0']; cat['寄せ方']=''
sm=small_groups('g')
m1=cat['g'].isin(sm)&(cat['tag']!='全般')
cat.loc[m1,'g']=cat['② ジャーニー']+'×（目的まとめ）×'+cat['tag']; cat.loc[m1,'寄せ方']='①-aをまとめた'
sm=small_groups('g')
m2=cat['g'].isin(sm)&(cat['tag']!='全般')&(cat['寄せ方']!='')
cat.loc[m2,'g']='（段階まとめ）×（目的まとめ）×'+cat['tag']; cat.loc[m2,'寄せ方']='①-aと②をまとめた'
small=set(cat.loc[cat['寄せ方']!='','g0'])
cat['merged']=cat['寄せ方']!=''
_gv=cat.groupby('g')[V].sum(); order=sorted(_gv.index,key=lambda g:(-_gv[g],g))   # 同じ検索数は名前順（入力の並びでIDが変わらないように）
gid={g:f'G{i+1:03d}' for i,g in enumerate(order)}; cat['GID']=cat['g'].map(gid)
cat['gt']=cat['tag']; cat['人の編集']=''
# 確認①の判断（まとめる・分ける・除く）：group_edit.tsv（GID、グループ、操作、相手、理由）。GIDは編集前の番号（同じ基本DBなら毎回同じ）
EF=sys.argv[3] if len(sys.argv)>3 else ''; edits=[]; ex_kw=0; ex_vol=0
if EF and os.path.exists(EF):
    E=pd.read_csv(EF,sep='\t',dtype=str).fillna('')
    need=['GID','グループ','操作','相手','理由']; miss=[c for c in need if c not in E.columns]
    if miss: sys.exit(f'group_edit.tsv：列 {"・".join(miss)} がありません（列：{"、".join(need)}）')
    E=E[E['GID'].str.strip()!='']
    name0=dict(zip(cat['GID'],cat['g'])); tag0=cat.drop_duplicates('GID').set_index('GID')['tag'].to_dict(); err=[]
    for i,r in E.iterrows():
        G,op,to,why=r['GID'].strip(),r['操作'].strip(),r['相手'].strip(),r['理由'].strip(); L=f'{i+2}行目 {G}'
        if G not in name0: err.append(f'{L}：そのGIDがありません'); continue
        if r['グループ'].strip() and r['グループ'].strip()!=name0[G]: err.append(f'{L}：グループ名が今の集計（{name0[G]}）と違います。基本DBが変わったので確認①をやり直してください')
        if op not in('まとめる','分ける','除く'): err.append(f'{L}：操作は まとめる／分ける／除く のどれか')
        if not why: err.append(f'{L}：理由が空です（判断の理由を必ず書く）')
        if op=='まとめる' and to not in name0: err.append(f'{L}：まとめ先のGID「{to}」がありません')
        if op=='まとめる' and to==G: err.append(f'{L}：まとめ先が自分です')
        if op=='分ける' and not to: err.append(f'{L}：分けるときは相手に「② ジャーニー」「①-a 目的」か、移すKW（／区切り）を書く')
    dup=E['GID'].str.strip(); dup=sorted(set(dup[dup.duplicated()]))
    if dup: err.append(f'1つのGIDに操作は1つ：{"・".join(dup)}')
    srcs=set(E.loc[E['操作'].str.strip().isin(['まとめる','除く']),'GID'].str.strip())
    for _,r in E[E['操作'].str.strip()=='まとめる'].iterrows():
        if r['相手'].strip() in srcs: err.append(f'{r["GID"]}：まとめ先 {r["相手"].strip()} も、まとめる・除くの対象です（まとめ先は残るグループにする）')
    if err: sys.exit('group_edit.tsv を直してください\n- '+'\n- '.join(err))
    for _,r in E.iterrows():
        G,op,to,why=r['GID'].strip(),r['操作'].strip(),r['相手'].strip(),r['理由'].strip(); m=cat['GID']==G
        n,v=int(m.sum()),cat.loc[m,V].sum(); res=''
        if op=='除く':
            cat=cat[~m].copy(); ex_kw+=n; ex_vol+=v; res=f'{n}語・月{v:,.0f}を外した（経路では⑤と同じく飛ばす）'
        elif op=='まとめる':
            cat.loc[m,['g','GID','gt']]=[name0[to],to,tag0[to]]; cat.loc[m,'人の編集']=f'{G}から{to}にまとめた'
            res=f'{n}語・月{v:,.0f}を {to} {name0[to]} に入れた'
        else:
            col={'②':'② ジャーニー','② ジャーニー':'② ジャーニー','①-a':'①-a 目的','①-a 目的':'①-a 目的'}.get(to)
            if col:
                parts=cat[m].groupby(col)[V].sum(); parts=sorted(parts.index,key=lambda x:(-parts[x],x))
                if len(parts)<2: sys.exit(f'group_edit.tsv：{G} は {col} が1種類（{parts[0]}）なので分けられません')
                for j,x in enumerate(parts):
                    mm=m&(cat[col]==x)
                    if j: cat.loc[mm,['g','GID']]=[f'{name0[G]}（{x}）',f'{G}-{j+1}']
                    else: cat.loc[mm,'g']=f'{name0[G]}（{x}）'
                    cat.loc[mm,'人の編集']=f'{G}を{col}で分けた'
                res=f'{col}で{len(parts)}つに分けた（{"／".join(parts)}）'
            else:
                ks=[N(x) for x in re.split(r'[／/]',to) if x.strip()]; mm=m&cat['k'].isin(ks)
                nf=[x for x in re.split(r'[／/]',to) if x.strip() and N(x) not in set(cat.loc[m,'k'])]
                if nf: sys.exit(f'group_edit.tsv：{G} に、移すKW {"・".join(nf)} がありません')
                if mm.sum()==n: sys.exit(f'group_edit.tsv：{G} の語をすべて移すことになります（分けるなら一部だけを書く）')
                top=cat.loc[mm].nlargest(1,V)['KW'].iloc[0]
                cat.loc[mm,['g','GID']]=[f'{name0[G]}（分けた：{top}）',f'{G}-2']; cat.loc[m,'人の編集']=f'{G}をKWで分けた'
                res=f'{int(mm.sum())}語・月{cat.loc[mm,V].sum():,.0f}を {G}-2 に移した'
        edits.append({'GID':G,'グループ（編集前）':name0[G],'操作':op,'相手':to,'理由':why,'結果':res})
    gid=dict(zip(cat['g'],cat['GID']))
cat['merged']=cat['寄せ方']!=''
gtag=cat.drop_duplicates('GID').set_index('GID')['gt'].to_dict()
sets,orig,kwpath=count('GID')
def kind(a,b):
    if a!='（経路の先頭）' and b!='（終点）': return '両方'
    return '直前のみ' if a!='（経路の先頭）' else ('次のみ' if b!='（終点）' else 'なし（単独）')
def theme(g,x): return '同じテーマ内' if x.startswith('G') and x!=g and gtag.get(x)==gtag[g] and gtag[g]!='全般' else ''
# 季節性・AIO・トレンド
mcols=[c for c in raw.columns if str(c).startswith('検索数_')]
raw['k']=raw['KW'].map(N); rk=raw.set_index('k')
rows=[]; setrows=[]
for g,s in cat.groupby('g'):
    G=gid[g]; ks=[k for k in s['k'] if k in rk.index]
    mon=rk.loc[ks,mcols].apply(pd.to_numeric,errors='coerce').sum()
    bym=mon.groupby([c[-2:] for c in mcols]).mean()
    peak=f"{int(bym.idxmax())}月（平均比{bym.max()/bym.mean():.2f}）" if bym.mean()>0 else ''
    aio=pd.to_numeric(rk.loc[ks,'SERP_ai_overview'],errors='coerce')
    vol=s[V].sum(); w=s.set_index('k')[V]
    aiow=(aio*w.reindex(aio.index)).sum()/w.reindex(aio.index).sum() if len(aio) and w.reindex(aio.index).sum()>0 else None
    tr=pd.to_numeric(s['トレンド'],errors='coerce'); trw=(tr*s[V]).sum()/vol if vol>0 else None
    pos=Counter(t for x in s['④ 位置情報'].dropna() for t in str(x).split(' / '))
    onpath=[k for k in s['k'] if kwpath.get(k)]; npath=len(set().union(*[kwpath[k] for k in onpath])) if onpath else 0
    c=sets.get(G,Counter()); ns=sum(c.values())
    top=s.nlargest(3,V)['KW'].tolist()
    flags=[x for x,b in [('KW数が少ない',len(s)<3),('セット10本未満',ns<MINSET),('1語に偏る',vol>0 and s[V].max()/vol>=0.8),('小グループを寄せた',s['merged'].any())] if b]
    rows.append({'GID':G,'グループ':g,'② ジャーニー':'／'.join(sorted(s['② ジャーニー'].unique())),'①-a 目的':'／'.join(sorted(s['①-a 目的'].unique())),'①-b 主タグ':s['gt'].iloc[0],
        'KW数':len(s),'合計検索数':vol,'代表KW（上位3）':' / '.join(top),'一般単体の語数':(s['③ キャンペーン区分']=='一般単体').sum(),
        '経路に出るKW数':len(onpath),'経路本数（カテゴリ起点）':npath,'セット本数':ns,
        '④ 内訳':' / '.join(f'{k}（{v}）' for k,v in pos.most_common() if k!='該当なし'),
        'ピーク月':peak,'トレンド（検索数加重）':trw,'AIOが出る割合（検索数加重）':aiow,'精度のフラグ':'／'.join(flags),'CEPの根拠':'経路セット＋検索数・季節性・代表KW' if ns>=MINSET else '経路なし（検索数・季節性・代表KWで作る）'})
    if edits: rows[-1]['人の編集']='／'.join(sorted(set(x for x in s['人の編集'] if x)))
    for i,((a,b),n) in enumerate(c.most_common(3),1):
        setrows.append({'GID':G,'グループ':g,'順位':i,'直前':a,'直前の種類':theme(G,a),'次':b,'次の種類':theme(G,b),
            '種類':kind(a,b),'本数':n,'割合':n/ns,'起点KWを含む本数':orig[G][(a,b)],'精度のフラグ':'セット10本未満' if ns<MINSET else ''})
gdf=pd.DataFrame(rows).sort_values('GID'); sdf=pd.DataFrame(setrows).sort_values(['GID','順位'])
names={r['GID']:r['グループ'] for r in rows}
for c in ['直前','次']: sdf[c+'（名前）']=sdf[c].map(lambda x: f'{x} {names[x]}' if x in names else x)
sdf=sdf[['GID','グループ','順位','直前（名前）','直前の種類','次（名前）','次の種類','種類','本数','割合','起点KWを含む本数','精度のフラグ']]
kmap=cat[['NO','KW','GID','g',V,'② ジャーニー','①-a 目的','tag','g0','寄せ方']+(['人の編集'] if edits else [])].rename(columns={'g':'グループ','tag':'①-b 主タグ','g0':'元のグループ'}).sort_values(['GID',V],ascending=[True,False])
tot_sets=sum(sum(c.values()) for c in sets.values())
both=sum(n for c in sets.values() for (a,b),n in c.items() if kind(a,b)=='両方')
summary=pd.DataFrame([
 ('対象','カテゴリ区分の語（⑤対象外・利用中を除く）。自社・競合の語はグループにせず、前後の語として「自社」「競合」で数える'),
 ('グループの単位','② ジャーニー × ①-a 目的 × ①-bの主タグ（悩み＞属性・状況＞こだわり条件の順に1つ。CEPを悩み優先で作るため）。①-bがない語は「全般」'),
 ('小グループ',f'合計検索数{MINVOL}未満、またはセット{MINSET}本未満のグループは、①-bのタグを残して寄せる。まず①-aをまとめ（②×（目的まとめ）×タグ）、それでも小さければ②もまとめる（（段階まとめ）×（目的まとめ）×タグ）。全般のグループは②×①-aのまま。寄せた元のグループ{len(small)}'),
 ('経路セット','カテゴリ起点の経路だけを使う。直前→グループ→次を1組とし、経路本数で数える（同じ経路の重複は1回）'),
 ('飛ばす語','⑤対象外・利用中・基本DBにない語は飛ばし、その先の一番近い語を直前・次とする'),
 ('続けて並ぶ語','同じグループの語が続けて並ぶときは、ひとかたまりとして1回に数える'),
 ('端の表示','直前がない＝（経路の先頭）、次がない＝（終点）。（終点）は経路データの区切りで、検索をやめたという意味ではない'),
 ('起点KW','起点KWを含むセットも数え、「起点KWを含む本数」で示す（起点に選んだ語は必ず経路に出るため）'),
 ('同じテーマ内','前後のグループが①-bの主タグと同じ（②・①-aだけが違う）とき、「同じテーマ内」と示す'),
 ('CEPの根拠',f'セット{MINSET}本以上のグループは経路セットも使う。{MINSET}本未満は「経路なし」とし、検索数・季節性・代表KWだけで作る（経路セットのシートの行は参考）'),
 ('精度のフラグ',f'KW数3未満／セット{MINSET}本未満／1語が検索数の80%以上／小グループを寄せた'),
 ('件数',f'グループ{len(gdf)}、うちセットあり{(gdf["セット本数"]>0).sum()}、セット{MINSET}本未満{(gdf["セット本数"]<MINSET).sum()}。セット計{tot_sets}本、両方そろう組{both/tot_sets:.0%}'),
],columns=['項目','内容'])
if LINK:
    summary=pd.concat([summary,pd.DataFrame([('つながりの判定',f'link.tsv（kw_db/link.py）で区分が価値の言葉・未接続・保留のタグ（{"・".join(sorted(LINK))}）は主タグにしない。ほかに悩み・属性・こだわり条件がなければ「区分：タグ」のグループにする（CEPにしない）')],columns=['項目','内容'])],ignore_index=True)
if edits:
    nop=Counter(e['操作'] for e in edits)
    summary=pd.concat([summary,pd.DataFrame([('人の編集（確認①）',f'group_edit.tsv の判断 {len(edits)}件（'+'・'.join(f'{k}{v}' for k,v in nop.items())+'）を、小グループを寄せた後に当てた。GIDは編集前の番号を残し、まとめたGIDは消え、分けた分は「元のGID-2」以降になる。除いたグループの語は経路では⑤と同じく飛ばす'+(f'（{ex_kw}語・月{ex_vol:,.0f}）' if ex_kw else '')+'。判断と理由は「グループの編集」シート')],columns=['項目','内容'])],ignore_index=True)
with pd.ExcelWriter(out,engine='openpyxl') as w:
    summary.to_excel(w,sheet_name='定義',index=False); gdf.to_excel(w,sheet_name='集計_グループ',index=False)
    sdf.to_excel(w,sheet_name='経路セット',index=False); kmap.to_excel(w,sheet_name='グループ_KW対応',index=False)
    if edits: pd.DataFrame(edits).to_excel(w,sheet_name='グループの編集',index=False)
print(summary.loc[summary['項目']=='件数','内容'].iloc[0])
if edits: print(f'人の編集 {len(edits)}件を当てた（グループの編集シート）')
