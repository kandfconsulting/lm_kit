# P7（任意）AIOのRAWを保存：AIO_RAW（1行＝1KW）、AIO_引用元（1行＝1引用）、取得ログ
# 使い方: python aio_raw.py 基本DB.xlsx 出力.xlsx AIOフォルダ 狙いの語.csv 取得日(YYYY-MM-DD) [P1のSERPフォルダ（p1/st/link）]
# P1のSERPフォルダを渡すと、P1 S7（つながりの判定）で取ったSERPのAIOを先に使う。狙いの語のうちそこにない語だけを ai_overview で取ればよい（足りない語を最後に表示）
import json, re, unicodedata, sys, os, pandas as pd
import os, sys; sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); from common import read_db
from urllib.parse import urlparse
dbf, outf, aiodir, targetsf, day = sys.argv[1:6]
N=lambda s: re.sub(r'\s+',' ',unicodedata.normalize('NFKC',str(s)).lower()).strip()
sig=lambda k: ''.join(sorted(N(k).replace('サプリメント','サプリ').replace(' ','').replace('の','')))
D=read_db(dbf,sheet_name=['基本DB','ブランド辞書','基本情報']); db=D['基本DB']; bd=D['ブランド辞書']; info=D['基本情報']
lp=info.loc[info['項目'].astype(str).str.contains('LP'),'内容'].astype(str)
OWN=tuple({urlparse(u).netloc.replace('www.','') for u in lp if u.startswith('http')})   # 自社ドメイン＝基本情報のLPのURL
no_by=dict(zip(db['KW'].map(N),db['NO'])); no_by_sig={}
for k,n in zip(db['KW'],db['NO']): no_by_sig.setdefault(sig(k),n)
brands=[(r['区分'],r['名称'],[v for v in [N(x) for x in str(r['表記ゆれ']).split('／')]+[N(r['名称'])] if v and v!='nan']) for _,r in bd.iterrows()]
def mentions(text):
    t=N(text); return '／'.join(f'{name}（{kind}）' for kind,name,vs in brands if any(v in t for v in vs))
isown=lambda u: bool(OWN) and urlparse(u).netloc.endswith(OWN)
def flat(blocks):
    out=[]
    for b in blocks or []:
        if b.get('snippet'): out.append(b['snippet'])
        for li in b.get('list') or []:
            if li.get('snippet'): out.append('・'+li['snippet'])
    return '\n'.join(out)
T=pd.read_csv(targetsf); tsig={(r.id,sig(r.kw)) for r in T.itertuples()}
FT=os.path.join(aiodir,'files.tsv')
files=[l.rstrip('\n').split('\t') for l in open(FT) if l.strip()] if os.path.exists(FT) else []
rows=[]; refs=[]; log=[]; seen={}
for fid,fname,sha,lim in files:
    unit=fid[:3]; items=json.load(open(os.path.join(aiodir,fid+'.json')))
    m=re.search(r'_(\d{4})(\d{2})(\d{2})T',fname); fday=f'{m[1]}-{m[2]}-{m[3]}' if m else day   # 取得日はファイル名の日付（なければ引数の日）
    log.append({'日時':fday,'取得元':'ListeningMind ai_overview（gl=jp）','単位ID':unit,'ファイル・検索語':fname,'sha256':sha,'上限（limit）':int(lim),'返った件数':len(items)})
    for it in items:
        k=it['keyword']; key=N(k)
        if key in seen:
            if (unit,sig(k)) in tsig: rows[seen[key]]['狙いの語']='○'; rows[seen[key]]['単位ID']=unit
            continue
        d=it.get('data') or {}; body=flat(d.get('text_blocks')); rf=d.get('references') or []
        links=[(l.get('text',''),l.get('url','')) for b in d.get('text_blocks') or [] for x in [b]+list(b.get('list') or []) for l in (x.get('snippet_links') or [])]
        seen[key]=len(rows)
        rows.append({'単位ID':unit,'狙いの語':'○' if (unit,sig(k)) in tsig else '','NO':no_by.get(key) or no_by_sig.get(sig(k)) or '基本DBにない語','KW':k,'検索数':it.get('volume'),
          'AIOの取得日':str(it.get('collected_at',''))[:10],'AIOの本文':body,'本文の文字数':len(body),'言及ブランド':mentions(body),'引用元の数':len(rf),'本文内リンクの数':len(links),
          '自社サイトの引用':'あり' if any(isown(r.get('url','')) for r in rf) else ''})
        for i,r in enumerate(rf,1):
            u=r.get('url','')
            refs.append({'KW':k,'種類':'引用カード','順位':i,'タイトル':r.get('title',''),'出典':r.get('source',''),'ドメイン':urlparse(u).netloc,'URL':u,'自社':'○' if isown(u) else '','タイトルに出るブランド':mentions(r.get('title',''))})
        for i,(tx,u) in enumerate(links,1):
            refs.append({'KW':k,'種類':'本文内リンク','順位':i,'タイトル':tx,'出典':'','ドメイン':urlparse(u).netloc,'URL':u,'自社':'○' if isown(u) else '','タイトルに出るブランド':mentions(tx)})
# P1 S7 のSERP（p1/st/link）：ai_overview で取っていない狙いの語だけ足す
LD=sys.argv[6] if len(sys.argv)>6 else ''; from_link=0
if LD and os.path.exists(os.path.join(LD,'map.tsv')):
    unit_of={sig(r.kw):r.id for r in T.itertuples()}
    for l in open(os.path.join(LD,'map.tsv'),encoding='utf-8'):
        x=l.rstrip('\n').split('\t'); i,k=x[:2]; dt=x[2] if len(x)>2 else ''
        if sig(k) not in unit_of or N(k) in seen: continue
        blocks=json.load(open(os.path.join(LD,'raw',f'{i}.json'),encoding='utf-8'))
        blocks=blocks.get('data',[]) if isinstance(blocks,dict) else blocks
        d=next((b for b in blocks if b.get('type')=='ai_overview'),None)
        if d is None: continue
        unit=unit_of[sig(k)]; body=flat(d.get('text_blocks')); rf=d.get('references') or []
        links=[(l2.get('text',''),l2.get('url','')) for b in d.get('text_blocks') or [] for y in [b]+list(b.get('list') or []) for l2 in (y.get('snippet_links') or [])]
        seen[N(k)]=len(rows); from_link+=1
        vol=T.loc[T['kw'].map(sig)==sig(k),'vol'].iloc[0]
        rows.append({'単位ID':unit,'狙いの語':'○','NO':no_by.get(N(k)) or no_by_sig.get(sig(k)) or '基本DBにない語','KW':k,'検索数':vol,
          'AIOの取得日':dt,'AIOの本文':body,'本文の文字数':len(body),'言及ブランド':mentions(body),'引用元の数':len(rf),'本文内リンクの数':len(links),
          '自社サイトの引用':'あり' if any(isown(r.get('url','')) for r in rf) else ''})
        for j,r in enumerate(rf,1):
            u=r.get('url','')
            refs.append({'KW':k,'種類':'引用カード','順位':j,'タイトル':r.get('title',''),'出典':r.get('source',''),'ドメイン':urlparse(u).netloc,'URL':u,'自社':'○' if isown(u) else '','タイトルに出るブランド':mentions(r.get('title',''))})
        for j,(tx,u) in enumerate(links,1):
            refs.append({'KW':k,'種類':'本文内リンク','順位':j,'タイトル':tx,'出典':'','ドメイン':urlparse(u).netloc,'URL':u,'自社':'○' if isown(u) else '','タイトルに出るブランド':mentions(tx)})
    log.append({'日時':day,'取得元':'P1 S7 のSERP（ListeningMind serp、gl=jp）','単位ID':'','ファイル・検索語':LD,'sha256':'','上限（limit）':0,'返った件数':from_link})
if not rows: sys.exit('AIOがありません（files.tsv も P1のSERPもない）')
raw=pd.DataFrame(rows).sort_values(['単位ID','狙いの語','検索数'],ascending=[True,False,False])
have=set(raw['KW'].map(sig))
miss=[{'単位ID':r.id,'狙いの語':'○','NO':r.no,'KW':r.kw,'検索数':r.vol,'AIOの本文':'（取得元のデータにAIOがない）'} for r in T.itertuples() if sig(r.kw) not in have]
raw=pd.concat([raw,pd.DataFrame(miss)],ignore_index=True)
with pd.ExcelWriter(outf,engine='openpyxl',mode='a',if_sheet_exists='replace') as w:
    raw.to_excel(w,sheet_name='AIO_RAW',index=False); pd.DataFrame(refs).to_excel(w,sheet_name='AIO_引用元',index=False); pd.DataFrame(log).to_excel(w,sheet_name='取得ログ',index=False)
ref=pd.DataFrame(refs)
if LD: print('P1のSERPから使った狙いの語',from_link,'／ ai_overview で取る語（AIOなし）：',' / '.join(f"{m['単位ID']} {m['KW']}" for m in miss) or 'なし')
print('AIO_RAW',len(raw),'狙い',(raw['狙いの語']=='○').sum(),'AIOなし',len(miss),'引用',len(ref),'自社引用KW',(raw['自社サイトの引用']=='あり').sum())
print(ref[ref['種類']=='引用カード']['ドメイン'].value_counts().head(10).to_string())
