# lmkit 共通部品：基本DB（読み取り専用の入力）を1回だけ読み、以後は中間ファイル（pickle）から読む
# 入力ファイルのパス・サイズ・更新時刻が同じなら中間ファイルを使う。基本DBを直したら自動で読み直す
import os, pickle, hashlib, pandas as pd
CACHE=os.environ.get('LMKIT_CACHE','/tmp/lmkit_cache')
def _all(path):
    st=os.stat(path); key=hashlib.sha1(f'{os.path.abspath(path)}|{st.st_size}|{st.st_mtime_ns}'.encode()).hexdigest()
    fp=os.path.join(CACHE,key+'.pkl')
    if os.path.exists(fp):
        with open(fp,'rb') as f: return pickle.load(f)
    d=pd.read_excel(path,sheet_name=None)
    os.makedirs(CACHE,exist_ok=True)
    with open(fp+'.tmp','wb') as f: pickle.dump(d,f)
    os.replace(fp+'.tmp',fp)
    return d
def read_db(path,sheet_name=None):
    """pd.read_excel(path, sheet_name=...) と同じ形で返す（None＝全シートのdict、list＝dict、str＝DataFrame）。毎回コピーを返す"""
    d=_all(path)
    if sheet_name is None: return {k:v.copy() for k,v in d.items()}
    if isinstance(sheet_name,(list,tuple)): return {k:d[k].copy() for k in sheet_name}
    return d[sheet_name].copy()
