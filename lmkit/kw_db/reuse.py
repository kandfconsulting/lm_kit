#!/usr/bin/env python3
"""同じカテゴリの前の案件の取得データ（p1/st/raw）を使い回す。kwdb.py は変えずに、st/raw と manifest.tsv を足して使う。

  python3 -I reuse.py copy  <元の案件>/p1 <新しい案件>/p1 <元の案件名>   取得データをコピーする（取得日を記録。期間は問わない）
  python3 -I reuse.py plan  <新しい案件>/p1                             コピーの中身と期間、新しいシード（intent_finder が要るもの）を出す
  python3 -I reuse.py refresh <新しい案件>/p1 kwinfo|seeds|path|all [起点／起点…]  取り直しの依頼を st_refresh/ に作る（path は起点を選べる）
  python3 -I reuse.py diff  <新しい案件>/p1                             コピー（st）と取り直し（st_refresh）の差分 → st_refresh/確認_差分.md
  python3 -I reuse.py adopt <新しい案件>/p1 new|all [--path replace|keep]  取り直しを採用する（new＝新しい語だけ／all＝検索数も新しい値に。
                                                                       経路を取り直したときは、起点ごとに入れ替えるか前のままかを必ず指定）

決まり（2026-12-04 利用者が決定）
- コピーは期間に関係なくよい。ただし取得日（期間）がわかるようにする：st/reuse.tsv と conf/info.tsv の「データの取得元」の行、確認_コピー.md。
- 検索数（keyword_info）かシードKW（intent_finder）から取り直せるようにし、差分を出して、新しい分だけを採用するか（new）、全部を新しくするか（all）を決められるようにする。
- 経路は時間がたつと大きく変わりやすいので、取り直すかどうかを必ず確認する（plan の ★。全部／起点を選ぶ／取り直さない）。取り直したら起点ごとの変化を diff で見せ、adopt の --path で決める（2026-12-04）。
- 新しいものはカテゴリ辞書にも返す（dictionary-jp の `dictionary.py from-kwdb-data`。手順は docs/S2.md「前の案件のデータを使う」）。

取り直しの取得は kwdb.py fetch を st_refresh に向けて行う（`python3 -I kwdb.py fetch conf st_refresh <種類> R <起点> <URL> <sha256>`）。
"""
import json, os, re, sys, glob, shutil, datetime, csv
from collections import defaultdict
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import kwdb as K   # norm・split_terms・manifest を同じ決まりで使う

TODAY = datetime.date.today().isoformat()


def die(m):
    print('エラー: ' + m); sys.exit(1)


def got_date(name):
    """ファイル名の取得日時（…_20261128T040946Z_…）→ 2026-11-28。なければ空"""
    m = re.search(r'_(\d{8})T\d{6}Z_', name)
    return f'{m.group(1)[:4]}-{m.group(1)[4:6]}-{m.group(1)[6:]}' if m else ''


def months_ago(d):
    if not d: return ''
    y, m = int(d[:4]), int(d[5:7]); t = datetime.date.today()
    return (t.year - y) * 12 + t.month - m


def read_reuse(st):
    p = os.path.join(st, 'reuse.tsv')
    return pd.read_csv(p, sep='\t', dtype=str, keep_default_na=False) if os.path.exists(p) else pd.DataFrame(
        columns=['元の案件', '種類', '起点', 'ファイル', '取得日', 'コピー日', '扱い'])


def add_info(conf, item, text, stage):
    p = os.path.join(conf, 'info.tsv')
    d = pd.read_csv(p, sep='\t', dtype=str, keep_default_na=False) if os.path.exists(p) else pd.DataFrame(columns=['分類', '項目', '内容', '確定した段階'])
    d = d[~((d['分類'] == 'データの取得元') & (d['項目'] == item))]
    d = pd.concat([d, pd.DataFrame([dict(分類='データの取得元', 項目=item, 内容=text, 確定した段階=stage)])])
    d.to_csv(p, sep='\t', index=False)


def cmd_copy(src, dst, name):
    s_raw = os.path.join(src, 'st', 'raw'); d_st = os.path.join(dst, 'st'); d_raw = os.path.join(d_st, 'raw')
    if not os.path.exists(os.path.join(s_raw, 'manifest.tsv')): die(f'{s_raw}/manifest.tsv がない')
    os.makedirs(d_raw, exist_ok=True)
    ms = pd.read_csv(os.path.join(s_raw, 'manifest.tsv'), sep='\t', dtype=str, keep_default_na=False)
    md = K.manifest(d_st)
    for f in os.listdir(s_raw):
        if f != 'manifest.tsv' and not os.path.exists(os.path.join(d_raw, f)):
            shutil.copy2(os.path.join(s_raw, f), os.path.join(d_raw, f))
    md = pd.concat([md[~md['ファイル'].isin(ms['ファイル'])], ms], ignore_index=True)
    md.to_csv(os.path.join(d_raw, 'manifest.tsv'), sep='\t', index=False)
    ru = read_reuse(d_st)
    rows = [dict(元の案件=name, 種類=r['種類'], 起点=r['起点'], ファイル=r['ファイル'], 取得日=got_date(r['ファイル']), コピー日=TODAY, 扱い='コピー') for _, r in ms.iterrows()]
    ru = pd.concat([ru[~ru['ファイル'].isin(ms['ファイル'])], pd.DataFrame(rows)], ignore_index=True)
    ru.to_csv(os.path.join(d_st, 'reuse.tsv'), sep='\t', index=False)
    # 元の案件で使ったシード（新しいシードとの差分を出すため）
    sp = os.path.join(src, 'conf', 'seeds.tsv')
    if os.path.exists(sp): shutil.copy2(sp, os.path.join(d_st, 'reuse_seeds.tsv'))
    ds = sorted(x for x in (got_date(f) for f in ms['ファイル']) if x)
    cnt = ms['種類'].value_counts().to_dict()
    text = f'{name}：' + '・'.join(f'{k} {v}件' for k, v in cnt.items()) + f'（取得 {ds[0] if ds else "不明"}〜{ds[-1] if ds else "不明"}、コピー {TODAY}）'
    add_info(os.path.join(dst, 'conf'), f'コピーした取得データ（{name}）', text, 'S2')
    print('コピーした：' + text)


def seeds_used(st):
    p = os.path.join(st, 'reuse_seeds.tsv')
    if not os.path.exists(p): return set()
    return {K.norm(w) for w in pd.read_csv(p, sep='\t', dtype=str, keep_default_na=False)['KW']}


def cmd_plan(p1):
    conf, st = os.path.join(p1, 'conf'), os.path.join(p1, 'st')
    ru = read_reuse(st)
    if ru.empty: die('st/reuse.tsv がない（先に copy）')
    C = K.load_conf(conf); seeds = C['seeds']
    used = seeds_used(st)
    new = seeds[~seeds['KW'].map(K.norm).isin(used)]
    lo = int(C['case'].get('intent下限') or 20)
    out = {}
    for nm, d, th in (('自社', new[new['区分'] == '自社'], 10), ('自社以外', new[new['区分'] != '自社'], lo)):
        ws = list(dict.fromkeys(d['KW']))
        out[nm] = dict(volume_threshold=th, 呼び出し=[ws[i:i + 100] for i in range(0, len(ws), 100)])
    json.dump(out, open(os.path.join(st, 'intent_seeds.json'), 'w'), ensure_ascii=False, indent=1)
    starts = {K.norm(r['起点']) for _, r in ru.iterrows() if r['種類'] == 'path'}
    L = ['# 確認_コピー（前の案件の取得データ）', '']
    L += ['| 元の案件 | 種類 | ファイル数 | 取得日 | 何か月前 | 扱い |', '|---|---|---|---|---|---|']
    for (c, k, a), d in ru.groupby(['元の案件', '種類', '扱い']):
        ds = sorted(x for x in d['取得日'] if x)
        L.append(f'| {c} | {k} | {len(d)} | {ds[0] if ds else "不明"}〜{ds[-1] if ds else "不明"} | {months_ago(ds[0]) if ds else ""} | {a} |')
    L += ['', f'- 新しいシード（intent_finder が要る）：{len(new)}語 → st/intent_seeds.json（kwdb.py seeds の代わりにこれを使う）。' + '、'.join(new['KW'][:20])]
    L.append(f'- 経路を取得済みの起点（S3で同じ起点は取り直さない）：' + '、'.join(sorted({r["起点"] for _, r in ru.iterrows() if r["種類"] == "path"})))
    L.append('- 検索数（keyword_info）はコピーした語の分は依頼済み。s2・s3 の todo には新しい語だけが出る。')
    # 経路：起点ごとの取得日・本数。起点案（s3 のあと）があれば、取得済みと新しい起点を分ける
    pr = path_rows(st)
    L += ['', '## 経路（起点ごと）', '| 起点 | 取得日 | 何か月前 | 本数 | 起点案に |', '|---|---|---|---|---|']
    ap = os.path.join(st, '起点案.tsv')
    plan_s = list(pd.read_csv(ap, sep='\t', dtype=str, keep_default_na=False)['KW']) if os.path.exists(ap) else []
    pk = {K.norm(x) for x in plan_s}
    for s, (d, n) in sorted(pr.items()):
        L.append(f'| {s} | {d} | {months_ago(d)} | {n} | {"入る" if K.norm(s) in pk else ("入らない" if plan_s else "（s3 のあとに出る）")} |')
    newst = [x for x in plan_s if K.norm(x) not in {K.norm(s) for s in pr}]
    if plan_s:
        L.append(f'- 起点案のうち、経路が未取得の新しい起点：{len(newst)}語（S3で取得する）：' + '、'.join(newst))
    L += ['', '★確認（S3で path_finder を呼ぶ前）：前の案件の経路を取り直すか。経路は検索の流れなので、時間がたつと前後の語が大きく変わりやすい。',
          '  - 取り直さない（前のまま使う）／全部取り直す（`refresh <p1> path`）／起点を選んで取り直す（`refresh <p1> path 起点／起点`）',
          '  - 取り直したら `diff` で起点ごとの変化を見せ、`adopt <p1> new|all --path replace|keep` で決める']
    pd.DataFrame([dict(起点=s, 取得日=d, 本数=n) for s, (d, n) in sorted(pr.items())]).to_csv(os.path.join(st, 'path_status.tsv'), sep='\t', index=False)
    L.append('- 検索数・シードを取り直すときは `reuse.py refresh <p1> kwinfo|seeds|all` → 取得 → `reuse.py diff` → `reuse.py adopt new|all`（経路も取り直したら --path）。')
    open(os.path.join(st, '確認_コピー.md'), 'w').write('\n'.join(L) + '\n'); print('\n'.join(L))


def old_sets(st):
    """コピー（と採用済み）のデータ：検索数つきの語、intent・経路の語"""
    R = K.load_raw(st); kw = {}
    for _, d in R['kwinfo']:
        for x in d: kw[K.norm(x['keyword'])] = x
    words = set(kw)
    for _, d in R['intent'] + R['intent0']: words |= {K.norm(w) for w in d}
    for _, d in R['path']:
        for p in d: words |= {K.norm(w) for w in p}
    return kw, words, R


def cmd_refresh(p1, what, starts=''):
    st, rf = os.path.join(p1, 'st'), os.path.join(p1, 'st_refresh')
    os.makedirs(os.path.join(rf, 'raw'), exist_ok=True)
    kw, words, R = old_sets(st)
    msg = []
    if what in ('kwinfo', 'all'):
        ws = sorted({x['keyword'] for x in kw.values()})
        for f in glob.glob(os.path.join(rf, 'todo_r*.json')): os.remove(f)
        for i in range(0, len(ws), 1000):
            json.dump(ws[i:i + 1000], open(os.path.join(rf, f'todo_r{i // 1000 + 1:02d}.json'), 'w', encoding='utf-8'), ensure_ascii=False, separators=(',', ':'))
        msg.append(f'検索数の取り直し：{len(ws)}語 → st_refresh/todo_r*.json（keyword_info、data_type="all"。fetch の種類 kwinfo・段階 R・起点に todo のファイル名）')
    if what in ('seeds', 'all'):
        C = K.load_conf(os.path.join(p1, 'conf')); used = seeds_used(st)
        s = C['seeds'][C['seeds']['KW'].map(K.norm).isin(used)] if used else C['seeds']
        lo = int(C['case'].get('intent下限') or 20); out = {}
        for nm, d, th in (('自社', s[s['区分'] == '自社'], 10), ('自社以外', s[s['区分'] != '自社'], lo)):
            w2 = list(dict.fromkeys(d['KW'])); out[nm] = dict(volume_threshold=th, 呼び出し=[w2[i:i + 100] for i in range(0, len(w2), 100)])
        json.dump(out, open(os.path.join(rf, 'intent_seeds.json'), 'w'), ensure_ascii=False, indent=1)
        msg.append(f'シードからの取り直し：{len(s)}語 → st_refresh/intent_seeds.json（intent_finder。fetch の種類 intent・段階 R・起点「全KW」）')
    if what in ('path', 'all'):
        pr = path_rows(st)
        want = K.split_terms(starts) if starts else list(pr)
        miss = [s for s in want if K.norm(s) not in {K.norm(x) for x in pr}]
        if miss: die('前の案件で経路を取っていない起点：' + '、'.join(miss) + '（新しい起点は S3 の手順で取る）')
        pd.DataFrame([dict(起点=s, 前の取得日=pr[s][0], 前の本数=pr[s][1]) for s in pr if K.norm(s) in {K.norm(w) for w in want}]).to_csv(
            os.path.join(rf, 'path_starts.tsv'), sep='\t', index=False)
        msg.append(f'経路の取り直し：{len(want)}起点 → st_refresh/path_starts.tsv（path_finder。limit は S3 と同じ。fetch の種類 path・段階 R・起点＝その語）')
    print('\n'.join(msg))


def path_rows(st):
    """コピーした経路（manifest にある path）の起点ごとの 取得日・本数"""
    out = {}
    for r, d in K.load_raw(st)['path']:
        out[r['起点']] = (got_date(r['ファイル']), len(d))
    return out


def path_change(old, new):
    """同じ起点の経路の変化：本数、同じ並びの経路の割合、経路に出た語の重なり、新しく出た語・出なくなった語"""
    so = {tuple(K.norm(w) for w in p) for p in old}; sn = {tuple(K.norm(w) for w in p) for p in new}
    wo = {w for p in so for w in p}; wn = {w for p in sn for w in p}
    from collections import Counter
    cn = Counter(w for p in sn for w in p)
    same = len(so & sn) / len(so | sn) if so | sn else 1
    words = len(wo & wn) / len(wo | wn) if wo | wn else 1
    newer = [w for w, _ in cn.most_common() if w not in wo]
    return dict(前の本数=len(old), 新しい本数=len(new), 同じ経路=round(same, 3), 語の重なり=round(words, 3),
                新しく出た語=len(newer), 例=newer[:5], 出なくなった語=len(wo - wn))


def vol(x):
    return (x.get('ads_metrics') or {}).get('volume_avg') if x else None


def last_month(x):
    mv = (x or {}).get('monthly_volume') or []
    return mv[-1]['month'] if mv else ''


def cmd_diff(p1):
    st, rf = os.path.join(p1, 'st'), os.path.join(p1, 'st_refresh')
    kw, words, _ = old_sets(st)
    nkw, nwords, NR = old_sets(rf)
    if not nkw and not NR['intent'] and not NR['path']: die('st_refresh に取り直しのデータがない')
    rows = []
    for k, x in nkw.items():
        o = kw.get(k)
        a, b = vol(o), vol(x)
        st_ = '新しい語' if k not in words else ('検索数の変化' if o is not None else '前は検索数なし')
        ch = (b - a) / a if (a and b is not None) else None
        rows.append(dict(KW=x['keyword'], 区分=st_, 前の検索数=a, 新しい検索数=b, 変化率=None if ch is None else round(ch, 3),
                         前の最新月=last_month(o), 新しい最新月=last_month(x)))
    newi = sorted({w for _, d in NR['intent'] for w in d if K.norm(w) not in words})
    for w in newi:
        if K.norm(w) not in nkw: rows.append(dict(KW=w, 区分='新しい語', 前の検索数=None, 新しい検索数=None, 変化率=None, 前の最新月='', 新しい最新月=''))
    olds_i = {K.norm(w) for _, d in K.load_raw(st)['intent'] for w in d}
    gone = sorted(olds_i - {K.norm(w) for _, d in NR['intent'] for w in d}) if NR['intent'] else []
    df = pd.DataFrame(rows, columns=['KW', '区分', '前の検索数', '新しい検索数', '変化率', '前の最新月', '新しい最新月'])
    df.to_csv(os.path.join(rf, '差分.tsv'), sep='\t', index=False)
    nw = df[df['区分'] == '新しい語'] if len(df) else df
    ch = df[(df['区分'] == '検索数の変化') & df['変化率'].notna()] if len(df) else df
    up = ch[ch['変化率'] >= 0.3]; dn = ch[ch['変化率'] <= -0.3]
    L = ['# 確認_差分（コピー → 取り直し）', '',
         f'- 新しい語：{len(nw)}語（検索数の合計 {int(pd.to_numeric(nw["新しい検索数"], errors="coerce").fillna(0).sum()) if len(nw) else 0}）。上位：' +
         '、'.join(nw.sort_values('新しい検索数', ascending=False, na_position='last')['KW'].head(15)) if len(nw) else '- 新しい語：0語',
         f'- 検索数を取り直した語：{len(ch)}語。30%以上増えた {len(up)}語・30%以上減った {len(dn)}語',
         f'- 前の intent にあり、取り直しで出なくなった語：{len(gone)}語' + ('（例：' + '、'.join(gone[:10]) + '）' if gone else ''),
         '', '## 採用のしかた', '- `reuse.py adopt <p1> new`：新しい語だけを足す（コピーした語の検索数は前の値のまま）',
         '- `reuse.py adopt <p1> all`：新しい語を足し、検索数も新しい値にする', '',
         '## 検索数が大きく変わった語（上位20）', '| KW | 前 | 新 | 変化率 | 前の最新月 | 新しい最新月 |', '|---|---|---|---|---|---|']
    big = pd.concat([up, dn]).assign(_a=lambda d: d['変化率'].abs()).sort_values('_a', ascending=False).head(20) if len(ch) else ch
    L += [f'| {r.KW} | {r.前の検索数} | {r.新しい検索数} | {r.変化率:+.0%} | {r.前の最新月} | {r.新しい最新月} |' for r in big.itertuples()]
    # 経路：起点ごとの変化（★＝語の重なりが50%未満。前後の流れが大きく変わった）
    op = {K.norm(r['起点']): d for r, d in K.load_raw(st)['path']}
    if NR['path']:
        L += ['', '## 経路の変化（起点ごと。★＝経路に出た語の重なりが50%未満）', '| 起点 | 前の本数 | 新しい本数 | 同じ経路 | 語の重なり | 新しく出た語 | 出なくなった語 | 新しく出た語の例 |', '|---|---|---|---|---|---|---|---|']
        for r, d in NR['path']:
            c = path_change(op.get(K.norm(r['起点']), []), d)
            L.append(f"| {'★' if c['語の重なり'] < 0.5 else ''}{r['起点']} | {c['前の本数']} | {c['新しい本数']} | {c['同じ経路']:.0%} | {c['語の重なり']:.0%} | {c['新しく出た語']} | {c['出なくなった語']} | {'、'.join(c['例'])} |")
        L += ['- 経路は `adopt <p1> new|all --path replace`（取り直した起点を新しい経路に入れ替える）か `--path keep`（前のまま）で決める']
    open(os.path.join(rf, '確認_差分.md'), 'w').write('\n'.join(L) + '\n'); print('\n'.join(L))


def cmd_adopt(p1, mode, path=None):
    if mode not in ('new', 'all'): die('new か all')
    st, rf = os.path.join(p1, 'st'), os.path.join(p1, 'st_refresh')
    kw, words, _ = old_sets(st)
    mr = K.manifest(rf); md = K.manifest(st); ru = read_reuse(st); add = []
    if (mr['種類'] == 'path').any() and path not in ('replace', 'keep'):
        die('経路を取り直している。--path replace（取り直した起点を新しい経路に入れ替える）か --path keep（前のまま）を指定する（確認_差分.md の「経路の変化」を見せて決める）')
    for _, r in mr.iterrows():
        if r['種類'] == 'path':
            if path == 'keep': continue
            olds = md[(md['種類'] == 'path') & (md['起点'].map(K.norm) == K.norm(r['起点']))]['ファイル']
            md = md[~md['ファイル'].isin(olds)]   # 同じ起点の前の経路は使わない（ファイルは残し、reuse.tsv に記録）
            ru.loc[ru['ファイル'].isin(olds), '扱い'] = '置き換え（取り直しの経路に）'
        src = os.path.join(rf, 'raw', r['ファイル']); d = json.load(open(src, encoding='utf-8'))
        if mode == 'new':
            if r['種類'] == 'kwinfo': d = [x for x in d if K.norm(x['keyword']) not in words]
            elif r['種類'] in ('intent', 'intent0'): d = [w for w in d if K.norm(w) not in words]
        name = f'refresh_{mode}_' + r['ファイル']
        json.dump(d, open(os.path.join(st, 'raw', name), 'w', encoding='utf-8'), ensure_ascii=False)
        if r['種類'] == 'kwinfo':   # 依頼した語（kwdb の todo 判定に使う）
            json.dump([x['keyword'] for x in d], open(os.path.join(st, 'raw', 'req_' + name), 'w', encoding='utf-8'), ensure_ascii=False)
        stg = 'S2' if r['種類'] in ('intent', 'intent0', 'kwinfo') else 'S3'
        add.append(dict(種類=r['種類'], 段階=stg, 起点=r['起点'] if r['種類'] == 'path' else ('全KW' if r['種類'] != 'kwinfo' else ''), ファイル=name))
        ru = pd.concat([ru, pd.DataFrame([dict(元の案件='取り直し', 種類=r['種類'], 起点=r['起点'], ファイル=name, 取得日=got_date(r['ファイル']), コピー日=TODAY,
                                                扱い=f'採用（{"新しい語だけ" if mode == "new" else "全部"}）')])], ignore_index=True)
    md = pd.concat([md[~md['ファイル'].isin([a['ファイル'] for a in add])], pd.DataFrame(add)], ignore_index=True)   # 後ろに足す＝検索数は後の値が使われる
    md.to_csv(os.path.join(st, 'raw', 'manifest.tsv'), sep='\t', index=False)
    ru.to_csv(os.path.join(st, 'reuse.tsv'), sep='\t', index=False)
    ds = sorted(x for x in (got_date(f) for f in mr['ファイル']) if x)
    pt = '' if path is None else ('。経路は取り直した起点を入れ替え' if path == 'replace' else '。経路は前のまま')
    add_info(os.path.join(p1, 'conf'), '取り直し', f'{"新しい語だけを採用" if mode == "new" else "全部を採用（検索数も新しい値）"}{pt}（取得 {ds[0] if ds else "不明"}〜{ds[-1] if ds else "不明"}、採用 {TODAY}）', 'S2')
    print(f'採用した（{mode}）：{len(add)}ファイル。s2 → s3 → flags → build をやり直す')


if __name__ == '__main__':
    a = sys.argv[1:]
    if not a: sys.exit(__doc__)
    {'copy': lambda: cmd_copy(a[1], a[2], a[3]), 'plan': lambda: cmd_plan(a[1]), 'refresh': lambda: cmd_refresh(a[1], a[2], a[3] if len(a) > 3 else ''),
     'diff': lambda: cmd_diff(a[1]), 'adopt': lambda: cmd_adopt(a[1], a[2], a[a.index('--path') + 1] if '--path' in a else None)}[a[0]]()
