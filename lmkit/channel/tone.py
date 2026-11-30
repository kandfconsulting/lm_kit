"""工程07 共通：LPのトーン（strategy/add/tone_YYYYMMDD.tsv）を施策の後段で読む・検査する。

トーンは「LPがどんな調子で話しているか」を項目ごとに書いたもの。施策の後段は本文を書くときに読み、
検査語のある行だけ機械で確かめる（扱い＝使わない→NG、言い換える→注意）。検査語のない行は「人が確認」。

  python3 -I tone.py show <案件フォルダ> [--channel SEM|LINE|…]   ← 施策で読む行を画面に出す
  python3 -I tone.py texts <設定フォルダ> --channel LINE|SEM [--ids ID,ID] [--grep 語／語]
        ← 本文だけの短い一覧（ID・場所・本文1行）。直す行だけを読むときに使う（xlsx・.json を開かない）
  python3 -I tone.py impact <案件フォルダ> <設定フォルダ> --channel LINE|SEM [--tn TN08,TN12] [--words 語／語]
        ← トーンの行（または語）が当たる本文IDだけを出す。検査語のない行は --words で語を指定する

tone の行の列（共通の列のほか）：
  項目（文体・呼びかけ・見出しの形・組み立て・語彙・数字・記号・強さ・注記 など）
  扱い（取り入れる／言い換える／使わない）
  トーン（どう書くか。言い換えるときは言い換え先も）
  任意：LPの例（原文の短い抜き出し）・根拠（LP:パーツ番号）・施策（空＝全施策、「／」区切り）
        ・範囲（空＝全文。例：見出し）・検査語（「／」区切り。特別な語：絵文字）
仕様：docs/07_トーン_仕様.md
"""
import os, re, sys, unicodedata

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'strategy'))

KINDS = ('取り入れる', '言い換える', '使わない')
LEVEL = {'使わない': 'NG', '言い換える': '注意'}
EMOJI = re.compile('[\U0001F000-\U0001FAFF☀-➿️]')


def _sp(v):
    return [x.strip() for x in re.split('[／/]', str(v or '')) if x.strip()]


def norm(x):
    return re.sub(r'[\s　]', '', unicodedata.normalize('NFKC', str(x))).lower()


def load(case, channel):
    """案件の strategy/add から、施策 channel で読むトーンの行。戻り値：(行のリスト, 警告のリスト)"""
    if not case:
        return [], []
    try:
        import add as ADD
    except Exception as e:
        return [], [f'strategy/add.py を読めない：{e}']
    types, rows, warn = ADD.load(case)
    warn = [w for w in warn if 'tone' in w]
    if 'tone' not in types:
        return [], warn + ['strategy/add の台帳（types.tsv）に tone がない：トーンを読まない']
    if channel not in types['tone']['channels']:
        return [], warn + [f'台帳の tone の 使う施策 に {channel} がない：トーンを読まない']
    live, _ = ADD.latest(rows)
    out = []
    for r in sorted([r for r in live if r['kind'] == 'tone'], key=lambda r: r['add_id']):
        v = r['values']
        ch = _sp(v.get('施策', ''))
        if ch and channel not in ch:
            continue
        kind = (v.get('扱い') or '').strip()
        if kind not in KINDS:
            warn.append(f"トーン {r['add_id']}：扱いは {'／'.join(KINDS)}（{kind}）。読まない"); continue
        words = _sp(v.get('検査語', ''))
        if kind == '取り入れる' and words:
            warn.append(f"トーン {r['add_id']}：取り入れるの行の検査語は使わない（言い換える・使わないの行に書く）")
        out.append({'ID': r['add_id'], '項目': v.get('項目', ''), '扱い': kind, 'トーン': v.get('トーン', ''),
                    'LPの例': v.get('LPの例', ''), '根拠': v.get('根拠', ''), '施策': '／'.join(ch) or '全施策',
                    '範囲': v.get('範囲', ''), '検査語': words if kind != '取り入れる' else [],
                    '出典': r['meta'].get('出典', ''), '追加した人': r['meta'].get('追加した人', '')})
    if not out:
        warn.append(f'{channel} で読むトーンの行がない')
    return out, warn


def hits(text, words):
    """text に含まれる検査語。絵文字は特別な語"""
    t = norm(text)
    out = []
    for w in words:
        if w == '絵文字':
            if EMOJI.search(str(text)): out.append('絵文字')
        elif norm(w) in t:
            out.append(w)
    return out


def check(texts, tone):
    """texts：[(場所, 範囲, 文)]。戻り値：[(検査, 判定, 結果)]。
    検査語のある行は 場所ごとの当たり（使わない→NG、言い換える→注意、なし→OK）。検査語のない行は「人が確認」1行。"""
    out = []
    for t in tone:
        name = f"トーン {t['ID']}（{t['項目']}・{t['扱い']}）"
        if not t['検査語']:
            out.append((name, '人が確認', t['トーン']))
            continue
        scope = _sp(t['範囲'])
        bad = []
        for where, kind, txt in texts:
            if scope and not any(s in kind for s in scope):
                continue
            h = hits(txt, t['検査語'])
            if h: bad.append(f"{where}（{'・'.join(h)}）")
        out.append((name, LEVEL[t['扱い']] if bad else 'OK', '／'.join(bad) or 'なし'))
    return out


def sheet_rows(tone):
    cols = ['ID', '項目', '扱い', 'トーン', 'LPの例', '根拠', '施策', '範囲', '検査語', '出典', '追加した人']
    return cols, [[('／'.join(t[c]) if c == '検査語' else t[c]) for c in cols] for t in tone]


# 施策ごとの本文の置き場所（設定フォルダの中）：(ファイル, IDの列, 本文の列, 場所の列)
TEXT_FILES = {
    'LINE': [('line_post_text.tsv', '本文ID', '本文', '段階'), ('line_post_ins.tsv', 'ID', '本文', '種類'), ('line_post_content.tsv', 'ID', '中身', 'コンテンツ')],
    'SEM': [('ad_text.tsv', '広告グループID', '文', '種類'), ('asset_text.tsv', '種類', '文', '範囲')],
}


def read_texts(conf, channel):
    """設定フォルダの本文を [(ID, 場所, 範囲, 本文)] で返す。範囲は検査の範囲（SEMは 見出し・説明文 など）"""
    import csv
    out = []
    for fn, idc, tc, wc in TEXT_FILES.get(channel, []):
        p = os.path.join(conf, fn)
        if not os.path.exists(p): continue
        with open(p, encoding='utf-8') as f:
            for r in csv.DictReader(f, delimiter='\t'):
                txt = (r.get(tc) or '').replace('\\n', '\n')
                if not txt.strip(): continue
                kind = (r.get('種類') or '') if channel == 'SEM' else 'メッセージ'
                if channel == 'SEM' and fn.startswith('asset'): kind = f"アセット {r.get('種類', '')}"
                out.append(((r.get(idc) or '').strip(), f"{fn}:{(r.get(wc) or '').strip()}", kind, txt))
                if channel == 'SEM' and fn.startswith('asset'):
                    for c in ('説明1', '説明2'):
                        if (r.get(c) or '').strip(): out.append(((r.get(idc) or '').strip(), f"{fn}:{c}", kind, r[c].strip()))
    return out


def _opt(a, k):
    return a[a.index(k) + 1] if k in a else None


if __name__ == '__main__':
    a = sys.argv[1:]
    if a and a[0] == 'texts' and len(a) >= 2:
        ch = _opt(a, '--channel') or 'LINE'
        ids = set(_sp((_opt(a, '--ids') or '').replace(',', '／')))
        words = _sp(_opt(a, '--grep'))
        n = 0
        for i, where, kind, txt in read_texts(a[1], ch):
            if ids and i not in ids: continue
            if words and not hits(txt, words): continue
            print(f"{i}\t{where}\t{txt.replace(chr(10), '⏎')}"); n += 1
        print(f'# {n}件', file=sys.stderr); sys.exit()
    if a and a[0] == 'impact' and len(a) >= 3:
        ch = _opt(a, '--channel') or 'LINE'
        tone, warn = load(a[1], ch)
        want = set(_sp((_opt(a, '--tn') or '').replace(',', '／')))
        words = _sp(_opt(a, '--words'))
        T = read_texts(a[2], ch)
        rows = [t for t in tone if not want or t['ID'] in want]
        if words: rows.append({'ID': '指定の語', '項目': '', '扱い': '', '検査語': words, '範囲': ''})
        for t in rows:
            if not t['検査語']:
                print(f"{t['ID']}（{t['項目']}・{t['扱い']}）：検査語なし。--words で語を指定すると当たる本文だけ出す（指定しないと全{len(T)}件が対象）"); continue
            scope = _sp(t['範囲'])
            hit = [(i, where, h) for i, where, kind, txt in T if not scope or any(x in kind for x in scope) for h in [hits(txt, t['検査語'])] if h]
            ids = list(dict.fromkeys(i for i, _, _ in hit))
            print(f"{t['ID']}（{'／'.join(t['検査語'])}）：{len(ids)}件 " + '・'.join(ids))
        for w in warn: print('警告：' + w)
        sys.exit()
    a = sys.argv[1:]
    if len(a) < 2 or a[0] != 'show':
        raise SystemExit(__doc__)
    ch = a[a.index('--channel') + 1] if '--channel' in a else 'SEM'
    tone, warn = load(a[1], ch)
    for t in tone:
        print(f"{t['ID']}\t{t['項目']}\t{t['扱い']}\t{t['トーン']}" + (f"\t検査語：{'／'.join(t['検査語'])}" if t['検査語'] else ''))
    for w in warn:
        print('警告：' + w)
