# 工程07 共通：情報の充足判定（施策ごとのスキルが使う部品。SEM以外の07も同じ部品を使う）
# 使い方（施策のスクリプトから）:
#   sys.path.insert(0, <lmkit/channel>); import gap
#   rows = gap.evaluate(units, ITEMS)   # units: [{'ID':..., ...}]、ITEMS: [{'項目','取得元','ないときの分類','判定':関数(unit)->(状態, 内容)}]
#   gap.summary(rows) / gap.requests(rows)
# 状態：充足／不足／保留／見送り。不足のときは「ないときの分類」（4分類）を付ける。
import pandas as pd

CATS = ['調査で取得可能', '事業者の保有情報が必要', '実行しないと分からない', '対応する価値が低い・実現困難']
STATES = ['充足', '不足', '保留', '見送り']


def evaluate(units, items, id_col='ID'):
    """units×items の判定表（1行＝1単位×1項目）。判定関数は (状態, 内容) か (状態, 内容, 分類) を返す。"""
    out = []
    for u in units:
        for it in items:
            r = it['判定'](u)
            st, detail = r[0], r[1]
            cat = r[2] if len(r) > 2 else (it['ないときの分類'] if st == '不足' else '')
            if st == '見送り' and not cat:
                cat = CATS[3]
            if st not in STATES:
                raise ValueError(f'状態が不正: {st}')
            if cat and cat not in CATS:
                raise ValueError(f'分類が不正: {cat}')
            out.append({id_col: u[id_col], '項目': it['項目'], '取得元': it['取得元'], '状態': st, '分類': cat, '内容': detail})
    return pd.DataFrame(out, columns=[id_col, '項目', '取得元', '状態', '分類', '内容'])


def summary(df):
    """項目×状態・分類の件数。"""
    if df.empty:
        return pd.DataFrame(columns=['項目', '取得元'] + STATES + CATS)
    a = df.pivot_table(index=['項目', '取得元'], columns='状態', values=df.columns[0], aggfunc='count', fill_value=0)
    b = df[df['分類'] != ''].pivot_table(index=['項目', '取得元'], columns='分類', values=df.columns[0], aggfunc='count', fill_value=0)
    s = a.join(b, how='left').fillna(0).astype(int)
    for c in STATES + CATS:
        if c not in s.columns:
            s[c] = 0
    order = list(dict.fromkeys(df['項目']))
    s = s.reset_index()
    s['_o'] = s['項目'].map({k: i for i, k in enumerate(order)})
    return s.sort_values('_o')[['項目', '取得元'] + STATES + CATS]


def by_category(df, cat):
    return df[df['分類'] == cat]
