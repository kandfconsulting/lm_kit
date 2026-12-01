#!/usr/bin/env python3
"""属性表：条件・テーマなどに足す項目を、工程ごとのExcelに通さず案件フォルダの attrs/ で渡す。下流は ID で引く。
契約：lm-cases の work/方針監査_改訂2/契約.md の「1. 属性表」。列の決まりは lmkit/attrs_schema/R1〜R5.tsv（合わせて読む）。

  python3 -I lmkit/attrs.py <案件フォルダ>      ← 読む属性表（表×工程ごとの最新）と件数を出す。誤りは終了コード1

部品として：
  import attrs
  attrs.write(case, "cond", "p3", rows)    → cases/<案件>/attrs/cond_p3_YYYYMMDD.tsv（同じ日の2本目以降は b, c …）
  A = attrs.load(case)                      → {表: {ID: {列: 値}}}（表×工程ごとに最新の1本）
  attrs.get(A, "cond", "S01_K1", "基本フローの分類")   → 値（なければ schema の「空のとき」の値）
  attrs.overlay(df, A, "cond", "条件ID", {"基本フローの分類": "基本フローの分類"})   ← 読み手が Excel の表を属性表の値で置き換える

- 文字コード UTF-8、タブ区切り、1行目が見出し（キーの列が先頭）。空欄は「値なし」。古いファイルは消さない。
- 止める（AttrsError、終了コード1）：write で必須の列がない・schema にない列がある・キーが空か重なる、
  load で同じ表の同じ列を2つの工程が作っている、ファイルの列が schema でその工程の列でない、get で schema にない列。
- 日付は LMKIT_DATE（なければ今日）。
"""
import csv, datetime, glob, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
SCHEMA_HEAD = ["表", "列", "作る工程", "版", "値の形", "空のとき", "説明"]
KEYS = {"theme": "theme_id", "cond": "条件ID", "crit": "区分ID", "seg": "セグメントID", "opp": "施策機会ID"}
NAME = re.compile(r"^([a-z]+)_([a-z0-9]+)_(\d{8})([b-z]?)\.tsv$")


class AttrsError(SystemExit):
    def __init__(self, msg):
        super().__init__(f"属性表：{msg}")


def _read(p):
    with open(p, newline="", encoding="utf-8-sig") as f:
        return [[(c or "").strip() for c in r] for r in csv.reader(f, delimiter="\t")]


# ---------------------------------------------------------------- schema
def schema(folder=None):
    """{(表, 列): {作る工程, 版, 値の形, 空のとき, 説明, 範囲}}"""
    folder = folder or os.path.join(HERE, "attrs_schema")
    S = {}
    for p in sorted(glob.glob(os.path.join(folder, "*.tsv"))):
        rows = _read(p)
        if not rows or rows[0][:len(SCHEMA_HEAD)] != SCHEMA_HEAD:
            raise AttrsError(f"{os.path.basename(p)} の見出しが {'・'.join(SCHEMA_HEAD)} でない")
        for r in rows[1:]:
            if not any(r):
                continue
            d = dict(zip(SCHEMA_HEAD, r + [""] * (len(SCHEMA_HEAD) - len(r))))
            k = (d["表"], d["列"])
            if d["表"] not in KEYS:
                raise AttrsError(f"{os.path.basename(p)}：表「{d['表']}」は {'／'.join(KEYS)} のどれか")
            if k in S:
                raise AttrsError(f"{d['表']} の列「{d['列']}」が {S[k]['範囲']} と {os.path.basename(p)} の両方にある")
            d["範囲"] = os.path.splitext(os.path.basename(p))[0]
            S[k] = d
    if not S:
        raise AttrsError(f"schema がない：{folder}/*.tsv")
    return S


def empty_value(S, table, col):
    """schema の「空のとき」：「空」は ''。「区分＝不明」のように 列＝値 で書いた行は値の部分。"""
    v = S[(table, col)]["空のとき"]
    if v in ("", "空") or v.startswith("空（"):
        return ""
    m = re.match(rf"^{re.escape(col)}＝(.+)$", v)
    return m.group(1) if m else v


# ---------------------------------------------------------------- 書く
def today():
    return os.environ.get("LMKIT_DATE") or datetime.date.today().strftime("%Y%m%d")


def new_name(folder, stem, date=None):
    """<stem>_YYYYMMDD.tsv が既にあれば、いちばん後ろの次の b, c … を付ける（strategy/layers.py の new_name と同じ決まり）。"""
    date = date or today()
    sufs = [""] + [chr(c) for c in range(ord("b"), ord("z") + 1)]
    used = [i for i, s in enumerate(sufs) if os.path.exists(os.path.join(folder, f"{stem}_{date}{s}.tsv"))]
    i = (max(used) + 1) if used else 0
    if i >= len(sufs):
        raise AttrsError(f"{stem}_{date} の名前が尽きた")
    return os.path.join(folder, f"{stem}_{date}{sufs[i]}.tsv")


def _plain(v):
    """値を文字に（None・NaN は ''、整数の float は整数の文字）。"""
    if v is None:
        return ""
    if isinstance(v, float):
        if v != v:
            return ""
        if v.is_integer():
            return str(int(v))
    return str(v)


def _cell(v):
    """ファイルに書く形（タブと改行は1行に収める。改行は \\n の2文字で書き、load で戻す）。"""
    return _plain(v).replace("\t", " ").replace("\r\n", "\n").replace("\n", "\\n")


def write(case, table, proc, rows):
    """rows：辞書の並び（キーの列と、schema でこの表×工程の列）。書いたファイルの場所を返す。"""
    S = schema()
    if table not in KEYS:
        raise AttrsError(f"表「{table}」は {'／'.join(KEYS)} のどれか")
    key = KEYS[table]
    cols = [c for (t, c), d in S.items() if t == table and d["作る工程"] == proc]
    if not cols:
        raise AttrsError(f"schema に {table} × {proc} の列がない")
    have = set().union(*[set(r) for r in rows]) if rows else set()
    miss = [c for c in [key] + cols if c not in have]
    if miss:
        raise AttrsError(f"{table}_{proc}：必須の列がない {miss}")
    extra = [c for c in have if c != key and c not in cols]
    if extra:
        raise AttrsError(f"{table}_{proc}：schema でこの工程の列でない {sorted(extra)}（列を足すときは attrs_schema に行を足す）")
    ids = [_cell(r[key]) for r in rows]
    if any(i == "" for i in ids):
        raise AttrsError(f"{table}_{proc}：{key} が空の行がある")
    dup = sorted({i for i in ids if ids.count(i) > 1})
    if dup:
        raise AttrsError(f"{table}_{proc}：{key} が重なる {dup[:5]}")
    folder = os.path.join(case, "attrs")
    os.makedirs(folder, exist_ok=True)
    p = new_name(folder, f"{table}_{proc}")
    with open(p, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter="\t", lineterminator="\n", quoting=csv.QUOTE_MINIMAL)
        w.writerow([key] + cols)
        for r in rows:
            w.writerow([_cell(r.get(c)) for c in [key] + cols])
    return p


# ---------------------------------------------------------------- 読む
class Attrs(dict):
    """{表: {ID: {列: 値}}}。schema と、読んだファイル（表×工程 → 場所）を持つ。"""
    def __init__(self, S):
        super().__init__(); self.schema = S; self.files = {}


def latest_files(case):
    """表×工程ごとの最新の1本：{(表, 工程): 場所}"""
    best = {}
    for p in glob.glob(os.path.join(case, "attrs", "*.tsv")):
        m = NAME.match(os.path.basename(p))
        if not m:
            continue
        k, key = (m.group(1), m.group(2)), (m.group(3), m.group(4))
        if k not in best or key > best[k][0]:
            best[k] = (key, p)
    return {k: v[1] for k, v in sorted(best.items())}


def has(case):
    return bool(case) and bool(latest_files(case))


def load(case):
    S = schema()
    A = Attrs(S)
    owner = {}   # (表, 列) → 工程
    for (table, proc), p in latest_files(case).items():
        if table not in KEYS:
            raise AttrsError(f"{os.path.basename(p)}：表「{table}」は {'／'.join(KEYS)} のどれか")
        rows = _read(p)
        if not rows:
            continue
        head, key = rows[0], KEYS[table]
        if head[0] != key:
            raise AttrsError(f"{os.path.basename(p)}：先頭の列が {key} でない")
        for c in head[1:]:
            if (table, c) in owner and owner[(table, c)] != proc:
                raise AttrsError(f"{table} の列「{c}」を2つの工程（{owner[(table, c)]}・{proc}）が作っている")
            d = S.get((table, c))
            if d is None:
                raise AttrsError(f"{os.path.basename(p)}：列「{c}」は schema にない")
            if d["作る工程"] != proc:
                raise AttrsError(f"{os.path.basename(p)}：列「{c}」を作る工程は {d['作る工程']}（ファイルは {proc}）")
            owner[(table, c)] = proc
        T = A.setdefault(table, {})
        for r in rows[1:]:
            if not any(r):
                continue
            r = r + [""] * (len(head) - len(r))
            rec = T.setdefault(r[0], {})
            for c, v in zip(head[1:], r[1:]):
                rec[c] = v.replace("\\n", "\n")
        A.files[(table, proc)] = p
    return A


def get(A, table, rid, col):
    S = A.schema
    if (table, col) not in S:
        raise AttrsError(f"{table} の列「{col}」は schema にない")
    rec = A.get(table, {}).get(str(rid))
    if rec is None or col not in rec or rec[col] == "":
        return empty_value(S, table, col)
    return rec[col]


def _norm(v):
    return _plain(v)


def _typed(v, form):
    if form.startswith("数") and v != "":
        try:
            f = float(v)
            return int(f) if f.is_integer() else f
        except ValueError:
            return v
    return v


def overlay(df, A, table, key_col, cols):
    """df（Excelから読んだ表）の列を、属性表の値で置き換える。cols：{属性表の列: df の列}。
    属性表にない ID・列は Excel の値のまま。値が同じセルは触らない（型を変えない）。変えたセルの数を返す。"""
    T = A.get(table, {}) if A else {}
    if not T or df is None or key_col not in df.columns:
        return 0
    n = 0
    for col, dcol in cols.items():
        form = A.schema.get((table, col), {}).get("値の形", "")
        if dcol not in df.columns:
            continue
        for i, rid in df[key_col].items():
            rec = T.get(_norm(rid))
            if rec is None or col not in rec:
                continue
            v = rec[col]
            if _norm(df.at[i, dcol]) != v:
                if df[dcol].dtype != object:
                    df[dcol] = df[dcol].astype(object)
                df.at[i, dcol] = _typed(v, form)
                n += 1
    return n


def v2_active(A):
    """版2の働きを入れるか（2026-12-01 波4のあとユーザー判断）。次のどれかがあるときだけ True：
    区分がわかる条件（cond の区分が不明以外）／下限未満でない SEG00 以外の購買セグメント／下限未満でない選び方のタイプ／主軸の条件（opp）。
    下限未満のセグメント・タイプだけなら、施策の側で使うかを選ぶ印なので版2にしない。"""
    if not A:
        return False
    if any((r.get("区分") or "不明") != "不明" for r in A.get("cond", {}).values()):
        return True
    for k, r in A.get("seg", {}).items():
        if r.get("下限未満") == "○":
            continue
        if r.get("層") == "タイプ" or (r.get("層") == "セグメント" and k != "SEG00"):
            return True
    return any(r.get("主軸の条件") for r in A.get("opp", {}).values())


def case_of(*paths):
    """案件フォルダ：pN/（p1〜p9）か ch/ の下のファイルなら、その1つ上。わからなければ None。"""
    for p in paths:
        if not p:
            continue
        d = os.path.dirname(os.path.abspath(p))
        while d and d != os.path.dirname(d):
            b = os.path.basename(d)
            if re.fullmatch(r"p\d", b) or b in ("ch", "strategy"):
                return os.path.dirname(d)
            d = os.path.dirname(d)
    return None


def main():
    if len(sys.argv) != 2:
        print(__doc__.strip().splitlines()[3].strip()); sys.exit(2)
    case = sys.argv[1].rstrip("/")
    A = load(case)
    if not A.files:
        print("属性表なし（attrs/ に表×工程のファイルがない）"); return
    for (table, proc), p in A.files.items():
        cols = [c for (t, c), d in A.schema.items() if t == table and d["作る工程"] == proc]
        print(f"{table} × {proc}：{os.path.relpath(p, case)}（{len(A.get(table, {}))}件。列 {'・'.join(cols)}）")


if __name__ == "__main__":
    main()
