#!/usr/bin/env python3
"""規模の設定（作る量・取る量・確認の扱い）。仕様は lmkit/scale/README.md。

  python3 -I lmkit/scale.py <案件フォルダ>      ← 使う値の一覧（項目・工程・値・元・標準）を出す。設定の誤りは終了コード1

部品として：
  import scale
  scale.get(case, "経路の本数")   → 1000（数は int / float、ほかは文字）
  scale.report(case)              → [{項目, 工程, 値, 元, 標準, 説明}, …]（シートや要約に出す用）

- 案件の cases/<案件>/scale.tsv（列：項目・値）。1行目に「プリセット<TAB>標準」（速い／標準／詳細）。ほかの行はプリセットの上書き。
  ファイルがなければ「標準」。
- 既定値は lmkit/scale/<範囲>.tsv（R1〜R5。列：項目・工程・標準・速い・詳細・説明）を合わせて読む。
- 「標準」は今の動き（今の値）。標準で動かした出力は前の版と一致すること。
- 止める（ScaleError、終了コード1）：既定にない項目、プリセットの値の誤り、数の項目に数でも既定の語（上限なし・全テーマ など）でもない値、
  確認の項目に「止める／既定で進む」以外の値、同じ項目が2行、既定の表で同じ項目が2つの範囲にある。
"""
import csv, glob, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
PRESETS = ("速い", "標準", "詳細")
CONFIRM = ("止める", "既定で進む")
HEAD = ["項目", "工程", "標準", "速い", "詳細", "説明"]
NUM = re.compile(r"^[+-]?(\d+(\.\d*)?|\.\d+)$")


class ScaleError(SystemExit):
    """規模の設定の誤り（止める）。"""
    def __init__(self, msg):
        super().__init__(f"規模の設定：{msg}")


def _read(p):
    with open(p, newline="", encoding="utf-8-sig") as f:
        return [[(c or "").strip() for c in r] for r in csv.reader(f, delimiter="\t")]


def _num(v):
    v = str(v).strip().replace(",", "")
    if not NUM.match(v):
        return None
    return int(v) if re.fullmatch(r"[+-]?\d+", v) else float(v)


def defaults(folder=None):
    """既定値の表（lmkit/scale/*.tsv を合わせたもの）：{項目: {工程, 標準, 速い, 詳細, 説明, 範囲}}"""
    folder = folder or os.path.join(HERE, "scale")
    D = {}
    files = sorted(glob.glob(os.path.join(folder, "*.tsv")))
    if not files:
        raise ScaleError(f"既定値の表がない：{folder}/*.tsv")
    for p in files:
        rows = _read(p)
        if not rows or rows[0][:len(HEAD)] != HEAD:
            raise ScaleError(f"{os.path.basename(p)} の見出しが {'・'.join(HEAD)} でない")
        for i, r in enumerate(rows[1:], 2):
            if not any(r):
                continue
            d = dict(zip(HEAD, r + [""] * (len(HEAD) - len(r))))
            k = d["項目"]
            if k in D:
                raise ScaleError(f"項目「{k}」が {D[k]['範囲']} と {os.path.basename(p)} の両方にある")
            for pr in PRESETS:
                if d[pr] == "":
                    raise ScaleError(f"{os.path.basename(p)} {i}行目（{k}）：{pr} が空")
            d["範囲"] = os.path.splitext(os.path.basename(p))[0]
            d["種類"] = _kind(k, d)
            D[k] = d
    return D


def _kind(k, d):
    """確認（止める／既定で進む）・数（数か、プリセットの列にある語）・文。"""
    if k.startswith("確認:"):
        bad = [d[p] for p in PRESETS if d[p] not in CONFIRM]
        if bad:
            raise ScaleError(f"確認の項目「{k}」の値は 止める／既定で進む（{bad}）")
        return "確認"
    if any(_num(d[p]) is not None for p in PRESETS):
        return "数"
    return "文"


def _check(k, v, d, where):
    """値を検査して返す（数は int / float）。"""
    if d["種類"] == "確認":
        if v not in CONFIRM:
            raise ScaleError(f"{where}：「{k}」は 止める／既定で進む のどちらか（「{v}」）")
        return v
    if d["種類"] == "数":
        n = _num(v)
        if n is not None:
            if n < 0:
                raise ScaleError(f"{where}：「{k}」に負の数「{v}」")
            if isinstance(n, float) and all(isinstance(_num(d[p]), int) for p in PRESETS if _num(d[p]) is not None):
                raise ScaleError(f"{where}：「{k}」は整数（「{v}」）")
            return n
        words = sorted({d[p] for p in PRESETS if _num(d[p]) is None})
        if v in words:
            return v
        alt = f"数か {'／'.join(words)}" if words else "数"
        raise ScaleError(f"{where}：「{k}」は{alt}。「{v}」は数でない")
    return v


def case_conf(case):
    """案件の scale.tsv：(プリセット, {項目: 値})。ファイルがなければ (標準, {})。"""
    p = os.path.join(case, "scale.tsv")
    if not os.path.exists(p):
        return "標準", {}
    rows = [r for r in _read(p) if any(r)]
    if rows and rows[0][:2] == ["項目", "値"]:
        rows = rows[1:]
    if not rows or rows[0][0] != "プリセット":
        raise ScaleError(f"{p}：1行目は「プリセット<TAB>標準」（速い／標準／詳細）")
    pre = rows[0][1] if len(rows[0]) > 1 else ""
    if pre not in PRESETS:
        raise ScaleError(f"{p}：プリセット「{pre}」は 速い／標準／詳細 のどれか")
    over = {}
    for r in rows[1:]:
        k, v = r[0], (r[1] if len(r) > 1 else "")
        if k == "プリセット":
            raise ScaleError(f"{p}：プリセットの行が2つある")
        if k in over:
            raise ScaleError(f"{p}：項目「{k}」が2行ある")
        if v == "":
            raise ScaleError(f"{p}：項目「{k}」の値が空（上書きしないなら行を消す）")
        over[k] = v
    return pre, over


def _resolve(case):
    D = defaults()
    pre, over = case_conf(case)
    for k in over:
        if k not in D:
            raise ScaleError(f"{case}/scale.tsv：項目「{k}」は既定にない（lmkit/scale/*.tsv の項目を書く）")
    out = {}
    for k, d in D.items():
        if k in over:
            out[k] = (_check(k, over[k], d, f"{case}/scale.tsv"), "上書き")
        else:
            out[k] = (_check(k, d[pre], d, f"lmkit/scale/{d['範囲']}.tsv"), pre)
    return D, pre, out


def get(case, item):
    """項目の値（数は int / float）。項目が既定にないときは止める。"""
    D, pre, out = _resolve(case)
    if item not in out:
        raise ScaleError(f"項目「{item}」は既定にない（lmkit/scale/*.tsv）")
    return out[item][0]


def preset(case):
    return case_conf(case)[0]


def report(case):
    """使った値の一覧（シートや要約に出す用）。元＝プリセット名か「上書き」。"""
    D, pre, out = _resolve(case)
    rows = []
    for k, d in D.items():
        v, src = out[k]
        rows.append({"項目": k, "工程": d["工程"], "値": v, "元": src, "標準": _check(k, d["標準"], d, "標準"),
                     "範囲": d["範囲"], "説明": d["説明"]})
    return rows


def main():
    if len(sys.argv) != 2:
        print(__doc__.strip().splitlines()[2].strip()); sys.exit(2)
    case = sys.argv[1].rstrip("/")
    if not os.path.isdir(case):
        raise ScaleError(f"案件フォルダがない：{case}")
    rows = report(case)
    print(f"プリセット：{preset(case)}（{'scale.tsv' if os.path.exists(os.path.join(case, 'scale.tsv')) else 'scale.tsv なし'}）")
    print("項目\t工程\t値\t元\t標準")
    for r in rows:
        mark = "" if r["値"] == r["標準"] else "　※標準と違う"
        print(f"{r['項目']}\t{r['工程']}\t{r['値']}\t{r['元']}\t{r['標準']}{mark}")


if __name__ == "__main__":
    main()
