#!/usr/bin/env python3
"""工程07 LINE・遷移マップ：LINE・後段の設計シート（LINE後段_*.xlsx）から、
来訪→ポップアップ→友だち追加→診断→段階0〜6→購入の全パターンを見られる遷移マップ（単一HTML）を作る。

使い方:
  python3 -I line_map.py check <後段.xlsx>
  python3 -I line_map.py build <後段.xlsx> <出力.html> [--prev <前の後段.xlsx>]

- 入力は後段の xlsx だけ（前段の .json・選択TSV・conf は読まない）。
- --prev を付けると、ページで「前の版からの変更」と、変わったノードに「更新」が出る。
- テンプレートは同じフォルダの map_template.html。図のルールは lm_kit/docs/07_line_遷移マップ_仕様.md。
"""
import argparse, json, os, sys
from openpyxl import load_workbook

KEEP = ["概要", "ポップアップ", "流入経路", "タグ設計", "診断アンケート", "シナリオ骨格", "メッセージ",
        "差し込み吹き出し", "遷移先コンテンツ", "LPとの対応", "分岐", "計測とKPI", "確認事項"]
REQUIRED = {
    "ポップアップ": ["ポップアップID", "入口", "テーマ", "見出し（22字以内）", "サブ（70字以内）", "ボタン", "友だち追加先（流入経路）"],
    "流入経路": ["流入経路名"],
    "タグ設計": ["分類", "タグ", "付けるタイミング"],
    "診断アンケート": ["設問", "選択肢（ボタン）", "付けるタグ"],
    "シナリオ骨格": ["段階", "目的", "タイミング", "扱い"],
    "メッセージ": ["メッセージID", "段階", "入口", "テーマ", "本文（テキスト）", "ボタン", "遷移先ID", "リンク", "形式"],
    "差し込み吹き出し": ["ID", "種類", "送る条件（タグ）", "段階", "本文"],
    "遷移先コンテンツ": ["ID", "コンテンツ", "作り方", "中身（下書き）"],
    "分岐": ["分岐ID", "きっかけ", "動き", "この案件での扱い"],
}
HERE = os.path.dirname(os.path.abspath(__file__))


def read(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    out = {}
    for name in wb.sheetnames:
        if name not in KEEP:
            continue
        rows = list(wb[name].iter_rows(values_only=True))
        if not rows:
            out[name] = []
            continue
        hdr = [str(h).strip() if h is not None else "" for h in rows[0]]
        data = []
        for r in rows[1:]:
            if all(v is None or str(v).strip() == "" for v in r):
                continue
            o = {}
            for i, h in enumerate(hdr):
                if not h:
                    continue
                v = r[i] if i < len(r) else None
                if v is None:
                    v = ""
                elif isinstance(v, float) and v.is_integer():
                    v = int(v)
                elif not isinstance(v, (int, float, str)):
                    v = str(v)
                o[h] = v
            data.append(o)
        out[name] = data
    return out


def validate(d):
    miss = []
    for s, cols in REQUIRED.items():
        if s not in d:
            miss.append(f"シート「{s}」がない")
            continue
        if not d[s]:
            miss.append(f"シート「{s}」に行がない")
            continue
        lack = [c for c in cols if c not in d[s][0]]
        if lack:
            miss.append(f"シート「{s}」に列がない：{'、'.join(lack)}")
    return miss


def notes(d):
    """図の前提と合わない行（ページ上部の注意と同じ趣旨）を数える。"""
    out = []
    bad = [m.get("メッセージID") for m in d["メッセージ"]
           if str(m.get("段階", "")) not in ("", "0") and m.get("入口") not in ("全入口", "")]
    if bad:
        out.append(f"段階1以降で入口が「全入口」以外のメッセージ {len(bad)}本（{'、'.join(map(str, bad[:5]))}…）")
    conf = [r for r in d.get("確認事項", []) if r]
    if conf:
        out.append(f"確認事項 {len(conf)}行（ページで「要対応」として出る）")
    return out


def summary(d):
    sc = d["シナリオ骨格"]
    sent = [str(r.get("段階")) for r in sc if "配信" in str(r.get("扱い", ""))]
    lanes = [r for r in d["タグ設計"] if r.get("分類") == "テーマ"]
    return (f"ポップアップ {len(d['ポップアップ'])}／テーマのレーン {len(lanes)}／配信する段階 {'・'.join(sent)}"
            f"／メッセージ {len(d['メッセージ'])}／差し込み {len(d['差し込み吹き出し'])}／遷移先 {len(d['遷移先コンテンツ'])}")


def load_checked(path):
    d = read(path)
    miss = validate(d)
    if miss:
        print(f"{os.path.basename(path)}：設計シートの形式が足りません（NG）\n  " + "\n  ".join(miss), file=sys.stderr)
        sys.exit(1)
    return d


def cmd_check(a):
    d = load_checked(a.xlsx)
    print(f"OK：{os.path.basename(a.xlsx)}")
    print("  " + summary(d))
    for n in notes(d):
        print("  注意：" + n)


def cmd_build(a):
    cur = load_checked(a.xlsx)
    prev = load_checked(a.prev) if a.prev else None
    t = open(a.template, encoding="utf-8").read()
    for k in ("__DATA__", "__PREV__", "__NAME__", "__PREVNAME__"):
        if k not in t:
            sys.exit(f"テンプレートに {k} がない：{a.template}")
    dump = lambda o: json.dumps(o, ensure_ascii=False).replace("</", "<\\/")
    html = (t.replace("__DATA__", dump(cur))
             .replace("__PREV__", dump(prev) if prev else "null")
             .replace("__NAME__", dump(os.path.basename(a.xlsx)))
             .replace("__PREVNAME__", dump(os.path.basename(a.prev)) if a.prev else '""'))
    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    open(a.out, "w", encoding="utf-8").write(html)
    print(f"作成しました：{a.out}（{len(html) // 1024} KB）")
    print("  " + summary(cur))
    if prev:
        print(f"  前の版：{os.path.basename(a.prev)}（変更はページ上部に出る）")
    for n in notes(cur):
        print("  注意：" + n)


def main():
    ap = argparse.ArgumentParser(description="LINE・遷移マップ（後段の設計シート → 単一HTML）")
    sp = ap.add_subparsers(dest="cmd", required=True)
    c = sp.add_parser("check", help="後段の xlsx が読めるかだけ確かめる")
    c.add_argument("xlsx")
    c.set_defaults(fn=cmd_check)
    b = sp.add_parser("build", help="遷移マップ HTML を作る")
    b.add_argument("xlsx")
    b.add_argument("out")
    b.add_argument("--prev", help="前の版の後段 xlsx（変更を表示する）")
    b.add_argument("--template", default=os.path.join(HERE, "map_template.html"))
    b.set_defaults(fn=cmd_build)
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
