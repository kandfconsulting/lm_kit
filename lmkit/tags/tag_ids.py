#!/usr/bin/env python3
"""タグIDの表：基本DB の「KW分類表」のタグにIDを振り、<案件>/p1/tag_ids.tsv に書く（lm-search-kw-database の最後に実行）。

  python3 -I lmkit/tags/tag_ids.py <案件フォルダ> [--db p1/基本データベース_*.xlsx]

決まり
- タグID＝区分の接頭辞（悩み PN／属性・状況 AT／こだわり条件 CR／絞り込み表現 FL）＋区分内の連番2桁。番号は KW分類表に出た順。
- 追記だけ：tag_ids.tsv がすでにあれば、同じ（区分・タグ）の行はIDと追加日を変えない。新しいタグはその区分の次の番号で足す。
  判定語・例外・除いて照合・該当KW数・追加した段階・出典は今の基本DBの値に書き換える。基本DBから消えたタグの行は残し、該当KW数＝0。
- 例外・除いて照合は p1/conf/tags.tsv（あれば）から引く。
- 基本DB は既定で p1/ の最新（ファイル名の並びで最後）。
止まるとき（終了コード1）：KW分類表がない、知らない区分。
"""
import argparse, csv, datetime, glob, os, sys

import openpyxl

PREFIX = {"悩み": "PN", "属性・状況": "AT", "こだわり条件": "CR", "絞り込み表現": "FL"}
COLS = ["タグID", "区分", "タグ", "判定語", "例外", "除いて照合", "該当KW数", "追加した段階", "出典", "追加日"]


def die(msg):
    print(f"tag_ids：{msg}")
    sys.exit(1)


def sv(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def read_tsv(p):
    if not os.path.exists(p):
        return []
    with open(p, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.reader(f, delimiter="\t", quoting=csv.QUOTE_NONE))
    if not rows:
        return []
    h = [c.strip() for c in rows[0]]
    return [dict(zip(h, [c.strip() for c in r] + [""] * (len(h) - len(r)))) for r in rows[1:] if any(c.strip() for c in r)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--db")
    a = ap.parse_args()
    case = os.path.abspath(a.case)
    db = a.db or (sorted(glob.glob(os.path.join(case, "p1", "基本データベース_*.xlsx"))) or [None])[-1]
    if not db:
        die("p1/基本データベース_*.xlsx が見つからない")
    wb = openpyxl.load_workbook(db, read_only=True, data_only=True)
    if "KW分類表" not in wb.sheetnames:
        die(f"{os.path.basename(db)} に KW分類表 がない")
    it = wb["KW分類表"].iter_rows(values_only=True)
    h = [sv(c) for c in next(it)]
    kb = [dict(zip(h, [sv(c) for c in r])) for r in it if any(c is not None for c in r)]
    conf = {(r["区分"], r["タグ"]): r for r in read_tsv(os.path.join(case, "p1", "conf", "tags.tsv"))}

    out = os.path.join(case, "p1", "tag_ids.tsv")
    old = read_tsv(out)
    byname = {(r["区分"], r["タグ"]): r for r in old}
    nxt = {}
    for r in old:
        p, n = r["タグID"][:2], r["タグID"][2:]
        if n.isdigit():
            nxt[p] = max(nxt.get(p, 0), int(n))
    today = os.environ.get("LMKIT_DATE_ISO") or datetime.date.today().isoformat()
    rows = [dict(r) for r in old]
    idx = {(r["区分"], r["タグ"]): i for i, r in enumerate(rows)}
    seen = set()
    added = 0
    for r in kb:
        k = (r["区分"], r["タグ"])
        if r["区分"] not in PREFIX:
            die(f"知らない区分「{r['区分']}」（タグ「{r['タグ']}」）")
        c = conf.get(k, {})
        val = dict(区分=k[0], タグ=k[1], 判定語=r.get("判定語", ""), 例外=c.get("例外", ""), 除いて照合=c.get("除いて照合", ""),
                   該当KW数=r.get("該当KW数", ""), 追加した段階=r.get("追加した段階", ""), 出典=os.path.basename(db))
        seen.add(k)
        if k in byname:
            rows[idx[k]].update(val)
        else:
            p = PREFIX[k[0]]
            nxt[p] = nxt.get(p, 0) + 1
            rows.append(dict(val, タグID=f"{p}{nxt[p]:02d}", 追加日=today))
            idx[k] = len(rows) - 1
            added += 1
    for r in rows:
        if (r["区分"], r["タグ"]) not in seen:
            r["該当KW数"] = "0"
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter="\t", lineterminator="\n", quoting=csv.QUOTE_NONE, escapechar="\\")
        w.writerow(COLS)
        for r in rows:
            w.writerow([r.get(c, "") for c in COLS])
    gone = sum(1 for r in rows if (r["区分"], r["タグ"]) not in seen)
    print(f"出力：{out}（{len(rows)}タグ。新しく振った {added}・基本DBから消えた {gone}。基本DB＝{os.path.basename(db)}）")


if __name__ == "__main__":
    main()
