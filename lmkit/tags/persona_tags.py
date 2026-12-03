#!/usr/bin/env python3
"""ペルソナCEPのタグID（lm-persona-cep の最後）：ペルソナCEP（p2）から theme・seg・crit の表を作り、タグID（p1/tag_ids.tsv）を付ける。
共通ブリーフ・照合は使わない。lmkit/attrs.py は書き換えず、部品（_cell・new_name）だけ使う。

  python3 -I lmkit/tags/persona_tags.py <案件フォルダ> [--pcep p2/ペルソナCEP_*.xlsx] [--tags p1/tag_ids.tsv]

出力：<案件>/p2/tags/theme_tag_YYYYMMDD.tsv・seg_tag_….tsv・crit_tag_….tsv（同じ日の2本目以降は b, c …）。
列の決まり：lmkit/tags/persona_tags_schema.tsv。
- タグ名 → タグID は p1/tag_ids.tsv の「タグ」と完全一致（「絞り込み：」＋名前は区分＝絞り込み表現）。
  一覧の区切り（テーマの含むタグ「／」、セグメントの条件「・」）は、タグ名に区切りの字が入る（例：申請・手続き）ので、
  知っているタグ名の最長一致で切る。切れない文字が残る・名前が2つのIDに当たるときは止める（終了コード1）。
- テーマの含むタグが「全般」（カテゴリ全般）はタグなし（タグの付け方＝タグなし）。
- 検査：案件の attrs/ に共通ブリーフが書いた theme_p2・seg_p2・crit_p2 があれば、同じ列の値が一致するかを出す（違いは警告）。
- 日付は LMKIT_DATE（なければ今日）。
"""
import argparse, csv, glob, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import attrs  # noqa: E402  lmkit/attrs.py（読むだけ）
import openpyxl  # noqa: E402

KEYS = {"theme": "theme_id", "seg": "セグメントID", "crit": "区分ID"}
SEP = "・"


def die(msg):
    raise SystemExit(f"persona_tags：{msg}")


def read_tsv(p):
    with open(p, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.reader(f, delimiter="\t"))
    h = rows[0]
    return [dict(zip(h, r + [""] * (len(h) - len(r)))) for r in rows[1:] if any(r)]


def schema():
    rows = read_tsv(os.path.join(HERE, "persona_tags_schema.tsv"))
    S = {}
    for r in rows:
        S.setdefault(r["表"], []).append(r["列"])
    return S


def sheet(wb, name):
    if name not in wb.sheetnames:
        die(f"ペルソナCEPにシート「{name}」がない")
    rows = list(wb[name].iter_rows(values_only=True))
    h = [str(c) if c is not None else "" for c in rows[0]]
    return [dict(zip(h, r)) for r in rows[1:] if any(c is not None for c in r)]


def s(v):
    return attrs._plain(v).strip()


# ---------------------------------------------------------------- タグ
class Tags:
    def __init__(self, path):
        self.rows = read_tsv(path)
        self.by_name = {}
        for r in self.rows:
            self.by_name.setdefault(r["タグ"], []).append(r)
        self.names = sorted(self.by_name, key=len, reverse=True)

    def id_of(self, name, ctx):
        kubun = None
        if name.startswith("絞り込み："):
            name, kubun = name[len("絞り込み："):], "絞り込み表現"
        hit = [r for r in self.by_name.get(name, []) if kubun is None or r["区分"] == kubun]
        if not hit:
            die(f"{ctx}：タグ「{name}」が tag_ids.tsv にない（タグIDの表に行を足してから再実行）")
        if len(hit) > 1:
            die(f"{ctx}：タグ「{name}」が {[r['タグID'] for r in hit]} の2つ以上に当たる（どれを使うか tag_ids.tsv で決める）")
        return hit[0]["タグID"]

    def split(self, text, seps, ctx):
        """区切りの字を含むタグ名もあるので、知っている名前の最長一致で切る。"""
        out, i, t = [], 0, s(text)
        while i < len(t):
            if t[i] in seps or t[i] == " ":
                i += 1
                continue
            for n in self.names + ["絞り込み：" + n for n in self.names]:
                if t.startswith(n, i) and (i + len(n) == len(t) or t[i + len(n)] in seps):
                    out.append(n); i += len(n); break
            else:
                die(f"{ctx}：「{t[i:]}」をタグ名に切れない")
        return out


# ---------------------------------------------------------------- 作る
def build(pcep, tags):
    wb = openpyxl.load_workbook(pcep, read_only=True, data_only=True)
    ts = {s(r["ID"]): r for r in sheet(wb, "テーマ×セグメント")}
    inc = {s(r["ID"]): s(r["含むタグ"]) for r in sheet(wb, "CEP")}
    inc.update({s(r["ID"]): s(r["含むタグ"]) for r in sheet(wb, "選び方・手段の入口")})
    theme = []
    for tid, r in ts.items():
        if tid not in inc:
            die(f"テーマ {tid} が CEP・選び方・手段の入口のシートにない")
        if inc[tid] in ("全般", ""):
            ids, how = [], "タグなし"
        else:
            names = tags.split(inc[tid], "／", f"テーマ {tid}")
            ids, how = [tags.id_of(n, f"テーマ {tid}") for n in names], "タグ名の一致"
        theme.append({"theme_id": tid, "テーマ名": s(r["名前"]), "テーマの種類": s(r["種別"]), "規模": s(r["規模"]),
                      "主なセグメント": s(r["主なセグメント"]), "主なタイプ": s(r["主なタイプ"]),
                      "含むタグ": inc[tid], "タグID": SEP.join(ids), "タグの付け方": how})
    missing = set(inc) - set(ts)
    if missing:
        die(f"テーマ×セグメントにないテーマ {sorted(missing)}")

    attr = {s(r["セグメント"]): s(r["属性"]) for r in sheet(wb, "購買セグメント")}
    seg = []
    for sh in ("購買セグメント一覧", "選び方のタイプ"):
        for r in sheet(wb, sh):
            sid = s(r["セグメントID"])
            row = {c: s(r[c]) for c in ["層", "名前", "必須の条件", "優先の条件", "規模の割合", "下限未満", "人物像"]}
            row["セグメントID"] = sid
            for c in ("必須の条件", "優先の条件"):
                row[c + "ID"] = SEP.join(tags.id_of(n, f"{sid} {c}") for n in tags.split(row[c], SEP, f"{sid} {c}"))
            names = [re.sub(r"\s+[\d,]+$", "", a).strip() for a in attr.get(sid, "").split(" / ") if a.strip()]
            row["属性"] = attr.get(sid, "")
            row["属性のタグID"] = SEP.join(tags.id_of(n, f"{sid} 属性") for n in names)
            seg.append(row)

    crit = []
    for r in sheet(wb, "条件の区分_テーマ"):
        cid = s(r["区分ID"])
        row = {c: s(r[c]) for c in ["theme_id", "条件の言葉", "セグメント", "区分", "確度", "根拠"]}
        row["区分ID"] = cid
        row["タグID"] = tags.id_of(row["条件の言葉"], f"区分 {cid}")
        if row["theme_id"] not in ts:
            die(f"区分 {cid} のテーマ {row['theme_id']} がテーマ×セグメントにない")
        crit.append(row)
    return {"theme": theme, "seg": seg, "crit": crit}


def write(case, table, rows, S):
    key, cols = KEYS[table], [c for c in S[table] if c != KEYS[table]]
    ids = [r[key] for r in rows]
    if len(set(ids)) != len(ids) or "" in ids:
        die(f"{table}：{key} が空か重なる")
    folder = os.path.join(case, "p2", "tags")
    os.makedirs(folder, exist_ok=True)
    p = attrs.new_name(folder, f"{table}_tag")
    with open(p, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter="\t", lineterminator="\n")
        w.writerow([key] + cols)
        for r in rows:
            w.writerow([attrs._cell(r.get(c, "")) for c in [key] + cols])
    return p


def compare(case, out):
    """共通ブリーフが書いた attrs/*_p2 と、同じ列の値を比べる（あれば）。"""
    msgs = []
    for table, rows in out.items():
        ps = sorted(glob.glob(os.path.join(case, "attrs", f"{table}_p2_*.tsv")))
        if not ps:
            continue
        old = {r[KEYS[table]]: r for r in read_tsv(ps[-1])}
        new = {r[KEYS[table]]: r for r in rows}
        if set(old) != set(new):
            msgs.append(f"警告 {table}：IDの違い（p2だけ {sorted(set(old) - set(new))}／タグ付きだけ {sorted(set(new) - set(old))}）")
        diff = [(k, c) for k in set(old) & set(new) for c in old[k] if c in new[k] and attrs._cell(new[k][c]) != old[k][c]]
        msgs.append(f"{table}：{os.path.basename(ps[-1])} と同じ列 {'一致' if not diff else '違い ' + str(sorted(diff)[:10])}")
    return msgs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--pcep")
    ap.add_argument("--tags")
    a = ap.parse_args()
    pcep = a.pcep or (sorted(glob.glob(os.path.join(a.case, "p2", "ペルソナCEP_*.xlsx"))) or [None])[-1]
    tagp = a.tags or os.path.join(a.case, "p1", "tag_ids.tsv")
    if not pcep or not os.path.exists(pcep):
        die("ペルソナCEP（p2/ペルソナCEP_*.xlsx）がない")
    if not os.path.exists(tagp):
        die("タグIDの表（p1/tag_ids.tsv）がない。lm-search-kw-database の tags/tag_ids.py を先に")
    tags, S = Tags(tagp), schema()
    out = build(pcep, tags)
    print(f"入力：{os.path.basename(pcep)}／{os.path.basename(tagp)}（{len(tags.rows)}タグ）")
    for t in ("theme", "seg", "crit"):
        print(f"出力：{write(a.case, t, out[t], S)}（{len(out[t])}行）")
    used = {i for t in out.values() for r in t for c in ("タグID", "必須の条件ID", "優先の条件ID", "属性のタグID") for i in r.get(c, "").split(SEP) if i}
    print("タグなしのテーマ：" + ("、".join(r["theme_id"] for r in out["theme"] if r["タグの付け方"] == "タグなし") or "なし"))
    print("どこにも出ないタグ：" + ("、".join(f"{r['タグID']} {r['タグ']}" for r in tags.rows if r["タグID"] not in used) or "なし"))
    for m in compare(a.case, out):
        print(m)


if __name__ == "__main__":
    main()
