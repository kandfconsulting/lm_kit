#!/usr/bin/env python3
"""X3 事業者側のタグ：事業者側DB（p3）のパーツと仕様に、タグID（x/tag_ids.tsv）と共通の条件の固定ID（common_ids.tsv）を付ける。
実験（3つのDBを基盤にする工程）。照合（lm-usp-match）・共通ブリーフは使わない。既存のスクリプトは書き換えず、
判定語の照合は lmkit/kw_db/kwdb.py の部品（Term・norm・key）をそのまま使う（基本DBと同じ当て方）。

  python3 -I lmkit/base3/biz_tags_x.py <案件フォルダ> [--biz p3/事業者側DB_*.xlsx] [--tags x/tag_ids.tsv]

付け方（進捗.md の決まり ①〜④）
 ① 判定語：パーツ（見出し・要点・辞書にない言葉）と仕様（値・短い原文）に、タグの判定語を当てる（機械＝事実）。
    「除いて照合」の語は取り除いてから当て、「例外」の語があれば当てない（基本DBと同じ）。
    事業者側の追加判定語（x/conf/biz_words.tsv。列：タグID・種類（判定語／除いて照合）・語・状態・根拠）は 状態＝確定 の行だけ使う
    （判定語は基本DBの判定語で当たらないときに当てる、除いて照合は基本DBの「除いて照合」に足す。案は「候補」として数だけ出す）。
    基本DB（tag_ids.tsv）の判定語は書き換えない。
 ② 寄せる・外す：x/conf/biz_judge.tsv の行で、判定語が当たらなかったタグを足す（付け方＝寄せた）、
    当たったが誤り（言葉は同じだが別の意味）を外す（採否＝外す）、どのタグにも当たらない内容を「条件外」にする。
    新しいタグは タグID を空、新タグ候補 に名前を書く（候補として出すだけ。tag_ids.tsv には足さない）。
 ③ 応えるか：biz_judge.tsv の 応えるか（応える／応えない／触れているだけ）。書いていない行は「未判定」。
 ④ 人が確定：biz_judge.tsv・biz_words.tsv の 状態 を「確定」にして再実行する。出力の 状態 は判定の行の状態をそのまま写す
    （判定の行がない機械の一致は、採否・応えるかが決まっていないので 状態＝案）。

出力：<案件>/x/biz_tags_YYYYMMDD.tsv（同じ日の2本目以降は b, c …）と、検査 x/biz_tags_検査_YYYYMMDD.md。
日付は LMKIT_DATE（なければ今日）。止まるとき（終了コード1）：判定の行が知らない対象ID・タグIDを指す、値が決まりの外。
"""
import argparse, csv, datetime, glob, os, re, sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "kw_db"))
import kwdb  # noqa: E402  lmkit/kw_db/kwdb.py（読むだけ。Term・norm・key・split_terms）
import openpyxl  # noqa: E402

ANSWER = ("応える", "応えない", "触れているだけ")
TAKE = ("採る", "外す")
STATE = ("案", "確定", "取消")
OUTSIDE = "条件外"
COLS = ["対象ID", "種類", "LP_ID", "商品ID", "ブランド", "位置", "内容", "タグID", "区分", "タグ",
        "付け方", "当たった語", "採否", "応えるか", "種別", "状態", "根拠", "新タグ候補", "参考_テーマID"]


def die(msg):
    print(f"biz_tags_x：{msg}")
    sys.exit(1)


def read_tsv(p, opt=False):
    if not os.path.exists(p):
        if opt:
            return []
        die(f"{p} がない")
    with open(p, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.reader(f, delimiter="\t", quoting=csv.QUOTE_NONE))
    if not rows:
        return []
    h = [c.strip() for c in rows[0]]
    return [dict(zip(h, [c.strip() for c in r] + [""] * (len(h) - len(r)))) for r in rows[1:] if any(c.strip() for c in r)]


def sv(v):
    return "" if v is None else str(v).strip()


def sheet(wb, name):
    if name not in wb.sheetnames:
        die(f"事業者側DBにシート「{name}」がない")
    rows = list(wb[name].iter_rows(values_only=True))
    h = [sv(c) for c in rows[0]]
    return [dict(zip(h, [sv(c) for c in r])) for r in rows[1:] if any(c is not None for c in r)]


def latest(case, pat):
    fs = sorted(glob.glob(os.path.join(case, pat)))
    if not fs:
        die(f"{pat} が見つからない")
    return fs[-1]


def out_path(case, stem, ext):
    d = os.environ.get("LMKIT_DATE") or datetime.date.today().strftime("%Y%m%d")
    for suf in [""] + list("bcdefghij"):
        p = os.path.join(case, "x", f"{stem}_{d}{suf}.{ext}")
        if not os.path.exists(p):
            return p
    die("同じ日の出力が多すぎる")


# ---------------------------------------------------------------- 対象（パーツ・仕様）
def targets(wb):
    brand = {}
    for r in sheet(wb, "LP一覧"):
        brand[r["LP_ID"]] = re.sub(r"（.*?）", "", r["ブランド"])
    pid2lp = {}
    out = []
    for r in sheet(wb, "メッセージ_LPパーツ"):
        tid = f"{r['LP_ID']}-{int(float(r['no'])):02d}"
        pid2lp[r["商品ID"]] = r["LP_ID"]
        text = "／".join(x for x in [r["見出し"], r["要点"], r["辞書にない言葉"]] if x)
        out.append(dict(対象ID=tid, 種類="パーツ", LP_ID=r["LP_ID"], 商品ID=r["商品ID"], ブランド=brand.get(r["LP_ID"], ""),
                        位置=r["パーツ種別"], 内容=f"{r['見出し']}｜{r['要点']}", text=text, テーマ=r["テーマID"]))
    for r in sheet(wb, "特徴"):
        tid = f"{r['対象ID']}-{r['項目ID']}"
        lp = pid2lp.get(r["対象ID"], "")
        text = "／".join(x for x in [r["値"], r["短い原文"]] if x)
        out.append(dict(対象ID=tid, 種類="仕様", LP_ID=lp, 商品ID=r["対象ID"], ブランド=brand.get(lp, ""),
                        位置=f"{r['項目ID']} {r['項目名']}", 内容=r["値"], text=text, テーマ=""))
    ids = [t["対象ID"] for t in out]
    if len(ids) != len(set(ids)):
        die("対象IDが重なる（事業者側DBの LP_ID・no／対象ID・項目ID を確かめる）")
    return out


# ---------------------------------------------------------------- タグ
def load_tags(tag_path):
    T = []
    for src, rows in [("tag_ids", read_tsv(tag_path)), ("common", read_tsv(os.path.join(HERE, "common_ids.tsv")))]:
        for r in rows:
            T.append(dict(id=r["タグID"], 区分=r["区分"], タグ=r["タグ"], 語=kwdb.terms(r["判定語"]),
                          例外=kwdb.terms(r.get("例外", "")), 除く=kwdb.terms(r.get("除いて照合", "")), 追加=[]))
    ids = [t["id"] for t in T]
    if len(ids) != len(set(ids)):
        die("タグIDが重なる（tag_ids.tsv と common_ids.tsv）")
    return T


def hit(T, text, words):
    x = kwdb.norm(text)
    for t in T["除く"]:
        for p in t.pats:
            x = p.sub(" ", x)
    x = kwdb.norm(x)
    k = kwdb.key(x)
    if T["例外"] and kwdb.first_hit(T["例外"], x, k):
        return None
    return kwdb.first_hit(words, x, k)


# ---------------------------------------------------------------- 本体
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--biz")
    ap.add_argument("--tags")
    a = ap.parse_args()
    case = os.path.abspath(a.case)
    biz = a.biz or latest(case, "p3/事業者側DB_*.xlsx")
    tag_path = a.tags or os.path.join(case, "x", "tag_ids.tsv")
    wb = openpyxl.load_workbook(biz, read_only=True, data_only=True)
    TG = targets(wb)
    T = load_tags(tag_path)
    Tby = {t["id"]: t for t in T}
    tby = {t["対象ID"]: t for t in TG}

    # 事業者側の追加判定語
    words = read_tsv(os.path.join(case, "x", "conf", "biz_words.tsv"), opt=True)
    n_word_cand = 0
    for w in words:
        if w["タグID"] not in Tby:
            die(f"biz_words.tsv：知らないタグID「{w['タグID']}」")
        if w["状態"] not in STATE:
            die(f"biz_words.tsv：状態「{w['状態']}」は {'／'.join(STATE)} のどれか")
        kind = w.get("種類") or "判定語"
        if kind not in ("判定語", "除いて照合"):
            die(f"biz_words.tsv：種類「{kind}」は 判定語／除いて照合 のどれか")
        if w["状態"] == "確定":
            Tby[w["タグID"]]["追加" if kind == "判定語" else "除く"] += kwdb.terms(w["語"])
        elif w["状態"] == "案":
            n_word_cand += 1

    # 判定（②③④）
    J = {}
    for j in read_tsv(os.path.join(case, "x", "conf", "biz_judge.tsv"), opt=True):
        if j["対象ID"] not in tby:
            die(f"biz_judge.tsv：知らない対象ID「{j['対象ID']}」")
        tid = j["タグID"]
        if tid and tid != OUTSIDE and tid not in Tby:
            die(f"biz_judge.tsv：知らないタグID「{tid}」（新しいタグは タグID を空にし、新タグ候補 に書く）")
        if not tid and not j.get("新タグ候補"):
            die(f"biz_judge.tsv：{j['対象ID']} の行は タグID か 新タグ候補 のどちらかを書く")
        for c, ok in [("採否", TAKE), ("応えるか", ANSWER), ("状態", STATE)]:
            if j.get(c) and j[c] not in ok:
                die(f"biz_judge.tsv：{j['対象ID']} {tid} の {c}「{j[c]}」は {'／'.join(ok)} のどれか（空欄も可）")
        kk = (j["対象ID"], tid or "新:" + j["新タグ候補"])
        if kk in J:
            die(f"biz_judge.tsv：{kk[0]} {kk[1]} の行が2つある")
        if j.get("状態") != "取消":
            J[kk] = j

    rows = []
    for t in TG:
        base = {c: t.get(c, "") for c in ["対象ID", "種類", "LP_ID", "商品ID", "ブランド", "位置", "内容"]}
        base["参考_テーマID"] = t["テーマ"]
        hits = {}
        for g in T:
            w = hit(g, t["text"], g["語"])
            how = "判定語"
            if not w and g["追加"]:
                w = hit(g, t["text"], g["追加"])
                how = "事業者側の判定語"
            if w:
                hits[g["id"]] = (how, w)
        keys = set(hits) | {k[1] for k in J if k[0] == t["対象ID"]}
        for k in sorted(keys, key=lambda x: (x.startswith("新:"), x == OUTSIDE, x)):
            j = J.get((t["対象ID"], k), {})
            if k not in hits and j.get("採否") == "外す":
                continue   # 判定語が当たらなくなった（事業者側の除いて照合を確定した）ので、外す行は要らない
            r = dict(base)
            if k.startswith("新:"):
                r.update(タグID="", 区分="", タグ="", 新タグ候補=k[2:])
            elif k == OUTSIDE:
                r.update(タグID=OUTSIDE, 区分="", タグ="", 新タグ候補=j.get("新タグ候補", ""))
            else:
                g = Tby[k]
                r.update(タグID=k, 区分=g["区分"], タグ=g["タグ"], 新タグ候補="")
            if k in hits:
                r["付け方"], r["当たった語"] = hits[k]
                r["種別"] = "事実"
            else:
                r["付け方"] = "人が付けた" if j.get("状態") == "確定" and j.get("付け方") == "人" else "寄せた"
                r["当たった語"] = ""
                r["種別"] = "案"
            r["採否"] = j.get("採否") or "採る"
            r["応えるか"] = j.get("応えるか") or ("" if r["採否"] == "外す" or k == OUTSIDE or k.startswith("新:") else "未判定")
            r["状態"] = j.get("状態") or "案"
            r["根拠"] = j.get("根拠", "")
            rows.append(r)

    out = out_path(case, "biz_tags", "tsv")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter="\t", lineterminator="\n", quoting=csv.QUOTE_NONE, escapechar="\\")
        w.writerow(COLS)
        for r in rows:
            w.writerow([str(r.get(c, "")).replace("\t", " ").replace("\n", " ") for c in COLS])

    # ---------------- 検査
    take = [r for r in rows if r["採否"] == "採る"]
    md = [f"# X3 事業者側のタグ 検査（{os.path.basename(out)}）", "",
          f"- 入力：{os.path.relpath(biz, case)}・{os.path.relpath(tag_path, case)}・kit の common_ids.tsv",
          f"- 対象：パーツ {sum(t['種類']=='パーツ' for t in TG)}・仕様 {sum(t['種類']=='仕様' for t in TG)}",
          f"- 行：{len(rows)}（判定語 {sum(r['付け方']=='判定語' for r in rows)}・事業者側の判定語 {sum(r['付け方']=='事業者側の判定語' for r in rows)}"
          f"・寄せた {sum(r['付け方']=='寄せた' for r in rows)}・人が付けた {sum(r['付け方']=='人が付けた' for r in rows)}）",
          f"- 外した（判定語の誤一致）：{sum(r['採否']=='外す' for r in rows)}",
          f"- 応えるか：" + "・".join(f"{v} {sum(r['応えるか']==v for r in take)}" for v in ANSWER + ("未判定",)),
          f"- 状態：" + "・".join(f"{v} {sum(r['状態']==v for r in rows)}" for v in ("案", "確定")),
          f"- 事業者側の追加判定語の候補（状態＝案）：{n_word_cand}",
          f"- 新タグ候補：{len({r['新タグ候補'] for r in rows if r['新タグ候補']})}", ""]
    no_tag = [t["対象ID"] for t in TG if not any(r["対象ID"] == t["対象ID"] and r["採否"] == "採る" for r in rows)]
    md += ["## タグのない対象（条件外にもしていない）", "", ("、".join(no_tag) if no_tag else "なし"), ""]
    brands = sorted({t["ブランド"] for t in TG if t["ブランド"]}, key=lambda b: min(t["LP_ID"] for t in TG if t["ブランド"] == b))
    md += ["## タグ×ブランド（応える の数／採ったタグの数）", "", "| タグID | タグ | " + " | ".join(brands) + " |",
           "|---|---|" + "---|" * len(brands)]
    for g in T:
        cells = []
        for b in brands:
            rr = [r for r in take if r["タグID"] == g["id"] and r["ブランド"] == b]
            cells.append(f"{sum(r['応えるか']=='応える' for r in rr)}／{len(rr)}" if rr else "—")
        md.append(f"| {g['id']} | {g['タグ']} | " + " | ".join(cells) + " |")
    md += ["", "—＝そのブランドのパーツ・仕様にタグがない（X4 で空白か、事業者側DBの取りこぼしかを見る）"]
    md_path = re.sub(r"biz_tags_(\w+)\.tsv$", r"biz_tags_検査_\1.md", out)
    with open(md_path, "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    print(f"出力：{os.path.relpath(out, case)}（{len(rows)}行）")
    print("\n".join(md[2:12]))


if __name__ == "__main__":
    main()
