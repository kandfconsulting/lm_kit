"""戦略判断：追加データ（strategy/add/）の検査とまとめ。仕様は docs/戦略判断_仕様.md の 2・3。
使い方:
  python3 -I add.py check <案件フォルダ>
  python3 -I add.py merge <案件フォルダ> <出力.json> [--channel <施策>]
既存のファイルは書き換えない。読むだけ。"""
import sys, os, re, csv, glob, json

COMMON = ["add_id", "対象", "効く先", "出典", "日付", "追加した人", "状態"]
EFFECTS = {"区分", "武器", "段階", "割当"}
CHANNELS = {"SEM", "SEO", "AIO", "SNS・Display", "LP・LPO", "商品企画", "LINE"}
# 台帳に「推奨の列」の列がないときの既定（空なら警告するが、行は読む）
RECOMMENDED = {"wording": ["消費者の言葉"]}
# 効く先に入れない組み合わせ（方針6：オファーは弱みのあるテーマの武器にしない）
NOT_EFFECT = {"offer": {"武器": "オファーは武器にしない（方針6。段階・割当に限る）"}}
FNAME = re.compile(r"^([a-z][a-z0-9-]*)_(\d{8})([b-z]?)\.tsv$")


def split(v):
    return [x.strip() for x in str(v or "").split("・") if x.strip()]


def read_tsv(p):
    with open(p, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f, delimiter="\t"))


def known_ids(case):
    """①にあるID（テーマ・施策機会・条件）。②の抜き出しがあればそこから、なければ空（IDの検査をしない）。"""
    ids = set()
    files = sorted(glob.glob(f"{case}/strategy/base/page_data_*.json")) or sorted(glob.glob(f"{case}/strategy/conf/page_data.json"))
    if not files:
        return None
    d = json.load(open(files[-1], encoding="utf-8"))
    for t in d.get("themes", []):
        ids.add(t["id"])
        for o in t.get("opps", []):
            ids.add(o["id"])
    for o in d.get("opps", []):
        ids.add(o["id"])
    for c in d.get("conditions", []):
        ids.add(c.get("id"))
    return ids


def split_channels(v):
    """使う施策は「／」区切り（施策名に「・」が入るため）。"""
    xs = [x.strip() for x in str(v or "").split("／") if x.strip()]
    return [x for x in xs if x in CHANNELS], [x for x in xs if x not in CHANNELS]


def load(case):
    d = f"{case}/strategy/add"
    warn, rows = [], []
    tp = f"{d}/types.tsv"
    if not os.path.exists(tp):
        return {}, [], [f"台帳がない：{tp}"] if os.path.isdir(d) else []
    types = {}
    trows = read_tsv(tp)
    has_rec = bool(trows) and "推奨の列" in trows[0]
    for r in trows:
        k = (r.get("種類") or "").strip()
        if not k:
            continue
        eff = set(split(r.get("効く先")))
        if eff - EFFECTS:
            warn.append(f"台帳 {k}：効く先に使えない語 {sorted(eff - EFFECTS)}")
        ch, bad = split_channels(r.get("使う施策"))
        if bad:
            warn.append(f"台帳 {k}：使う施策に使えない語 {bad}")
        for e, why in NOT_EFFECT.get(k, {}).items():
            if e in eff:
                warn.append(f"台帳 {k}：効く先に「{e}」がある。{why}")
        types[k] = dict(name=r.get("名前", ""), effects=sorted(eff & EFFECTS), channels=ch,
                        required=split(r.get("必須の列")), note=r.get("説明", ""),
                        recommended=split(r.get("推奨の列")) if has_rec else RECOMMENDED.get(k, []))
    ids = known_ids(case)
    for p in sorted(glob.glob(f"{d}/*.tsv")):
        fn = os.path.basename(p)
        if fn == "types.tsv":
            continue
        m = FNAME.match(fn)
        if not m:
            warn.append(f"{fn}：ファイル名が <種類>_YYYYMMDD.tsv ではない。読まない"); continue
        kind, date, suf = m.groups()
        if kind not in types:
            warn.append(f"{fn}：台帳にない種類 {kind}。読まない"); continue
        t = types[kind]
        data = read_tsv(p)
        cols = list(data[0].keys()) if data else []
        miss = [c for c in COMMON + t["required"] if c not in cols]
        if data and miss:
            warn.append(f"{fn}：列がない {miss}。読まない"); continue
        for i, r in enumerate(data, start=2):
            where = f"{fn} {i}行目"
            if not (r.get("add_id") or "").strip():
                warn.append(f"{where}：add_id が空。読まない"); continue
            empty = [c for c in t["required"] if not (r.get(c) or "").strip()]
            if empty:
                warn.append(f"{where}（{r['add_id']}）：必須の列が空 {empty}。読まない"); continue
            st = (r.get("状態") or "").strip()
            if st not in ("有効", "取消"):
                warn.append(f"{where}（{r['add_id']}）：状態は 有効／取消。読まない"); continue
            blank = [c for c in t["recommended"] if not (r.get(c) or "").strip()]
            eff = set(split(r.get("効く先")))
            for e, why in NOT_EFFECT.get(kind, {}).items():
                if e in eff:
                    warn.append(f"{where}（{r['add_id']}）：効く先に「{e}」がある。{why}")
            if eff - set(t["effects"]):
                warn.append(f"{where}（{r['add_id']}）：効く先 {sorted(eff - set(t['effects']))} は台帳の {kind} にない")
            tgt = split(r.get("対象"))
            if ids is not None:
                bad = [x for x in tgt if x not in ids and not re.match(r"^X\d+$", x)]
                if bad:
                    warn.append(f"{where}（{r['add_id']}）：対象のIDが①にも X にもない {bad}。読まない"); continue
            rows.append(dict(kind=kind, file=fn, order=(date, suf, r.get("日付", ""), i), add_id=r["add_id"].strip(),
                             targets=tgt, effects=sorted(eff), state=st,
                             values={k: v for k, v in r.items() if k not in COMMON}, meta={k: r.get(k, "") for k in COMMON},
                             blank=blank, where=where))
    live, _ = latest(rows)   # 推奨の列の空欄は、使われる行（add_id ごとの最新で有効）だけ警告する
    for r in sorted(live, key=lambda r: r["order"]):
        if r["blank"]:
            warn.append(f"{r['where']}（{r['add_id']}）：推奨の列が空 {r['blank']}（行は読む）")
    return types, rows, warn


def latest(rows):
    """add_id ごとに最新の行。最新が取消なら外す。"""
    best = {}
    for r in rows:
        k = (r["kind"], r["add_id"])
        if k not in best or r["order"] > best[k]["order"]:
            best[k] = r
    return [r for r in best.values() if r["state"] == "有効"], [r for r in best.values() if r["state"] == "取消"]


def main():
    if len(sys.argv) < 3 or sys.argv[1] not in ("check", "merge"):
        print(__doc__); sys.exit(1)
    cmd, case = sys.argv[1], sys.argv[2]
    types, rows, warn = load(case)
    live, gone = latest(rows)
    if cmd == "check":
        print(f"種類 {len(types)}・読んだ行 {len(rows)}・有効 {len(live)}・取消 {len(gone)}・警告 {len(warn)}")
        for w in warn:
            print("警告：" + w)
        return
    out = sys.argv[3]
    ch = sys.argv[sys.argv.index("--channel") + 1] if "--channel" in sys.argv else None
    if ch and ch not in CHANNELS:
        print(f"施策は {sorted(CHANNELS)} のどれか"); sys.exit(1)
    use = [r for r in live if not ch or ch in types[r["kind"]]["channels"]]
    res = dict(channel=ch, types={k: v for k, v in types.items() if not ch or ch in v["channels"]},
               rows=[dict(kind=r["kind"], add_id=r["add_id"], file=r["file"], targets=r["targets"], effects=r["effects"],
                          values=r["values"], **{k: r["meta"][k] for k in ("出典", "日付", "追加した人")}) for r in sorted(use, key=lambda r: (r["kind"], r["add_id"]))],
               canceled=sorted(f'{r["kind"]}:{r["add_id"]}' for r in gone), warnings=warn)
    json.dump(res, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    print(f"{len(res['rows'])} 行を {out} に出した（警告 {len(warn)}）")


if __name__ == "__main__":
    main()
