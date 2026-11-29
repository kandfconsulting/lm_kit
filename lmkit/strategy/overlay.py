"""戦略判断：②抜き出しに ③追加・案件の設定（strategy/conf）・④判断 を重ねて、判断に使う形にする。
assign.py と sheet.py が使う。単体で動かすと重ねた結果の要約を出す（python3 -I overlay.py <案件フォルダ>）。
重ね方（docs/戦略判断_仕様.md）:
- ルールは kit の rules.tsv を、add/rule の行（項目が同じもの）で上書きする。
- 武器は照合の条件のうち差別化の候補・同質・共通の空白（商品課題を除く）を、strategy/conf/weapons.tsv でまとめる。共通の空白・実績は rules.tsv の名前で自動にまとめる。
- 補足・表現の注意の強さは strategy/conf/theme_text.tsv（Claudeが書く）。強さは空なら rules.tsv の語で決める。
- add の行は、対象のテーマ・施策機会・条件に印（add_id）を付ける。price の行が要確認の価格条件を対象にしていれば、その条件は確認済みとして扱う。
- 区分・戦略は ④ strategies_*.tsv（最新）があればそれを使い、推奨区分はルールの結果。なければ推奨区分だけ。"""
import sys, os, math, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from layers import latest, read_tsv, rules, rv, merged_add, conf, load_json, split, STAGE

KEEP = {"差別化の候補", "同質", "共通の空白"}


def weapon_of(c, W, R):
    for w in W:
        sel = split(w.get("条件ID"))
        if c["id"] in sel:
            return w["武器"], "設定"
        for s in sel:
            if "=" in s:
                k, v = s.split("=", 1)
                if (k == "区分" and c["compare"] == v) or (k == "種類" and c["kind"] == v):
                    return w["武器"], "設定"
    if c["compare"] == "共通の空白":
        return rv(R, "共通の空白の武器名"), "ルール"
    if c["kind"] == "実績":
        return rv(R, "実績の武器名"), "ルール"
    return None, None


def build(case):
    base_p = latest(case, "strategy/base/page_data_*.json")
    if not base_p:
        raise SystemExit("②抜き出しがない。先に extract.py を動かす")
    B = load_json(base_p)
    R, warn = rules(case)
    A = merged_add(case)
    warn = A["warnings"] + warn
    C = conf(case)
    W = C["weapons"]
    strong_re = re.compile("|".join(map(re.escape, split(rv(R, "強い表現の注意の語"))))) if rv(R, "強い表現の注意の語") else None

    # add の印：対象ID → 行
    by_target = {}
    for r in A["rows"]:
        for t in r["targets"]:
            by_target.setdefault(t, []).append(r)
    priced = {t for r in A["rows"] if r["kind"] == "price" for t in r["targets"]}

    matched = [t for t in B["themes"] if t["matched"]]
    top_n = math.ceil(len(matched) * float(rv(R, "重点の検索数上位の割合")))
    top = {t["id"] for t in sorted(matched, key=lambda t: -t["size"])[:top_n]}
    grow_word = rv(R, "重点の伸びの判定")

    worder = [w["武器"] for w in W]
    unmapped = set()
    themes = []
    for t in B["themes"]:
        x = dict(id=t["id"], name=t["name"], size=t["size"], judge=t["judge"], cagr=t["cagr"],
                 own=t["own"], comp=t["comp"], paths=t["paths"], opps=[], weapons=[], adds=[])
        conds = t["conditions"]
        for c in conds:
            c["priced"] = c["id"] in priced and c["cls"] == "要確認"
        if t["matched"]:
            n = t["counts"]
            x.update(mamoru=n.get("守る"), sugu=n.get("すぐ打てる"), kakunin=n.get("要確認"), kadai=n.get("商品課題"))
            x["diff"] = [c["text"] for c in conds if c["compare"] == "差別化の候補"]
            x["blank"] = sum(c["compare"] == "共通の空白" for c in conds)
            issues = [c["text"] for c in conds if c["cls"] == "商品課題"]
            actionable = n.get("すぐ打てる", 0) + n.get("差別化の余地", 0) > 0
            if (t["id"] in top or t["judge"] == grow_word) and actionable and n.get("商品課題", 0) == 0:
                x.update(rec="重点", why=("検索数が上位" if t["id"] in top else "") + (f"・伸びが{grow_word}" if t["judge"] == grow_word else ""))
            elif n.get("商品課題", 0) > 0:
                x.update(rec="商品課題", why="今の商品では応えられない条件がある：" + "／".join(issues))
            else:
                x.update(rec="維持", why="規模が小さく伸びも縮小・並み。今のLPで受けている条件を守る")
            for c in conds:
                if c["compare"] not in KEEP or c["cls"] == "商品課題":
                    continue  # 商品で応えられない条件は武器にしない
                w, how = weapon_of(c, W, R)
                if not w:
                    w = c["text"]; unmapped.add(c["id"])
                x["weapons"].append(dict(w=w, c=c["text"], k=c["compare"], cond=c["id"]))
                if w not in worder:
                    worder.append(w)
        else:
            x.update(mamoru=None, sugu=None, kakunin=None, kadai=None, diff=[], blank=0,
                     rec="保留", why="照合していない（工程05の対象外）")
        ops = t["opps"]
        x["direct"] = max((o["direct"] for o in ops), default=None)
        x["caution"] = ops[0]["caution"] if ops else ""
        x["newpage"] = any("新しいページ" in str(o["apt"].get("LP・LPO", "")) for o in ops)
        pend = [c for c in conds if c["cls"] == "要確認" and not c["priced"]]
        x["unknown"] = any(str(o["fit"]).startswith("未確定") for o in ops) and (bool(pend) or not any(c["priced"] for c in conds))
        tt = C["theme"].get(t["id"], {})
        sv = tt.get("表現の注意が強い", "")
        x["strong"] = (sv == "はい") if sv in ("はい", "いいえ") else bool(strong_re and x["caution"] and strong_re.search(x["caution"]))
        x["note"] = tt.get("補足", "")
        for o in ops:
            x["opps"].append(dict(id=o["id"], type=o["type"], size=o["size"], apt=o["apt"], fit=o["fit"],
                                  adds=[r["add_id"] for r in by_target.get(o["id"], [])]))
        ids = {t["id"]} | {c["id"] for c in conds}
        x["adds"] = sorted({r["add_id"] for i in ids for r in by_target.get(i, [])})
        themes.append(x)
    if unmapped:
        warn.append("武器が weapons.tsv にない条件（条件の文をそのまま武器名にした）：" + "・".join(sorted(unmapped)))

    # ④ 判断
    st_p = latest(case, "strategy/strategies_*.tsv")
    strategies, decided = [], False
    if st_p:
        decided = True
        rows = {r["theme_id"]: r for r in read_tsv(st_p)}
        for x in themes:
            r = rows.get(x["id"])
            if not r:
                warn.append(f"{os.path.basename(st_p)} に {x['id']} の行がない（推奨区分を使う）")
                x["cls"], x["st"] = x["rec"], ""
                continue
            x["cls"], x["st"] = r["区分"], (r["戦略番号"] if r["区分"] == "重点" else "")
            if r.get("推奨区分") and r["推奨区分"] != x["rec"]:
                warn.append(f"{x['id']}：TSVの推奨区分「{r['推奨区分']}」と今のルールの結果「{x['rec']}」が違う")
        seen = {}
        for r in rows.values():
            if r["区分"] == "重点" and r["戦略番号"]:
                s = seen.setdefault(r["戦略番号"], dict(no=r["戦略番号"], name=r["戦略名"], order=int(r["順番"] or 0), themes=[]))
                s["themes"].append(r["theme_id"])
        strategies = sorted(seen.values(), key=lambda s: (s["order"], s["no"]))
    else:
        for i, x in enumerate([x for x in themes if x["rec"] == "重点"], 1):
            x["cls"], x["st"] = x["rec"], str(i)
            strategies.append(dict(no=str(i), name=f"{x['name']}の戦略（仮）", order=i, themes=[x["id"]]))
        for x in themes:
            x.setdefault("cls", x["rec"]); x.setdefault("st", "")
        warn.append("④ strategies_*.tsv がない。重点テーマを1つずつ仮の戦略にした（束ね方は人が決める）")

    # 言い方（add/wording）：戦略番号ごと
    say = []
    for r in A["rows"]:
        if r["kind"] == "wording":
            say.append(dict(add_id=r["add_id"], no=r["values"].get("戦略番号", ""), weapon=r["values"].get("武器", ""),
                            targets=r["targets"], text=r["values"].get("言い方", "")))

    return dict(base=os.path.basename(base_p), strategies_file=os.path.basename(st_p) if st_p else None, decided=decided,
                src=B["sources"], all_cagr=B["all_cagr"], themes=themes, strategies=strategies, weapons=worder,
                rules={k: v for k, v in R.items()}, rule_note=dict(top_n=top_n, matched=len(matched), grow=grow_word),
                add=A, say=say, page=C["page"], warnings=warn)


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)
    D = build(sys.argv[1].rstrip("/"))
    for x in D["themes"]:
        print(x["id"], x["name"], x["size"], "推奨", x["rec"], "区分", x["cls"], x["st"], "強い" if x["strong"] else "", "add:" + "・".join(x["adds"]) if x["adds"] else "")
    for w in D["warnings"]:
        print("警告：" + w)
