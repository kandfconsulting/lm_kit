"""戦略判断：②抜き出しに ③追加・案件の設定（strategy/conf）・④判断 を重ねて、判断に使う形にする。
assign.py と sheet.py が使う。単体で動かすと重ねた結果の要約を出す（python3 -I overlay.py <案件フォルダ>）。
重ね方（docs/戦略判断_仕様.md）:
- ルールは kit の rules.tsv を、add/rule の行（項目が同じもの）で上書きする。
- 武器は照合の条件のうち差別化の候補・同質・共通の空白（商品課題を除く）を、strategy/conf/weapons.tsv でまとめる。共通の空白・実績は rules.tsv の名前で自動にまとめる。
- 補足・表現の注意の強さは strategy/conf/theme_text.tsv（Claudeが書く）。強さは空なら rules.tsv の語で決める。
- weapons.tsv の「消費者の言葉」（代表KW・ブリーフ06/07の項目）が空の武器は警告（方針2）。weapons.tsv・theme_text.tsv の
  「状態」は 案／確定。空・列なしは案として扱い、シートに「案」の印を出す（方針9）。
- 商品企画に渡す条件：分類が商品課題の条件と、商品課題（弱み）の印の条件（方針6）。sheet.py がファイルに出す。
- add の行は、対象のテーマ・施策機会・条件に印（add_id）を付ける。price の行が要確認の価格条件を対象にしていれば、その条件は確認済みとして扱う。
- 区分・戦略は ④ strategies_*.tsv（最新）があればそれを使い、推奨区分はルールの結果。なければ推奨区分だけ。
- 版2（②に "v2" があるとき。改訂2 W2-R3）：条件の区分（必須寄り／優先寄り／不明）で次を変える。区分が不明の条件は前の版と同じ扱い。
  - 推奨：必須の×（分類が商品課題で区分が必須寄り）があれば商品課題。商品課題の条件が優先寄りだけなら、それを除いて重点・維持を決め、
    「商品課題の印」を付ける（商品課題の条件に不明が1つでもあれば前の版と同じく商品課題）。
  - 武器は必須寄りでない条件に限る。必須寄りの条件（同質・差別化の候補・共通の空白）は「守る（出場条件）」にまとめ、武器・重なりの警告に入れない。
  - テーマの主なセグメント・タイプは strategies_*.tsv の「主なセグメント」「タイプ」（人が確定）。空・列なしなら属性表の値（案）。
  - 商品企画に渡す条件に「区分」を足し、必須の×を上に並べる。"""
import sys, os, math, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from layers import latest, read_tsv, rules, rv, merged_add, conf, load_json, split, STAGE

KEEP = {"差別化の候補", "同質", "共通の空白"}
must = lambda c: str(c.get("tier", "")).startswith("必須")
pri = lambda c: str(c.get("tier", "")).startswith("優先")
issue = lambda c: str(c["cls"]).startswith("商品課題")
STATES = ("案", "確定")


def state_of(r, where, warn):
    """Claudeが書く行の状態（案／確定）。空・列なしは案。それ以外の値は警告して案。"""
    v = (r.get("状態") or "").strip()
    if v and v not in STATES:
        warn.append(f"{where}：状態「{v}」は 案／確定 のどちらか（案として扱った）")
        return "案"
    return v or "案"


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
    v2 = bool(B.get("v2"))
    R, warn = rules(case)
    A = merged_add(case)
    warn = A["warnings"] + warn
    C = conf(case)
    W = C["weapons"]
    winfo = {}
    for w in W:
        winfo[w["武器"]] = dict(words=(w.get("消費者の言葉") or "").strip(), state=state_of(w, f"weapons.tsv の「{w['武器']}」", warn),
                               note=w.get("説明", ""))
    nowords = [w["武器"] for w in W if not winfo[w["武器"]]["words"]]
    if nowords:
        warn.append("weapons.tsv の「消費者の言葉」（代表KW・ブリーフ06/07の項目）が空の武器：" + "・".join(nowords))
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
            blocking = n.get("商品課題", 0) > 0
            if v2:   # 版2：優先寄りだけの商品課題は推奨を止めず、印にする
                ic = [c for c in conds if issue(c)]
                x["kadai_mark"] = [c["text"] for c in ic if pri(c)] if ic and all(pri(c) for c in ic) else []
                x["kadai_must"] = [c["text"] for c in ic if must(c)]
                blocking = bool(ic) and not x["kadai_mark"]
            if (t["id"] in top or t["judge"] == grow_word) and actionable and not blocking:
                x.update(rec="重点", why=("検索数が上位" if t["id"] in top else "") + (f"・伸びが{grow_word}" if t["judge"] == grow_word else ""))
            elif blocking:
                x.update(rec="商品課題", why=("必須の条件に今の商品で応えられない：" + "／".join(x["kadai_must"]) if v2 and x["kadai_must"]
                                             else "今の商品では応えられない条件がある：" + "／".join(issues)))
            else:
                x.update(rec="維持", why="規模が小さく伸びも縮小・並み。今のLPで受けている条件を守る")
            if v2 and x["kadai_mark"]:
                x["why"] = (x["why"] or "") + "（商品課題の印：優先の条件 " + "／".join(x["kadai_mark"]) + "）"
            for c in conds:
                if c["compare"] not in KEEP or c["cls"] == "商品課題":
                    continue  # 商品で応えられない条件は武器にしない
                if v2 and must(c):   # 版2：必須の条件は武器にせず「守る（出場条件）」へ
                    x.setdefault("guard", []).append(dict(c=c["text"], k=c["compare"], cond=c["id"]))
                    continue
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
        x["strong_set"] = sv in ("はい", "いいえ")
        x["note"] = tt.get("補足", "")
        x["note_state"] = state_of(tt, f"theme_text.tsv の {t['id']}", warn) if tt else ""
        for o in ops:
            x["opps"].append(dict(id=o["id"], type=o["type"], size=o["size"], apt=o["apt"], fit=o["fit"],
                                  adds=[r["add_id"] for r in by_target.get(o["id"], [])], **({"seg": o.get("seg", "SEG00")} if v2 else {})))
        if v2:
            x.setdefault("guard", []); x.setdefault("kadai_mark", [])
            x["seg_main"], x["type_main"] = t.get("seg_main", "SEG00:1"), t.get("type_main", "")
            x["seg_set"] = False
        ids = {t["id"]} | {c["id"] for c in conds}
        x["adds"] = sorted({r["add_id"] for i in ids for r in by_target.get(i, [])})
        themes.append(x)
    if unmapped:
        warn.append("武器が weapons.tsv にない条件（条件の文をそのまま武器名にした）：" + "・".join(sorted(unmapped)))

    # 商品企画に渡す条件（方針6）：分類が商品課題の条件と、商品課題（弱み）の印の条件
    product = []
    for t in B["themes"]:
        o5 = [o["id"] for o in t["opps"] if o["type"] == "O5"]
        for c in t["conditions"]:
            why = []
            if c["cls"] == "商品課題":
                why.append("今の商品では応えられない（基本フローの分類＝商品課題）")
            if c.get("weak"):
                why.append(f"競合が自社より上（比較の区分＝弱み・種類＝{c['kind']}）。訴求・後押しでは解決しない")
            if why:
                product.append(dict(theme=t["id"], tname=t["name"], cond=c["id"], text=c["text"], kind=c["kind"],
                                    compare=c["compare"], cls=c["cls"], weak="○" if c.get("weak") else "", o5="・".join(o5), why="／".join(why),
                                    **({"tier": c.get("tier", "不明")} if v2 else {})))
    if v2:   # 必須の×（必須寄りで分類が商品課題）を上に。ほかは元の順
        product.sort(key=lambda p: not (str(p["tier"]).startswith("必須") and str(p["cls"]).startswith("商品課題")))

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
            x["reason"] = r.get("理由", "")
            if v2 and ((r.get("主なセグメント") or "").strip() or (r.get("タイプ") or "").strip()):
                x["seg_main"] = (r.get("主なセグメント") or "").strip() or x["seg_main"]
                x["type_main"] = (r.get("タイプ") or "").strip() or x["type_main"]
                x["seg_set"] = True
            if (r.get("推奨から変更") == "はい" or r["区分"] != x["rec"]) and not x["reason"]:
                warn.append(f"{os.path.basename(st_p)} の {x['id']}：推奨から変えた行の「理由」が空")
            if r.get("推奨区分") and r["推奨区分"] != x["rec"]:
                warn.append(f"{x['id']}：TSVの推奨区分「{r['推奨区分']}」と今のルールの結果「{x['rec']}」が違う")
        if v2:
            nos = [x["id"] for x in themes if x.get("cls") == "重点" and not x.get("seg_set")]
            if nos:
                warn.append(f"{os.path.basename(st_p)}：重点の {'・'.join(nos)} の「主なセグメント」「タイプ」が空（属性表の値を案として使った。人が確かめて書く）")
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
                            targets=r["targets"], text=r["values"].get("言い方", ""), words=r["values"].get("消費者の言葉", "")))

    return dict(base=os.path.basename(base_p), strategies_file=os.path.basename(st_p) if st_p else None, decided=decided,
                src=B["sources"], all_cagr=B["all_cagr"], themes=themes, strategies=strategies, weapons=worder, winfo=winfo,
                product=product, weak_known=any("weak" in c for t in B["themes"] for c in t["conditions"]),
                rules={k: v for k, v in R.items()}, rule_note=dict(top_n=top_n, matched=len(matched), grow=grow_word),
                add=A, say=say, page=C["page"], warnings=warn,
                **(dict(v2=True, segments=B.get("segments", [])) if v2 else {}))


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)
    D = build(sys.argv[1].rstrip("/"))
    for x in D["themes"]:
        print(x["id"], x["name"], x["size"], "推奨", x["rec"], "区分", x["cls"], x["st"], "強い" if x["strong"] else "", "add:" + "・".join(x["adds"]) if x["adds"] else "")
    for w in D["warnings"]:
        print("警告：" + w)
