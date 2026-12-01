"""戦略判断 ②抜き出し：p2・p3・p4 の出力（①）から、判断に使う事実だけを1本のJSONにする。
仕分け（区分）・武器・表現の注意の強さなどの判断は入れない（overlay.py が③の追加と重ねて出す）。
使い方: python3 -I extract.py <案件フォルダ>   → <案件>/strategy/base/page_data_YYYYMMDD.json
条件の属性（テーマID・条件・種類・比較の区分・分類・差別化の余地・商品課題（弱み））とテーマ名は、案件の attrs/ に属性表
（cond_p3・theme_p2。lmkit/attrs.py）があればそこから読む。なければ照合の「基本フローの分類」・ペルソナCEPから読む。
版2（改訂2 W2-R3）：属性表に区分・セグメント・タイプ（cond_p3 の区分・区分の確度・区分の元・セグメント・対象のタイプ、theme_p2 の
主なセグメント・主なタイプ、seg_p2、opp_p4 のセグメント）があれば、条件・テーマ・施策機会に足し、"v2" を入れる。
なければ前の版と同じJSON（版2の項目を入れない）。
手で直さない。①が変わったら作り直す。"""
import sys, os, json
import pandas as pd
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import attrs
from layers import latest, new_name, CH

WEAK = "商品課題（弱み）"
COND_COLS = ["テーマID", "テーマ名", "条件ID", "条件", "種類", "自社", "比較の区分", "LP対応", "分類", "差別化の余地"]


def nz(v):
    return None if pd.isna(v) else v


def read_cond(f3, A=None):
    """照合の「基本フローの分類」：上の表（テーマごとの件数）と、下の表（条件ごと）。空行で分かれる。"""
    raw = pd.read_excel(f3, "基本フローの分類", header=None)
    heads = [i for i, r in raw.iterrows() if str(r[0]) == "テーマID"]
    if len(heads) < 2:
        raise SystemExit("照合の「基本フローの分類」に表が2つない")
    top = pd.read_excel(f3, "基本フローの分類", header=heads[0], nrows=heads[1] - heads[0] - 1).dropna(subset=["テーマID"])
    top = top[top["テーマID"].astype(str).str.match(r"^[A-Z]\d+$")]
    full = pd.read_excel(f3, "基本フローの分類", header=heads[1]).dropna(subset=["条件ID"])
    cond = full.iloc[:, :len(COND_COLS)].copy()   # 後ろに足された列は名前で読む（下の印だけ）
    cond.columns = COND_COLS[:len(cond.columns)]
    # 商品課題（弱み）の印（usp_match/flow4.py 2026.12.01c 以降）。列がなければ空（前の版と同じ）
    has_weak = WEAK in full.columns
    cond["弱み"] = full[WEAK].astype(str).str.strip().eq("○").values if has_weak else False
    if A:   # 属性表があれば条件の属性はそこから（Excel と同じ値なら触らない）
        attrs.overlay(cond, A, "cond", "条件ID", {"theme_id": "テーマID", "条件": "条件", "種類": "種類", "比較の区分": "比較の区分",
                                                 "基本フローの分類": "分類", "差別化の余地": "差別化の余地"})
        T = A.get("cond", {})
        if any(WEAK in rec for rec in T.values()):
            has_weak = True
            cond["弱み"] = [(T[str(i)][WEAK] == "○") if str(i) in T and WEAK in T[str(i)] else bool(w)
                           for i, w in zip(cond["条件ID"], cond["弱み"])]
    return top, cond, has_weak


V2 = {"cond": ("区分", "区分の確度", "区分の元", "セグメント", "対象のタイプ"), "theme": ("主なセグメント", "主なタイプ"),
      "opp": ("セグメント",)}
V2_EMPTY = {"区分": "不明", "セグメント": "SEG00", "主なセグメント": "SEG00:1"}


def v2_of(A):
    """版2の属性（区分・セグメント・タイプ）が属性表にあるか。schema にまだ列がなくても、ファイルにあれば読む（attrs.load が止めない範囲）。"""
    if not A:
        return False
    if A.get("crit") or A.get("seg"):
        return True
    return any(c in rec for t, cols in V2.items() for rec in A.get(t, {}).values() for c in cols)


def v2_get(A, table, rid, col):
    """版2の列の値。属性表になければ契約の「空のとき」（区分＝不明・セグメント＝SEG00・主なセグメント＝SEG00:1、ほかは空）。"""
    v = (A.get(table, {}).get(str(rid), {}).get(col) or "").strip()
    return v or V2_EMPTY.get(col, "")


def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)
    case = sys.argv[1].rstrip("/")
    f2, f3, f4 = latest(case, "p2/ペルソナCEP_*.xlsx"), latest(case, "p3/照合_訴求_*.xlsx"), latest(case, "p4/施策機会DB_*.xlsx")
    miss = [n for n, f in (("p2 ペルソナCEP", f2), ("p3 照合_訴求", f3), ("p4 施策機会DB", f4)) if not f]
    if miss:
        raise SystemExit("必須の入力がない：" + "・".join(miss))
    opp = pd.read_excel(f4, "施策機会一覧")
    unk = pd.read_excel(f4, "未対応ニーズ")
    grow = pd.read_excel(f2, "CEPの伸び")
    idx = pd.read_excel(f2, "CEPの伸び_グラフ")
    reach = pd.read_excel(f2, "CEPの到達率")
    pers = pd.read_excel(f2, "ペルソナ一覧")
    A = attrs.load(case) if attrs.has(case) else None
    if A:
        attrs.overlay(grow, A, "theme", "ID", {"テーマ名": "名前"})
    top, cond, has_weak = read_cond(f3, A)
    tl = pd.read_excel(f3, "テーマ一覧")
    v2 = v2_of(A)

    size = {}
    for _, r in opp.iterrows():
        size[r["テーマID"]] = int(r["テーマ規模"])
    for _, r in unk.iterrows():
        size.setdefault(r["テーマID"], int(r["規模"]))
    g = {r["ID"]: r for _, r in grow.iterrows()}
    rc = {r["ID"]: r for _, r in reach.iterrows()}
    cnt = {r["テーマID"]: r for _, r in top.iterrows()}

    themes = []
    for t in sorted(size, key=lambda t: (-size[t], t)):
        gr = g.get(t)
        row = dict(id=t, name=nz(gr["名前"]) if gr is not None else None, size=size[t],
                   judge=nz(gr["判定"]) if gr is not None else None,
                   cagr=round(float(gr["年平均成長率（3年）"]), 3) if gr is not None else 0.0,
                   matched=t in cnt)
        if t in cnt:
            c = cnt[t]
            row["counts"] = {k: int(c[k]) for k in ["守る", "すぐ打てる", "商品課題", "要確認", "差別化の余地"] if k in c}
        else:
            row["counts"] = None
        k = cond[cond["テーマID"] == t]
        row["conditions"] = [dict(id=r["条件ID"], text=r["条件"], kind=r["種類"], compare=r["比較の区分"], cls=r["分類"],
                                  **({"weak": bool(r["弱み"])} if has_weak else {}))
                             for _, r in k.iterrows()]
        r = rc.get(t)
        row["paths"] = int(r["経路本数（テーマを通る）"]) if r is not None else None
        row["own"] = int(r["自社に届く"]) if r is not None else None
        row["comp"] = round(float(r["競合だけに届く割合（自社の取りこぼし）"]), 3) if r is not None else None
        row["first_brands"] = nz(r["最初に届くブランド（上位3・本数）"]) if r is not None else None
        os_ = opp[opp["テーマID"] == t]
        row["opps"] = [dict(id=o["施策機会ID"], type=str(o["変化の型"]).split(" ")[0], size=int(o["施策機会規模（紐づくKWの検索数）"]),
                            direct=int(o["うち直接のKWの検索数"]), fit=o["自社適合性"],
                            caution=nz(o["表現の注意"]) or "", point=nz(o["提供情報（訴求ポイント）"]) or "",
                            now=nz(o["現在の状態"]), ideal=nz(o["理想の状態"]), conf=nz(o["現在の状態の確度"]),
                            apt={c: (o[f"初期適性_{c}"] if not pd.isna(o[f"初期適性_{c}"]) else "－") for c in CH},
                            rank=int(o["06での順位"]))
                       for _, o in os_.iterrows()]
        if v2:
            row["seg_main"], row["type_main"] = v2_get(A, "theme", t, "主なセグメント"), v2_get(A, "theme", t, "主なタイプ")
            for c in row["conditions"]:
                crit = v2_get(A, "cond", c["id"], "区分の元")
                tier = (A.get("cond", {}).get(c["id"], {}).get("区分") or "").strip() or \
                    ((A.get("crit", {}).get(crit, {}).get("区分") or "").strip() if crit else "") or "不明"
                c.update(tier=tier, tier_conf=v2_get(A, "cond", c["id"], "区分の確度"),
                         crit=v2_get(A, "cond", c["id"], "区分の元"), seg=v2_get(A, "cond", c["id"], "セグメント"),
                         types=v2_get(A, "cond", c["id"], "対象のタイプ"))
            for o in row["opps"]:
                o["seg"] = v2_get(A, "opp", o["id"], "セグメント")
        themes.append(row)

    data = dict(
        kind="strategy_base", sources=dict(p2=os.path.basename(f2), p3=os.path.basename(f3), p4=os.path.basename(f4)),
        themes=themes,
        conditions=[dict(id=r["条件ID"], theme=r["テーマID"]) for _, r in cond.iterrows()],
        all_cagr=round(float(g["ALL"]["年平均成長率（3年）"]), 3) if "ALL" in g else 0.0,
        all_yoy=round(float(g["ALL"]["前年比（直近12か月）"]), 3) if "ALL" in g else None,
        growth_index=idx.astype(object).where(idx.notna(), None).to_dict("records"),
        persona=pers[["ペルソナ", "名前", "有効な検索数に対する割合"]].to_dict("records"),
        unknown=unk.astype(object).where(unk.notna(), None).to_dict("records"),
        appeal=tl[["テーマID", "訴求ポイント"]].astype(object).where(tl[["テーマID", "訴求ポイント"]].notna(), None).to_dict("records"),
    )
    if v2:   # 版2：セグメント・タイプの名前（seg_p2）。ない表は SEG00（共通）だけ
        S = A.get("seg", {}) or {"SEG00": {"層": "セグメント", "名前": "共通"}}
        data["v2"] = True
        data["segments"] = [dict(id=k, layer=r.get("層", ""), name=r.get("名前", ""), share=r.get("規模の割合", ""), under=r.get("下限未満", ""))
                            for k, r in S.items()]
    os.makedirs(f"{case}/strategy/base", exist_ok=True)
    out = new_name(f"{case}/strategy/base", "page_data", "json")
    json.dump(data, open(out, "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    print(f"{out}：" + ("版2（区分・セグメント・タイプ）あり・" if v2 else "") + f"テーマ {len(themes)}（照合済み {sum(t['matched'] for t in themes)}）・施策機会 {sum(len(t['opps']) for t in themes)}・条件 {len(data['conditions'])}")


if __name__ == "__main__":
    main()
