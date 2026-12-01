"""戦略判断 ④の割当：決めた戦略（strategies_*.tsv の最新）とテーマの施策機会から、戦略×施策の割当を作る。
使い方: python3 -I assign.py <案件フォルダ>   → <案件>/strategy/strategy_channel_YYYYMMDD.tsv
ルール（rules.tsv と add/rule で上書き）:
- 戦略に入れた重点テーマの施策機会のうち、テーマ規模×「主な施策機会の下限」以上を入れる。
- 「O3の持ち方」が 各戦略に持たせる なら O3 は下限未満でも入れる。「O5の扱い」が 割当に入れない なら O5 は除く。
- 施策ごとの役割は工程06の初期適性から：◎＝主、○＝補助、△＝候補（07で読む）、－は行を作らない。
- 遷移先：O2でLPの適性が「新しいページ」なら 新しい情報ページ、LPの適性が－ならLPを使わない、それ以外は 今のLP。
- 言い方：add/wording の行（戦略番号が同じで、対象のテーマか施策機会、武器の列があればその武器を持つテーマ）を「言い方」に入れる。
  対象に施策機会IDだけを書いた行は、その施策機会の行にだけ入る。
- 追加：その行に効いた add_id（ルールの上書き・言い方・対象の印）を「追加」に入れる。
- 版2（改訂2 W2-R3）：「主なセグメント」「タイプ」の列を足す。テーマの値（strategies_*.tsv の列、空なら属性表の値）を引き継ぎ、
  施策機会のセグメントが共通（SEG00）以外ならそのセグメントにする（施策機会ID {theme_id}-{セグメントID}-{型}）。版2の属性がなければ列を足さない。"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from layers import write_tsv, new_name, rv, CH, STAGE
from overlay import build

ROLE = {"◎": "主", "○": "補助", "△": "候補（07で読む）"}
HEAD = ["戦略番号", "戦略名", "順番", "theme_id", "テーマ", "施策機会ID", "変化の型", "施策機会規模", "施策", "初期適性", "役割",
        "遷移先", "入れた理由", "言い方", "自社適合性", "追加"]
HEAD_V2 = ["主なセグメント", "タイプ"]


def plan(D):
    """割当の行（施策機会ごと）と、気づき。sheet.py も使う。"""
    R = D["rules"]
    low = float(rv(R, "主な施策機会の下限"))
    o3_all = rv(R, "O3の持ち方").startswith("各戦略に持たせる")
    o5_out = rv(R, "O5の扱い") == "割当に入れない"
    o3_src = R["O3の持ち方"]["src"]
    th = {t["id"]: t for t in D["themes"]}
    A = []
    for s in D["strategies"]:
        for tid in s["themes"]:
            t = th[tid]
            if t["cls"] != "重点":
                continue
            for o in t["opps"]:
                if o["type"] == "O5" and o5_out:
                    continue
                main = o["size"] >= t["size"] * low
                if not (main or (o["type"] == "O3" and o3_all)):
                    continue
                why = f"テーマ規模の{low:.0%}以上" if main else "各戦略にO3を持たせる（判断）"
                adds = list(o["adds"])
                if not main and o3_src != "kit":
                    adds.append(o3_src)
                lp = str(o["apt"].get("LP・LPO", ""))
                dest = ("新しい情報ページ" if (o["type"] == "O2" and "新しいページ" in lp)
                        else "LPを使わない（記事・AI回答・SNSで知らせる）" if lp.startswith("－") else "今のLP")
                say = [w for w in D["say"] if w["no"] == s["no"] and
                       (tid in w["targets"] or o["id"] in w["targets"] or (w["weapon"] and any(x["w"] == w["weapon"] for x in t["weapons"])))]
                A.append(dict(no=s["no"], name=s["name"], order=s["order"], theme=tid, tname=t["name"], opp=o["id"],
                              type=o["type"], size=o["size"], dest=dest, why=why, fit=o["fit"],
                              say="／".join(w["text"] for w in say),
                              adds=sorted(set(adds + [w["add_id"] for w in say])),
                              ch={c: str(o["apt"].get(c, "－")) for c in CH},
                              **(dict(seg=o["seg"] if o.get("seg", "SEG00") != "SEG00" else t.get("seg_main", ""),
                                      types=t.get("type_main", "")) if D.get("v2") else {})))
    notes = []
    live = [s for s in D["strategies"] if any(th[t]["cls"] == "重点" for t in s["themes"])]
    for k in ["O3", "O4"]:
        has = sorted({a["no"] for a in A if a["type"] == k}, key=int)
        lack = [s["no"] for s in live if s["no"] not in has]
        if has and lack:
            ids = "・".join(a["opp"] for a in A if a["type"] == k)
            unk = [a["opp"] for a in A if a["type"] == k and str(a["fit"]).startswith("未確定")]
            notes.append(f"<b>{STAGE[k]}（{k}）</b>　戦略{'・'.join(lack)}には {k} がありません。受け皿は戦略{'・'.join(has)}（{ids}）です。"
                         + (f"{'・'.join(unk)} は自社が不明の条件があり「未確定」です。" if unk else ""))
        elif not has and live:
            notes.append(f"<b>{STAGE[k]}（{k}）</b>　どの戦略にも {k} がありません。")
    small = [a for a in A if a["why"].startswith("各戦略")]
    if small:
        notes.append(f"<b>O3の規模</b>　{'・'.join(a['opp'] for a in small)} は月間 {min(a['size'] for a in small):,}〜{max(a['size'] for a in small):,} と小さく、施策では小さい単位（検索広告なら小さい広告グループ）になります。")
    return A, notes


def rows(A):
    out = []
    for a in A:
        for c in CH:
            v = a["ch"][c]
            role = ROLE.get(v[:1])
            if not role:
                continue
            out.append({"戦略番号": a["no"], "戦略名": a["name"], "順番": a["order"], "theme_id": a["theme"], "テーマ": a["tname"],
                        "施策機会ID": a["opp"], "変化の型": f'{a["type"]} {STAGE[a["type"]]}', "施策機会規模": a["size"],
                        "施策": c, "初期適性": v, "役割": role, "遷移先": a["dest"], "入れた理由": a["why"],
                        "言い方": a["say"], "自社適合性": a["fit"], "追加": "・".join(a["adds"]),
                        **({"主なセグメント": a["seg"], "タイプ": a["types"]} if "seg" in a else {})})
    return out


def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)
    case = sys.argv[1].rstrip("/")
    D = build(case)
    if not D["decided"]:
        raise SystemExit("④ strategies_*.tsv がない。区分と束ね方を決めてから割当を作る")
    A, notes = plan(D)
    out = new_name(f"{case}/strategy", "strategy_channel", "tsv")
    R = rows(A)
    write_tsv(out, R, HEAD + (HEAD_V2 if D.get("v2") else []))
    print(f"{out}：{len(R)} 行・施策機会 {len(A)}（{D['strategies_file']}・{D['base']}）")
    for w in D["warnings"]:
        print("警告：" + w)


if __name__ == "__main__":
    main()
