"""戦略判断シート（HTML）：②抜き出し＋③追加＋案件の設定＋④判断（strategies・strategy_channel・decisions.md）を重ねて1枚にする。
使い方: python3 -I sheet.py <案件フォルダ>   → <案件>/strategy/戦略判断シート_<案件名>_YYYYMMDD.html
- 案件の文言は strategy/conf/page_text.tsv（案件名・見出し・リード）と theme_text.tsv（補足・表現の注意の強さ）。
- 割当は strategy_channel_*.tsv（最新）を表示する。今の判断・ルールで作り直した割当と違えば警告を出す（作り直しは assign.py）。
- シートで変えた区分・束ね方は、画面のTSVをコピーして渡す（正本はリポジトリのTSV）。推奨から変えた行は「理由」を書く（空なら警告）。
- 同時に、商品企画に渡す条件（分類が商品課題の条件と、商品課題（弱み）の印の条件）を
  <案件>/strategy/商品企画_<案件名>_YYYYMMDD.tsv に出す（該当がなければ出さない）。
- 版2（改訂2 W2-R3。②に "v2" があるとき）：商品企画のファイルに「区分」の列（必須の×が上）、別の軸に「セグメント・タイプ」、
  武器の軸に「守る（出場条件）」の行、判断の結果のTSVに「主なセグメント」「タイプ」の列を出す。版2の属性がなければ前の版と同じHTML・TSV。"""
import sys, os, json, re
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from layers import HERE, latest, read_tsv, write_tsv, new_name, rv, CH
from overlay import build
from assign import plan

PHEAD = ["theme_id", "テーマ", "テーマの区分", "条件ID", "条件", "種類", "比較の区分", "基本フローの分類", "商品課題（弱み）", "施策機会（O5）", "理由"]
PHEAD_V2 = PHEAD[:5] + ["区分"] + PHEAD[5:]
V2 = {   # 版2のときだけ sheet_template.html の印に入れる（なければ空にして前の版と同じHTML）
    "__V2_BTN__": '<button id="ax-seg" data-ax="seg" aria-pressed="false">セグメント・タイプ</button>',
    "__V2_TSVH__": ".concat(['主なセグメント','タイプ'])",
    "__V2_TSVR__": ".concat([t.seg_main||'', t.type_main||''])",
    "__V2_PDTH__": "<th>区分</th>",
    "__V2_PDTD__": "<td data-l=\"区分\">${esc(r['区分']||'不明')}</td>",
    "__V2_GUARD__": """{ const G = t => (t.guard||[]); const gs = live.map(s => tsOf(s.no).filter(t => G(t).length)); const go = off.filter(t => G(t).length);
      if (gs.some(c => c.length) || go.length) rows += `<tr><th>守る（出場条件）<div class="small">必須の条件。武器・重なりに入れない</div></th>${gs.map(c => `<td class="cell">${c.map(t => `<div>${esc(t.name)}<div class="small">${G(t).map(g => esc(g.c)).join('・')}</div></div>`).join('') || '<span class="small">－</span>'}</td>`).join('')}<td class="cell">${go.map(t => `<div class="small">${esc(t.name)}：${G(t).map(g => esc(g.c)).join('・')}</div>`).join('') || '<span class="small">－</span>'}</td></tr>`; }
    """,
    "__V2_AXES__": """if (AX === 'seg') {
    note = '行＝主なセグメント×タイプの組（判断の結果の「主なセグメント」「タイプ」、空なら属性表の値）。セル＝その組を主に狙うテーマ。同じ組が2つ以上の戦略にあれば重なり。';
    const ids = v => String(v||'').split(/[／\\/]/).map(x => x.split(':')[0].trim()).filter(Boolean);
    const combos = t => { const ss = ids(t.seg_main); const ys = ids(t.type_main); return (ss.length ? ss : ['SEG00']).flatMap(a => (ys.length ? ys : ['']).map(y => a + '|' + y)); };
    const nm = id => { const g = (D.segments||[]).find(x => x.id === id); return g && g.name ? `${id} ${g.name}` : id; };
    const keys = [...new Set(D.themes.flatMap(combos))];
    keys.forEach(k => {
      const [sg, ty] = k.split('|'); const lab = `${nm(sg)}×${ty ? nm(ty) : 'タイプなし'}`;
      const cells = live.map(s => tsOf(s.no).filter(t => combos(t).includes(k)));
      const offs = off.filter(t => combos(t).includes(k));
      const used = cells.filter(c => c.length).length;
      rows += `<tr><th>${esc(nm(sg))}<div class="small">${ty ? esc(nm(ty)) : 'タイプなし'}</div></th>${cells.map(c => `<td class="cell ${c.length && used>1 ? 'hit' : ''}">${c.map(t => `<div>${esc(t.name)}</div>`).join('') || '<span class="small">－</span>'}</td>`).join('')}<td class="cell">${offs.map(t => `<div class="small">${esc(t.name)}</div>`).join('') || '<span class="small">－</span>'}</td></tr>`;
      if (used > 1) F.push(`<b>重なり</b>　${esc(lab)}を${used}つの戦略で狙っています（${cells.flatMap(c => c.map(t => t.name)).map(esc).join('・')}）。言い方をそろえるか、どちらかを主にしてください。`);
    });
    const unset = live.flatMap(s => tsOf(s.no)).filter(t => !t.seg_set);
    if (unset.length) F.push(`<b>未確定</b>　${unset.map(t => esc(t.name)).join('・')}の主なセグメント・タイプは属性表の値（案）です。判断の結果のTSVで確かめてください。`);
  } else """,
}
KIT = open(os.path.join(HERE, "..", "VERSION")).read().strip()


def log_rows(case):
    p = f"{case}/strategy/decisions.md"
    if not os.path.exists(p):
        return []
    out = []
    for ln in open(p, encoding="utf-8"):
        ln = ln.strip()
        if not ln.startswith("|") or re.match(r"^\|[\s\-|:]+\|$", ln):
            continue
        out.append([c.strip() for c in ln.strip("|").split("|")])
    return out


def channel(case, D):
    p = latest(case, "strategy/strategy_channel_*.tsv")
    if not p:
        return None, []
    rows = read_tsv(p)
    by = {}
    for r in rows:
        k = (r["戦略番号"], r["施策機会ID"])
        a = by.setdefault(k, dict(no=r["戦略番号"], theme=r["theme_id"], opp=r["施策機会ID"], type=r["変化の型"].split(" ")[0],
                                  size=int(r["施策機会規模"]), dest=r["遷移先"], why=r["入れた理由"],
                                  say=next((v for k, v in r.items() if k.endswith("言い方")), ""), adds=[x for x in r.get("追加", "").split("・") if x],
                                  ch={c: "－" for c in CH}))
        a["ch"][r["施策"]] = r["初期適性"]
    return os.path.basename(p), list(by.values())


def main():
    if len(sys.argv) < 2:
        print(__doc__); sys.exit(1)
    case = sys.argv[1].rstrip("/")
    D = build(case)
    R = D["rules"]
    low = float(rv(R, "主な施策機会の下限"))
    st_rows = {}
    if D["strategies_file"]:
        st_rows = {r["theme_id"]: r for r in read_tsv(f"{case}/strategy/{D['strategies_file']}")}
    themes = []
    for t in D["themes"]:
        x = dict(t)
        x["state"] = st_rows.get(t["id"], {}).get("状態", "")
        x["reason"] = st_rows.get(t["id"], {}).get("理由", "")
        themes.append(x)
    cf, A = channel(case, D)
    warn = list(D["warnings"])
    planned, notes = plan(D) if D["decided"] else ([], [])
    if cf:
        key = lambda a: (a["no"], a["opp"], a["dest"], a["why"], tuple(sorted((k, v) for k, v in a["ch"].items() if not v.startswith("－"))))
        if sorted(map(key, A)) != sorted(map(key, planned)):
            warn.append(f"{cf} は今の判断・ルールで作り直した割当と違う。assign.py で作り直す")
        elif any(a["say"] != p["say"] or sorted(a["adds"]) != sorted(p["adds"]) for a, p in zip(sorted(A, key=key), sorted(planned, key=key))):
            warn.append(f"{cf} の言い方・追加の印が今の add と違う。assign.py で作り直す")
    elif D["decided"]:
        warn.append("strategy_channel_*.tsv がない。assign.py で作る")
    pg = D["page"]
    name = pg.get("案件名") or os.path.basename(case)
    rn = D["rule_note"]
    rule_text = (f"照合した{rn['matched']}テーマのうち、検索数の上位{float(rv(R, '重点の検索数上位の割合')):.0%}（{rn['top_n']}テーマ）か伸びが「{rn['grow']}」で、"
                 "今の商品で応えられるものを重点にしています。商品で応えられない条件があれば商品課題、照合していなければ保留です。")
    over = [f"{k}＝{v['value']}（{v['src']}）" for k, v in R.items() if v["src"] != "kit"]
    if over:
        rule_text += "　案件で変えたルール：" + "／".join(over)
    types = D["add"]["types"]
    add_rows = [dict(add_id=r["add_id"], kind_name=types[r["kind"]]["name"], targets=r["targets"], effects=r["effects"],
                     text="／".join(f"{k}：{v}" for k, v in r["values"].items() if v), src=r["meta"]["出典"], date=r["meta"]["日付"],
                     channels=types[r["kind"]]["channels"]) for r in D["add"]["rows"]]
    nopp = sum(len(t["opps"]) for t in themes)
    cls_of = {t["id"]: t["cls"] for t in themes}
    prows = [{"theme_id": p["theme"], "テーマ": p["tname"], "テーマの区分": cls_of.get(p["theme"], ""), "条件ID": p["cond"], "条件": p["text"],
              "種類": p["kind"], "比較の区分": p["compare"], "基本フローの分類": p["cls"], "商品課題（弱み）": p["weak"],
              "施策機会（O5）": p["o5"], "理由": p["why"], **({"区分": p["tier"]} if "tier" in p else {})} for p in D["product"]]
    if not D["weak_known"]:
        warn.append("照合に「商品課題（弱み）」の列がない（usp_match 2026.12.01c より前）。商品企画に渡す条件は分類が商品課題のものだけ")
    pf = None
    if prows:
        pf = new_name(f"{case}/strategy", f"商品企画_{name}", "tsv")
        write_tsv(pf, prows, PHEAD_V2 if D.get("v2") else PHEAD)
    lead = pg.get("リード") or (f"{pg.get('カテゴリ', '')}（{name}）。工程06の施策機会{nopp}件をもとに、テーマの区分・戦略への束ね方・順番・施策への割当を決めるシートです。"
                                 "ここで区分などを変えて試すこともできますが、正本はリポジトリの strategies_*.tsv です。")
    data = dict(
        kit=KIT, key=f"lm-strategy-{os.path.basename(case)}-{D['strategies_file'] or 'rec'}", decided=D["decided"],
        base=D["base"], strategies_file=D["strategies_file"], channel_file=cf, src=D["src"], all_cagr=D["all_cagr"],
        themes=themes, strategies=[dict(no=s["no"], name=s["name"], themes=s["themes"]) for s in D["strategies"]],
        weapons=D["weapons"], winfo=D["winfo"], product=prows, product_file=os.path.basename(pf) if pf else "", weapon_common=[rv(R, "共通の空白の武器名"), rv(R, "実績の武器名")],
        assign=A, say=D["say"], notes=notes, low=low, lowp=f"{low:.0%}",
        cond_max=max([(t["mamoru"] or 0) + (t["sugu"] or 0) + (t["kakunin"] or 0) + (t["kadai"] or 0) for t in themes] + [1]),
        add_rows=add_rows, canceled=D["add"]["canceled"], warnings=warn, log=log_rows(case),
        lead=lead, headline=pg.get("見出し", ""), rule_text=rule_text,
        **(dict(v2=True, segments=D.get("segments", [])) if D.get("v2") else {}))
    html = open(os.path.join(HERE, "sheet_template.html"), encoding="utf-8").read()
    for k, v in V2.items():
        html = html.replace(k, v if D.get("v2") else "")
    html = (html.replace("__TITLE__", f"{name} 戦略判断シート")
                .replace("__RESET__", "決めた案に戻す" if D["decided"] else "推奨案に戻す")
                .replace("__DATA__", json.dumps(data, ensure_ascii=False).replace("</", "<\\/")))
    out = new_name(f"{case}/strategy", f"戦略判断シート_{name}", "html")
    open(out, "w", encoding="utf-8").write(html)
    print(f"{out}：テーマ {len(themes)}・戦略 {len(D['strategies'])}・割当 {len(A)}（{cf}）・追加 {len(add_rows)}・ログ {max(len(data['log']) - 1, 0)}")
    print(f"{pf}：商品企画に渡す条件 {len(prows)}（テーマ {len({r['theme_id'] for r in prows})}）" if pf else "商品企画に渡す条件はない（ファイルは出さない）")
    for w in warn:
        print("警告：" + w)


if __name__ == "__main__":
    main()
