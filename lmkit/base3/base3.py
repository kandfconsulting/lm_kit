#!/usr/bin/env python3
"""X4 結合：顧客側（基本DB・ペルソナCEPの属性表 x/attrs）と事業者側（x/biz_tags）を タグID で結合し、
タグごとに 差別化の候補・一部と差・同質・弱み・共通の空白・差なし（△）の区分をつける。施策の前段が読む表。
実験（3つのDBを基盤にする工程）。共通ブリーフ・照合（lm-usp-match）は読まない。既存のスクリプトは書き換えない
（区分の決め方は lmkit/usp_match/match.py の「比較（商品ごとの最良）」と同じ規則を関数にして使う）。

  python3 -I lmkit/base3/base3.py <案件フォルダ> [--biz x/biz_tags_*.tsv] [--db p1/基本データベース_*.xlsx]

読むもの（すべて読むだけ）
  x/tag_ids.tsv（タグID）・kit の common_ids.tsv（共通の条件 CM）
  x/attrs/theme_x2_*・seg_x2_*・crit_x2_*（最新）
  x/biz_tags_*.tsv（最新。状態＝案 の行があれば警告）
  基本DB（tag_ids.tsv の「出典」の版。--db で変えられる）の「基本DB」シート（KW NO とタグ）
  p3/事業者側DB_*.xlsx の「提供単位」（ブランドの 自社／競合）

決まり（2026-12-03 ユーザー判断）
  応えるか → 段階：応える＝○・触れているだけ＝△・応えない＝×（事業者側DBに「記載なし」）。
  そのブランドのパーツ・仕様にタグが1行もない（書いていないだけ）＝「空白」。表示は空白、区分の判定は × と同じ。
  ブランドの値は、そのブランドの行（採否＝採る）の最良。自社が○で競合に○がなければ 差別化の候補、など（match.py と同じ）。
  条件外（新タグ候補）は tag_ids.tsv に足さず、「条件外の訴求」シートに別枠で出す（ある／ないで区分）。

出力：<案件>/x/結合_YYYYMMDD.xlsx と 検査 x/結合_検査_YYYYMMDD.md（同じ日の2本目以降は b, c …。日付は LMKIT_DATE）。
"""
import argparse, csv, datetime, glob, os, re, sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))
GR = {"○": 3, "△": 2, "×": 1}
ANS = {"応える": "○", "触れているだけ": "△", "応えない": "×"}
BLANK = "空白"
OUTSIDE = "条件外"
SEG0 = "SEG00"


def die(msg):
    print(f"base3：{msg}")
    sys.exit(1)


def read_tsv(p):
    if not os.path.exists(p):
        die(f"{p} がない")
    with open(p, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.reader(f, delimiter="\t", quoting=csv.QUOTE_NONE))
    h = [c.strip() for c in rows[0]]
    return [dict(zip(h, [c.strip() for c in r] + [""] * (len(h) - len(r)))) for r in rows[1:] if any(c.strip() for c in r)]


def sv(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def latest(case, pat, exclude=None):
    fs = sorted(f for f in glob.glob(os.path.join(case, pat)) if not (exclude and exclude in os.path.basename(f)))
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


def xl_rows(path, name):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if name not in wb.sheetnames:
        die(f"{os.path.basename(path)} にシート「{name}」がない")
    it = wb[name].iter_rows(values_only=True)
    h = [sv(c) for c in next(it)]
    return [dict(zip(h, [sv(c) for c in r])) for r in it if any(c is not None for c in r)]


def ids(s):
    return [x for x in re.split("[・／]", s) if x]


# ---------------------------------------------------------------- 区分（match.py の比較と同じ規則）
def classify(o, rivals):
    """o：自社の段階（○△×）、rivals：{ブランド: 段階}。空白は × として渡す。返す：(区分, 差がつく相手, 上の相手)"""
    rk = {b: x for b, x in rivals.items() if x in GR}
    below = [b for b, x in rk.items() if GR[x] < GR.get(o, 0)]
    above = [b for b, x in rk.items() if GR[x] > GR.get(o, 0)]
    if o not in GR:
        cls = "自社が不明"
    elif o == "○" and rk and not any(x == "○" for x in rk.values()):
        cls = "差別化の候補"
    elif o == "○" and not rk:
        cls = "差別化の候補（競合は不明）"
    elif o == "○" and below:
        cls = "一部と差"
    elif o == "○":
        cls = "同質"
    elif above:
        cls = "弱み"
    elif o == "×" and all(x == "×" for x in rk.values()):
        cls = "共通の空白"
    else:
        cls = "差なし（△）"
    return cls, below, above


def best(vals):
    v = [x for x in vals if x in GR]
    return max(v, key=lambda x: GR[x]) if v else BLANK


def lp_fit(lp, spec, o):
    if lp == "○":
        return "今のLPで受けられる"
    if spec == "○":
        return "訴求を足せば受けられる（仕様にある）"
    if o == "△":
        return "触れているだけ（具体を足す）"
    if o == "×" and (lp == "×" or spec == "×"):
        return "記載なし（商品・情報で応えられるかを事業側に確かめる）"
    return "自社に材料なし（商品・情報を足す）"


# ---------------------------------------------------------------- 本体
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--biz")
    ap.add_argument("--db")
    a = ap.parse_args()
    case = os.path.abspath(a.case)
    errs, warns = [], []

    # タグ
    T = {}
    for r in read_tsv(os.path.join(case, "x", "tag_ids.tsv")):
        T[r["タグID"]] = dict(区分=r["区分"], タグ=r["タグ"], 該当KW数=r.get("該当KW数", ""), 出典=r.get("出典", ""), 共通="")
    for r in read_tsv(os.path.join(HERE, "common_ids.tsv")):
        T[r["タグID"]] = dict(区分=r["区分"], タグ=r["タグ"], 該当KW数="", 出典="kit common_ids.tsv", 共通="○")
    name2id = {}
    for k, t in T.items():
        name2id[(t["区分"], t["タグ"])] = k

    # 顧客側の属性表
    fth = latest(case, "x/attrs/theme_x2_*.tsv")
    fsg = latest(case, "x/attrs/seg_x2_*.tsv")
    fcr = latest(case, "x/attrs/crit_x2_*.tsv")
    TH, SG, CR = read_tsv(fth), read_tsv(fsg), read_tsv(fcr)

    # 事業者側のタグ
    fbz = a.biz or latest(case, "x/biz_tags_2*.tsv")
    BZ = read_tsv(fbz)
    n_an = sum(1 for r in BZ if r["状態"] == "案")
    if n_an:
        warns.append(f"事業者側のタグに 状態＝案 が {n_an} 行ある（人の確定前の値で結合した）")
    BZ = [r for r in BZ if r["採否"] == "採る" and r["状態"] != "取消"]

    # ブランドの自社／競合
    fbiz = latest(case, "p3/事業者側DB_*.xlsx")
    side = {}
    for r in xl_rows(fbiz, "提供単位"):
        side.setdefault(r["ブランド"], r["区分"])
    own = [b for b, s in side.items() if s == "自社"]
    rivals = [b for b, s in side.items() if s != "自社"]
    if len(own) != 1:
        die(f"自社のブランドが1つでない：{own}")
    own = own[0]
    brands = [own] + rivals
    for r in BZ:
        if r["ブランド"] not in side:
            errs.append(f"{r['対象ID']}：ブランド {r['ブランド']} が提供単位にない")

    # 基本DB（KW NO × タグID）
    src = {t["出典"] for t in T.values() if t["出典"].endswith(".xlsx")}
    fdb = a.db or (os.path.join(case, "p1", sorted(src)[-1]) if src else latest(case, "p1/基本データベース_*.xlsx"))
    if len(src) > 1:
        warns.append(f"tag_ids.tsv の出典が複数：{sorted(src)}（最後の版を使った）")
    KW = xl_rows(fdb, "基本DB")
    COLB = {"①-b 悩み": "悩み", "①-b 属性・状況": "属性・状況", "①-b こだわり条件": "こだわり条件", "①-b 絞り込み表現": "絞り込み表現"}
    kwtag = []
    for r in KW:
        for c, kb in COLB.items():
            for nm in [x for x in r.get(c, "").split("／") if x]:
                k = name2id.get((kb, nm))
                if not k:
                    errs.append(f"基本DB NO {r['NO']}：{c} のタグ「{nm}」が tag_ids.tsv にない")
                    continue
                kwtag.append(dict(NO=r["NO"], KW=r["KW"], 区分=r["区分"], 検索数=r.get("検索数（直近3ヶ月平均）", ""),
                                  対象外=r.get("⑤ 対象外", ""), タグID=k, タグ=nm))
    kwn = {}
    vol = {}
    for x in kwtag:
        kwn[x["タグID"]] = kwn.get(x["タグID"], 0) + 1
        if not x["対象外"]:
            try:
                vol[x["タグID"]] = vol.get(x["タグID"], 0) + float(x["検索数"] or 0)
            except ValueError:
                pass
    for k, t in T.items():
        if not t["共通"] and t["該当KW数"] and int(t["該当KW数"]) != kwn.get(k, 0):
            errs.append(f"{k}：該当KW数が tag_ids.tsv（{t['該当KW数']}）と基本DB（{kwn.get(k, 0)}）で違う")

    # 顧客側で出る場所
    where = {k: [] for k in T}
    kub = {k: [] for k in T}
    for th in TH:
        for k in ids(th["タグID"]):
            if k not in T:
                errs.append(f"テーマ {th['theme_id']}：タグID {k} が tag_ids.tsv にない")
                continue
            where[k].append(f"{th['theme_id']}（テーマ）")
    for c in CR:
        k = c["タグID"]
        if k not in T:
            errs.append(f"区分 {c['区分ID']}：タグID {k} が tag_ids.tsv にない")
            continue
        where[k].append(f"{c['theme_id']}（条件）")
        kub[k].append(c["区分"])
    segrole = {k: [] for k in T}
    for s in SG:
        for k in ids(s.get("必須の条件ID", "")):
            segrole.setdefault(k, []).append(f"{s['セグメントID']} 必須")
        for k in ids(s.get("優先の条件ID", "")):
            segrole.setdefault(k, []).append(f"{s['セグメントID']} 優先")
        for k in ids(s.get("属性のタグID", "")):
            segrole.setdefault(k, []).append(f"{s['セグメントID']} 属性")

    if errs:
        print("止めました（直して再実行）：")
        for e in errs:
            print(" -", e)
        sys.exit(1)

    # タグ×ブランド
    TB = {}
    for k in T:
        row = {}
        for b in brands:
            rs = [r for r in BZ if r["タグID"] == k and r["ブランド"] == b]
            g_all = best([ANS.get(r["応えるか"], "") for r in rs])
            g_lp = best([ANS.get(r["応えるか"], "") for r in rs if r["種類"] == "パーツ"])
            g_sp = best([ANS.get(r["応えるか"], "") for r in rs if r["種類"] == "仕様"])
            ok = [r["対象ID"] for r in rs if r["応えるか"] == "応える"]
            row[b] = dict(g=g_all, lp=g_lp, sp=g_sp, n=len(rs), ok=ok, ids=[r["対象ID"] for r in rs])
        o = row[own]["g"]
        cmpv = lambda g: "×" if g == BLANK else g
        cls, below, above = classify(cmpv(o), {b: cmpv(row[b]["g"]) for b in rivals})
        TB[k] = dict(row=row, cls=cls, below=below, above=above, fit=lp_fit(row[own]["lp"], row[own]["sp"], cmpv(o)))

    # ---------------------------------------------------------------- Excel
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    COL = {"一部と差": "EAF4E4", "差別化の候補": "D9EAD3", "差別化の候補（競合は不明）": "D9EAD3", "弱み": "F4CCCC",
           "共通の空白": "FFF2CC", "同質": "EFEFEF"}

    def put(name, head, rows, widths=None, clscol="比較の区分"):
        ws = wb.create_sheet(name)
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True)
            c.fill = PatternFill("solid", fgColor="DDE4EE")
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for r in rows:
            ws.append([r.get(h, "") for h in head])
        ci = head.index(clscol) + 1 if clscol in head else None
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            if ci and row[ci - 1].value in COL:
                row[ci - 1].fill = PatternFill("solid", fgColor=COL[row[ci - 1].value])
        ws.freeze_panes = "B2" if name != "説明" else None
        for i, h in enumerate(head):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = (widths or {}).get(h, 14)
        if len(rows):
            ws.auto_filter.ref = ws.dimensions
        return ws

    def cmp_cols(k):
        t = TB[k]
        d = {}
        for b in brands:
            x = t["row"][b]
            d[b] = x["g"] + (f"（{x['n']}行）" if x["n"] else "")
        d.update(比較の区分=t["cls"], 差がつく相手="・".join(t["below"]), 上の相手="・".join(t["above"]),
                 自社LPでの扱い=t["fit"], 自社のLP=t["row"][own]["lp"], 自社の仕様=t["row"][own]["sp"],
                 応える根拠_自社="・".join(t["row"][own]["ok"]),
                 応える根拠_競合=" ／ ".join(f"{b}:{'・'.join(t['row'][b]['ok'])}" for b in rivals if t["row"][b]["ok"]))
        return d

    CMPH = brands + ["比較の区分", "差がつく相手", "上の相手", "自社LPでの扱い", "自社のLP", "自社の仕様", "応える根拠_自社", "応える根拠_競合"]
    W = {"タグ": 26, "テーマ名": 22, "顧客側で出る場所": 30, "セグメントでの扱い": 20, "比較の区分": 14, "自社LPでの扱い": 26,
         "応える根拠_自社": 22, "応える根拠_競合": 30, "内容": 60, "根拠": 40, "KW": 30, "人物像": 40, "対象ID": 30}

    # 説明
    exp = [
        ("この表", "顧客側（基本DB・ペルソナCEPの属性表）と事業者側（事業者側DBのタグ）を タグID で結合し、タグごとに自社と競合の比較の区分をつけた。施策の前段はこの表から必要な行を取る（共通ブリーフ・照合は使わない）。"),
        ("入力", f"tag_ids：x/tag_ids.tsv／共通の条件：kit common_ids.tsv／属性表：{os.path.basename(fth)}・{os.path.basename(fsg)}・{os.path.basename(fcr)}／事業者側のタグ：{os.path.basename(fbz)}／基本DB：{os.path.basename(fdb)}／自社・競合：{os.path.basename(fbiz)} の提供単位"),
        ("鍵", "KW NO（基本DB）・theme_id／セグメントID／区分ID（ペルソナCEP）・タグID（KW分類表のタグ。CM は共通の条件の固定ID）・対象ID（事業者側DBのパーツ LP_ID-no と仕様 商品ID-項目ID）"),
        ("段階", "○＝応える（条件を満たすと具体的に示す）／△＝触れているだけ／×＝応えない（事業者側DBに「記載なし」）／空白＝そのブランドのパーツ・仕様にタグが1行もない（書いていないだけ。区分の判定は × と同じ）。ブランドの値は採った行の最良。（n行）はタグが付いた行数"),
        ("比較の区分", "差別化の候補＝自社○・競合に○なし／一部と差＝自社○で、○でない競合がいる（差がつく相手）／同質＝自社も全競合も○（出場条件）／弱み＝自社より上の競合がいる（上の相手）／共通の空白＝全社が×か空白（先に応えれば差になりうる）／差なし（△）＝それ以外（自社△で競合も△以下 など）。規則は lm-usp-match の match.py と同じ"),
        ("自社LPでの扱い", "今のLPで受けられる＝自社のパーツで○／訴求を足せば受けられる（仕様にある）＝仕様で○だがLPでは○でない／触れているだけ（具体を足す）／記載なし（事業側に確かめる）／自社に材料なし（商品・情報を足す）"),
        ("シート", "タグ別＝タグ1行（全タグ）／テーマ×タグ＝テーマごとのタグ（テーマのタグ・条件・共通の条件）／セグメント＝購買セグメントとタイプの必須・優先・属性のタグ／KW×タグ＝基本DBのKW NO とタグID／根拠_事業者側＝結合に使った事業者側の行／条件外の訴求＝顧客側のタグにない事業者側の訴求（新タグ候補。tag_ids には足していない）"),
        ("直し", "DBは書き換えない。前段での調整・直しは x/overrides.tsv に残す。事業者側の判定を直すときは x/conf/biz_judge.tsv を直して biz_tags_x.py → base3.py の順に再実行"),
    ]
    put("説明", ["項目", "内容"], [dict(項目=a_, 内容=b_) for a_, b_ in exp], {"項目": 16, "内容": 120}, clscol=None)

    # タグ別
    rows = []
    for k, t in T.items():
        d = dict(タグID=k, 区分=t["区分"], タグ=t["タグ"], 該当KW数=t["該当KW数"] if not t["共通"] else "（共通の条件）",
                 月の検索数=int(vol.get(k, 0)) if not t["共通"] else "",
                 顧客側で出る場所="・".join(where[k]) if where[k] else ("（全テーマ共通）" if t["共通"] else "（テーマ・条件に出ない）"),
                 区分_条件="・".join(sorted(set(kub[k]))), セグメントでの扱い="・".join(segrole.get(k, [])))
        d.update(cmp_cols(k))
        rows.append(d)
    put("タグ別", ["タグID", "区分", "タグ", "該当KW数", "月の検索数", "顧客側で出る場所", "区分_条件", "セグメントでの扱い"] + CMPH, rows,
        dict(W, 該当KW数=10, 月の検索数=10, 区分_条件=12))

    # テーマ×タグ
    rows = []
    thh = ["theme_id", "テーマ名", "テーマの種類", "規模", "主なセグメント", "主なタイプ"]
    for th in TH:
        base = {h: th.get(h, "") for h in thh}
        items = [(k, "テーマのタグ", "", "", "") for k in ids(th["タグID"])]
        items += [(c["タグID"], "条件", c["区分ID"], c["区分"], c["確度"]) for c in CR if c["theme_id"] == th["theme_id"]]
        items += [(k, "共通の条件", "", "", "") for k, t in T.items() if t["共通"]]
        if not ids(th["タグID"]):
            rows.append(dict(base, 役割="テーマのタグ", タグID="", タグ="（タグなし：" + th.get("含むタグ", "") + "）", 比較の区分="タグなし"))
        for k, role, cid, kb, kd in items:
            d = dict(base, 役割=role, 区分ID=cid, 区分=kb, 確度=kd, タグID=k, タグ=T[k]["タグ"])
            d.update(cmp_cols(k))
            rows.append(d)
    put("テーマ×タグ", thh + ["役割", "区分ID", "区分", "確度", "タグID", "タグ"] + CMPH, rows, dict(W, theme_id=9, 規模=9, 役割=12, 区分ID=12))

    # セグメント
    rows = []
    for s in SG:
        for role, col in [("必須", "必須の条件ID"), ("優先", "優先の条件ID"), ("属性", "属性のタグID")]:
            for k in ids(s.get(col, "")):
                d = dict(セグメントID=s["セグメントID"], 層=s["層"], 名前=s["名前"], 規模の割合=s.get("規模の割合", ""),
                         下限未満=s.get("下限未満", ""), 役割=role, タグID=k, タグ=T[k]["タグ"])
                d.update(cmp_cols(k))
                rows.append(d)
    put("セグメント", ["セグメントID", "層", "名前", "規模の割合", "下限未満", "役割", "タグID", "タグ"] + CMPH, rows, dict(W, 名前=24))

    # KW×タグ
    put("KW×タグ", ["NO", "KW", "区分", "検索数", "対象外", "タグID", "タグ"], kwtag, dict(W, NO=7, 検索数=9, 対象外=8), clscol=None)

    # 根拠_事業者側
    order = {k: i for i, k in enumerate(T)}
    bz = sorted([r for r in BZ if r["タグID"] != OUTSIDE], key=lambda r: (order.get(r["タグID"], 999), brands.index(r["ブランド"]) if r["ブランド"] in brands else 9, r["対象ID"]))
    bh = ["タグID", "タグ", "ブランド", "対象ID", "種類", "位置", "内容", "付け方", "当たった語", "応えるか", "根拠"]
    for r in bz:
        r["段階"] = ANS.get(r["応えるか"], "")
    put("根拠_事業者側", bh[:9] + ["段階"] + bh[9:], bz, dict(W, 対象ID=10), clscol=None)

    # 条件外の訴求
    out = {}
    for r in BZ:
        if r["タグID"] == OUTSIDE:
            out.setdefault(r["新タグ候補"] or "（名前なし）", []).append(r)
    rows = []
    for nm, rs in out.items():
        d = dict(新タグ候補=nm)
        pres = {}
        for b in brands:
            x = [r["対象ID"] for r in rs if r["ブランド"] == b]
            d[b] = "・".join(x) if x else BLANK
            pres[b] = "○" if x else "×"
        cls, below, above = classify(pres[own], {b: pres[b] for b in rivals})
        d.update(比較の区分=cls, 差がつく相手="・".join(below), 上の相手="・".join(above),
                 根拠=" ／ ".join(f"{r['対象ID']}：{r['根拠']}" for r in rs))
        rows.append(d)
    put("条件外の訴求", ["新タグ候補"] + brands + ["比較の区分", "差がつく相手", "上の相手", "根拠"], rows, dict(W, 新タグ候補=30, 根拠=70, **{b: 24 for b in brands}))

    fx = out_path(case, "結合", "xlsx")
    wb.save(fx)

    # ---------------------------------------------------------------- 検査
    from collections import Counter
    cc = Counter(TB[k]["cls"] for k in T)
    used = [k for k in T if where[k] or T[k]["共通"]]
    cu = Counter(TB[k]["cls"] for k in used)
    md = [f"# X4 結合 検査（{os.path.basename(fx)}）", "",
          f"- 入力：{os.path.basename(fth)}・{os.path.basename(fsg)}・{os.path.basename(fcr)}・{os.path.basename(fbz)}・{os.path.basename(fdb)}・x/tag_ids.tsv・kit common_ids.tsv",
          f"- 自社：{own}／競合：{'・'.join(rivals)}",
          f"- タグ：{len(T)}（顧客側のテーマ・条件に出る {sum(1 for k in T if where[k])}・共通の条件 {sum(1 for k in T if T[k]['共通'])}）",
          f"- 事業者側の行（採る）：{len(BZ)}（条件外 {sum(1 for r in BZ if r['タグID'] == OUTSIDE)}）",
          f"- KW×タグ：{len(kwtag)} 行（該当KW数は tag_ids.tsv とすべて一致）",
          f"- 比較の区分（全タグ）：{dict(cc)}",
          f"- 比較の区分（テーマ・条件に出るタグと共通の条件）：{dict(cu)}", ""]
    if warns:
        md += ["## 警告", ""] + [f"- {w}" for w in warns] + [""]
    md += ["## タグ別の区分", "", "| タグID | タグ | 出る場所 | " + " | ".join(brands) + " | 区分 | 自社LPでの扱い |",
           "|---|---|---|" + "---|" * len(brands) + "---|---|"]
    for k in T:
        t = TB[k]
        md.append(f"| {k} | {T[k]['タグ']} | {'・'.join(where[k] + segrole.get(k, [])) or ('共通' if T[k]['共通'] else '—')} | "
                  + " | ".join(t["row"][b]["g"] for b in brands) + f" | {t['cls']} | {t['fit']} |")
    md += ["", "## 条件外の訴求", ""] + [f"- {r['新タグ候補']}：" + "・".join(f"{b} {r[b]}" for b in brands) + f" → {r['比較の区分']}" for r in rows]
    fm = out_path(case, "結合_検査", "md")
    with open(fm, "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    print(f"出力：{fx}\n検査：{fm}")
    for w in warns:
        print("警告：", w)


if __name__ == "__main__":
    main()
