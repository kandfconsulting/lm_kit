#!/usr/bin/env python3
"""タグ付きの事業者側DB（lm-3c-persona の入力）：事業者側DB（p3）の写しに、事業者側のタグ（p3/biz_tags_*.tsv）を足した「タグ付き」の事業者側DB を作る。
元の事業者側DB は書き換えない（写しを p3/ に書く）。シート・切り抜き画像・式は元のまま残す。

  python3 -I lmkit/tags/biz_db_tagged.py <案件フォルダ> [--biz p3/事業者側DB_*.xlsx] [--tags p3/biz_tags_*.tsv]

足すもの
- 「メッセージ_LPパーツ」「特徴」「パーツDB_L..」の右端に5列：対象ID・応える・触れているだけ・応えない・条件外／新タグ候補
  （値は「タグID タグ」を「／」でつなぐ。採否＝外す の行は入れない）。足した列の見出しは緑。
- シート「タグ_説明」（先頭から2枚目）・「タグ_一覧」（biz_tags の行そのまま）・「タグ×ブランド」（タグ_一覧 を数える式）・「タグIDの表」。
出力：<案件>/p3/事業者側DB_タグ付き_<案件名>_YYYYMMDD.xlsx（同じ日の2本目以降は b, c …）。biz_tags は既定で p3/ の最新。
"""
import argparse, copy, csv, datetime, glob, os, re, sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
ADD = ["対象ID", "応える", "触れているだけ", "応えない", "条件外／新タグ候補"]
HEAD_FILL = PatternFill("solid", fgColor="1E6B52")   # 足した列・シートの見出し（元の見出しは紺）
HEAD_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BODY = Font(name="Arial", size=10)
WRAP = Alignment(wrap_text=True, vertical="top")


def die(msg):
    print(f"biz_db_tagged：{msg}")
    sys.exit(1)


def read_tsv(p):
    with open(p, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.reader(f, delimiter="\t", quoting=csv.QUOTE_NONE))
    h = rows[0]
    return h, [dict(zip(h, r + [""] * (len(h) - len(r)))) for r in rows[1:] if any(r)]


def latest(case, pat):
    fs = sorted(glob.glob(os.path.join(case, pat)), key=lambda p: (re.sub(r"[b-j]?\.\w+$", "", p), p))
    if not fs:
        die(f"{pat} が見つからない")
    return fs[-1]


def header(ws):
    return {str(c.value).strip(): c.column for c in ws[1] if c.value is not None}


def add_cols(ws, idf, by):
    """idf(行の値の辞書)→対象ID。右端に5列を足す"""
    h = header(ws)
    if "応える" in h:
        die(f"シート「{ws.title}」には、もうタグの列がある")
    c0 = ws.max_column + 1
    body_font = copy.copy(ws.cell(2, 1).font) if ws.max_row >= 2 else BODY
    for i, name in enumerate(ADD):
        c = ws.cell(1, c0 + i, name)
        c.fill, c.font, c.alignment = HEAD_FILL, HEAD_FONT, Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c0 + i)].width = 10 if i == 0 else 30
    n = 0
    for r in range(2, ws.max_row + 1):
        vals = {k: ws.cell(r, col).value for k, col in h.items()}
        if not any(v is not None for v in vals.values()):
            continue
        tid = idf(vals)
        rows = by.get(tid, [])
        n += bool(rows)
        cells = [tid,
                 "／".join(f"{x['タグID']} {x['タグ']}" for x in rows if x["応えるか"] == "応える"),
                 "／".join(f"{x['タグID']} {x['タグ']}" for x in rows if x["応えるか"] == "触れているだけ"),
                 "／".join(f"{x['タグID']} {x['タグ']}" for x in rows if x["応えるか"] == "応えない"),
                 "／".join(x["新タグ候補"] or "条件外" for x in rows if x["タグID"] in ("", "条件外"))]
        for i, v in enumerate(cells):
            c = ws.cell(r, c0 + i, v or None)
            c.font, c.alignment = body_font, WRAP
    if ws.auto_filter.ref:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    return n


def new_sheet(wb, title, header_row, rows, widths):
    ws = wb.create_sheet(title)
    ws.append(header_row)
    for c in ws[1]:
        c.fill, c.font, c.alignment = HEAD_FILL, HEAD_FONT, Alignment(wrap_text=True, vertical="center")
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font, c.alignment = BODY, WRAP
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    return ws


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("case")
    ap.add_argument("--biz")
    ap.add_argument("--tags")
    a = ap.parse_args()
    case = os.path.abspath(a.case)
    biz = a.biz or latest(case, "p3/事業者側DB_*.xlsx")
    tags = a.tags or latest(case, "p3/biz_tags_2*.tsv")
    th, T = read_tsv(tags)
    take = [r for r in T if r["採否"] == "採る"]
    by = {}
    for r in take:
        by.setdefault(r["対象ID"], []).append(r)

    wb = openpyxl.load_workbook(biz)   # 画像・式を残すため、data_only にしない
    n_img = sum(len(ws._images) for ws in wb.worksheets)
    got = {}
    got["メッセージ_LPパーツ"] = add_cols(wb["メッセージ_LPパーツ"], lambda v: f"{v['LP_ID']}-{int(float(v['no'])):02d}", by)
    got["特徴"] = add_cols(wb["特徴"], lambda v: f"{v['対象ID']}-{v['項目ID']}", by)
    for name in wb.sheetnames:
        if name.startswith("パーツDB_"):
            got[name] = add_cols(wb[name], lambda v: f"{v['LP_ID']}-{int(float(v['順番'])):02d}", by)
    # 漏れの検査：biz_tags の対象ID が「メッセージ_LPパーツ」「特徴」に出たか（足した対象ID列＝右端から5列目）
    ids, seen = set(by), set()
    for name in ["メッセージ_LPパーツ", "特徴"]:
        ws = wb[name]
        col = ws.max_column - 4
        seen |= {ws.cell(r, col).value for r in range(2, ws.max_row + 1)}
    miss = sorted(ids - seen)
    if miss:
        die(f"biz_tags の対象ID が事業者側DB にない：{'、'.join(miss)}")

    # タグIDの表
    tag_rows = []
    for p in [os.path.join(case, "p1", "tag_ids.tsv"), os.path.join(HERE, "common_ids.tsv")]:
        _, rr = read_tsv(p)
        tag_rows += [[r["タグID"], r["区分"], r["タグ"], r["判定語"]] for r in rr]

    # タグ_一覧（biz_tags そのまま）
    ws_list = new_sheet(wb, "タグ_一覧", th, [[r[c] for c in th] for r in T], [10, 7, 7, 7, 12, 18, 50, 8, 12, 22, 14, 12, 7, 12, 6, 6, 45, 24, 14])
    ws_list.auto_filter.ref = f"A1:{get_column_letter(len(th))}{ws_list.max_row}"
    n = ws_list.max_row
    col = {h: get_column_letter(i + 1) for i, h in enumerate(th)}

    # タグ×ブランド（式で数える）
    brands = []
    for r in T:
        if r["ブランド"] and r["ブランド"] not in brands:
            brands.append(r["ブランド"])
    hdr = ["タグID", "区分", "タグ"] + [f"{b}：応える" for b in brands] + [f"{b}：触れているだけ" for b in brands] + [f"{b}：応えない" for b in brands]
    ws_m = new_sheet(wb, "タグ×ブランド", hdr, [], [8, 12, 30] + [11] * (3 * len(brands)))
    rng = lambda c: f"'タグ_一覧'!${col[c]}$2:${col[c]}${n}"
    for i, t in enumerate(tag_rows, 2):
        ws_m.cell(i, 1, t[0]); ws_m.cell(i, 2, t[1]); ws_m.cell(i, 3, t[2])
        for k, ans in enumerate(["応える", "触れているだけ", "応えない"]):
            for j, b in enumerate(brands):
                cc = 4 + k * len(brands) + j
                ws_m.cell(i, cc, f'=COUNTIFS({rng("タグID")},$A{i},{rng("ブランド")},"{b}",{rng("採否")},"採る",{rng("応えるか")},"{ans}")')
        for c in ws_m[i]:
            c.font, c.alignment = BODY, WRAP
            if c.column > 3:
                c.number_format = '0;-0;"—"'
                c.alignment = Alignment(horizontal="center", vertical="top")
    ws_m.cell(len(tag_rows) + 3, 1, "数＝タグ_一覧 で、そのタグ・ブランドの「採る」行を応えるかごとに数えた数（式）。—＝0。").font = BODY

    new_sheet(wb, "タグIDの表", ["タグID", "区分", "タグ", "判定語"], tag_rows, [8, 12, 34, 80])

    # タグ_説明（2枚目に置く）
    exp = [
        ["このファイル", "事業者側DB（" + os.path.basename(biz) + "）の写しに、事業者側のタグを足したもの。元の事業者側DB は書き換えていない。シート・切り抜き画像・式は元のまま"],
        ["タグの元", os.path.relpath(tags, case) + "（判定は p3/conf/biz_judge.tsv・biz_words.tsv。状態＝" + "・".join(sorted({r['状態'] for r in T})) + "）"],
        ["足した列", "「メッセージ_LPパーツ」「特徴」「パーツDB_L..」の右端の緑の見出し5列：対象ID・応える・触れているだけ・応えない・条件外／新タグ候補。値は「タグID タグ」を「／」でつないだもの"],
        ["対象ID", "パーツ＝LP_ID-順番（例 L01-02）、仕様＝商品ID-項目ID（例 P01-F01）"],
        ["応える", "そのタグの条件を満たすと、具体的に示している"],
        ["触れているだけ", "悩みとして挙げる・言葉が出るだけ・数字がない"],
        ["応えない", "事業者側DBに「記載なし」「確認できず」とある（書いていないだけのものは入れていない）"],
        ["条件外／新タグ候補", "顧客側のタグ（基本DBの KW分類表）にない内容。新タグ候補はタグIDの表には足していない"],
        ["外したもの", "判定語は当たったが意味が違う（例：比較相手の「航空機リース」とリース）。足した列には入れず、タグ_一覧 に 採否＝外す で残す"],
        ["タグ_一覧", "パーツ・仕様×タグID の行（付け方：判定語／事業者側の判定語／寄せた、当たった語、根拠つき）"],
        ["タグ×ブランド", "タグ_一覧 を数える式。どのタグに、どの会社が応えているかの一覧"],
        ["タグIDの表", "顧客側のタグ（p1/tag_ids.tsv、悩み PN・属性・状況 AT・こだわり条件 CR・絞り込み表現 FL）と共通の条件（CM01〜03）"],
    ]
    ws_e = new_sheet(wb, "タグ_説明", ["項目", "内容"], exp, [18, 110])
    wb.move_sheet(ws_e, offset=-(len(wb.sheetnames) - 2))

    name = re.sub(r"^事業者側DB_", "事業者側DB_タグ付き_", re.sub(r"_\d{8}[b-j]?\.xlsx$", "", os.path.basename(biz)))
    d = os.environ.get("LMKIT_DATE") or datetime.date.today().strftime("%Y%m%d")
    for suf in [""] + list("bcdefghij"):
        out = os.path.join(case, "p3", f"{name}_{d}{suf}.xlsx")
        if not os.path.exists(out):
            break
    wb.save(out)
    n_img2 = sum(len(ws._images) for ws in openpyxl.load_workbook(out).worksheets)
    if n_img2 != n_img:
        die(f"画像の数が変わった（{n_img}→{n_img2}）")
    print(f"出力：{os.path.relpath(out, case)}（画像 {n_img2}枚）")
    for k, v in got.items():
        print(f"- {k}：タグのある行 {v}")


if __name__ == "__main__":
    main()
