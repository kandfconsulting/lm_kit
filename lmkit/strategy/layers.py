"""戦略判断：層（①基礎 ②抜き出し ③追加 ④判断）を読むための共通部品。仕様は docs/戦略判断_仕様.md。
既存のファイルは書き換えない。出力は日付つきの新しいファイル（同じ日の2本目以降は末尾に b, c …）。"""
import os, re, csv, glob, json, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
CH = ["SEM", "SEO", "AIO", "SNS・Display", "LP・LPO", "商品企画"]
STAGE = {"O1": "解決手段の認知", "O2": "理解・不安の解消", "O3": "比較で選ばれる", "O4": "購入の後押し", "O5": "商品の改善"}


def read_tsv(p):
    with open(p, newline="", encoding="utf-8") as f:
        return [{k: (v or "").strip() for k, v in r.items() if k} for r in csv.DictReader(f, delimiter="\t")]


def write_tsv(p, rows, head=None):
    head = head or (list(rows[0].keys()) if rows else [])
    with open(p, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, head, delimiter="\t", lineterminator="\n", extrasaction="ignore")
        w.writeheader(); w.writerows(rows)


def split(v, sep="・"):
    return [x.strip() for x in str(v or "").split(sep) if x.strip()]


def latest(case, pattern):
    """日付つきファイルのうち最新（YYYYMMDD と末尾の b, c … の順）。"""
    fs = glob.glob(f"{case}/{pattern}")
    def key(p):
        m = re.search(r"_(\d{8})([b-z]?)\.[a-z]+$", os.path.basename(p))
        return (m.group(1), m.group(2)) if m else ("", os.path.basename(p))
    return sorted(fs, key=key)[-1] if fs else None


def today():
    return os.environ.get("LMKIT_DATE") or datetime.date.today().strftime("%Y%m%d")


def new_name(folder, stem, ext, date=None):
    """<stem>_YYYYMMDD.<ext> が既にあれば、いちばん後ろの次の b, c … を付ける。既存のファイルは上書きしない。"""
    date = date or today()
    sufs = [""] + [chr(c) for c in range(ord("b"), ord("z") + 1)]
    used = [i for i, suf in enumerate(sufs) if os.path.exists(f"{folder}/{stem}_{date}{suf}.{ext}")]
    i = (max(used) + 1) if used else 0  # 空き番は埋めない（最新が名前の並びで一番後ろになるように）
    if i < len(sufs):
        return f"{folder}/{stem}_{date}{sufs[i]}.{ext}"
    raise SystemExit(f"{stem}_{date} の名前が尽きた")


# ---- ルール（kitの既定 → 案件の add/rule の行で上書き） ----
def rules(case):
    R = {}
    for r in read_tsv(f"{HERE}/rules.tsv"):
        R[r["項目"]] = dict(value=r["値"], src="kit", note=r.get("説明", ""))
    add = merged_add(case)
    warn = []
    for r in add["rows"]:
        if r["kind"] != "rule":
            continue
        k, v = r["values"].get("項目", ""), r["values"].get("値", "")
        if k not in R:
            warn.append(f"rule {r['add_id']}：項目「{k}」は rules.tsv にない。読まない"); continue
        R[k] = dict(value=v, src=r["add_id"], note=R[k]["note"])
    return R, warn


def rv(R, k):
    return R[k]["value"]


def merged_add(case):
    """③：add.py の読み方（add_id ごとに最新、取消を外す）で有効な行をまとめる。"""
    import importlib.util
    spec = importlib.util.spec_from_file_location("lm_add", f"{HERE}/add.py")
    m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m)
    types, rows, warn = m.load(case)
    live, gone = m.latest(rows)
    return dict(types=types, rows=sorted(live, key=lambda r: (r["kind"], r["add_id"])),
                canceled=sorted(f'{r["kind"]}:{r["add_id"]}' for r in gone), warnings=warn)


# ---- 案件の設定（strategy/conf/） ----
def conf(case):
    d = f"{case}/strategy/conf"
    out = dict(page={}, theme={}, weapons=[])
    if os.path.exists(f"{d}/page_text.tsv"):
        out["page"] = {r["キー"]: r["値"] for r in read_tsv(f"{d}/page_text.tsv")}
    if os.path.exists(f"{d}/theme_text.tsv"):
        out["theme"] = {r["theme_id"]: r for r in read_tsv(f"{d}/theme_text.tsv")}
    if os.path.exists(f"{d}/weapons.tsv"):
        out["weapons"] = read_tsv(f"{d}/weapons.tsv")
    return out


def load_json(p):
    return json.load(open(p, encoding="utf-8"))
