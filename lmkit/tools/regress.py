#!/usr/bin/env python3
"""比べるスクリプト：試行案件を2つの kit（前の版と新しい版）で全工程動かし、出力の違いと工程ごとの時間を1本の報告にする。

  python3 -I lmkit/tools/regress.py <案件フォルダ> --old <kitのlmkit> --new <kitのlmkit>
          [--from <工程>] [--to <工程>] [--out <報告.md>] [--date YYYYMMDD] [--keep <作業フォルダ>]
          [--cep-reach <cep_reach.py>] [--line-sel <選択.tsv>] [--cells N] [--timeout 秒]

- 案件フォルダは作業用に2つ写し（旧・新）、それぞれで同じ命令を順に動かす。元の案件フォルダは書き換えない。
- LMKIT_DATE を固定する（既定 20991231。案件の既存の日付より後にして、出力が「最新」として次の工程に読まれるようにする）。
  PYTHONHASHSEED も固定する。
- 工程：P1 → P2 → P3 → P4 → 戦略判断 → 検索広告・前段 → 検索広告・後段 → LINE・前段 → LINE・後段 → LINE・遷移マップ。
  命令の引数は案件の設定ファイルの置き場所から組み立てる。組めない工程は「飛ばした（理由）」と報告に出す。
- 出力：工程の前後で作業フォルダのファイルを比べ、増えた・変わったファイルを出力とする。旧と新で同じ相対パスどうしを比べる。
- 比べ方：xlsx はシートごと・セルの値（書式は見ない）、json・tsv・md・csv は中身、html は埋め込んだデータ（const D = …; など）と
  それ以外のテキスト。作業フォルダ・kit の場所、kit の版、日付の文字だけの違いは「同じ」とみなし、違いの種類を分けて数える。
- 属性表（作業フォルダの attrs/*.tsv）は、旧・新の両方にあれば中身（行）を比べ、片方だけにあるときは「属性表・新だけ」などと出して
  違いには数えない（属性表の列を足す版のたびに「違う」にならないように。中身の違いは数える）。
- 終了コード：0＝全工程同じ、1＝違いがある（または片方だけ失敗）、2＝使い方の誤り。
工程の命令の一覧と使い方は lmkit/tools/README.md。
"""
import argparse, csv, datetime, difflib, glob, hashlib, io, json, os, re, shutil, subprocess, sys, tempfile, time

STEPS = ["P1", "P2", "P3", "P4", "戦略判断", "検索広告・前段", "検索広告・後段", "LINE・前段", "LINE・後段", "LINE・遷移マップ"]
ALIAS = {"p1": "P1", "p2": "P2", "p3": "P3", "p4": "P4", "strategy": "戦略判断", "sem_pre": "検索広告・前段",
         "sem_post": "検索広告・後段", "line_pre": "LINE・前段", "line_post": "LINE・後段", "line_map": "LINE・遷移マップ"}
PY = [sys.executable, "-I", "-W", "ignore"]
SKIP_DIRS = {".git", "__pycache__"}


class Skip(Exception):
    """この工程は組み立てられない（理由つき）。"""


# ---------------------------------------------------------------- 案件のファイルを探す
def date_key(p):
    """<名前>_YYYYMMDD<後ろ>.<拡張子> の (日付, 後ろ)。同じ日の b, c … や j2 も名前の順で並べる。"""
    m = re.search(r"_(\d{8})([0-9a-z]*)\.[A-Za-z]+$", os.path.basename(p))
    return (m.group(1), len(m.group(2)) > 0, m.group(2)) if m else ("", False, os.path.basename(p))


def latest(case, pattern):
    fs = [f for f in glob.glob(os.path.join(case, pattern)) if os.path.isfile(f)]
    return sorted(fs, key=date_key)[-1] if fs else None


def need(case, pattern, what):
    f = latest(case, pattern)
    if not f:
        raise Skip(f"{what}がない（{pattern}）")
    return f


def case_name(case):
    for pat in ["p1/基本データベース_*.xlsx", "p2/ペルソナCEP_*.xlsx", "p3/照合_訴求_*.xlsx", "p4/施策機会DB_*.xlsx"]:
        f = latest(case, pat)
        if f:
            m = re.match(r"^[^_]+_(.+)_\d{8}[0-9a-z]*\.xlsx$", os.path.basename(f))
            if m:
                return m.group(1)
    return os.path.basename(os.path.abspath(case))


def sem_dir(case):
    for d in ["ch/sem", "p5/sem"]:   # 検索広告は ch/sem/（旧名の案件は p5/sem/）
        if os.path.isdir(os.path.join(case, d, "conf")):
            return d
    raise Skip("検索広告の設定がない（ch/sem/conf・p5/sem/conf）")


def kit_script(kit, rel):
    p = os.path.join(kit, rel)
    if not os.path.exists(p):
        raise Skip(f"kit に {rel} がない")
    return p


def kit_version(kit):
    p = os.path.join(kit, "VERSION")
    return open(p, encoding="utf-8").read().strip() if os.path.exists(p) else "（VERSIONなし）"


# ---------------------------------------------------------------- 工程の命令
def first_aio_date(case):
    """P7 の取得日：案件の既存のペルソナCEPの取得ログから。なければ AIO のファイル名の日付。"""
    f = latest(case, "p2/ペルソナCEP_*.xlsx")
    if f:
        try:
            import openpyxl
            wb = openpyxl.load_workbook(f, read_only=True)
            if "取得ログ" in wb.sheetnames:
                for r in wb["取得ログ"].iter_rows(min_row=2, values_only=True):
                    if r and r[0]:
                        return str(r[0])[:10]
        except Exception:
            pass
    for g in sorted(glob.glob(os.path.join(case, "p2/st/aio/*.json"))):
        m = re.search(r"_(\d{4})(\d{2})(\d{2})T", g)
        if m:
            return "-".join(m.groups())
    return None


def copy_reach_sheet(case_orig, out):
    """cep_reach.py（lp-captures）がないとき：案件の既存のペルソナCEPから「CEPの到達率」を写す（旧・新で同じもの）。"""
    import openpyxl
    src = latest(case_orig, "p2/ペルソナCEP_*.xlsx")
    if not src:
        return "「CEPの到達率」の元がない"
    s = openpyxl.load_workbook(src, read_only=True)
    if "CEPの到達率" not in s.sheetnames:
        return "案件のペルソナCEPに「CEPの到達率」がない"
    wb = openpyxl.load_workbook(out)
    if "CEPの到達率" in wb.sheetnames:
        return None
    i = wb.sheetnames.index("CEPの伸び") + 1 if "CEPの伸び" in wb.sheetnames else len(wb.sheetnames)
    ws = wb.create_sheet("CEPの到達率", i)
    for r in s["CEPの到達率"].iter_rows(values_only=True):
        ws.append(list(r))
    wb.save(out)
    return None


def build_step(step, W, kit, ctx):
    """工程の命令（[(説明, argv または 関数)]）。組めなければ Skip。W＝作業フォルダの案件。"""
    D, N = ctx["date"], ctx["name"]
    ver = kit_version(kit)
    if step == "P1":
        kw = kit_script(kit, "kw_db/kwdb.py")
        for d in ["p1/conf", "p1/st/raw"]:
            if not os.path.isdir(os.path.join(W, d)):
                raise Skip(f"{d} がない（P1 は取得済みの st/raw から作り直す）")
        return [("基本DB build", PY + [kw, "build", f"{W}/p1/conf", f"{W}/p1/st", f"{W}/p1/基本データベース_{N}_{D}.xlsx"])]
    if step == "P2":
        db = need(W, "p1/基本データベース_*.xlsx", "基本DB")
        C = f"{W}/p2/conf"
        if not os.path.isdir(C):
            raise Skip("p2/conf がない")
        run_all = kit_script(kit, "persona_cep/run_all.sh")
        brief = kit_script(kit, "common_brief/brief.py")
        out = f"{W}/p2/ペルソナCEP_{N}_{D}.xlsx"
        cmds = [("run_all.sh（P2〜P6）", ["bash", run_all, db, out, C])]
        day = ctx.get("aio_day")
        if os.path.isdir(f"{W}/p2/st/aio") and os.path.exists(f"{C}/aio_targets.csv") and day:
            cmds.append(("aio_raw.py（P7 AIO）", PY + [kit_script(kit, "persona_cep/aio_raw.py"), db, out, f"{W}/p2/st/aio", f"{C}/aio_targets.csv", day]))
        if any(os.path.exists(f"{C}/{n}") for n in ["chiebukuro.tsv", "check_posts.tsv", "aio_points.tsv"]) and day:
            cmds.append(("ext_cols.py（P7 知恵袋・AIOの要点）", PY + [kit_script(kit, "persona_cep/ext_cols.py"), out, C, day]))
        cmds.append(("handoff.py（P8）", PY + [kit_script(kit, "persona_cep/handoff.py"), out, db, f"lm-persona-cep@{ver}"]))
        kit_reach = os.path.join(kit, "persona_cep", "cep_reach.py")
        reach = ctx.get("cep_reach") or (kit_reach if os.path.exists(kit_reach) else None)
        if reach and os.path.exists(f"{C}/brands.tsv"):
            br = f"{C}/brands.tsv"
            cmds.append(("cep_reach.py（到達率）", PY + [reach, db, out, br, out]))
        else:
            cmds.append(("「CEPの到達率」を案件の既存のペルソナCEPから写す（cep_reach.py も brands.tsv もない）",
                         lambda: copy_reach_sheet(ctx["case"], out)))
        cmds.append(("brief.py（共通ブリーフ）", PY + [brief, out, db, C, f"{W}/p2/共通ブリーフ_{N}_{D}.xlsx", f"lm-common-brief@{ver}"]))
        return cmds
    if step == "P3":
        biz = need(W, "p3/事業者側DB_*.xlsx", "事業者側DB（入力）")
        br = need(W, "p2/共通ブリーフ_*.xlsx", "共通ブリーフ")
        if not os.path.exists(f"{W}/p3/usp/conditions.tsv"):
            raise Skip("p3/usp/（conditions.tsv・judgments.tsv・axes.tsv）がない")
        out = f"{W}/p3/照合_訴求_{N}_{D}.xlsx"
        return [("match.py", PY + [kit_script(kit, "usp_match/match.py"), biz, br, f"{W}/p3/usp", out]),
                ("flow4.py", PY + [kit_script(kit, "usp_match/flow4.py"), out])]
    if step == "P4":
        pc = need(W, "p2/ペルソナCEP_*.xlsx", "ペルソナCEP")
        br = need(W, "p2/共通ブリーフ_*.xlsx", "共通ブリーフ")
        us = need(W, "p3/照合_訴求_*.xlsx", "照合_訴求")
        if not os.path.isdir(f"{W}/p4/conf"):
            raise Skip("p4/conf がない")
        return [("opp.py build", PY + [kit_script(kit, "opportunity/opp.py"), "build", pc, br, us, f"{W}/p4/conf", f"{W}/p4/施策機会DB_{N}_{D}.xlsx"])]
    if step == "戦略判断":
        if not os.path.isdir(f"{W}/strategy"):
            raise Skip("strategy/ がない")
        for pat, what in [("p2/ペルソナCEP_*.xlsx", "ペルソナCEP"), ("p3/照合_訴求_*.xlsx", "照合_訴求"), ("p4/施策機会DB_*.xlsx", "施策機会DB")]:
            need(W, pat, what)
        return [(f"{s}", PY + [kit_script(kit, f"strategy/{s}"), W]) for s in ["extract.py", "assign.py", "sheet.py"]]
    if step == "検索広告・前段":
        S = sem_dir(W)
        cmd = PY + [kit_script(kit, "channel/sem/sem_pre.py"), "build", need(W, "p4/施策機会DB_*.xlsx", "施策機会DB"),
                    need(W, "p1/基本データベース_*.xlsx", "基本DB"), need(W, "p3/照合_訴求_*.xlsx", "照合_訴求"),
                    f"{W}/{S}/conf", f"{W}/{S}/SEM前段_{N}_{D}.xlsx"]
        sc = latest(W, "strategy/strategy_channel_*.tsv")
        if sc:
            cmd += ["--strategy", sc]
        return [("sem_pre.py build", cmd)]
    if step == "検索広告・後段":
        S = sem_dir(W)
        return [("sem_post.py build", PY + [kit_script(kit, "channel/sem/sem_post.py"), "build", need(W, f"{S}/SEM前段_*.xlsx", "SEM前段"),
                                            f"{W}/{S}/conf", f"{W}/{S}/SEM後段_{N}_{D}.xlsx", "--case", W])]
    if step == "LINE・前段":
        C = f"{W}/ch/line/conf"
        if not os.path.isdir(C):
            raise Skip("ch/line/conf がない")
        lp = kit_script(kit, "channel/line/line_pre.py")
        out = f"{W}/ch/line/LINE前段_{N}_{D}.xlsx"
        cmd = PY + [lp, "build", need(W, "p4/施策機会DB_*.xlsx", "施策機会DB"), need(W, "p3/照合_訴求_*.xlsx", "照合_訴求"),
                    need(W, "p2/共通ブリーフ_*.xlsx", "共通ブリーフ"), need(W, "p2/ペルソナCEP_*.xlsx", "ペルソナCEP"), C, out]
        biz = latest(W, "p3/事業者側DB_*.xlsx")
        if biz:
            cmd += ["--bdb", biz]
        sc = latest(W, "strategy/strategy_channel_*.tsv")
        if sc:
            cmd += ["--strategy", sc]
        cmd += ["--case", W]
        return [("line_pre.py build", cmd),
                ("line_pre.py page", PY + [lp, "page", out[:-5] + ".json", f"{W}/ch/line/遷移図_{N}_{D}.html"])]
    if step == "LINE・後段":
        C = f"{W}/ch/line/conf"
        pre = need(W, "ch/line/LINE前段_*.json", "LINE前段の .json")
        sel = os.path.join(W, os.path.relpath(ctx["line_sel"], ctx["case"])) if ctx.get("line_sel") else latest(W, "ch/line/conf/選択_*.tsv")
        if not sel or not os.path.exists(sel):
            raise Skip("選択TSV（ch/line/conf/選択_*.tsv）がない")
        return [("line_post.py build", PY + [kit_script(kit, "channel/line/line_post.py"), "build", pre, sel, C, f"{W}/ch/line/LINE後段_{N}_{D}.xlsx"])]
    if step == "LINE・遷移マップ":
        post = need(W, "ch/line/LINE後段_*.xlsx", "LINE後段")
        return [("line_map.py build", PY + [kit_script(kit, "channel/line/line_map.py"), "build", post, f"{W}/ch/line/遷移マップ_{N}_{D}.html"])]
    raise Skip("工程の名前が違う")


# ---------------------------------------------------------------- 動かす
def snapshot(root):
    out = {}
    for d, ds, fs in os.walk(root):
        ds[:] = [x for x in ds if x not in SKIP_DIRS]
        for f in fs:
            p = os.path.join(d, f)
            h = hashlib.sha1()
            with open(p, "rb") as fh:
                for b in iter(lambda: fh.read(1 << 20), b""):
                    h.update(b)
            out[os.path.relpath(p, root)] = h.hexdigest()
    return out


def run_step(step, W, kit, ctx, env, timeout):
    """1つの kit で1工程を動かす。戻り値：dict(skip, cmds, sec, outputs, failed)"""
    try:
        cmds = build_step(step, W, kit, ctx)
    except Skip as e:
        return dict(skip=str(e))
    before = snapshot(W)
    log, failed, t0 = [], False, time.time()
    for label, c in cmds:
        t1 = time.time()
        if callable(c):
            msg = c()
            log.append(dict(label=label, argv=None, code=0 if not msg else 1, out=msg or "", sec=time.time() - t1))
            continue
        try:
            p = subprocess.run(c, cwd=W, env=env, capture_output=True, text=True, timeout=timeout)
            code, out = p.returncode, (p.stdout + p.stderr)
        except subprocess.TimeoutExpired:
            code, out = "timeout", f"{timeout}秒で止めた"
        log.append(dict(label=label, argv=c, code=code, out=out, sec=time.time() - t1))
        if code != 0:
            failed = True   # 後の命令は動かさない（opp.py のように出力を書いてから終了コード1で終わるものも、出力は比べる）
            break
    after = snapshot(W)
    outs = sorted(k for k, v in after.items() if before.get(k) != v)
    return dict(skip=None, cmds=log, sec=time.time() - t0, outputs=outs, failed=failed)


# ---------------------------------------------------------------- 比べる
class Norm:
    """違いの種類：作業フォルダ・kit の場所 → kit の版 → 日付 の順に置き換えて、同じになるかを見る。"""
    VER = re.compile(r"(?<![\d.])20\d{2}\.\d{2}\.\d{2}[a-z]?(?:-[a-z]+\d+)?(?![\d.])")
    DATES = [re.compile(r"20\d{2}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?"),
             re.compile(r"20\d{2}/\d{1,2}/\d{1,2}(?: \d{1,2}:\d{2}(?::\d{2})?)?"),
             re.compile(r"20\d{6}T\d{6}Z?"), re.compile(r"(?<!\d)20\d{6}(?:[a-z]\d?)?(?![\d])"),
             re.compile(r"20\d{2}年\d{1,2}月\d{1,2}日")]

    def __init__(self, places, versions):
        self.places = sorted({p for p in places if p}, key=len, reverse=True)
        self.versions = sorted({v for v in versions if v}, key=len, reverse=True)

    def loc(self, s):
        for p in self.places:
            s = s.replace(p, "<場所>")
        return s

    def ver(self, s):
        for v in self.versions:
            s = s.replace(v, "<版>")
        return self.VER.sub("<版>", s)

    def date(self, s):
        for r in self.DATES:
            s = r.sub("<日付>", s)
        return s

    def kind(self, a, b):
        """a≠b のとき：同じとみなす種類（'場所'・'版'・'日付'）か None（本当の違い）。"""
        a, b = sval(a), sval(b)
        a, b = self.loc(a), self.loc(b)
        if a == b:
            return "作業フォルダ・kit の場所"
        a, b = self.ver(a), self.ver(b)
        if a == b:
            return "kit の版"
        a, b = self.date(a), self.date(b)
        if a == b:
            return "日付"
        return None


def sval(v):
    if v is None:
        return ""
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def short(v, n=60):
    s = sval(v).replace("\n", "⏎")
    return s if len(s) <= n else s[:n] + "…"


class Diff:
    def __init__(self, norm, cells):
        self.norm, self.cells = norm, cells
        self.kinds = {}      # 同じとみなした違いの種類 → 件数
        self.real = 0        # 本当の違いの件数
        self.samples = []    # 最初の数件
        self.notes = []      # シート・行数などの要約

    def val(self, where, a, b):
        if sval(a) == sval(b):
            return
        k = self.norm.kind(a, b)
        if k:
            self.kinds[k] = self.kinds.get(k, 0) + 1
            return
        self.real += 1
        if len(self.samples) < self.cells:
            self.samples.append(f"{where}：{short(a)} → {short(b)}")

    def extra(self, where, side, v):
        self.real += 1
        if len(self.samples) < self.cells:
            self.samples.append(f"{where}：{'旧だけ' if side == 'old' else '新だけ'} {short(v)}")


def cmp_xlsx(a, b, d, pre=""):
    """a・b はファイルの場所か BytesIO。pre は報告の場所の前に付ける（埋め込んだ xlsx のとき）。"""
    import openpyxl
    wa, wb = openpyxl.load_workbook(a, read_only=True), openpyxl.load_workbook(b, read_only=True)
    sa, sb = wa.sheetnames, wb.sheetnames
    for s in [x for x in sa if x not in sb]:
        d.real += 1; d.notes.append(f"{pre}シート「{s}」は旧だけ")
    for s in [x for x in sb if x not in sa]:
        d.real += 1; d.notes.append(f"{pre}シート「{s}」は新だけ")
    if [x for x in sa if x in sb] != [x for x in sb if x in sa]:
        d.notes.append(f"{pre}シートの並びが違う"); d.real += 1
    for s in [x for x in sa if x in sb]:
        ra = [tuple(r) for r in wa[s].iter_rows(values_only=True)]
        rb = [tuple(r) for r in wb[s].iter_rows(values_only=True)]
        r0 = d.real
        from openpyxl.utils import get_column_letter
        for i in range(max(len(ra), len(rb))):
            x = ra[i] if i < len(ra) else ()
            y = rb[i] if i < len(rb) else ()
            for j in range(max(len(x), len(y))):
                d.val(f"{pre}{s}!{get_column_letter(j + 1)}{i + 1}", x[j] if j < len(x) else None, y[j] if j < len(y) else None)
        if d.real > r0 or len(ra) != len(rb):
            d.notes.append(f"{pre}シート「{s}」：行 {len(ra)} → {len(rb)}、違うセル {d.real - r0}")


def read_text(p):
    raw = open(p, "rb").read()
    for enc in ("utf-8-sig", "utf-16"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return None


def cmp_lines(la, lb, d, label="行"):
    sm = difflib.SequenceMatcher(None, la, lb, autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            continue
        n = max(i2 - i1, j2 - j1)
        for k in range(n):
            a = la[i1 + k] if i1 + k < i2 else None
            b = lb[j1 + k] if j1 + k < j2 else None
            where = f"{label} {i1 + k + 1 if a is not None else '-'}/{j1 + k + 1 if b is not None else '-'}"
            if a is None:
                d.extra(where, "new", b)
            elif b is None:
                d.extra(where, "old", a)
            else:
                d.val(where, a, b)
    if len(la) != len(lb):
        d.notes.append(f"{label}数 {len(la)} → {len(lb)}")


def cmp_obj(a, b, d, path="$"):
    if isinstance(a, dict) and isinstance(b, dict):
        for k in a.keys() | b.keys():
            p = f"{path}.{k}"
            if k not in b:
                d.extra(p, "old", json.dumps(a[k], ensure_ascii=False))
            elif k not in a:
                d.extra(p, "new", json.dumps(b[k], ensure_ascii=False))
            else:
                cmp_obj(a[k], b[k], d, p)
    elif isinstance(a, list) and isinstance(b, list):
        for i in range(max(len(a), len(b))):
            p = f"{path}[{i}]"
            if i >= len(b):
                d.extra(p, "old", json.dumps(a[i], ensure_ascii=False))
            elif i >= len(a):
                d.extra(p, "new", json.dumps(b[i], ensure_ascii=False))
            else:
                cmp_obj(a[i], b[i], d, p)
    elif isinstance(a, str) and isinstance(b, str) and a.startswith("UEsDB") and b.startswith("UEsDB") and len(a) > 200:
        # 埋め込んだ xlsx（base64）：中身のセルの値で比べる（圧縮の時刻だけの違いを出さない）
        import base64
        try:
            cmp_xlsx(io.BytesIO(base64.b64decode(a)), io.BytesIO(base64.b64decode(b)), d, f"{path} の xlsx ")
        except Exception:
            d.val(path, a, b)
    elif type(a) != type(b) and not (isinstance(a, (int, float)) and isinstance(b, (int, float))):
        d.val(path, json.dumps(a, ensure_ascii=False), json.dumps(b, ensure_ascii=False))
    else:
        d.val(path, a, b)


DATA_DECL = re.compile(r"(?:const|let|var)\s+([A-Za-z_$][\w$]*)\s*=\s*(?=[\[{\"])")


def split_html(t):
    """埋め込んだデータ（const D = {...}; など、JSONとして読める値）と、それ以外のテキスト。"""
    dec, data, rest, pos = json.JSONDecoder(), {}, [], 0
    for m in DATA_DECL.finditer(t):
        if m.start() < pos:
            continue
        try:
            v, end = dec.raw_decode(t, m.end())
        except ValueError:
            continue
        if isinstance(v, str) and len(v) < 200:
            continue
        data[m.group(1)] = v
        rest.append(t[pos:m.end()]); rest.append("<データ>")
        pos = end
    rest.append(t[pos:])
    return data, "".join(rest)


class PathDiff(Diff):
    """JSON の違いを、場所ごとにまとめて出す。"""
    def __init__(self, norm, cells):
        super().__init__(norm, cells); self.where = {}

    def _count(self, where):
        k = re.sub(r"\[\d+\]", "[]", where)
        k = re.sub(r"(行) [\d-]+/[\d-]+$", r"\1", k)              # 行番号はまとめる
        k = re.sub(r"( の xlsx \S+?)![A-Z]+\d+$", r"\1", k)         # セルはシートにまとめる
        self.where[k] = self.where.get(k, 0) + 1

    def val(self, where, a, b):
        r = self.real; super().val(where, a, b)
        if self.real > r:
            self._count(where)

    def extra(self, where, side, v):
        super().extra(where, side, v); self._count(where)


def compare(a, b, norm, cells):
    """1つのファイルの旧・新を比べる。戻り値：(結果, Diff)"""
    ext = os.path.splitext(a)[1].lower()
    if open(a, "rb").read() == open(b, "rb").read():
        return "同じ", None
    if ext in (".xlsx", ".xlsm"):
        d = Diff(norm, cells); cmp_xlsx(a, b, d)
    elif ext == ".json":
        d = PathDiff(norm, cells)
        try:
            cmp_obj(json.load(open(a, encoding="utf-8")), json.load(open(b, encoding="utf-8")), d)
        except ValueError:
            cmp_lines(read_text(a).splitlines(), read_text(b).splitlines(), d)
    elif ext in (".html", ".htm"):
        d = PathDiff(norm, cells)
        da, ta = split_html(read_text(a)); db, tb = split_html(read_text(b))
        for k in da.keys() | db.keys():
            if k not in db:
                d.extra(f"データ {k}", "old", "（データ）"); continue
            if k not in da:
                d.extra(f"データ {k}", "new", "（データ）"); continue
            cmp_obj(da[k], db[k], d, f"データ {k}")
        r0 = d.real; cmp_lines(ta.splitlines(), tb.splitlines(), d, "データ以外の行")
        if d.real > r0:
            d.notes.append(f"データ以外のテキストの違い {d.real - r0}")
    else:
        ta, tb = read_text(a), read_text(b)
        if ta is None or tb is None:
            d = Diff(norm, cells); d.real = 1; d.notes.append("バイナリが違う")
        else:
            d = Diff(norm, cells); cmp_lines(ta.splitlines(), tb.splitlines(), d)
    if d.real:
        return "違う", d
    if not d.kinds:
        return "同じ", d   # 値は同じ（xlsx の圧縮の時刻などバイトだけ違う）
    return "同じ（" + "・".join(sorted(d.kinds)) + "だけの違い）", d


# ---------------------------------------------------------------- 報告
def fmt_cmd(argv, places):
    if argv is None:
        return None
    if argv[:len(PY)] == PY:
        argv = ["python3", "-I"] + argv[len(PY):]
    return norm_out(" ".join(argv), places)


def main():
    ap = argparse.ArgumentParser(description="2つの kit で試行案件を全工程動かし、出力の違いと時間を報告する")
    ap.add_argument("case"); ap.add_argument("--old", required=True); ap.add_argument("--new", required=True)
    ap.add_argument("--from", dest="frm", default="P1"); ap.add_argument("--to", default=STEPS[-1])
    ap.add_argument("--out", default=None); ap.add_argument("--date", default="20991231")
    ap.add_argument("--keep", default=None, help="作業フォルダをこの場所に作って残す（既定は一時フォルダで、終わったら消す）")
    ap.add_argument("--cep-reach", default=None, help="cep_reach.py の場所（既定は kit の persona_cep/cep_reach.py。どちらもなければ「CEPの到達率」を案件から写す）")
    ap.add_argument("--line-sel", default=None, help="LINE・後段の選択TSV（既定は ch/line/conf/選択_*.tsv の最新）")
    ap.add_argument("--cells", type=int, default=5, help="違いの例を出す件数（ファイルごと）")
    ap.add_argument("--timeout", type=int, default=1800, help="命令1つの上限（秒）")
    a = ap.parse_args()

    case = os.path.abspath(a.case.rstrip("/"))
    old, new = os.path.abspath(a.old.rstrip("/")), os.path.abspath(a.new.rstrip("/"))
    for p, what in [(case, "案件フォルダ"), (old, "--old"), (new, "--new")]:
        if not os.path.isdir(p):
            ap.error(f"{what} がない：{p}")
    for k in (old, new):
        if not os.path.exists(os.path.join(k, "VERSION")):
            ap.error(f"kit の lmkit フォルダ（VERSION のある所）を渡す：{k}")
    frm, to = ALIAS.get(a.frm, a.frm), ALIAS.get(a.to, a.to)
    if frm not in STEPS or to not in STEPS or STEPS.index(frm) > STEPS.index(to):
        ap.error(f"--from・--to は次のどれか（この順）：{'／'.join(STEPS)}（別名 {'・'.join(ALIAS)}）")
    if not re.fullmatch(r"20\d{6}", a.date):
        ap.error("--date は YYYYMMDD")
    steps = STEPS[STEPS.index(frm):STEPS.index(to) + 1]

    root = os.path.abspath(a.keep) if a.keep else tempfile.mkdtemp(prefix="regress_")
    if a.keep and os.path.exists(root) and os.listdir(root):
        ap.error(f"--keep の場所が空でない：{root}")
    side = {}
    for k, kit in [("old", old), ("new", new)]:
        w = os.path.join(root, k, os.path.basename(case))
        shutil.copytree(case, w, ignore=shutil.ignore_patterns(*SKIP_DIRS))
        side[k] = dict(kit=kit, W=w, ver=kit_version(kit))
    ctx = dict(date=a.date, name=case_name(case), case=case, aio_day=first_aio_date(case),
               cep_reach=os.path.abspath(a.cep_reach) if a.cep_reach else None,
               line_sel=os.path.abspath(a.line_sel) if a.line_sel else None)
    env = dict(os.environ, LMKIT_DATE=a.date, PYTHONHASHSEED="0", PYTHONDONTWRITEBYTECODE="1")
    norm = Norm([side["old"]["W"], side["new"]["W"], old, new, root], [side["old"]["ver"], side["new"]["ver"]])

    results, t_all = [], time.time()
    for st in steps:
        print(f"[{st}] 旧…", end="", flush=True)
        ro = run_step(st, side["old"]["W"], old, ctx, env, a.timeout)
        print(" 新…", end="", flush=True)
        rn = run_step(st, side["new"]["W"], new, ctx, env, a.timeout)
        files = []
        if not ro["skip"] and not rn["skip"]:
            for rel in sorted(set(ro["outputs"]) | set(rn["outputs"])):
                pa, pb = os.path.join(side["old"]["W"], rel), os.path.join(side["new"]["W"], rel)
                attr = rel.startswith("attrs" + os.sep) and rel.endswith(".tsv")   # 属性表：片方だけは違いに数えない
                if rel not in ro["outputs"] or not os.path.exists(pa):
                    files.append((rel, f"{'属性表・' if attr else ''}新だけ{size_of(pb)}", None)); continue
                if rel not in rn["outputs"] or not os.path.exists(pb):
                    files.append((rel, f"{'属性表・' if attr else ''}旧だけ{size_of(pa)}", None)); continue
                try:
                    files.append((rel,) + compare(pa, pb, norm, a.cells))
                except Exception as e:
                    files.append((rel, f"比べられなかった（{type(e).__name__}: {e}）", None))
        results.append(dict(step=st, old=ro, new=rn, files=files))
        print(" " + step_status(results[-1]))
    total = time.time() - t_all

    rep = report(case, a, side, ctx, results, total)
    out = os.path.abspath(a.out) if a.out else os.path.join(os.getcwd(), f"regress_{os.path.basename(case)}_{datetime.date.today():%Y%m%d}.md")
    open(out, "w", encoding="utf-8").write(rep)
    print(f"報告：{out}（全体 {total:.1f} 秒）")
    if a.keep:
        print(f"作業フォルダ：{root}")
    else:
        shutil.rmtree(root, ignore_errors=True)
    bad = any(step_status(r).startswith(("違う", "失敗")) for r in results)
    sys.exit(1 if bad else 0)


def size_of(p):
    """片方だけの出力の大きさ（xlsx はシートと行数、テキストは行数）。"""
    try:
        if p.endswith((".xlsx", ".xlsm")):
            import openpyxl
            wb = openpyxl.load_workbook(p, read_only=True)
            return "（" + "・".join(f"{s} {wb[s].max_row}行" for s in wb.sheetnames[:8]) + ("…" if len(wb.sheetnames) > 8 else "") + "）"
        t = read_text(p)
        return f"（{len(t.splitlines())}行）" if t is not None else ""
    except Exception:
        return ""


def step_status(r):
    o, n = r["old"], r["new"]
    if o["skip"] or n["skip"]:
        if o["skip"] == n["skip"]:
            return f"飛ばした（{o['skip']}）"
        return f"違う（飛ばした：旧 {o['skip'] or 'なし'}／新 {n['skip'] or 'なし'}）"
    codes_o = [c["code"] for c in o["cmds"]]; codes_n = [c["code"] for c in n["cmds"]]
    if codes_o != codes_n:
        return f"違う（終了コード 旧 {codes_o}／新 {codes_n}）"
    if not r["files"]:
        return "失敗（出力なし）" if o["failed"] else "同じ（出力なし）"
    if any(f[1] != "同じ" and not f[1].startswith(("同じ（", "属性表・")) for f in r["files"]):
        return "違う"
    tail = "（どちらも終了コード≠0）" if o["failed"] else ""
    return "同じ" + tail


def report(case, a, side, ctx, results, total):
    places = [(side["old"]["W"], "<作業>"), (side["new"]["W"], "<作業>"), (side["old"]["kit"], "<kit>"), (side["new"]["kit"], "<kit>")]
    L = [f"# 比べた結果：{os.path.basename(case)}", "",
         f"- 旧の kit：{side['old']['kit']}（{side['old']['ver']}）",
         f"- 新の kit：{side['new']['kit']}（{side['new']['ver']}）",
         f"- 工程：{results[0]['step']} → {results[-1]['step']}　LMKIT_DATE={a.date}　PYTHONHASHSEED=0",
         f"- P7 の取得日：{ctx['aio_day'] or '（不明）'}　「CEPの到達率」：{'指定の cep_reach.py で作る' if ctx['cep_reach'] else 'kit の persona_cep/cep_reach.py で作る（その kit になければ案件の既存のペルソナCEPから写す）'}",
         f"- 全体の時間：{total:.1f} 秒", "",
         "| 工程 | 旧（秒） | 新（秒） | 結果 | 出力 |", "|---|---|---|---|---|"]
    for r in results:
        so = "－" if r["old"]["skip"] else f"{r['old']['sec']:.1f}"
        sn = "－" if r["new"]["skip"] else f"{r['new']['sec']:.1f}"
        L.append(f"| {r['step']} | {so} | {sn} | {step_status(r)} | {len(r['files'])} |")
    kinds = {}
    for r in results:
        for f in r["files"]:
            if f[2]:
                for k, v in f[2].kinds.items():
                    kinds[k] = kinds.get(k, 0) + v
    L += ["", "## 同じとみなした違いの種類（全工程の件数）", ""]
    L += [f"- {k}：{v}" for k, v in sorted(kinds.items())] or ["- なし"]
    for r in results:
        L += ["", f"## {r['step']}：{step_status(r)}", ""]
        for k, lab in [("old", "旧"), ("new", "新")]:
            x = r[k]
            if x["skip"]:
                L.append(f"- {lab}：飛ばした（{x['skip']}）"); continue
            for c in x["cmds"]:
                cmd = fmt_cmd(c["argv"], places)
                L.append(f"- {lab}：{c['label']}（{c['sec']:.1f}秒、終了コード {c['code']}）" + (f"　`{cmd}`" if cmd else ""))
                if c["code"] != 0:
                    tail = [ln for ln in c["out"].strip().splitlines() if ln.strip()][-5:]
                    for ln in tail:
                        L.append(f"    - {short(norm_out(ln, places), 200)}")
        if r["files"]:
            L += ["", "| 出力 | 結果 |", "|---|---|"]
            for rel, res, d in r["files"]:
                L.append(f"| {rel} | {res} |")
            for rel, res, d in r["files"]:
                if not d or not d.real:
                    continue
                L += ["", f"### {rel}", ""]
                L += [f"- {n}" for n in d.notes]
                if isinstance(d, PathDiff) and d.where:
                    L.append("- 違う場所（番号は [] にまとめた）：" + "、".join(f"{k}（{v}）" for k, v in sorted(d.where.items(), key=lambda x: -x[1])[:15]))
                L += [f"- 例：{s}" for s in d.samples]
                if d.kinds:
                    L.append("- 同じとみなした違い：" + "、".join(f"{k} {v}" for k, v in sorted(d.kinds.items())))
    return "\n".join(L) + "\n"


def norm_out(s, places):
    for p, n in places:
        s = s.replace(p, n)
    return s


if __name__ == "__main__":
    main()
