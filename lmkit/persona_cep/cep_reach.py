"""CEP・選び方ごとのブランド到達率（後段到達率）をペルソナCEPに足す。search-intent-priority の到達率を lm-persona-cep に寄せたもの。

  python3 -I lmkit/persona_cep/cep_reach.py <基本DB.xlsx> <ペルソナCEP.xlsx> <brands.tsv> <出力.xlsx>

（2026.12.01g に lp-captures の tools/cep_reach.py から kit に移した。中身は同じ）

- 経路：基本DBの「経路_RAW」（ステップ1〜8）のうち、起点区分が「カテゴリ」の経路だけ（自社・競合起点の経路は最初からブランドが出ていて到達率が膨らむため。lm-persona-cep の cep2.py・p2.py と同じ）。語は KW対応（ペルソナCEP）でテーマID（C・S）に結ぶ
- ブランド：dictionary-jp の `export <カテゴリ> <案件> brands-tsv` の出力（区分：自社／自社他商品／競合、競合の種別：直接競合／量販）
- テーマを通る経路：ステップのどこかにテーマの語がある経路。到達：その語より後のステップにブランドの表記がある
- 出力：ペルソナCEPのコピーに「CEPの到達率」シートを足す（元のシートは変えない）
  列：経路本数（テーマを通る）、自社に届く・直接競合に届く・量販に届く（本数と割合）、競合だけに届く割合（自社の取りこぼし）、
      最初に届くブランド（上位3・本数）、テーマの前にブランドが出る本数（ブランドを知った後に確かめている）
- 経路は上位1,000本前後の取得なので、本数の少ないテーマ（10本未満）は「参考」にする
"""
import sys, csv, re, unicodedata
import pandas as pd, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

dbf, perf, brf, outf = sys.argv[1:5]
N = lambda s: re.sub(r'\s+', '', unicodedata.normalize('NFKC', str(s)).lower())

B = list(csv.DictReader(open(brf, encoding='utf-8'), delimiter='\t'))
brands = []  # (名称, 区分, 種別, [表記])
for r in B:
    if r['区分'] == '自社他商品': continue
    al = sorted({N(x) for x in [r['名称']] + r['表記ゆれ'].split('／') if x and len(N(x)) >= 2}, key=len, reverse=True)
    brands.append((r['名称'], r['区分'], r['競合の種別'] or ('自社' if r['区分'] == '自社' else ''), al))
def brand_of(kw):
    k = N(kw)
    for name, side, kind, al in brands:
        if any(a in k for a in al): return name, side, kind
    return None

per = pd.read_excel(perf, sheet_name=None)
kw = per['KW対応']; kw2t = {}
for _, r in kw.iterrows():
    ids = [x for x in str(r['CEP・選び方のID']).split('／') if x and x != 'nan']
    if ids: kw2t[N(r['KW'])] = ids
names = dict(zip(per['CEP']['ID'], per['CEP']['名前'])) | dict(zip(per['選び方・手段の入口']['ID'], per['選び方・手段の入口']['名前']))
size = dict(zip(per['CEP']['ID'], per['CEP']['規模（合計検索数）'])) | dict(zip(per['選び方・手段の入口']['ID'], per['選び方・手段の入口']['規模（合計検索数）']))

raw = pd.read_excel(dbf, sheet_name='経路_RAW')
# カテゴリ起点の経路だけを数える（自社・競合起点の経路は最初からブランドが出ていて到達率が膨らむため。cep2.py・p2.py と同じ数え方）
if '起点区分' in raw.columns:
    n_all = len(raw); raw = raw[raw['起点区分'] == 'カテゴリ']
    print(f'経路：カテゴリ起点 {len(raw)}本を使う（全{n_all}本のうち）')
steps = [c for c in raw.columns if str(c).startswith('ステップ')]
stat = {}
for _, r in raw.iterrows():
    seq = [str(r[c]) for c in steps if pd.notna(r[c]) and str(r[c]).strip()]
    if not seq: continue
    bseq = [brand_of(s) for s in seq]
    seen = set()
    for i, s in enumerate(seq):
        for t in kw2t.get(N(s), []):
            if t in seen: continue
            seen.add(t)
            d = stat.setdefault(t, dict(n=0, own=0, direct=0, mass=0, rival_only=0, first={}, before=0))
            d['n'] += 1
            later = [b for b in bseq[i + 1:] if b]
            if any(b for b in bseq[:i]): d['before'] += 1
            o = any(b[1] == '自社' for b in later); dr = any(b[2] == '直接競合' for b in later); ms = any(b[2] == '量販' for b in later)
            d['own'] += o; d['direct'] += dr; d['mass'] += ms; d['rival_only'] += (not o) and (dr or ms)
            if later: d['first'][later[0][0]] = d['first'].get(later[0][0], 0) + 1

rows = []
for t, d in stat.items():
    n = d['n']; p = lambda x: round(x / n, 3) if n else 0
    rows.append({'ID': t, '名前': names.get(t, ''), '規模（合計検索数）': size.get(t, ''), '経路本数（テーマを通る）': n,
                 '自社に届く': d['own'], '自社に届く割合': p(d['own']), '直接競合に届く': d['direct'], '直接競合に届く割合': p(d['direct']),
                 '量販に届く': d['mass'], '量販に届く割合': p(d['mass']), '競合だけに届く割合（自社の取りこぼし）': p(d['rival_only']),
                 '最初に届くブランド（上位3・本数）': '／'.join(f'{k} {v}' for k, v in sorted(d['first'].items(), key=lambda x: -x[1])[:3]),
                 'テーマの前にブランドが出る本数': d['before'], '精度': '参考（10本未満）' if n < 10 else ''})
R = pd.DataFrame(rows).sort_values(['ID']) if rows else pd.DataFrame()

wb = openpyxl.load_workbook(perf)
if 'CEPの到達率' in wb.sheetnames: del wb['CEPの到達率']
ws = wb.create_sheet('CEPの到達率', wb.sheetnames.index('CEPの伸び') + 1 if 'CEPの伸び' in wb.sheetnames else None)
ws.append(list(R.columns))
for c in ws[1]: c.font, c.fill = Font(bold=True, color='FFFFFF'), PatternFill('solid', fgColor='1F3A5F')
for v in R.itertuples(index=False): ws.append([None if pd.isna(x) else x for x in v])
for i, c in enumerate(R.columns): ws.column_dimensions[get_column_letter(i + 1)].width = 34 if 'ブランド' in c else 14
for c in [i + 1 for i, col in enumerate(R.columns) if col.endswith('割合') or col.endswith('（自社の取りこぼし）')]:
    for row in ws.iter_rows(min_row=2, min_col=c, max_col=c):
        for x in row: x.number_format = '0.0%'
for row in ws.iter_rows():
    for x in row: x.alignment = Alignment(wrap_text=True, vertical='top')
ws.freeze_panes = 'C2'
if '定義' in wb.sheetnames:
    d = wb['定義']
    d.append(['CEPの到達率', 'テーマ（CEP・選び方）の語を通る経路のうち、その後のステップにブランドが出る割合。自社の取りこぼし＝競合（直接競合・量販）には届くが自社には届かない割合。ブランドは dictionary-jp から書き出した brands.tsv。経路はカテゴリ起点のものだけを数える。経路は取得の上位分なので10本未満は参考'])
wb.save(outf)
print(R[['ID', '名前', '経路本数（テーマを通る）', '自社に届く割合', '直接競合に届く割合', '量販に届く割合', '競合だけに届く割合（自社の取りこぼし）', '最初に届くブランド（上位3・本数）']].to_string(index=False))
