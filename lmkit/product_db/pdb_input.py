# 入力xlsx（テンプレート形式）を作る・行を足す
# 使い方:
#   python3 pdb_input.py new 入力.xlsx                  空のテンプレートを作る
#   python3 pdb_input.py add 入力.xlsx シート名 行.tsv   TSV（1行目は見出し＝テンプレートの列名）の行をシートに足す
import sys, os, csv, openpyxl
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from pdb_schema import SHEETS, write_template

cmd, xl = sys.argv[1], sys.argv[2]
if cmd == 'new':
    write_template(xl); print('new', xl); sys.exit()
sheet, tsv = sys.argv[3], sys.argv[4]
if sheet not in SHEETS: sys.exit(f'シート名が違う: {sheet}（{"・".join(SHEETS)}）')
cols = SHEETS[sheet]
rows = list(csv.DictReader(open(tsv, encoding='utf-8-sig'), delimiter='\t'))
extra = [c for c in (rows[0].keys() if rows else []) if c not in cols]
if extra: sys.exit(f'テンプレートに無い列: {extra}')
wb = openpyxl.load_workbook(xl); ws = wb[sheet]
num = {'換算の分母（数量）', '税込価格', '数値'}
for r in rows:
    vals = []
    for c in cols:
        v = (r.get(c) or '').strip()
        if v == '': v = None
        elif c in num:
            try: v = float(v) if '.' in v else int(v)
            except ValueError: pass
        vals.append(v)
    ws.append(vals)
wb.save(xl); print(f'{sheet}: {len(rows)}行を追加')
