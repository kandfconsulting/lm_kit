"""lm-usp-match の出力（照合_訴求.xlsx）に、基本フローの4分類を足す（U5）。

  python3 -I -W ignore lmkit/usp_match/flow4.py <照合_訴求.xlsx> [--case <案件フォルダ>]

match.py の後に実行する（lp-captures の tools/usp_flow4.py を lmkit に移したもの。分類の決め方は同じ）。
比較シートの各条件に次の3列を足し、「基本フローの分類」シート（上：テーマ×分類の件数、下：条件の一覧）を作る。
- 基本フローの分類：守る／すぐ打てる／商品課題／要確認
    商品の条件：自社○△かつLP対応「今のLPで受けられる」＝守る、「訴求を足せば受けられる」＝すぐ打てる、自社×＝商品課題
    情報の条件：「今のLPで受けられる」＝守る、「一部を受けている」「情報を足すページが要る」＝すぐ打てる
    共通の条件（価格・実績・オファー）は商品の条件と同じ扱い（オファーを足すのは販売条件の変更なので商品課題）
    自社が不明＝要確認
- 差別化の余地：競合に○がない（比較の区分が「差別化の候補」「共通の空白」）とき ○。
    自社○なら先に言い切れる、自社×なら先に応えれば差になる（商品側の機会）
- 商品課題（弱み）：比較の区分が「弱み」で、種類が情報以外（商品・価格・実績・オファー＝実体）のとき ○。
    基本フローの分類は変えずに、商品課題にも載せる印として付ける（方針6：実体の弱みを訴求・後押しで消さない）。
    情報の弱みは伝え方の課題（情報を足せば応えられる）なので付けない。
版2（照合の比較に「区分」の列があるとき。match.py が conditions.tsv の区分の元から引く）：
- 必須で同質（自社も全競合も○）＝「守る」（出場条件。LPに出ていなくても訴求の主軸にしない）。
- 必須で自社×の商品課題は「商品課題（必須）」として、集計の先頭の列と条件の一覧の先頭に出す（分類の値は「商品課題」のまま。下流が値で読むため）。
- 商品課題（弱み）の印は○のまま、基本フローの分類シートの一覧に区分を添える（「○（必須寄り）」など）。
区分の列がなければ前の版と同じ。
最後に条件の属性表 <案件>/attrs/cond_p3_YYYYMMDD.tsv（条件ID・theme_id・条件・種類・比較の区分・基本フローの分類・差別化の余地・
商品課題（弱み）、版2の 区分・区分の確度・区分の元・セグメント・対象のタイプ。lmkit/attrs.py、列は attrs_schema/R2.tsv）を書く。
対象のタイプ＝訴求シートで、その条件を根拠にした訴求の「対象のタイプ」を合わせたもの。案件フォルダは --case、なければ照合ファイルが p3/ にあればその上。
どちらでもなければ書かない（下流は Excel から読む）。
"""
import os, sys
import pandas as pd, openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import attrs
ARGV = sys.argv[1:]; CASE = None
if '--case' in ARGV:
    i = ARGV.index('--case'); CASE = ARGV[i + 1]; del ARGV[i:i + 2]
f = ARGV[0]
CP = pd.read_excel(f, sheet_name='比較')
V2 = '区分' in CP.columns   # 版2：match.py が区分を出したとき
if not V2: CP['区分'] = '不明'; CP['区分の確度'] = ''; CP['区分の元'] = ''; CP['セグメント'] = 'SEG00'
CP[['区分', '区分の確度', '区分の元', 'セグメント']] = CP[['区分', '区分の確度', '区分の元', 'セグメント']].fillna('')
CP.loc[CP['区分'] == '', '区分'] = '不明'; CP.loc[CP['セグメント'] == '', 'セグメント'] = 'SEG00'
AXS = pd.read_excel(f, sheet_name='訴求') if '訴求' in openpyxl.load_workbook(f, read_only=True).sheetnames else None
TYPE_OF = {}
if AXS is not None and '対象のタイプ' in AXS.columns:
    for _, a in AXS.fillna('').iterrows():
        for c in str(a['根拠の条件ID']).split('／'):
            for t in [x for x in str(a['対象のタイプ']).split('・') if x]: TYPE_OF.setdefault(c, []).append(t)


def flow(r):
    o, fit, kind = r['自社'], str(r['LP対応']), r['種類']
    if o == '不明': return '要確認'
    if r['区分'] == '必須寄り' and r['比較の区分'] == '同質': return '守る'   # 必須の同質＝出場条件（版2）
    if kind == '情報':
        return '守る' if fit == '今のLPで受けられる' else 'すぐ打てる'
    if o == '×' or fit in ('商品では応えられない',) or 'オファーを足す' in fit: return '商品課題'
    return '守る' if fit == '今のLPで受けられる' else 'すぐ打てる'


CP['基本フローの分類'] = CP.apply(flow, axis=1)
CP['差別化の余地'] = CP['比較の区分'].astype(str).map(lambda s: '○' if s.startswith('差別化の候補') or s == '共通の空白' else '')
CP['商品課題（弱み）'] = [('○' if c == '弱み' and k != '情報' else '') for c, k in zip(CP['比較の区分'].astype(str), CP['種類'])]
order = ['守る', 'すぐ打てる', '商品課題', '要確認']
sm = CP.pivot_table(index=['テーマID', 'テーマ名'], columns='基本フローの分類', values='条件ID', aggfunc='count', fill_value=0)
sm = sm.reindex(columns=[c for c in order if c in sm.columns]).reset_index()
cnt = lambda col: sm['テーマID'].map(CP[CP[col] == '○'].groupby('テーマID')['条件ID'].count()).fillna(0).astype(int)
sm['差別化の余地'] = cnt('差別化の余地')
sm['商品課題（弱み）'] = cnt('商品課題（弱み）')
CP['_必須課題'] = ((CP['基本フローの分類'] == '商品課題') & (CP['区分'] == '必須寄り')).map(lambda b: '○' if b else '')
if V2:
    sm.insert(2, '商品課題（必須）', cnt('_必須課題'))   # 必須で自社が応えていない＝最上位（版2）

wb = openpyxl.load_workbook(f)
ws = wb['比較']; hdr = [c.value for c in ws[1]]
for name in ['基本フローの分類', '差別化の余地', '商品課題（弱み）']:
    if name in hdr: col = hdr.index(name) + 1
    else: col = ws.max_column + 1; ws.cell(1, col, name); hdr.append(name)
    ws.cell(1, col).font = Font(bold=True)
    for i, v in enumerate(CP[name], start=2): ws.cell(i, col, v)
if '基本フローの分類' in wb.sheetnames: del wb['基本フローの分類']
ws2 = wb.create_sheet('基本フローの分類', 1)
H = Font(bold=True, color='FFFFFF'); FILL = PatternFill('solid', fgColor='1F3A5F')
ws2.append(list(sm.columns))
for c in ws2[1]: c.font, c.fill = H, FILL
for v in sm.itertuples(index=False): ws2.append(list(v))
ws2.append([])
lst = CP[['テーマID', 'テーマ名', '条件ID', '条件', '種類', '自社', '比較の区分', 'LP対応', '基本フローの分類', '差別化の余地', '商品課題（弱み）']]
if V2:   # 区分とセグメントを添え、商品課題（必須）を先頭に
    lst = lst.assign(区分=CP['区分'], セグメント=CP['セグメント'], _o=CP['_必須課題'].map(lambda v: 0 if v else 1))
    lst['商品課題（弱み）'] = [f'○（{k}）' if w == '○' else '' for w, k in zip(lst['商品課題（弱み）'], lst['区分'])]
    lst = lst.sort_values(['_o', '基本フローの分類', 'テーマID']).drop(columns='_o')
else: lst = lst.sort_values(['基本フローの分類', 'テーマID'])
ws2.append(list(lst.columns)); r0 = ws2.max_row
for c in ws2[r0]: c.font, c.fill = H, FILL
for v in lst.itertuples(index=False): ws2.append([None if pd.isna(x) else x for x in v])
for i, w in enumerate([10, 18, 12, 40, 8, 8, 16, 22, 16, 12, 12]): ws2.column_dimensions[get_column_letter(i + 1)].width = w
for row in ws2.iter_rows():
    for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')
if '定義' in wb.sheetnames:
    d = wb['定義']
    d.append(['基本フローの分類', '守る＝自社が応え、今のLPで受けている／すぐ打てる＝自社が応えるがLPで伝えていない（訴求・情報を足す）／商品課題＝自社が応えていない（商品・販売条件の変更が要る）／要確認＝自社が不明'])
    d.append(['差別化の余地', '競合に○がない条件（差別化の候補・共通の空白）。自社○なら先に言い切る、自社×なら商品側の機会'])
    if V2: d.append(['商品課題（必須）・守る（版2）', '区分が必須寄りで自社が応えていない商品課題を「商品課題（必須）」として先頭に数える（分類の値は商品課題のまま）。必須寄りで同質（自社も全競合も○）は、LPに出ていなくても「守る」（出場条件。訴求の主軸にしない）。区分は推定（共通ブリーフ13）'])
    d.append(['商品課題（弱み）', '比較の区分が「弱み」（競合が自社より上）で、種類が商品・価格・実績・オファー（実体）の条件に○。基本フローの分類は変えず、商品課題にも載せる印。実績・オファーの後押しの訴求を置いても消えない（後押しは比較の不安を減らす補助で、弱みそのものの解決ではない）。情報の弱みは伝え方の課題なので付けない'])
wb.save(f)
print(sm.to_string(index=False))

# 条件の属性表（attrs/cond_p3）：下流（施策機会DB・戦略判断・LINE）は条件IDで引く
case = CASE or attrs.case_of(f)
if case:
    rows = [{'条件ID': r['条件ID'], 'theme_id': r['テーマID'], '条件': r['条件'], '種類': r['種類'], '比較の区分': r['比較の区分'],
             '基本フローの分類': r['基本フローの分類'], '差別化の余地': r['差別化の余地'], '商品課題（弱み）': r['商品課題（弱み）'],
             '区分': r['区分'], '区分の確度': r['区分の確度'], '区分の元': r['区分の元'], 'セグメント': r['セグメント'],
             '対象のタイプ': '・'.join(dict.fromkeys(TYPE_OF.get(r['条件ID'], [])))}
            for _, r in CP.iterrows()]
    print('属性表：' + attrs.write(case, 'cond', 'p3', rows))
else:
    print('属性表：案件フォルダがわからないので書かない（--case で指定する）')
