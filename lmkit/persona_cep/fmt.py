# 書式：Arial、見出し色、列幅、折り返し、数値の書式、シートの並び
import openpyxl, sys
from openpyxl.styles import Font, PatternFill, Alignment
f=sys.argv[1]; wb=openpyxl.load_workbook(f)
WRAP=['文','推測','照合','備考','含むタグ','直前','次の行動','代表KW','内容','事実','理由','フラグ','根拠','人物像','使う言葉']
for ws in wb:
    if ws.title=='CEPの伸び_グラフ': continue
    ws.freeze_panes=ws.freeze_panes or 'A2'
    for row in ws.iter_rows():
        for c in row: c.font=Font(name='Arial',bold=c.row==1,color='FFFFFF' if c.row==1 else '000000')
    for c in ws[1]: c.fill=PatternFill('solid',fgColor='1F3864'); c.alignment=Alignment(wrap_text=True,vertical='center')
    for col in ws.columns:
        h=str(col[0].value)
        w=max(sum(2 if ord(ch)>255 else 1 for ch in str(c.value or '')) for c in col[:200])
        ws.column_dimensions[col[0].column_letter].width=min(max(8,w+2),60)
        if any(x in h for x in WRAP):
            ws.column_dimensions[col[0].column_letter].width=60 if ws.title.startswith(('ペルソナ','購買セグメント')) else 45
            for c in col[1:]: c.alignment=Alignment(wrap_text=True,vertical='top')
        if h in('合計検索数','規模（合計検索数）','合計','検索数（直近3ヶ月平均）') or h.startswith('年間検索数') or (ws.title=='ペルソナ×CEP' and h.startswith('P') and '割合' not in h):
            for c in col[1:]: c.number_format='#,##0'
        if ws.title!='CEPの伸び' and ('割合' in h or 'トレンド' in h):
            for c in col[1:]: c.number_format='0%'
order=['購買セグメント一覧','選び方のタイプ','購買セグメント','購買セグメント×CEP','テーマ×セグメント','条件の区分','条件の区分_テーマ','ペルソナ一覧','ペルソナ','ペルソナ×CEP','CEP','選び方・手段の入口','CEPの伸び','CEPの伸び_グラフ','ペルソナ辞書','購買セグメントの定義','ペルソナの定義','CEPの定義','CEPの伸びの定義','定義','集計_グループ','経路セット','グループ_KW対応']
for i,sn in enumerate([s for s in order if s in wb.sheetnames]): wb.move_sheet(sn,offset=i-wb.sheetnames.index(sn))
wb.save(f)
