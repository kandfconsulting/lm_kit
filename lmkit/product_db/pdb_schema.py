# 商品DB（lm-product-db）の入力形式。PDFから起こした行も、手入力の行も、この同じ形で持つ
# 使い方: python3 pdb_schema.py 入力テンプレート.xlsx   （空のテンプレートを作る）
import sys, openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

SHEETS = {
 'PDF一覧': ['PDF_ID','ファイル名','URL','区分','ブランド','商品ID','ページの種類','保存日','備考'],
 '提供単位': ['提供単位ID','区分','競合の種別','会社','ブランド','商品ID','商品','提供単位名','単位の種類','換算の分母（数量）','対象にした理由','備考'],
 'LP': ['LP_ID','商品ID','PDF_ID','URL','LPの種類','販売チャネル','FVのコピー','訴求の並び','オファー','CTA','出典の種類','取得手段','取得日'],
 '価格': ['提供単位ID','LP_ID','購入形態','税込価格','条件','出典','出典の種類','取得手段','取得日'],
 '特徴': ['対象ID','項目ID','値','数値','情報の性質','出典','出典の種類','短い原文','取得手段','取得日'],
 '訴求コピー': ['LP_ID','商品ID','位置','コピー','出典','出典の種類','取得手段','取得日'],
 '表現の制約': ['商品ID','区分・届出','注意点','出典'],
}
HELP = {
 'PDF一覧': '1行＝1PDF。PDF_IDはPDF_01から順に振る。URLはそのPDFを保存したページのURL（必須）。手入力だけの場合は空でよい。',
 '提供単位': '1行＝最小の提供単位（物ならSKU＝中身が違うもの、BtoBならプラン・エディション）。商品IDは同じ商品で共通。換算の分母は比較項目辞書の換算単位（例：日）で何単位分か。',
 'LP': '1行＝1LP（広告のリンク先になるページ）。訴求とリンク先はセットで扱う。販売チャネル＝自社EC／モールのみ など。訴求の並びはFVから順に「／」区切り。',
 '価格': '1行＝提供単位×購入形態。LPごとにオファーが違えばLP_IDを書く。非公開・要見積は税込価格を空欄にし、条件に書く。',
 '特徴': '対象IDは提供単位ID（U..）か商品ID（P..＝その商品の全提供単位に共通）。項目IDは比較項目辞書のID。',
 '訴求コピー': 'LPの見出し・キャッチをそのまま1行ずつ。位置＝FV／セクション番号など。',
 '表現の制約': '区分・届出（例：栄養機能食品、機能性表示食品の届出番号、医療機器の区分）と、表現の注意点。',
}
CHOICES = {
 '区分': ['自社','競合'], '単位の種類': ['SKU','プラン','エディション','その他'],
 '情報の性質': ['公称','仕様表示','第三者'],
 '出典の種類': ['公式サイト','公式ショップ（モール）','プレスリリース','販売店','第三者サイトの公式情報','比較・メディア','レビュー・口コミ','クライアント提供資料','その他'],
 '取得手段': ['Firecrawl','PDF','手入力','Web検索','Chrome','ファイル'],
}
NOTE_SRC = '出典＝PDF_ID（PDF_01など）か、URLか、資料名。手入力の行は取得手段を「手入力」にし、出典に資料名や確認したURLを書く。'

def write_template(path):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '使い方'
    ws.append(['シート','書き方'])
    for k, v in HELP.items(): ws.append([k, v])
    ws.append(['出典', NOTE_SRC])
    ws.append(['選択肢', ' / '.join(f'{k}：{"・".join(v)}' for k, v in CHOICES.items())])
    ws.append(['取得日','YYYY-MM-DD'])
    ws.column_dimensions['A'].width = 14; ws.column_dimensions['B'].width = 120
    for name, cols in SHEETS.items():
        ws = wb.create_sheet(name); ws.append(cols)
        for c in ws[1]:
            c.font = Font(bold=True, color='FFFFFF'); c.fill = PatternFill('solid', fgColor='1F3A5F')
        for i, col in enumerate(cols):
            L = openpyxl.utils.get_column_letter(i + 1)
            ws.column_dimensions[L].width = 18
            if col in CHOICES:
                dv = DataValidation(type='list', formula1='"' + ','.join(CHOICES[col]) + '"', allow_blank=True)
                ws.add_data_validation(dv); dv.add(f'{L}2:{L}500')
        ws.freeze_panes = 'A2'
    wb.save(path)

if __name__ == '__main__':
    write_template(sys.argv[1]); print('template', sys.argv[1])
