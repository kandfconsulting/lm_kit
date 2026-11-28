# lmkit（lm-search-kw-database・lm-persona-cep・lm-common-brief・lm-product-db・lm-usp-match の実行スクリプト）
版はVERSIONのとおり。スキル本文の「スクリプトの取り出し」に従って作業フォルダに展開して使う。
- kw_db/kwdb.py seeds／fetch／s2／s3／flags／build（基本DB。設定の雛形は kw_db/conf_template、①-aの既定は kw_db/purpose.tsv）
- persona_cep/run_all.sh 基本DB 出力 設定フォルダ（P2〜P6）
- persona_cep/aio_raw.py・ext_cols.py（P7）、handoff.py（P8）
- common_brief/brief.py（共通ブリーフ）
- write_sheets.py（記入用シート：cep / persona / posts / brief）
- common.py（基本DBを1回だけ読み、中間ファイルから読む）
- product_db/（商品DB。版は product_db/VERSION）：pdf_text.py（PDFのテキストと画像ページ）／pdb_input.py（入力xlsxの作成・行の追加）／pdb_schema.py（入力テンプレート）／pdb.py（合わせて検査し商品DBを出す）。設定の雛形は product_db/conf_template
- opportunity/opp.py（工程06 施策機会DB）：sheet（記入用md）／build（施策機会DB.xlsx）。設定の雛形は opportunity/conf_template（channel_rules.tsv＝変化の型×施策の適性、opp_text.tsv＝Claudeが書く文）
- usp_match/（照合・訴求。版は usp_match/VERSION）：match_sheet.py（記入用シート）／match.py（条件・判定・訴求の検査と集計）。記入の雛形と例は usp_match/conf_template

## 2026.11.28b の版（正本）
- opportunity/opp.py を足した（工程06 施策機会DB）。入力はペルソナCEP・共通ブリーフ・照合_訴求のxlsx。施策機会＝テーマ×変化の型（O1認知／O2理解・不安の解消／O3比較で選ばれる／O4購入の後押し／O5商品の改善）をルールで作り、KW・条件・訴求と多対多で紐づけ、施策適性（channel_rules.tsv）・需要性・自社適合性・06での順位を付ける。Claudeが書くのは opp_text.tsv（現在の状態・理想の状態・阻害要因の補足）だけ。
- 確認：グラマラスパッツの照合（11テーマ・条件47）で施策機会31件、全条件がどれかの施策機会に入り、実績以外は1つだけに入ること（実績はO3・O4の両方。実績だけのテーマにはO3を作らない）、訴求のない施策機会にもテーマの表現の注意が付くこと、2回の実行で全シートが一致すること、opp_text.tsv が空でも出力できることを確かめた。
- 他は 2026.11.28 版と同じ（既存のスクリプトは変えていない）。

## 2026.11.28 の版
- kw_db/kwdb.py に命令 seeds を足した：他のシードの語をすべて含むシードを除き、intent_finderに渡すシードを st/intent_seeds.json（自社は volume_threshold=10、それ以外は case.tsv の「intent下限」、既定20。100語ずつ）と st/確認_シード.md に出す。レピールでは61語→37語。
- kwdb.py collect：seeds.tsv の「必須KW」に印のある語は、収集で出なくても「シード（必須）」として語に足す（検索数が下限より少なくても残すため）。印がなければ前の版と同じ。
- kwdb.py s3：確認_S3.md に「経路の起点の案」（定義C1〜C5：カテゴリ語を軸・同じ話題でまとめ、中心・悩み・手段・種類・成分・選び方の1位を先に取り、残りを検索数の順に「起点の数」まで。自社は検索数が最大の1語。競合は起点にしない）と警告を足し、st/起点案.tsv に書く。case.tsv の「商品語」「手段の語」「起点の数」「自社の起点」を読む。
- conf_template/case.tsv に intent下限 20／起点の数 9／手段の語／自社の起点／検索数を取る上限 2000／上限の例外区分 自社 を足した。
- 確認：レピールの取得データで、前の版と s2 の出力・依頼リスト（todo）・s3 の既存の出力が一致し、s3 に起点の案の節だけが増えることを確かめた。起点の案は、実際に使った起点のうち「ヘム鉄 サプリメント」を「ヘム 鉄」にまとめた9語＋自社1語になった（下限20・競合の起点なしで、CEP・ペルソナの名前と前後の流れが変わらないことを別に確かめた組み合わせ）。
- 他は 2026.11.27b 版と同じ。

## 2026.11.27b の版
- kw_db/kwdb.py：ブランドの表記ゆれの並びを「長さ→文字」の順に固定した。同じ長さの語の順が実行ごとに変わり、基本DBの「競合ブランド」列の並び（例 A／B と B／A）が揺れることがあったため。値が変わるのは並びの順だけ。同じ入力で PYTHONHASHSEED を変えて3回実行し、全シートの値が一致することを確かめた。
- 他は 2026.11.27 版と同じ。

## 2026.11.27 の版
- kw_db/kwdb.py に「検索数を取る上限」を足した（case.tsv の「検索数を取る上限」「上限の例外区分」）。上限を書いたときだけ働き、書かなければ 2026.11.26 版と同じ動き（同じ入力で s2 の出力と build の全シートの値が一致することを確かめた）。
  - s2／s3：依頼済みの語数を差し引いた残りだけを、収集した順（intent_finder は検索数の多い順）に依頼する。例外区分（例：自社）は上限を超えても依頼する。依頼しなかった語は st/over_cap.json に残す。
  - build：上限外の語は止めずに残し、検索数を「{目安}未満（上限外）」（intent_finder の語。目安＝例外区分を除いて検索数を取った語の最小値）か「未取得（上限外）」（経路など）と書く。
- 他は 2026.11.26 版と同じ。

## 2026.11.26 の版
- 土台は 2026.11.17 版（product_db・usp_match を含む唯一の版）。kw_db は 2026.11.18 版（依頼の上限5,000語を超えたら止まる）に差し替えた。
- product_db/VERSION 2026.11.26-pdb3：pdb1 のコードに、取得手段の選択肢「Firecrawl」を足した（lm-business-db で公式ページをFirecrawlで取るため）。pdb2（オファー・信頼シート）のコードは見つからず、引き継いでいない。オファーはLPシートのオファー欄で持つ。
- usp_match/VERSION 2026.11.26-usp4：usp3（usp1 のコードを採番し直したもの）に、(1) 共通の条件のオファー（{テーマID}_O。LPのオファー欄の文で判定）、(2) 訴求の型「試しやすさ・保証」と、弱みがあり後押しで応えられるのに後押しの訴求がないときの警告、(3) テーマ一覧の「後押し」列、(4) 初回の1日あたりを参考として並べる列（判定シート・価格の参考）を足した。usp2 のコードは失われたため、スキル本文の仕様から書き直した（オファー・信頼シートは pdb3 にないので読まない）。同じ入力で usp3 と比べ、足したオファーの行と新しい列以外は全シートの値が一致することを確かめた
- lm-group-appeal 用の appeal は別パッケージ lmkit-appeal を使う（このzipには入れない）。
- 事業者側DB・照合の前後に使うスクリプト（build_business_db.py・usp_biz_sheet.py・usp_flow4.py・cep_reach.py）は kandfconsulting/lp-captures の tools/ にある。
