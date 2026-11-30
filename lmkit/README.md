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
- channel/gap.py（工程07 共通：情報の充足判定。4分類）／channel/sem/sem_pre.py（工程07 検索広告・前段）：sheet（記入用md）／build（SEM前段.xlsx）。設定の雛形は channel/sem/conf_template（sem_rules.tsv＝採否のルール、business.tsv＝事業者の入力、group_text.tsv＝Claudeが書く名前と補足）。仕様は docs/07_sem_前段_仕様.md
- channel/sem/sem_post.py（工程07 検索広告・後段、新規アカウント）：sheet（記入用md）／check（広告文の検査）／build（SEM後段.xlsx と upload/ の入稿用CSV）。設定の雛形は channel/sem/conf_template（post_rules.tsv・lp.tsv・brands.tsv・negatives.tsv・ad_text.tsv・test_text.tsv）。仕様は docs/07_sem_後段_仕様.md
- channel/line/line_pre.py（工程07 LINE・前段）：build（LINE前段.xlsx と遷移図のデータ .json）／page（遷移図 HTML。テンプレートは page_template.html）／check（遷移図で書き出した選択TSVの検査）。設定の雛形は channel/line/conf_template（line_rules.tsv・line_text.tsv・lp_parts.tsv）。仕様は docs/07_line_前段_仕様.md
- channel/sem/explain.py（検索広告・説明資料の前処理）：案件フォルダと検索広告フォルダから、プロセス1〜4と前段・後段の数字と理由を1本の 説明サマリー.md と図（fig1〜fig5.png）・図データ.json にまとめる。説明資料はこの要約だけを読んで書く
- strategy/（戦略判断。仕様は docs/戦略判断_仕様.md）：add.py（追加データの check／merge）、extract.py（②抜き出し strategy/base/）、overlay.py（②③④と案件の設定を重ねる）、assign.py（strategy_channel_*.tsv）、sheet.py（戦略判断シート HTML、テンプレートは sheet_template.html）、rules.tsv（ルールの既定）。雛形は strategy/conf_template（add・conf）
- usp_match/（照合・訴求。版は usp_match/VERSION）：match_sheet.py（記入用シート）／match.py（条件・判定・訴求の検査と集計）。記入の雛形と例は usp_match/conf_template

## 2026.11.30 の版（正本）
- LINE・前段（channel/line/）を足した：line_pre.py（build／page／check）、page_template.html（遷移図：テーマ・入口・段階0〜6・診断・分岐を選び、選択TSVを書き出す）、conf_template。仕様は docs/07_line_前段_仕様.md。06の初期適性と戦略判断の割当には LINE の列がないため、前段で変化の型から材料を割り当て、検査で警告を出す（方針A）。
- 確認：lmkit/ の差分は channel/line/・VERSION・README だけ（他のスクリプトは変えていない）。試行の案件で build・page・check を通し、遷移図をヘッドレスのブラウザで開いてエラー0・横はみ出しなし（1280px・390px）を確かめた。

## 2026.11.29n の版
- スキル本文を段ごとに分けた docs を足した：usp_match/docs/（lm-usp-match）、common_brief/docs/（lm-common-brief）、business_db/docs/（lm-business-db。フォルダは docs だけ）、channel/sem/docs/（lm-sem-planner）。スキル本文は手順と止める所だけにし、段に入るときにその段のファイルだけを読む。スクリプトは変えていない（usp_match/VERSION・product_db/VERSION もそのまま）。
- 確認：lmkit/ の差分は 4つの docs/・VERSION・README だけ。docs は 2026.11.28〜29k 版のスキル本文の該当行をそのまま移したもの（元の本文の各行が docs か新しい本文にあることを機械的に確かめた）。

## 2026.11.29m の版
- persona_cep/docs/ を足した（lm-persona-cep の本文を段ごとに分けたもの：P1-P3.md・P4-P6.md・P7.md・P7_AIO.md・P7_知恵袋.md・P8-P10.md・点検.md・限界.md）。外部データ（P7）の手順は、足すと選んだときだけ読む。スクリプトは変えていない。
- 確認：lmkit/ の差分は persona_cep/docs/・VERSION・README だけ。docs は 2026.11.28 版スキル本文の該当行をそのまま移したもの。

## 2026.11.29l の版
- kw_db/docs/ を足した（lm-search-kw-database の本文を段ごとに分けたもの：S1.md・S2.md・S3.md・S4-S6.md・設定.md・出力.md・理由.md）。スキル本文は手順と止める所だけにし、段に入るときにその段のファイルだけを読む。スクリプトは変えていない。
- 確認：lmkit/ の差分は kw_db/docs/・VERSION・README だけ。docs は 2026.11.28 版スキル本文の該当行をそのまま移したもの（理由の3段落を 理由.md に分けた）。

## 2026.11.29k の版
- 検索広告・前段（channel/sem/sem_pre.py）の保留の規則を直した。他のスクリプトは変えていない。
  - --strategy のとき、戦略の役割が主・補助の施策機会は「表現の注意が強い語」による保留をかけず、ほかの規則で採否を決める（表現は後段の広告文の検査で管理する）。採否の理由に外したことを書く。自社が不明の条件・遷移先による保留は今までどおり。
  - sem_rules.tsv に「戦略の主で外す保留」（既定：表現の注意。空にすると外さない）を足した。docs/07_sem_前段_仕様.md の 07-6 を直した。
- 確認（実案件1件）：--strategy なしの出力は 2026.11.29j と一致（差は 対応方針のルール・定義 に足した行だけ）。--strategy ありで変わったのは、表現の注意で保留だった主の候補1件が採用候補になったことと、その語の KW割当・充足判定の行だけ。

## 2026.11.29j の版
- 検索広告・前段（channel/sem/sem_pre.py）が戦略判断の割当を読めるようにした。他のスクリプトは変えていない。
  - sheet・build の末尾に `--strategy strategy_channel_*.tsv` を付けると、施策＝SEM の行で直す：役割が主・補助の施策機会は小さくても他の型と混ぜず「施策機会ID-ETC」にまとめる／一般のKWは遷移先が新しい情報ページ・LPを使わないなら保留／割当のない施策機会は採用候補を慎重（テスト）に下げる（保留・除外はそのまま）。指名・競合は変えない。広告グループ候補に列「戦略番号」「戦略の役割」「言い方（戦略）」を足す（後段の広告文で使う）。
  - 付けないときは今までどおり06から作り、検査に「戦略判断の割当：なし」の注意を出す。
  - ルールは sem_rules.tsv の4行（戦略判断の施策名・戦略で分けて残す役割・戦略で保留にする遷移先・戦略の割当がない施策機会の採否）。雛形に足した。docs/07_sem_前段_仕様.md に「07-6 戦略判断の割当」を足した。
- 確認（実案件1件）：--strategy なしでは、広告グループ候補・KW割当・除外・充足判定・追加調査・入力依頼の各シートが 2026.11.29f の出力と一致（差は 引き継ぎ情報・対応方針のルール・定義・検査 に足した行だけ）。--strategy ありでは KWの割当（NO・重複0）は変わらず、候補の分け方と採否だけが変わる。PYTHONHASHSEED を変えた2回の実行で一致。sem_post.py build はこの出力で動く（後段は記入の作り直しが要る）。

## 2026.11.29i の版
- 戦略判断の2点を直した。他のスクリプトは変えていない。
  - assign.py：add/wording の対象に施策機会IDを書けるようにした（その施策機会の行にだけ言い方が入る。例：同じテーマのO4だけ言い方を変える）。sheet_template.html の言い方の一覧に対象を出す。docs/戦略判断_仕様.md も直した。
  - layers.py の new_name：同じ日付で空き番があっても埋めず、いちばん後ろの次の記号を付ける（以前は c が空いていれば e より前の c を作り、名前の並びで最新にならなかった）。
- 確認（グラマラスパッツ）：追加データを変えずに動かすと、strategy_channel は 2026.11.29h の出力・既存の 20261129b と一致し、判断シートの差は言い方の一覧の表示だけ。対象を施策機会IDにした wording を足すと、変わるのはその施策機会の行（S01-O4 の3行）だけ。シートのスクリプトは node --check で構文エラーなし。

## 2026.11.29h の版
- 戦略判断をkitに入れた（案件の strategy/conf/ の試作 extract.py・assign.py・decide_template.html を置き換え）。他のスクリプトは変えていない。
  - extract.py：①から②（strategy/base/page_data_*.json）。判断は入れない。照合の表の位置は見出し行で探す（固定の行数をやめた）。
  - overlay.py：②に③（add）と案件の設定（strategy/conf/page_text・theme_text・weapons）と④（strategies_*.tsv）を重ねる。ルールは rules.tsv を add/rule で上書き。武器から商品課題の条件を外す。price の追加で価格の確認待ちを外す。
  - assign.py：strategy_channel_*.tsv。列「hPaの言い方」を「言い方」（add/wording から）にし、「追加」（効いた add_id）を足した。O3の持ち方・O5の扱い・下限はルールから。
  - sheet.py＋sheet_template.html：案件の文言・武器の一覧・下限・localStorage の名前をデータから読む。追加データの一覧と警告、decisions.md のログを足した。割当の気づき（O3・O4の受け皿、小さいO3）は割当から自動で書く。
  - 出力は日付つきの新しいファイルで、既存は上書きしない（LMKIT_DATE で日付を指定できる）。
- 確認（グラマラスパッツ）：②＋重ねた結果のテーマの全項目が試作の page_data.json と一致（補足は theme_text.tsv に移した）。strategy_channel は55行で、列名の変更と「追加」の列のほかは strategy_channel_20261129.tsv と一致。RU01 を外すと O3 の小さい3件が外れて40行、price の行を足すと S01 の価格の確認待ちが外れること、④がないとき仮の戦略と警告が出ることを確かめた。シートを Chrome で開き、スクリプトのエラーがなく、幅390pxで横にはみ出さないことを確かめた。PYTHONHASHSEED を変えた2回の実行で②・割当・シートが一致。

## 2026.11.29g の版
- 戦略判断の部品 strategy/add.py を足した（追加データの検査とまとめ）。仕様は docs/戦略判断_仕様.md（データの層①基礎〜④判断、追加データの置き方・読み方、07への2つの届き方）。他のスクリプトは変えていない。
  - check：台帳 strategy/add/types.tsv と <種類>_YYYYMMDD.tsv を読み、ファイル名・列・状態・効く先・対象のIDを検査する。
  - merge：add_id ごとに最新の行を使い、取消を外して1本のJSONにする。--channel で「使う施策」にその施策がある種類だけを出す。
  - 雛形：strategy/conf_template/add/（types.tsv と架空の記入例。取消の例を含む）。
- 確認：架空の案件で、名前の違うファイル・列の欠けたファイルを警告で外し、OF02 の取消が効き、--channel SEM で sns が出ないこと。実案件の抜き出しと照らし、①にないIDの行を外すこと。

## 2026.11.29f の版
- channel/sem/explain.py を足した（検索広告の説明資料の前処理）。他のスクリプトは変えていない。
  - 読む：p1 基本DB・p2 ペルソナCEP・p3 照合_訴求・p4 施策機会DB・SEM前段・SEM後段（それぞれ日付が最も新しいもの）。
  - 出す：説明サマリー.md（前提・消費者・事業者・施策機会・戦略・戦術・具体・未確定とテスト・図の一覧）、図5枚（流れと件数／テーマ×変化の型の採否／キャンペーンと広告グループ／予算の比率／保留の量と理由）、図データ.json。
- 確認：グラマラスパッツで要約は約1万字。図を目で確かめた。PYTHONHASHSEED を変えた2回の実行で要約が一致。

## 2026.11.29e の版
- スクリプトは 2026.11.29d と同じ。docs/07_sem_前段_仕様.md・07_sem_後段_仕様.md の工程名と置き場所だけを変えた：プロセス4から先は施策名で呼ぶ（検索広告・前段／検索広告・後段）、置き場所は ch/sem/。必須の入力がなければ止め、あると使う入力（他の施策の出力）は反映する。旧名（プロセス5・6、p5/sem/）の案件はフォルダを移さない。
- 確認：lmkit/ の差分は VERSION と README だけ。

## 2026.11.29d の版
- channel/sem/sem_post.py の入稿用CSVを広告エディタのヘルプ（CSV file columns・Prepare a CSV file）に合わせた。他のスクリプトとxlsxの中身は変えていない（引き継ぎ情報の「入稿用CSV」の説明だけ）。
  - 列名：Campaign type・Networks（Google Search）・Bid strategy type・Campaign status・Language・Location／Location ID・Campaign daily budget（予算があるときだけ）・Ad group・Ad group status・Keyword・Criterion type・Headline 1〜15・Description 1〜4・Path 1/2・Final URL・Link text・Description line 1/2・Callout text・Header・Snippet values・Business name。
  - 除外は Criterion type「Campaign negative phrase／exact」。共通の除外も全キャンペーンのキャンペーン除外として出す（共有リストの列はヘルプで確かめられないため）。
  - アセットは Campaign に <Account-level>（アカウント単位）。サイトリンク・コールアウト・構造化スニペット（ヘッダーは英語）・ビジネス名を別ファイルで出す。
  - 保存は Unicode（UTF-16・タブ区切り）。ファイル名は取り込みの順（1_campaigns〜9_business_name）。upload/README.txt に手順とヘルプで確かめられなかった値を書く。
- 確認：グラマラスパッツで、xlsx の全シートが前の版と同じ（引き継ぎ情報の1行を除く）。PYTHONHASHSEED を変えた2回の実行で xlsx と CSV が一致。広告エディタでの取り込みはまだ（手元で要確認）。

## 2026.11.29c の版
- channel/sem/sem_post.py：negatives.tsv の範囲にキャンペーン名とその先頭（例：「一般」＝一般_比較検討・購入と一般_課題認知テストの両方）を書けるようにし、範囲の中でその語を含む登録KWを登録しない（negatives.tsv は登録KWより優先）。キャンペーン単位の除外は種類「案件の除外」。登録しない理由の文言を「除外語（negatives.tsv）を含む」に改めた。他のスクリプトは変えていない。
- 確認：グラマラスパッツで、同じ設定なら前の版との差は「登録しない語」の理由の文言と「定義」の1行だけ。範囲「一般」の除外（ライザップ）で一般の7語、範囲「指名」の除外（ブラ）で指名の2語が登録されなくなることを確かめた。PYTHONHASHSEED を変えた2回の実行で全シートが一致。

## 2026.11.29b の版
- channel/sem/sem_post.py にアセットと総額表示の検査を足した。他のスクリプトは変えていない。
  - アセット：設定 asset_text.tsv（Claudeが書く：サイトリンク・コールアウト・構造化スニペット・ビジネス名・価格）を読み、本数・文字数・禁止語・他社名・税込・根拠・サイトリンクのURL（別のURL）・構造化スニペットのヘッダーを検査し、「アセット」「アセットの検査」シートと upload/assets.csv を出す。価格は3つ未満なら見送り。画像・ロゴは扱わない（事業者の元データ）。
  - 広告文に「価格の総額表示（税込）」の検査を足した（円の金額を書く文に「税込」がなければNG）。
  - post_rules.tsv に 税込の語・税抜の語・構造化スニペットのヘッダー を足した。
- 確認：グラマラスパッツで、足したシート（アセット・アセットの検査）と、広告文の検査・定義・検査の足した行以外は 2026.11.29 と一致。税別の文を入れるとNGになることを確かめた。PYTHONHASHSEED を変えた2回の実行で全シートが一致。

## 2026.11.29 の版
- channel/sem/sem_post.py の予算配分を変えた：キャンペーンの比率を先に決め（post_rules.tsv「キャンペーンの予算比率」、既定 指名20%・一般_比較検討・購入60%・一般_課題認知テスト20%・競合0%。配信候補がないキャンペーンの分は他に比率で配り直す）、キャンペーンの中を重みで分ける。「テストの予算の上限比率」は廃止。他のスクリプトは変えていない。
- 確認：グラマラスパッツで、キャンペーンの比率が 指名0.20・比較検討0.60・テスト0.20（丸め）になり、変わったのは「キャンペーン」「広告グループ」の配分の比率と、「後段のルール」「定義」の該当行だけで、他の全シートが 2026.11.28e と一致。PYTHONHASHSEED を変えた2回の実行で全シートが一致。

## 2026.11.28e の版
- channel/sem/sem_post.py と conf_template（post_rules.tsv・lp.tsv・brands.tsv・negatives.tsv・ad_text.tsv・test_text.tsv）を足した（工程07 検索広告・後段、新規アカウント。docs/07_sem_後段_仕様.md）。既存のスクリプトは変えていない（sem_pre.py も同じ）。business.tsv・sem_rules.tsv・group_text.tsv の雛形も同じ。
  - キャンペーン：指名／競合／一般_比較検討・購入／一般_課題認知テスト。競合は方針が未回答の間「方針待ち」で予算配分から外す。検索数0・登録KWの検索数100未満の候補は見送り。
  - KW：検索数10以上、KWの採否が採用・慎重、表記の重複なし、共通の除外語を含まない。マッチタイプは指名＝完全＋フレーズ、競合・比較検討＝上位3語は完全＋フレーズ・他はフレーズ、テスト＝フレーズ。部分一致は使わない。
  - 除外：前段の除外候補（完全一致）・交差除外（ブランド辞書の表記ゆれ）・保留中の除外・共通の除外。登録KWを止める除外は完全一致に変えるか外す。
  - 広告文：本数・文字数（全角2）・禁止語・他社名・時点の併記・注記・根拠を検査。予算は比率だけ（仮）、テストは全体の20%まで。キャンペーンの設定（AI Maxはオン・検索語句のマッチングとテキストのカスタマイズはオフ、入札はCV数の最大化から）を出す。入稿用CSVは一時停止で出す。
- 確認：グラマラスパッツで、広告グループ23（配信候補12・方針待ち7・見送り4）・登録KW 1,505語（1,710行）・除外181行。検査（KWの重複0、除外が登録KWを止める0、広告文NG 0、最終ページURL、予算が仮）がすべてOK。PYTHONHASHSEED を変えた2回の実行で全シートが一致。

## 2026.11.28d の版
- channel/gap.py・channel/sem/sem_pre.py・channel/sem/conf_template を足した（工程07 検索広告・前段。docs/07_sem_前段_仕様.md の07-1〜07-5）。既存のスクリプトは変えていない。
  - 対象：初期適性_SEM ◎○△の施策機会、適合性 高・中の語、基本DBの ③ 指名・競合の語（⑤は除く）。適合性 低は「除外候補KW」に残す。
  - 組み替え：指名（自社ブランドごと）／競合（競合ブランドごと）／一般（施策機会×GID）。1KW＝1候補（適合性→O3＞O4＞O2＞O1→施策機会規模）。検索数1,000未満はテーマの「その他」（比較検討・購入の語は「その他（比較検討・購入）」）、競合は「競合-その他」。
  - 採否はKWごとにルールで決め、候補は検索数が最も多い採否。優先度＝施策対象規模×CPC×重み（目標CPAがない間は「仮」）。
  - 充足判定は gap.py（状態：充足・不足・保留・見送り、不足は4分類）。追加調査（keyword_info・serp）は呼び出し回数の見積もりだけ出し、実行は確認してから。
- 確認：グラマラスパッツで候補36（指名2・競合7・一般27）・割当2,535語・除外候補42件。検査（KWの重複割当0、SEM対象の施策機会29がすべて候補か除外に入る、採用候補に遷移先LP、未確定は「仮」）がすべてOK。PYTHONHASHSEED を変えた2回の実行で全シートが一致。

## 2026.11.28c の版
- opportunity/opp.py を第三者レビューに沿って直した（他のスクリプトは変えていない）。
  - KW対応に「KWの関連性（直接・代替手段・一般）」「施策機会との適合性（高・中・低）」「KWの役割」「判定理由」を足した。語は設定の kw_terms.tsv と brands.tsv（p2/conf の写し）で判定する。採用・除外は07で決める。
  - 「変化を阻害する要因」を「消費者側の阻害要因」（opp_text.tsv の列。旧名「阻害要因の補足」も読む）と「事業者側の対応不足」（照合から自動）に分けた。
  - 施策適性を「初期適性」に改め、07は◎○△を読む（△も再評価）。
  - 「現在の状態の根拠」「現在の状態の確度」を、ペルソナCEPの生の声_根拠から自動で付ける。定義に事実と仮説の区別を足した。
  - 「テーマ規模」「うち直接のKWの検索数」を足し、規模を「施策機会規模」に改めた。到達率がないテーマの取りこぼしは「未計測」と書く。
- 確認：グラマラスパッツで施策機会31件のまま、施策機会・条件の紐づけが前の版と同じで、足した列だけが変わること、2回の実行で全シートが一致することを確かめた。

## 2026.11.28b の版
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
