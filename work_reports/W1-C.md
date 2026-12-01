# W1-C 報告
- ブランチ：work/r2-w1c（main の f55420e から）
- 当たる監査の行：なし（方針監査 改訂2 の共通の部品。計画「改訂2の進め方」の2＝項目の受け渡しを1か所にまとめる）
- 直したファイル：
  - 新しく：lmkit/attrs.py、lmkit/attrs_schema/R1.tsv〜R5.tsv（R1＝theme の p2 の3列、R2＝cond の p3 の7列、R3〜R5 は見出しだけ）
  - 作り手：lmkit/usp_match/flow4.py（cond_p3）、lmkit/common_brief/brief.py（theme_p2）
  - 読み手：lmkit/opportunity/opp.py、lmkit/strategy/extract.py、lmkit/channel/line/line_pre.py
  - 手順書（1行ずつ）：lmkit/usp_match/docs/U5-U6.md、lmkit/common_brief/docs/B1-B4.md、docs/戦略判断_仕様.md、lmkit/channel/line/docs/前段.md、lmkit/channel/sem/docs/前段.md
  - lmkit/VERSION・lmkit/README.md は変えていない
- 変えたこと：
  - attrs.py：契約どおり `write(case, 表, 工程, rows)`・`load(case)`・`get(A, 表, ID, 列)`。ほかに `overlay(df, A, 表, キーの列, {属性表の列: dfの列})`（読み手が Excel の表を属性表の値で置き換える。値が同じセルは触らず型も変えない）、`has(case)`、`case_of(path)`（pN/・ch/・strategy/ の下のファイルならその上を案件フォルダとする）、`python3 -I lmkit/attrs.py <案件>`（読む属性表と件数）。
    - write：名前は attrs/<表>_<工程>_YYYYMMDD.tsv（LMKIT_DATE、同じ日の2本目以降は b, c …、空き番は埋めない＝layers.py の new_name と同じ）。キーの列が先頭。必須の列（schema のその表×工程の列）がない・schema にない列がある・キーが空か重なると止める。改行は \n の2文字で書き load で戻す。
    - load：表×工程ごとに最新の1本。同じ表の同じ列を2つの工程が作っていればエラー。ファイルの列が schema にない・schema の作る工程と違うときもエラー。
    - get：表・ID・列がなければ schema の「空のとき」（「空」は ''、「区分＝不明」の形は値の部分）。schema にない列はエラー。
    - 誤りは AttrsError（SystemExit の子、終了コード1）。
  - flow4.py：最後に attrs/cond_p3 を書く（条件ID・theme_id・条件・種類・比較の区分・基本フローの分類・差別化の余地・商品課題（弱み））。案件フォルダは `--case`、なければ照合ファイルが p3/ にあればその上、どちらでもなければ書かずにそう出す。
  - brief.py：最後に attrs/theme_p2 を書く（theme_id・テーマ名・テーマの種類＝ブリーフ一覧の種別・規模＝規模（月の検索回数の推計））。案件フォルダは末尾の `--case`、なければ出力が p2/ にあればその上。handoff.py ではなく brief.py にしたのは、下流（LINE・前段）が読む規模がブリーフ一覧の値のため。
  - 読み手：属性表があれば overlay で置き換え、なければ今までどおり Excel から（attrs/ がない既存案件はそのまま動く）。
- 切り替えた読み手（ファイル・関数・読んでいた列 → 属性表の列）：
  | ファイル | 場所 | 読んでいた列（Excel） | 属性表 |
  |---|---|---|---|
  | opportunity/opp.py | 読み込みの直後（施策機会の生成・未対応ニーズ・施策機会_条件対応・自社適合性が使う U['比較']） | 照合「比較」のテーマID・条件・種類・比較の区分・基本フローの分類・差別化の余地・商品課題（弱み） | cond（theme_id ほか同名） |
  | opportunity/opp.py | 同上（TH のテーマ名） | ペルソナCEP「CEP」「選び方・手段の入口」の名前 | theme テーマ名 |
  | strategy/extract.py | read_cond（下の表） | 照合「基本フローの分類」のテーマID・条件・種類・比較の区分・分類・差別化の余地・商品課題（弱み） | cond（分類＝基本フローの分類） |
  | strategy/extract.py | main（themes の name） | ペルソナCEP「CEPの伸び」の名前 | theme テーマ名 |
  | channel/line/line_pre.py | build（CP：テーマの合致・段階の条件・不足・診断の候補） | 照合「比較」のテーマID・条件・種類・比較の区分 | cond |
  | channel/line/line_pre.py | build（CL：段階の条件・入口の推奨の語） | 施策機会DB「施策機会_条件対応」の条件・種類・比較の区分 | cond |
  | channel/line/line_pre.py | build（BF：テーマの一覧・ニーズの大きさ） | 共通ブリーフ「ブリーフ一覧」の名前・種別・規模（月の検索回数の推計） | theme テーマ名・テーマの種類・規模 |
  - opp.py・line_pre.py の案件フォルダ：opp.py は末尾の `--case`（新しく足した任意の引数）、なければ照合ファイルが p3/ にあればその上。line_pre.py は今ある `--case`、なければ同じく照合ファイルから。
- 切り替えなかった所と理由（波2・3の作業者向け）：
  - 照合「比較」の 自社・LP対応、照合のテーマ一覧・訴求（axes の比較の区分を含む）：契約の波1の列にない。opp.py・sem_pre.py・line_pre.py は Excel から読む。足すなら cond に列を足して作り手（flow4.py）と使う工程だけを直す。
  - strategy/extract.py の上の表（テーマごとの 守る・すぐ打てる・商品課題・要確認・差別化の余地 の件数）：照合の集計の写し。cond の分類と同じ元なので今は一致するが、属性表だけを変えると件数とずれる。波2で分類を変える工程が出たら、件数を cond から数え直す形にする。
  - strategy/extract.py のテーマの規模：施策機会DB の「テーマ規模」（p4 の値）を使っていて、theme の規模（p2）とは出どころが別。今の出力を変えないため切り替えていない。
  - opportunity/opp.py の共通ブリーフの文（01〜12）・KW対応の検索数・CEPの伸び・到達率：テーマの属性ではなく本文と集計。属性表に載せない。
  - channel/sem/sem_pre.py：照合からは「訴求」だけ、条件は施策機会DB の「施策機会_条件対応」の LP対応・訴求（テーマ#番号）だけを読み、契約の列を読んでいない。sem_post.py は前段の xlsx だけを読む。手順書に「属性表は直接読まない（施策機会DB を通して受け取る）」と書いた。版2で区分・セグメントを検索広告で使うときは、sem_pre.py に attrs.load と overlay（または get）を足す。
  - channel/line/line_post.py・line_map.py：前段の .json・後段の xlsx だけを読む（条件の属性は line_pre.py が .json に入れる）。
  - persona_cep/handoff.py：作り手にしなかった（上の理由で brief.py にした）。
- 契約から外れたこと・まとめ役に決めてほしいこと：
  - opp.py に任意の引数 `--case` を足した（なければ照合ファイルの場所から求める）。flow4.py・brief.py にも `--case`。
  - attrs.py に契約にない関数（overlay・has・case_of）と、命令 `python3 -I lmkit/attrs.py <案件>` を足した。
  - write は schema にない列を止める（契約は「必須の列がなければ止める」だけ）。新しい列はまず attrs_schema に行を足す決まりにした。
  - W1-A の比べるスクリプトでは、新しく出る attrs/*.tsv が「新だけ」として P2・P3 が「違う」になる。属性表の列を足す版のたびに同じになるので、W1-A 側で attrs/ を別の扱い（中身を表示し、違いには数えない等）にするかを決めてほしい。
- 確かめたこと（比べた方法）：W1-A のスクリプト（ブランチ work/r2-w1a の lmkit/tools/regress.py を取り出して使った）で、試行案件（施策まで通っている案件）の写しを main（2026.12.01e）と新版で全工程動かした（pandas 2）。
  - attrs を作ってから下流を動かす（全工程）：違いは P2 の attrs/theme_p2（13テーマ）と P3 の attrs/cond_p3（47条件）が新だけにあることだけ。基本DB・ペルソナCEP・共通ブリーフ・照合・施策機会DB・戦略判断（page_data・strategy_channel・シート・商品企画）・検索広告の前段・後段・LINE の前段・遷移図・後段・遷移マップはすべて「同じ」。
  - 属性表から本当に読んでいるか：写しの属性表で S01_K1 を「弱み・商品課題」に、C01 のテーマ名を変えた新しいファイル（…b.tsv）を置くと、opp.py の施策機会_条件対応に S01-O5 が増え（O5 が S01・S03・S06）テーマ名が変わり、extract.py の page_data の S01_K1 が compare＝弱み・cls＝商品課題・C01 の name が変わり、line_pre.py の .json の S01_K1 が 弱み・C01 のテーマ名が変わった。
  - attrs を消す：attrs/ のない試行案件で P4 から下流を main と新版で動かすと、全工程「同じ」（Excel から読む）。
  - 同じ表・列を2つの工程が作る：cond_p4 に「種類」の列を置くと load が「cond の列「種類」を2つの工程（p3・p4）が作っている」で止まる（終了コード1）。必須の列がない write、schema にない列の write、schema にない列の get も止まる。
- 既存案件への影響：attrs/ がなければ今までどおり。flow4.py・brief.py を案件フォルダの p3/・p2/ で動かすと、attrs/ に TSV が1本ずつ増える（以後の下流はそれを読む。中身は今の Excel と同じ値）。lp-captures の specs/ で照合を作る案件は、flow4.py に --case を付けないと attrs/cond_p3 ができない（下流は Excel から読むので止まらない）。
