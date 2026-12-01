# W1-B 報告
- ブランチ：work/r2-w1b（main の f55420e から）
- 当たる監査の行：なし（方針監査 改訂2 の共通の部品。計画の「規模の設定」）
- 直したファイル：新しく作ったファイルだけ（各工程のスクリプト・手順書、lmkit/VERSION・lmkit/README.md は変えていない）
  - lmkit/scale.py
  - lmkit/scale/R1.tsv〜R5.tsv、lmkit/scale/README.md
  - work_reports/W1-B.md（この報告）
- 変えたこと：
  - scale.py：契約どおり `get(case, 項目)`（数は int / float）・`report(case)`、ほかに `preset(case)`。`python3 -I lmkit/scale.py <案件フォルダ>` で使う値の一覧（標準と違う値に ※）。誤りは ScaleError（SystemExit の子、終了コード1）で止める。
  - 案件の scale.tsv：1行目「プリセット<TAB>標準」、2行目から上書き（見出し行「項目<TAB>値」はあってもよい）。ファイルがなければ標準。
  - 止める条件：既定にない項目、プリセットの値の誤り、数の項目に数でも既定の語でもない値（整数の項目に小数・負の数も）、確認の項目に「止める／既定で進む」以外、同じ項目が2行、値が空、既定の表で同じ項目が2つの範囲にある、表の見出しの誤り。
  - 項目の種類は表から決める：名前が「確認:」で始まれば確認、プリセットの列に数があれば数（数でない語＝上限なし・全テーマ・確認で決める も値として認める）、ほかは文。
- 契約から外れたこと・まとめ役に決めてほしいこと：
  - 「知恵袋を取るテーマ数・AIOを取るテーマ数」は1行の案だったが、取り方と対象（AIOは CEP・選び方、知恵袋は CEP とペルソナ）が違うので2項目に分けた。
  - 「テーマあたりの条件の上限」の速いは、契約の案（4）が今の値（4）と同じで絞れないため 2 にした。
  - 「比べる競合の社数」の標準は、今は数の決まりがなく確認①でユーザーが決めるので「確認で決める」（文の値）にした。速い 1・詳細 3 は案のまま。
  - 「KWの上限（語）」の標準の「上限なし」は、規模で上限をかけない（case.tsv の「検索数を取る上限」をそのまま使う）という意味にした。雛形 case.tsv と手順書 S2.md は既定 2,000語、kwdb.py は書いてなければ上限なし。数を書いたら case.tsv の値と小さい方を使う決まりを README に書いた（波2の R1 でつなぐ）。
  - 契約の表にない項目を足した：LINEのポップアップのテーマ数（R5）と、確認の項目（R1〜R5 の21行）。R3・R4 は確認の項目だけ。
  - 「確認:P2-P7」の今の手順（P7.md）は「無人のときは足さずに進む」なので、既定で進むの既定は「足さない」。
- 確かめたこと：
  - scale.tsv なしの案件と「プリセット 標準」の案件で、全31項目が標準の列（今の値）を返す（両者の値が一致、※0件）。試行案件のフォルダ（scale.tsv なし）でも ※0件。
  - 速い：26項目が速いの列の値になる。詳細：照合するテーマ数＝全テーマ・比べる競合の社数＝3 だけが標準と違う。上書き（速い＋経路の本数 600・確認:P1-S3 止める・KWの上限 上限なし／800・照合するテーマ数 全テーマ）が「上書き」として効く。
  - 止まる：既定にない項目、経路の本数「たくさん」、KWの上限「全テーマ」（その項目の語でない）、照合するテーマ数 7.5（整数の項目）、プリセット「普通」、確認の項目「はい」、1行目がプリセットでない、get の項目が既定にない。いずれも終了コード1とエラーの文。
- 項目ごとの今の値とその場所：
  | 項目 | 標準（今の値） | 場所 |
  |---|---|---|
  | KWの上限（語） | 上限なし（case.tsv の値をそのまま。雛形 2000） | kw_db/kwdb.py cmd_s23 の lim（case.tsv「検索数を取る上限」）、kw_db/conf_template/case.tsv、kw_db/docs/S2.md |
  | 経路の本数 | 1000 | kw_db/docs/S3.md の3（path_finder limit=100）×起点10語（起点の数9＋自社1） |
  | 経路の起点の語数 | 9 | kw_db/kwdb.py start_plan（`起点の数` or 9）、conf_template/case.tsv、kw_db/docs/S3.md C4・理由.md |
  | AIOを取るテーマ数 | 全テーマ（CEP・選び方の全単位） | persona_cep/docs/P7_AIO.md |
  | 知恵袋を取るテーマ数 | 全テーマ（CEP 全単位＋ペルソナ） | persona_cep/docs/P7_知恵袋.md |
  | 照合するテーマ数 | 10 | usp_match/docs/U1.md、usp_match/match_sheet.py（第4引数の既定 '10'） |
  | テーマあたりの条件の上限 | 4 | usp_match/docs/U2-U4.md の U2（1テーマ1〜4個。スクリプトは検査しない） |
  | 比べる競合の社数 | 確認で決める | business_db/docs/1-2.md の確認① |
  | LINEのテーマ数 | 6 | channel/line/page_template.html deflt()（matched.slice(0, 6)）、docs/07_line_前段_仕様.md |
  | LINEのポップアップのテーマ数 | 2 | 同上（matched.slice(0, 2)） |
  | LINEのメッセージの上限 | 上限なし | channel/line/line_post.py（テーマ×採用した段階で決まる） |
  | 確認の項目（21） | すべて止める | 各 TSV の説明の列（kw_db/docs/S1〜S6、persona_cep/docs/P1-P3・P4-P6・P7、common_brief/docs/B1-B4、business_db/docs/1-2、usp_match/docs/U1・U2-U4、opportunity/opp.py の decisions.tsv、docs/戦略判断_仕様.md、channel/sem/docs/前段.md、channel/line/docs/前段.md） |
- 波2・3でつなぐときの直す箇所（範囲ごと）：
  - R1：kw_db/kwdb.py の cmd_s23（KWの上限：case.tsv の上限と小さい方。上限外の語は今の「上限外」の扱いと st/over_cap.json に残し、「規模で外したもの」に出す）と start_plan（経路の起点の語数。外した起点の候補を確認_S3.md に残す）、kw_db/docs/S3.md（path_finder の limit＝経路の本数÷起点の数）、S1〜S6 の確認の手順（既定で進むときの記録を info.tsv の「確定した段階」に）。persona_cep/docs/P7*.md（取るテーマ数：規模の大きい順、外した単位は「外部未検証（規模で外した）」）、P1-P3.md・P4-P6.md・P7.md の確認、common_brief/docs/B1-B4.md の B4。出力の定義シートに scale.report の行（P1 は基本情報、P2 は引き継ぎ情報）。
  - R2：usp_match/match_sheet.py の第4引数の既定（照合するテーマ数）、usp_match/docs/U1.md・U2-U4.md（条件の上限、match.py の検査に条件数の上限を足すか）、business_db/docs/1-2.md（比べる競合の社数と確認①）、opportunity/opp.py と手順5（decisions.tsv がないときの「既定で進む」の記録）。外したテーマは照合の出力に「規模で外したもの」。
  - R3：docs/戦略判断_仕様.md と strategy/overlay.py（strategies_*.tsv がないとき、既定で進むなら推奨案を④として記録するか、今の「仮の戦略と警告」のままか）、sheet.py の表示。
  - R4：channel/sem/docs/前段.md の5（追加調査の確認）、sem_pre.py の検査の「追加調査」の行に既定で進んだことを出す。
  - R5：channel/line/line_pre.py（.json に既定のテーマ数を渡す）と page_template.html の deflt()（slice(0, 2)・slice(0, 6) を値で）、line_post.py（メッセージの上限と、外したメッセージを確認事項・「規模で外したもの」に）、channel/line/docs/前段.md（既定で進むなら遷移図の既定を選択TSVに書く手順。line_pre.py に既定の選択TSVを書く命令を足すか）。
- 既存案件への影響：なし（新しいファイルだけ。どの工程もまだ scale を読まない）。
