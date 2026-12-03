# base3（実験：3つのDBを基盤にする工程）

基本DB・ペルソナCEP・事業者側DBの3つだけを基盤にし、施策の前段が直接結合して使えるかを確かめる実験。
共通ブリーフ・照合は使わない。release ブランチには入れない（作業ブランチ work/base3、元は release/v2026.12.01j）。
既存のスクリプトは書き換えず、既存の出力を読んで案件の x/ の下に別のファイルを書く。
試す案件：lm-cases の cases/iore-gpu-server-x（決まりは進捗.md）。

| 工程 | スクリプト | 入力 | 出力 |
|---|---|---|---|
| X1 タグIDの表 | （手作業。基本DBの KW分類表から） | p1 の基本DB | x/tag_ids.tsv |
| X2 顧客側の属性表 | attrs_x.py（列は attrs_schema_x2.tsv） | p2 のペルソナCEP・x/tag_ids.tsv | x/attrs/theme_x2・seg_x2・crit_x2 |
| X3 見る用 | biz_db_tagged_x.py | p3 の事業者側DB・x/biz_tags_*.tsv（最新） | x/事業者側DB_タグ付き_*.xlsx（元の写しに、タグの5列とシート タグ_説明・タグ_一覧・タグ×ブランド（式）・タグIDの表を足す。画像・式は残す） |
| X3 事業者側のタグ | biz_tags_x.py（共通の条件の固定IDは common_ids.tsv） | p3 の事業者側DB・x/tag_ids.tsv・x/conf/biz_judge.tsv・biz_words.tsv | x/biz_tags_*.tsv・x/biz_tags_検査_*.md |
| X4 結合 | base3.py | x/tag_ids.tsv・common_ids.tsv・x/attrs（最新）・x/biz_tags（最新）・基本DB（tag_ids の出典の版）・p3 の提供単位 | x/結合_*.xlsx・x/結合_検査_*.md |

```
python3 -I lmkit/base3/attrs_x.py <lm-cases>/cases/iore-gpu-server-x
python3 -I lmkit/base3/biz_tags_x.py <lm-cases>/cases/iore-gpu-server-x
python3 -I lmkit/base3/biz_db_tagged_x.py <lm-cases>/cases/iore-gpu-server-x
python3 -I lmkit/base3/base3.py <lm-cases>/cases/iore-gpu-server-x
```

## X3 事業者側のタグ（biz_tags_x.py）
- 対象：事業者側DBの「メッセージ_LPパーツ」（対象ID＝LP_ID-no、見出し・要点・辞書にない言葉）と「特徴」（対象ID＝商品ID-項目ID、値・短い原文）。
- ① 判定語：tag_ids.tsv と common_ids.tsv の判定語を当てる（kw_db/kwdb.py の Term をそのまま使う。除いて照合・例外も基本DBと同じ）。付け方＝判定語、種別＝事実。
- 事業者側の言い回しは x/conf/biz_words.tsv（タグID・種類（判定語／除いて照合）・語・状態・根拠）。**状態＝確定の行だけ**使う。基本DBの判定語は書き換えない。
- ②③ x/conf/biz_judge.tsv（対象ID・タグID・新タグ候補・付け方・採否・応えるか・状態・根拠）：
  - 判定語が当たらないタグを足す（付け方＝寄せた、種別＝案）／当たったが別の意味なら 採否＝外す／どのタグにも当たらない内容は タグID＝条件外、新しいタグは 新タグ候補 に名前（tag_ids.tsv には足さない）。
  - 応えるか：応える（条件を満たすと具体的に示す）／触れているだけ（悩みの提示・言葉が出るだけ・数字なし）／応えない（事業者側DBに「記載なし」「確認できず」とあるときだけ。書いていないだけのものは X4 で空白として扱う）。
- ④ 人が biz_judge.tsv・biz_words.tsv の 状態 を確定にして再実行。除いて照合を確定して判定語が当たらなくなった 外す の行は出力から消える。
- 共通の条件（common_ids.tsv）：CM01 価格・費用／CM02 実績・裏付け／CM03 オファー・申込の入口。カテゴリをまたいで同じID（追記だけ）。

## X4 結合（base3.py）
- 顧客側（属性表 theme・seg・crit と基本DBの KW×タグ）と事業者側（biz_tags の 採否＝採る）を タグID で結合する。共通ブリーフ・照合は読まない。
- 段階：応える＝○・触れているだけ＝△・応えない＝×。そのブランドにタグの行がない＝空白（表示は空白、区分の判定は × と同じ。2026-12-03 ユーザー判断）。ブランドの値は行の最良。
- 比較の区分は usp_match/match.py の「比較（商品ごとの最良）」と同じ規則（classify 関数）：差別化の候補・一部と差・同質・弱み・共通の空白・差なし（△）。
- 自社LPでの扱い：パーツ（LP）と仕様を分けて、今のLPで受けられる／訴求を足せば受けられる（仕様にある）／触れているだけ／記載なし／材料なし。
- シート：説明・タグ別・テーマ×タグ（テーマのタグ・条件・共通の条件 CM）・セグメント・KW×タグ（KW NO）・根拠_事業者側・条件外の訴求（新タグ候補。tag_ids には足さない。ある／ないで区分）。
- 止まるとき：基本DB・属性表のタグが tag_ids.tsv にない、該当KW数が tag_ids.tsv と基本DBで違う、自社が1つでない。状態＝案 の事業者側の行があれば警告。
