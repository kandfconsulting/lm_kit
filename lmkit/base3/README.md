# base3（実験：3つのDBを基盤にする工程）

基本DB・ペルソナCEP・事業者側DBの3つだけを基盤にし、施策の前段が直接結合して使えるかを確かめる実験。
共通ブリーフ・照合は使わない。release ブランチには入れない（作業ブランチ work/base3、元は release/v2026.12.01j）。
既存のスクリプトは書き換えず、既存の出力を読んで案件の x/ の下に別のファイルを書く。
試す案件：lm-cases の cases/iore-gpu-server-x（決まりは進捗.md）。

| 工程 | スクリプト | 入力 | 出力 |
|---|---|---|---|
| X1 タグIDの表 | （手作業。基本DBの KW分類表から） | p1 の基本DB | x/tag_ids.tsv |
| X2 顧客側の属性表 | attrs_x.py（列は attrs_schema_x2.tsv） | p2 のペルソナCEP・x/tag_ids.tsv | x/attrs/theme_x2・seg_x2・crit_x2 |
| X3 事業者側のタグ | biz_tags_x.py（共通の条件の固定IDは common_ids.tsv） | p3 の事業者側DB・x/tag_ids.tsv・x/conf/biz_judge.tsv・biz_words.tsv | x/biz_tags_*.tsv・x/biz_tags_検査_*.md |

```
python3 -I lmkit/base3/attrs_x.py <lm-cases>/cases/iore-gpu-server-x
python3 -I lmkit/base3/biz_tags_x.py <lm-cases>/cases/iore-gpu-server-x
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
