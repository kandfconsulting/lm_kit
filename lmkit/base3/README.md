# base3（実験：3つのDBを基盤にする工程）

基本DB・ペルソナCEP・事業者側DBの3つだけを基盤にし、施策の前段が直接結合して使えるかを確かめる実験。
共通ブリーフ・照合は使わない。release ブランチには入れない（作業ブランチ work/base3、元は release/v2026.12.01j）。
既存のスクリプトは書き換えず、既存の出力を読んで案件の x/ の下に別のファイルを書く。
試す案件：lm-cases の cases/iore-gpu-server-x（決まりは進捗.md）。

| 工程 | スクリプト | 入力 | 出力 |
|---|---|---|---|
| X1 タグIDの表 | （手作業。基本DBの KW分類表から） | p1 の基本DB | x/tag_ids.tsv |
| X2 顧客側の属性表 | attrs_x.py（列は attrs_schema_x2.tsv） | p2 のペルソナCEP・x/tag_ids.tsv | x/attrs/theme_x2・seg_x2・crit_x2 |

```
python3 -I lmkit/base3/attrs_x.py <lm-cases>/cases/iore-gpu-server-x
```
