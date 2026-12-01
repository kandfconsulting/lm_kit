# lm_kit

ListeningMindを使ったマーケティング施策の基本フロー（プロセス1〜3）を、Claudeのスキルから実行するためのスクリプト一式。

| 工程 | スキル | このkitの中 |
|---|---|---|
| プロセス1 基本DB | lm-search-kw-database | lmkit/kw_db |
| プロセス2 ペルソナ・CEP、共通ブリーフ | lm-persona-cep、lm-common-brief | lmkit/persona_cep、lmkit/common_brief |
| プロセス3 商品DB・照合 | lm-product-db、lm-usp-match | lmkit/product_db、lmkit/usp_match |

- 版：lmkit/VERSION と、版ごとのブランチ release/v<版>。変更履歴は lmkit/README.md。
- 使い方と直し方：CLAUDE.md。
- 判断の基準：docs/基本方針_選ばれる理由の設計原理.md と、その追記の docs/定義_購買セグメントと選び方のタイプ.md。
- 案件データは別リポジトリ（非公開）に置く。
