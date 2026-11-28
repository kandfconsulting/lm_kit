# lm_kit：ListeningMind基本フローの実行スクリプト（kit）

スキル（lm-search-kw-database・lm-persona-cep・lm-common-brief・lm-product-db・lm-usp-match など）が使うスクリプトの正本。案件データは置かない（案件データは kandfconsulting/lm-cases）。

## 取り出し方（スキルから）
```
git clone --depth 1 --branch release/v<版> https://github.com/kandfconsulting/lm_kit lm_kit && cat lm_kit/lmkit/VERSION
```
- スキルは版のブランチ（例：release/v2026.11.28）を指定して取る。main の最新を使わない。
- 版はタグではなくブランチ release/v<版> で持つ（この作業環境からはタグをpushできないため）。版のブランチは作ったあと変えない（直すときは新しい版のブランチを作る）。
- VERSION がスキルの「必要な版」と違えば止めて伝える。

## 直すときの決まり
1. lmkit/ 以下を直し、lmkit/VERSION の版を上げる（YYYY.MM.DD、同じ日の2回目以降は末尾に b, c …）。
2. lmkit/README.md の先頭に、その版の変更点と確かめたことを書く（前の版を「（正本）」から外す）。
3. 同じ入力で前の版と出力を比べ、意図した変更以外が一致することを確かめる。
4. main にpushし、同じコミットを release/v<版> としてpushする（`git push origin main:refs/heads/release/v<版>`）。
5. 版を指定しているスキル本文の「必要な版」を、修正案として出す（スキルの保存はユーザーが行う）。

## 扱い
- パートナーと共有する前提。クライアントの実名・データ・APIキーを入れない。
- 記入例は架空にする（未対応：usp_match/conf_template/*_例_レピール.tsv、product_db/conf_template/items_例_鉄分サプリ.tsv は実案件由来。共有前に差し替える）。
