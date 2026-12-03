# tags（タグID：基本DB と事業者側DB をタグIDでつなぐ）

基本DB の KW分類表のタグにIDを振り、事業者側DB のパーツと仕様に同じタグIDを付ける。
出力の「タグ付きの事業者側DB」は lm-3c-persona の入力になる（lm-3c-persona は基本DB・ペルソナCEP をタグ名のまま読む）。
ペルソナCEPのテーマ・セグメント・条件の区分にも同じタグIDを付け、施策の前段が3つのDBをIDで結合できるようにする。

| いつ | スクリプト | 入力 | 出力 |
|---|---|---|---|
| lm-search-kw-database の最後 | tag_ids.py | p1/基本データベース_*.xlsx（最新）の KW分類表・p1/conf/tags.tsv | p1/tag_ids.tsv |
| lm-persona-cep の最後 | persona_tags.py（列は persona_tags_schema.tsv） | p2/ペルソナCEP_*.xlsx（最新）・p1/tag_ids.tsv | p2/tags/theme_tag_*.tsv・seg_tag_*.tsv・crit_tag_*.tsv |
| lm-business-db の最後（①〜④） | biz_tags.py | p3/事業者側DB_*.xlsx（最新）・p1/tag_ids.tsv・common_ids.tsv・p3/conf/biz_judge.tsv・biz_words.tsv | p3/biz_tags_*.tsv・p3/biz_tags_検査_*.md |
| lm-business-db の最後（確定のあと） | biz_db_tagged.py | p3/事業者側DB_*.xlsx・p3/biz_tags_*.tsv（最新） | p3/事業者側DB_タグ付き_*.xlsx |

```
python3 -I lmkit/tags/tag_ids.py <案件フォルダ>
python3 -I lmkit/tags/persona_tags.py <案件フォルダ>
python3 -I lmkit/tags/biz_tags.py <案件フォルダ>
python3 -I lmkit/tags/biz_db_tagged.py <案件フォルダ>
```

## タグID（tag_ids.py）
- タグID＝区分の接頭辞（悩み PN／属性・状況 AT／こだわり条件 CR／絞り込み表現 FL）＋区分内の連番2桁。番号は KW分類表に出た順。
- 追記だけ：一度振ったIDは変えない・使い回さない。基本DBを作り直して実行し直すと、同じ（区分・タグ）は同じID、新しいタグは次の番号。消えたタグの行は残し、該当KW数＝0。
- 共通の条件（common_ids.tsv）：CM01 価格・費用／CM02 実績・裏付け／CM03 オファー・申込の入口。カテゴリをまたいで同じID（追記だけ）。

## ペルソナCEPのタグID（persona_tags.py）
- ペルソナCEPの「テーマ×セグメント」「CEP」「選び方・手段の入口」「購買セグメント一覧」「選び方のタイプ」「購買セグメント」「条件の区分_テーマ」を読み、theme（含むタグ→タグID）・seg（必須・優先の条件→条件ID、属性→属性のタグID）・crit（条件の言葉→タグID）を書く。ほかの列はペルソナCEPの値のまま。
- タグ名→タグID は tag_ids.tsv の「タグ」の完全一致（「絞り込み：〇〇」は区分＝絞り込み表現）。名前に「・」が入るので、一覧は知っているタグ名の最長一致で切る。切れない・2つのIDに当たるときは止まる（tag_ids.tsv を作り直してから再実行）。
- 含むタグ＝全般（カテゴリ全般）のテーマはタグなし。案件の attrs/ に共通ブリーフの theme_p2・seg_p2・crit_p2 があれば、同じ列の値が一致するかを出す。

## 事業者側のタグ（biz_tags.py）
- 対象：事業者側DBの「メッセージ_LPパーツ」（対象ID＝LP_ID-no、見出し・要点・辞書にない言葉）と「特徴」（対象ID＝商品ID-項目ID、値・短い原文）。
1. **判定語**（機械）：何も書かずに実行すると、tag_ids.tsv と common_ids.tsv の判定語が当たった行が出る（kw_db/kwdb.py の Term。除いて照合・例外も基本DBと同じ）。種別＝事実、状態＝案。
2. **寄せる・外す**（Claude）：p3/conf/biz_judge.tsv（列：対象ID・タグID・新タグ候補・付け方・採否・応えるか・状態・根拠）に書く。
   - 判定語が当たらないが中身がそのタグ → タグIDを書く（付け方＝寄せた）。
   - 当たったが別の意味（言葉は同じで意味が違う） → 採否＝外す。
   - どのタグにも当たらない訴求 → タグID＝条件外、新タグ候補に名前（tag_ids.tsv には足さない）。
   - 事業者側の言い回しは p3/conf/biz_words.tsv（列：タグID・種類（判定語／除いて照合）・語・状態・根拠）。基本DBの判定語は書き換えない。
3. **応えるか**（Claude）：応える（条件を満たすと具体的に示す）／触れているだけ（悩みの提示・言葉が出るだけ・数字なし）／応えない（事業者側DBに「記載なし」「確認できず」とあるときだけ。書いていないだけのものは書かない）。
4. **人が確定**：検査（biz_tags_検査_*.md のタグ×ブランドの表）を見てもらい、biz_judge.tsv・biz_words.tsv の 状態 を「確定」にして再実行する。そのあと biz_db_tagged.py。
- 止まるとき：判定の行が知らない対象ID・タグIDを指す、値が決まりの外、同じ（対象ID・タグID）の行が2つ。

## タグ付きの事業者側DB（biz_db_tagged.py）
- 元の事業者側DBの写しに、シート「タグ_説明」「タグ_一覧」「タグ×ブランド」「タグIDの表」と、「メッセージ_LPパーツ」「特徴」「パーツDB_L..」の右端に5列（対象ID・応える・触れているだけ・応えない・条件外／新タグ候補）を足す。元のファイルは書き換えない。
