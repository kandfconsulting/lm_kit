# lmkit/tools

## regress.py（比べるスクリプト）
試行案件を2つの kit（前の版と新しい版）で全工程動かし、出力の違いと工程ごとの時間を1本の報告（md）にする。直しのたびに「前の版と出力を比べる」ときと、まとめ役の確認で使う。

```
python3 -I lmkit/tools/regress.py <案件フォルダ> --old <kitのlmkit> --new <kitのlmkit> [--from <工程>] [--to <工程>] [--out <報告.md>]
```

### 準備
- 2つの kit を別の場所に置く。版のブランチは git worktree で取ると速い（`--old`・`--new` には VERSION のある lmkit フォルダを渡す）。
  ```
  git -C lm_kit fetch origin
  git -C lm_kit worktree add --detach /tmp/kit_old origin/release/v2026.12.01d
  git -C lm_kit worktree add --detach /tmp/kit_new origin/<作業ブランチ>
  python3 -I lm_kit/lmkit/tools/regress.py lm-cases/cases/<案件> --old /tmp/kit_old/lmkit --new /tmp/kit_new/lmkit --out 比べた結果.md
  ```
- Python の pandas は 2 系で動かす（pandas 3 では kit の Excel の読み書きが止まる。`pip install "pandas<3"`）。
- 案件フォルダは読むだけ。作業用に2つ（旧・新）写して動かす。`--keep <空のフォルダ>` を付けると写しを残す（中を見たいとき）。付けなければ終わったら消す。

### オプション
| オプション | 既定 | 説明 |
|---|---|---|
| `--from`・`--to` | P1・LINE・遷移マップ | 動かす工程の範囲（下の表の名前か別名）。途中から始めると、前の工程の出力は案件の既存のファイル（最新）を使う |
| `--out` | `regress_<案件>_<今日>.md` | 報告の置き場所 |
| `--date` | 20991231 | LMKIT_DATE（出力のファイル名の日付）。案件の既存の日付より後にして、出力が「最新」として次の工程に読まれるようにする |
| `--cep-reach` | なし | lp-captures の `tools/cep_reach.py`。なければ P2 の「CEPの到達率」を案件の既存のペルソナCEPから写す（旧・新で同じもの） |
| `--line-sel` | `ch/line/conf/選択_*.tsv` の最新 | LINE・後段の選択TSV |
| `--cells` | 5 | ファイルごとに出す違いの例の件数 |
| `--timeout` | 1800 | 命令1つの上限（秒） |

終了コード：0＝全工程同じ、1＝違いがある（または片方だけ失敗）、2＝使い方の誤り。

### 動かし方の決まり
- LMKIT_DATE（`--date`）と PYTHONHASHSEED=0 を固定する。旧・新は同じ相対パスに同じ名前で出力するので、名前で対になる。
- 工程の前後で作業フォルダの全ファイルのハッシュを比べ、増えた・変わったファイルをその工程の出力とする（upload/ の CSV のように別の場所に書くものも拾う）。
- 命令が終了コード≠0で終わると、その工程の残りの命令は動かさない。書かれた出力は比べる（opp.py build は検査NGでも出力を書いて終了コード1）。旧・新の終了コードが違えば「違う」。
- 組めない工程（設定や入力がない、kit にスクリプトがない）は「飛ばした（理由）」と出す。

### 比べ方
| 種類 | 比べるもの |
|---|---|
| xlsx | シートの有無と並び、シートごとのセルの値（書式は見ない。数式は式の文字） |
| json | 中身（キーと値）。違う場所は番号を [] にまとめて数える |
| tsv・md・csv・txt | 行（UTF-8・UTF-16 を読む） |
| html | 埋め込んだデータ（`const D = …;` など JSON として読める値。base64 の xlsx は中身のセル）と、それ以外のテキストの行 |
| その他 | バイト |

属性表（attrs/*.tsv、lmkit/attrs.py）は、旧・新の両方にあれば行を比べ、片方だけにあるときは「属性表・新だけ／旧だけ」と出して違いには数えない（列を足す版で毎回「違う」にならないように）。

値が違っても、次の置き換えで同じになれば「同じ」とみなし、種類ごとに数えて報告に出す：作業フォルダ・kit の場所 → kit の版（VERSION の文字と YYYY.MM.DD 形）→ 日付（YYYYMMDD・YYYY-MM-DD・時刻など）。

### 報告
工程ごとに 時間（秒、旧・新）・結果（同じ／違う／飛ばした）・出力ファイル。違うファイルは、シート名・行数・違うセルの数・最初の数件（場所：旧 → 新）。最後に全体の時間。命令は `<kit>`・`<作業>` に置き換えて書く。

## 工程の命令の一覧
`<作業>` は作業用の写しの案件フォルダ、`<名>` は案件名（p1〜p4 のファイル名から）、`<日付>` は `--date`。入力の「最新」は日付つきのファイル名の順（同じ日の b, c …、j2 なども）。

| 工程 | 命令（順に） | 要るもの |
|---|---|---|
| P1 | `kw_db/kwdb.py build <作業>/p1/conf <作業>/p1/st p1/基本データベース_<名>_<日付>.xlsx`（取得はしない） | p1/conf、p1/st/raw |
| P2 | `persona_cep/run_all.sh 基本DB ペルソナCEP p2/conf` → `aio_raw.py 基本DB ペルソナCEP p2/st/aio p2/conf/aio_targets.csv 取得日`（AIOがあれば）→ `ext_cols.py ペルソナCEP p2/conf 取得日`（知恵袋・AIOの要点の設定があれば）→ `handoff.py ペルソナCEP 基本DB lm-persona-cep@<版>` → 到達率（`--cep-reach` か、案件から写す）→ `common_brief/brief.py ペルソナCEP 基本DB p2/conf p2/共通ブリーフ_<名>_<日付>.xlsx lm-common-brief@<版>` | p2/conf。取得日は案件のペルソナCEPの取得ログ（なければ AIO のファイル名） |
| P3 | `usp_match/match.py 事業者側DB 共通ブリーフ p3/usp p3/照合_訴求_<名>_<日付>.xlsx` → `usp_match/flow4.py 照合_訴求` | p3/事業者側DB_*.xlsx（入力。作り直さない）、p3/usp/（conditions・judgments・axes） |
| P4 | `opportunity/opp.py build ペルソナCEP 共通ブリーフ 照合_訴求 p4/conf p4/施策機会DB_<名>_<日付>.xlsx` | p4/conf |
| 戦略判断 | `strategy/extract.py <作業>` → `assign.py <作業>` → `sheet.py <作業>` | strategy/（conf・add・strategies_*.tsv） |
| 検索広告・前段 | `channel/sem/sem_pre.py build 施策機会DB 基本DB 照合_訴求 <SEM>/conf <SEM>/SEM前段_<名>_<日付>.xlsx [--strategy strategy_channel（最新）]` | `<SEM>`＝ch/sem（旧名の案件は p5/sem）の conf |
| 検索広告・後段 | `channel/sem/sem_post.py build SEM前段 <SEM>/conf <SEM>/SEM後段_<名>_<日付>.xlsx --case <作業>` | 同上（ad_text.tsv など） |
| LINE・前段 | `channel/line/line_pre.py build 施策機会DB 照合_訴求 共通ブリーフ ペルソナCEP ch/line/conf ch/line/LINE前段_<名>_<日付>.xlsx [--bdb 事業者側DB] [--strategy strategy_channel] --case <作業>` → `line_pre.py page LINE前段.json ch/line/遷移図_<名>_<日付>.html` | ch/line/conf |
| LINE・後段 | `channel/line/line_post.py build LINE前段.json 選択.tsv ch/line/conf ch/line/LINE後段_<名>_<日付>.xlsx` | ch/line/conf/選択_*.tsv |
| LINE・遷移マップ | `channel/line/line_map.py build LINE後段.xlsx ch/line/遷移マップ_<名>_<日付>.html`（--prev は付けない） | — |

別名（`--from`・`--to`）：p1・p2・p3・p4・strategy・sem_pre・sem_post・line_pre・line_post・line_map。

検索広告・説明資料（explain.py）は工程から外したので動かさない。
