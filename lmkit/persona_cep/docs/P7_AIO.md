# P7 AIO

- 取る単位：CEP・選び方・手段の入口の全単位。規模の設定「AIOを取るテーマ数」が数なら、targets.py が示す規模の大きい順のその数だけ。
- 狙いの語：CEP・選び方の単位ごとに代表KW上位3（表記ゆれ・語順違いは1つにまとめる）。aio_targets.csv（id,name,no,kw,vol）に書く。
- P1 S7（つながりの判定）のSERP（p1/st/link）があれば、先に aio_raw.py をAIOフォルダが空のまま6番目の引数に p1/st/link を付けて実行し、「ai_overview で取る語」に出た単位だけを取る（SERPのAIOを使い回して二重取得を避ける）。
- mcp__listeningMind__ai_overview（ListeningMind_Daasではない方。gl=jp）を、単位ごとに狙いの語を入れて1回、limit=5で呼ぶ。同時実行1なので1件ずつ順に呼ぶ。limitを大きくすると関連語が多く返り件数が増える（試行で40にして多すぎた）。
- 狙いの語が返らなければ、その語だけで取り直す（1回まで）。それでもなければ「取得元のデータにAIOがない」として残る。
- download_urlのファイルはsha256を確かめてAIOフォルダに「単位ID.json」で保存し、files.tsv（単位ID、ファイル名、sha256、limit。見出しなし・タブ区切り）に書く。取り直しは「C13b」のように単位IDの後に1文字足す。
- aio_raw.py でAIO_RAW（S7のSERPがあるときは6番目の引数に p1/st/link）（1行＝1KW、狙いの語に○）・AIO_引用元・取得ログを作る。自社ドメインは基本情報のLPのURLから取る。
- Claudeが書く：aio_points.tsv（ID、答えの要点、答えていないこと）。狙いの語のAIO本文から要約し、答えていないことは推測として書く。
