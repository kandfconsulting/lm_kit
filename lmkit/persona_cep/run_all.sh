#!/bin/bash
# 使い方: bash run_all.sh 基本DB.xlsx 出力.xlsx 設定フォルダ
set -e; DB="$1"; OUT="$2"; C="$3"; D="$(dirname "$0")"
python3 -I -W ignore "$D/p2.py" "$DB" "$OUT" "$C/group_edit.tsv" "$C/link.tsv"   # group_edit.tsv（確認①の判断）がなければ編集なし。link.tsv（P1 S7 つながりの判定。p1/link.tsv の写し）がなければ判定なし（前の版と同じ）
python3 -I -W ignore "$D/cep2.py" "$DB" "$OUT" "$C/cep_text.tsv" "$C/persona_dict.tsv" "$C/shudan_tags.tsv"
python3 -I -W ignore "$D/persona2.py" "$DB" "$OUT" "$C/persona_dict.tsv" "$C/persona_names.tsv" "$C/link.tsv"   # 旧ペルソナ（下流が購買セグメントに切り替わるまで互換で残す）
python3 -I -W ignore "$D/segment.py" "$DB" "$OUT" "$C"   # 購買セグメントと選び方のタイプ（区分の推定）
python3 -I -W ignore "$D/growth.py" "$DB" "$OUT"
python3 -I "$D/fmt.py" "$OUT"
