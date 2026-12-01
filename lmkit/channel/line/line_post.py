#!/usr/bin/env python3
"""工程07 LINE・後段：KUZENの設計シート（仕様は docs/07_line_後段_仕様.md）

  python line_post.py build 前段.json 選択.tsv 設定フォルダ 出力.xlsx
  python line_post.py check 前段.json 選択.tsv 設定フォルダ   ← 検査だけ（NGがあれば終了コード1）

入力は前段の .json と選択TSVだけ（2026.11.30l〜）。LPのパーツ・事実・言い方・禁止語・トーン（2026.11.30p〜）は .json から読む。
事業者側DB（--bdb）・strategy/add は読まない（--bdb を付けても使わない）。
LINE内カード（ページIDのない遷移先コンテンツ）は Flexメッセージにし、ボタンはポストバックで呼ぶ（2026.11.30r〜）。
build は 出力.xlsx と同じフォルダの flex/<ID>.json に Flex の下書きを出す。
"""
import csv, json, os, re, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import tone as TONE
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ENTRY_CODE = {'診断': 'diag', '選び方ガイド': 'guide', '不安Q&A': 'qa', '友だち限定特典': 'offer'}


def opt(argv, key):
    if key in argv:
        i = argv.index(key); v = argv[i + 1]; del argv[i:i + 2]; return v
    return None


def tsv(path, need=True):
    if not os.path.exists(path):
        if need: raise SystemExit(f'設定がない：{path}')
        return []
    with open(path, encoding='utf-8') as f:
        rows = list(csv.DictReader(f, delimiter='\t'))
    return [{k: (v or '').strip() for k, v in r.items() if k} for r in rows]


def nl(s): return (s or '').replace('\\n', '\n')


def read_sel(path):
    raw = [l.rstrip('\n').split('\t') for l in open(path, encoding='utf-8') if l.strip()]
    while raw and raw[0][0].strip() != '種類': raw.pop(0)
    if not raw: raise SystemExit('選択TSVに 種類 の見出しがない')
    head = [h.strip() for h in raw[0]]
    return [dict(zip(head, [c.strip() for c in r] + [''] * (len(head) - len(r)))) for r in raw[1:]]


def split_list(v): return [x.strip() for x in re.split('[／/]', v or '') if x.strip()]


class Model:
    def __init__(self, js, sel, conf):
        self.d = json.load(open(js, encoding='utf-8'))
        if any('キー' not in q for q in self.d.get('診断', [])) or 'LPのパーツ' not in self.d:
            raise SystemExit('前段の .json が前の型（診断にキーがない・LPのパーツがない）：前段を lmkit 2026.11.30k 以降で作り直す')
        self.case = re.sub(r'_\d{8}[a-z]?$', '', self.d['案件'].replace('LINE前段_', ''))
        self.js, self.selp = os.path.basename(js), os.path.basename(sel)
        self.sel = read_sel(sel)
        R = {r['項目']: r['値'] for r in tsv(f'{conf}/line_post_rules.tsv')}
        self.R = R
        self.popup_sub = {r['テーマID']: r['サブ'] for r in tsv(f'{conf}/line_post_popup.tsv', False)}
        self.diag = tsv(f'{conf}/line_post_diag.tsv')
        self.texts = tsv(f'{conf}/line_post_text.tsv')
        self.ins = tsv(f'{conf}/line_post_ins.tsv')
        self.cont = {r['ID']: r for r in tsv(f'{conf}/line_post_content.tsv')}
        self.menu = tsv(f'{conf}/line_post_menu.tsv', False)
        self.example = tsv(f'{conf}/line_post_example.tsv', False)
        self.pages = {r['ページID']: r for r in tsv(f'{conf}/lp_pages.tsv')}
        for t in self.texts: t['本文'] = nl(t['本文'])
        for t in self.ins: t['本文'] = nl(t['本文'])
        for c in self.cont.values(): c['中身'] = nl(c.get('中身', ''))
        self.TH = {t['テーマID']: t for t in self.d['テーマ']}
        self.STG = {s['段階']: s for s in self.d['段階']}
        by = lambda k: [r for r in self.sel if r['種類'] == k]
        self.by = by
        self.pop = [r for r in by('ポップアップ') if r['採用'] == '○']
        self.scen = [r['ID'] for r in by('シナリオ') if r['採用'] == '○']
        self.stage_sel = {r['ID']: r for r in by('段階')}
        # 不採用の段階の対応（前段の 不採用の対応）：シナリオを止める＝その段階で止まる（以降は送らない）／共通テーマの材料で送る＝送る（本文は共通テーマの材料で書く）
        self.stop_at, self.common_at = {}, set()
        for r in by('段階'):
            if r['採用'] == '○' or '-' not in r['ID']: continue
            th, n = r['ID'].rsplit('-', 1)
            if not n.isdigit(): continue
            if r['値'] == 'シナリオを止める': self.stop_at[th] = min(self.stop_at.get(th, 7), int(n))
            elif r['値'] == '共通テーマの材料で送る': self.common_at.add((th, int(n)))
        self.q_sel = by('設問')
        self.br_sel = {r['ID']: r for r in by('分岐')}
        self.pop_mode = (by('ポップアップの出し方') or [{'値': ''}])[0]['値']
        self.ng, self.warn, self.notes = [], [], []
        old = [r['ID'] for r in self.q_sel if r['ID'].startswith('Q2-') and r['ID'][3:] in self.TH]
        if old: raise SystemExit('前の型の選択TSV（Q2がテーマ：' + '・'.join(old) + '）：新しい遷移図で選び直すか、選択を移す')
        # 前段 .json の受け渡し（LPのパーツ・事実・言い方・禁止語）
        self.parts = {p['番号']: p for p in self.d['LPのパーツ']}
        self.own_lp = self.d.get('自社LP', '')
        self.facts = self.d.get('事実', [])
        self.wording = self.d.get('言い方', [])
        self.ng_case = self.d.get('禁止語', [])
        self.tone = self.d.get('トーン', [])
        self.slot_sel = {r['ID']: r for r in by('差し込み')}
        self.link_sel = {r['ID']: r for r in by('遷移先')}
        self.gap_memo = {g['ID']: (g['メモ'].split('｜', 1)[1].strip() if '｜' in g['メモ'] else '') for g in by('不足')}
        self.auto_content()
        for x in self.texts: x['遷移先'] = self.dest(x)
        # 版2：前段の .json の「版2」（区分・セグメント・タイプ）。なければ前の版と同じ
        self.v2 = self.d.get('版2') or {}
        self.kub = self.v2.get('条件の区分', {})
        # 規模の設定「LINEのメッセージの上限」（lmkit/scale.py。案件は設定フォルダが <案件>/ch/line/conf ならその案件）。数のとき、ニーズの小さいテーマの後ろの段階から外す
        self.scale_out = []
        try:
            sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..')); import attrs, scale
            case = attrs.case_of(os.path.join(conf, 'x.tsv')) if os.path.basename(os.path.dirname(os.path.abspath(conf))) == 'line' else None
            cap = scale.get(case or os.path.join(os.path.dirname(os.path.abspath(__file__)), '（案件なし）'), 'LINEのメッセージの上限')
        except SystemExit as e: self.warn.append(f'規模の設定を読めない：{e}'); cap = '上限なし'
        if isinstance(cap, int):
            need = {t['テーマID']: t.get('ニーズ', 0) for t in self.d['テーマ']}
            body = [x for x in self.texts if x['段階'].isdigit() and int(x['段階']) > 0]
            if len(body) > cap:
                drop = sorted(body, key=lambda x: (need.get(x['テーマID'], 0), -int(x['段階'])))[:len(body) - cap]
                ids = {x['本文ID'] for x in drop}
                self.scale_out = [(x['本文ID'], x['テーマID'], x['段階']) for x in drop]
                self.texts = [x for x in self.texts if x['本文ID'] not in ids]

    # ---------- 遷移先（選択TSVの 遷移先 → コンテンツID）
    def auto_content(self):
        """LPのパーツ（LP-<番号>）とLPトップ（LP-TOP）は .json から作る。line_post_content に同じIDがあれば中身・作り方はそちらを使う。関心タグは .json（line_parts）が正"""
        if 'LP-TOP' not in self.cont:
            self.cont['LP-TOP'] = {'ID': 'LP-TOP', 'コンテンツ': 'LP：トップ', '作り方': '既存のLP', 'ページID': self.own_lp, 'LPパーツ': '', '補う条件': '', '関心タグ': '', '中身': 'LPのトップ'}
        for n, p in self.parts.items():
            cid = f'LP-{n}'; kan = f"関心:{p['関心']}" if p.get('関心') else ''
            if cid in self.cont:
                c = self.cont[cid]
                if c.get('関心タグ', '') != kan:
                    self.notes.append((f'遷移先 {cid} の関心タグ', '警告', f"line_post_content「{c.get('関心タグ', '')}」→ 前段（line_parts）の「{kan}」を使う"))
                c['関心タグ'] = kan; c.setdefault('LPパーツ', n); c['LPパーツ'] = c['LPパーツ'] or n
                continue
            self.cont[cid] = {'ID': cid, 'コンテンツ': f"LP：{(p.get('見出し') or '')[:24]}", '作り方': '既存のLP（アンカーを付ける）', 'ページID': self.own_lp, 'LPパーツ': n, '補う条件': '', '関心タグ': kan, '中身': 'LPの該当箇所にアンカーを付けて、リンク先にする'}

    def card_of(self, t):
        cs = [cid for cid, c in self.cont.items() if not c.get('ページID') and cid.endswith('-' + t)]
        return cs[0] if len(cs) == 1 else ''

    def dest(self, x):
        t, n = x['テーマID'], x['段階']
        cur = x.get('遷移先', '')
        if x['入口'] not in ('全入口', '診断結果'): return cur      # 入口の段階0（診断・Q&Aを渡す）は本文のまま
        r = self.link_sel.get(f'{t}-{n}')
        if not r or r['採用'] != '○' or not r['値']:
            if n.isdigit() and self.adopted(t, int(n)) and (t, int(n)) not in self.common_at:
                self.notes.append((f"{x['本文ID']} の遷移先", 'NG', f'選択TSVに 遷移先 {t}-{n} がない（メッセージごとにリンク先が要る。前段の遷移図で選ぶ）'))
            elif cur: self.notes.append((f"{x['本文ID']} の遷移先", '警告', f'選択TSVに 遷移先 {t}-{n} がない（本文の {cur} を使う）'))
            return cur
        v = r['値']
        if v.startswith('パーツ'): new = f'LP-{v[3:]}'
        elif v == 'LPトップ': new = 'LP-TOP'
        elif v == 'カード': new = cur if cur in self.cont and not self.cont[cur].get('ページID') else self.card_of(t)
        else: new = ''
        if v == 'カード' and not new:
            self.notes.append((f"{x['本文ID']} の遷移先（カード）", 'NG', f'line_post_content にテーマ {t} のカード（ID 末尾 -{t}）がない'))
        if cur and new != cur:
            self.notes.append((f"{x['本文ID']} の遷移先", '警告', f'本文の {cur} → 選択TSVの {v}（{new}）を使う'))
        return new

    # ---------- 段階
    def adopted(self, t, n):
        if n >= self.stop_at.get(t, 7): return False
        if (t, n) in self.common_at: return True
        r = self.stage_sel.get(f'{t}-{n}'); return bool(r) and r['採用'] == '○'

    def stages(self, t): return [n for n in range(7) if self.adopted(t, n)]

    def resolve(self, t, n):
        for m in range(n, min(7, self.stop_at.get(t, 7))):
            if self.adopted(t, m): return m
        return None

    def prev(self, t, n):
        p = [m for m in self.stages(t) if m < n]; return p[-1] if p else None

    def when(self, n): return self.STG[n]['タイミング']

    # ---------- リンク
    def link(self, cid, theme, stage):
        c = self.cont.get(cid)
        if not cid: return ''
        if not c: return f'（遷移先 {cid} がない）'
        utm = self.R.get('UTM', '').replace('{テーマ}', (theme or 'all').lower()).replace('{段階}', str(stage))
        pid = c.get('ページID', '')
        if pid:
            u = self.pages.get(pid, {}).get('URL', '')
            if not u or '要確認' in u: return f'{pid}（URL未確定）'
            u = u + ('&' if '?' in u else '?') + utm
            if c.get('LPパーツ'): u += f"#【要設定：パーツ{c['LPパーツ']}】"
            return u
        return f'ポストバック → LINE内カード {cid}（Flex：flex/{cid}.json）'

    # ---------- 表現
    def ng_words(self):
        """共通（line_post_rules の NG語）＋案件（.json の 禁止語）。NG語_追加 は前の版の書き方（読むが警告）"""
        return list(dict.fromkeys(split_list(self.R.get('NG語', '')) + [x['語'] for x in self.ng_case] + split_list(self.R.get('NG語_追加', ''))))

    def fact_text(self): return ' '.join(f"{f.get('値', '')} {f.get('注記', '')} {f.get('原文', '')}" for f in self.facts)

    NUM = re.compile(r'(\d[\d,]*(?:\.\d+)?)\s*(万枚|枚|円|着|日間|日|hPa|％|%|cm|名)')

    def num_check(self, s):
        """本文の数字（単位つき）が事実の一覧にあるか。例外は line_post_rules の 数字の例外（例：30秒／4つ）"""
        ft = self.fact_text().replace(',', '')
        exc = split_list(self.R.get('数字の例外', ''))
        out = []
        for v, u in self.NUM.findall(s):
            tok = v.replace(',', '')
            if f'{v}{u}' in exc or f'{tok}{u}' in exc: continue
            if u in ('日間', '日') and re.search(rf'{tok}日', ft): continue
            if u in ('％', '%') and re.search(rf'{re.escape(tok)}\s*[％%]', ft): continue
            if u in ('万枚', '枚', '円', '着', 'hPa', 'cm', '名') and re.search(rf'(?<![\d.]){re.escape(tok)}(?![\d.])', ft): continue
            out.append(f'{v}{u}')
        return out

    def wording_for(self, t):
        return [w for w in self.wording if any(o == t or o.startswith(t + '-') for o in split_list(w.get('対象', '').replace('・', '／')))]

    def text_check(self, s):
        ng = self.ng_words()
        hit = [w for w in ng if w and w in s]
        notes = []
        if re.search(r'\d+\s*hPa', s) and '測定条件' not in s: notes.append('hPaの数値に測定条件がない')
        if '補整' in s and '着用中' not in s: notes.append('補整に着用中の注記がない')
        blanks = [b for b in split_list(self.R.get('空欄の印', '')) if b.strip('【】') and b.strip('【】') in s]
        if blanks: notes.append('空欄あり（' + '・'.join(blanks) + '）')
        nn = self.num_check(s)
        if nn: hit += ['事実の一覧にない数字 ' + '・'.join(nn)]
        if hit: return 'NG：' + '・'.join(hit)
        return '注意：' + '／'.join(notes) if notes else 'OK'

    # ---------- 診断
    def diagnosis(self):
        """設問・選択肢は前段の .json と選択TSV（設問 Q1〜Q4、採用○）から。line_post_diag は設問文の言い換えとメモだけ"""
        qtext = {q['キー']: re.sub(r'^Q\d\s*', '', q['設問']) for q in self.d['診断']}
        qtext.update({r['設問']: r['選択肢'] for r in self.diag if r['選択肢ID'] == '設問'})
        memo = {(r['設問'], r['選択肢ID']): r.get('メモ', '') for r in self.diag if r['選択肢ID'] != '設問'}
        on = {r['ID'] for r in self.q_sel if r['採用'] == '○'}
        skip = {r['ID'] for r in self.by('設問の扱い') if r['採用'] == 'スキップ'}
        Q = []
        for q in self.d['診断']:
            k = q['キー']
            for o in q['選択肢']:
                if f"{k}-{o['ID']}" not in on: continue
                m = memo.get((k, o['ID']), '') or (f"根拠 {o['根拠']}" if o.get('根拠') else '')
                if k in skip: m = ('スキップ（タグを自動で付ける）。' + m).strip('。')
                Q.append((k, o['ID'], o['文'], f"{q['タグ']}:{o.get('タグ名') or o['ID']}", m))
        return qtext, Q

    def tags_of(self, i): return split_list(i.get('タグ', ''))

    def cond_text(self, i):
        tg = self.tags_of(i)
        kan = [x for x in tg if x.startswith('関心:')]
        neg = [x[2:] for x in tg if x.startswith('非:')]
        other = [x for x in tg if not x.startswith(('関心:', '非:'))]
        base = '、'.join(other)
        if neg: base = (base + ' かつ ' if base else '') + '・'.join(f'{n} なし' for n in neg)
        if kan:
            return '、'.join(kan) + (f'、または（関心のタグなし かつ {base}）' if base else '')
        return base

    def click_tag(self, cid): return (self.cont.get(cid) or {}).get('関心タグ', '')

    def ins_stage(self, i, t):
        """段階＝line_post_ins の 段階（例外の指定）→ 選択TSVの 差し込み（種類ごと）→ line_post_rules の既定。差し込みの枠が不採用なら送らない"""
        r = self.slot_sel.get(i['種類'])
        if r and r['採用'] != '○' and not i.get('段階'): return None, None
        dflt = {k: int(v) for k, v in (x.split('=') for x in split_list(self.R.get('差し込みの既定の段階', '')))}
        if i.get('段階'): n = int(i['段階'])
        elif r and r['値'].isdigit(): n = int(r['値'])
        else: n = dflt.get(i['種類'])
        return n, (self.resolve(t, n) if n is not None else None)

    def ins_src(self, i):
        if i.get('段階'): return '指定'
        r = self.slot_sel.get(i['種類'])
        return '選択' if r else '既定'


    # ---------- 検査
    def run_checks(self):
        C = list(self.notes)
        def chk(name, ok, msg='', level='NG'):
            C.append((name, 'OK' if ok else level, msg))
        # 受け渡し（前段 .json・選択TSV）
        kinds = [x['種類'] for x in self.d.get('差し込みの枠', [])]
        chk('選択TSVに差し込みの行（種類ごと）がある', all(k in self.slot_sel for k in kinds), '・'.join(k for k in kinds if k not in self.slot_sel))
        for i in self.ins:
            chk(f"差し込み {i['ID']} の種類（{i['種類']}）が差し込みの枠にある", i['種類'] in kinds)
        chk('選択TSVに遷移先の行がある', bool(self.link_sel), '後段は本文の遷移先を使う', '警告')
        chk('前段の禁止語に出典がある', all(x.get('出典') for x in self.ng_case), '・'.join(x['語'] for x in self.ng_case if not x.get('出典')))
        chk('前段の事実の一覧がある', bool(self.facts), '本文の数字を確かめられない')
        if self.R.get('NG語_追加'):
            extra = [w for w in split_list(self.R['NG語_追加']) if w not in {x['語'] for x in self.ng_case}]
            chk('line_post_rules の NG語_追加 は前の版の書き方（案件の禁止語は前段の line_ng に）', not extra, '前段にない語：' + '・'.join(extra) if extra else '前段と同じ語なので消してよい', '警告')
        pops = [r['ID'] for r in self.pop]
        chk('ポップアップのテーマはシナリオに含まれる', set(pops) <= set(self.scen), '、'.join(set(pops) - set(self.scen)))
        chk('採用シナリオの段階0は採用', all(self.adopted(t, 0) for t in self.scen))
        qtext, Q = self.diagnosis()
        q1 = [o for q, o, *_ in Q if q == 'Q1']
        chk('診断Q1の選択肢＝採用シナリオ', set(q1) == set(self.scen), '・'.join(q1))
        chk('ポップアップの出し方がテーマの数と合う', (len(pops) >= 2) == self.pop_mode.startswith('ローテーション'), self.pop_mode)
        for q in ('Q1', 'Q2', 'Q3', 'Q4'):
            chk(f'診断{q}の設問文がある', q in qtext)
        # 本文
        T = {t['本文ID']: t for t in self.texts}
        for t in self.scen:
            for n in self.stages(t):
                if n == 0: continue
                chk(f'{t} 段階{n} のメッセージ', any(x['テーマID'] == t and x['段階'] == str(n) for x in self.texts) or any(b == t and c == str(n) for _, b, c in self.scale_out))
            chk(f'{t} 診断結果のカード', any(x['テーマID'] == t and x['入口'] == '診断結果' for x in self.texts))
            if t in self.stop_at:
                chk(f'{t} 段階{self.stop_at[t]}でシナリオを止める（前段の対応）', True, f'段階{self.stop_at[t]}以降は送らない・分岐の行き先もなし', '参考')
        for t, n in sorted(self.common_at):
            if t in self.scen and self.adopted(t, n):
                chk(f'{t} 段階{n}：共通テーマの材料で送る（前段の対応）', True, 'その段階のメッセージは共通テーマ（S01など）の材料で書く', '参考')
        drop = {g['ID'] for g in self.by('不足') if g['値'] == 'この条件は使わない'}
        memo_act = self.d.get('メモを採用する対応', 'メモ欄を採用する')
        for g in self.by('不足'):
            if g['値'] == memo_act:
                chk(f"不足 {g['ID']}：メモ欄の対応を本文・コンテンツに反映したか", False, self.gap_memo[g['ID']] or 'メモが空（前段の足りない情報のメモ欄に対応を書く）', '人が確認' if self.gap_memo[g['ID']] else 'NG')
        supp_all = {k for c in self.cont.values() for k in split_list(c.get('補う条件', '').replace('、', '／'))}
        for g in self.by('不足'):
            if g['値'].startswith('新しく作る') and g['ID'] not in supp_all:
                chk(f"不足 {g['ID']}：{g['値']}", False, 'line_post_content に、この条件を 補う条件 に持つコンテンツがない', 'NG')
            elif g['値'] == '既存のページで代用' and g['ID'] not in supp_all:
                chk(f"不足 {g['ID']}：既存のページで代用", False, 'どのページで代用するかを line_post_content の 補う条件 に書く', '警告')
        for cid, c in self.cont.items():
            hit = [k for k in split_list(c.get('補う条件', '').replace('、', '／')) if k in drop]
            used_c = any(x.get('遷移先') == cid for x in self.texts + self.ins)
            if hit and used_c: chk(f'{cid} が「使わない」と選んだ条件を補っている', False, '・'.join(hit) + '（前段の足りない情報で 使わない。補うなら前段で対応を変える）', 'NG')
        for x in self.texts + self.ins:
            hit = [k for k in drop if k in (x.get('メモ', '') + x.get('根拠', ''))]
            if hit: chk(f"{x.get('本文ID') or x.get('ID')} が「使わない」と選んだ条件を使っている", False, '・'.join(hit), 'NG')
        for r in self.pop:
            chk(f"{r['ID']} 入口（{r['値']}）の段階0", any(x['テーマID'] == r['ID'] and x['段階'] == '0' and x['入口'] == r['値'] for x in self.texts))
        # クリックで判定する分岐
        b04 = int(self.R.get('B04の判定段階', '3'))
        for t in self.scen:
            js = self.resolve(t, b04)
            before = [x for x in self.texts if x['テーマID'] == t and x['段階'].isdigit() and 0 < int(x['段階']) < (js or 7)]
            cut = [a_ for a_, b_, c_ in self.scale_out if b_ == t]   # 規模の設定で本文を外したテーマは警告（上限を戻せば送る）
            chk(f'{t} B01・B04：判定より前の段階にボタン', any(x['ボタン'] and x['遷移先'] for x in before),
                (f"判定＝段階{js}の配信前" if js else '判定の段階なし') + (f"（規模の設定で外した本文：{'・'.join(cut)}）" if cut else ''), '警告' if cut else 'NG')
        # 遷移先・リンク
        for x in self.texts + self.ins:
            if x.get('遷移先'):
                chk(f"{x.get('本文ID') or x.get('ID')} の遷移先 {x['遷移先']} がある", x['遷移先'] in self.cont)
            elif x.get('段階', '') not in ('0', '') and x.get('入口') != '診断結果' and 'ID' not in x:
                chk(f"{x['本文ID']} にボタン・遷移先", False, 'クリックを測れない', '警告')
        used = {x.get('遷移先') for x in self.texts + self.ins if x.get('遷移先')}
        for cid, c in self.cont.items():
            if cid not in used: continue
            if c.get('ページID'):
                u = self.pages.get(c['ページID'], {}).get('URL', '')
                chk(f'遷移先 {cid} のURL', bool(u) and '要確認' not in u, c['ページID'], '警告')
            if not c.get('ページID') and not cid.startswith('LP-'):
                chk(f'LINE内カード {cid} の中身（Flex）', bool((c.get('中身') or '').strip()), 'line_post_content の 中身 が空だと Flex を作れない')
            if c.get('LPパーツ'):
                chk(f'遷移先 {cid} のLPアンカー', False, f"パーツ{c['LPパーツ']}にアンカーを付ける（【要設定】）", '警告')
                if self.parts: chk(f"遷移先 {cid} のLPパーツ{c['LPパーツ']}が前段のLPのパーツにある", c['LPパーツ'] in self.parts)
        # 診断の使い道
        used_tags = set()
        for x in self.ins: used_tags.update(self.tags_of(x))
        kan_tags = {c.get('関心タグ') for cid, c in self.cont.items() if c.get('関心タグ') and cid in used}
        for k in sorted(kan_tags):
            chk(f'関心タグ {k} の使い道（差し込み）', k in used_tags, '差し込みのタグにない', '警告')
        for i in self.ins:
            for k in [x for x in self.tags_of(i) if x.startswith('関心:')]:
                for t in self.scen:
                    n, r = self.ins_stage(i, t)
                    if r is None: continue
                    src = [x['本文ID'] for x in self.texts if x['テーマID'] == t and x['段階'].isdigit() and int(x['段階']) < r and self.click_tag(x.get('遷移先')) == k]
                    src += [j['ID'] for j in self.ins if j is not i and self.click_tag(j.get('遷移先')) == k and (self.ins_stage(j, t)[1] is not None) and self.ins_stage(j, t)[1] < r]
                    if not src: chk(f"差し込み {i['ID']}（{t}）：{k} が付くリンクが段階{r}より前にない", False, '関心のタグでは届かない（重視のタグだけで届く）', '警告')
        for q, o, txt, tag, memo in Q:
            if q in ('Q2', 'Q3', 'Q4'):
                ok = tag in used_tags or '使わない' in memo
                chk(f'診断{q}「{txt}」のタグ（{tag}）の使い道', ok, '差し込みがない（使わないならメモに「使わない」と理由）' if not ok else '', 'NG')
        for i in self.ins:
            for t in self.scen:
                n, r = self.ins_stage(i, t)
                if r is None: chk(f"差し込み {i['ID']}（{t}）の段階", False, f'段階{n}以降に採用がない' if n is not None else '差し込みの枠が不採用', '警告')
        # 表現
        for x in self.texts + self.ins:
            res = self.text_check(x['本文'])
            if res.startswith('NG'): chk(f"{x.get('本文ID') or x.get('ID')} の表現", False, res)
        for c in self.cont.values():
            res = self.text_check(c['中身'])
            if res.startswith('NG'): chk(f"遷移先 {c['ID']} の表現", False, res)
        # トーン（前段 .json の トーン＝strategy/add の tone の LINE の行）
        if 'トーン' not in self.d:
            chk('前段の .json にトーンがある', False, '前段を lmkit 2026.11.30p 以降で --case を付けて作り直すとトーンを読む', '警告')
        elif not self.tone:
            chk('前段の .json にトーンがある', False, 'トーンの行が0（strategy/add の tone に LINE の行がない）', '警告')
        else:
            txt = [(x.get('本文ID') or x.get('ID'), 'メッセージ', x['本文']) for x in self.texts + self.ins]
            txt += [(f"遷移先 {c['ID']}", '遷移先', c['中身']) for c in self.cont.values()]
            for name, lv, msg in TONE.check(txt, self.tone):
                C.append((name, {'注意': '警告'}.get(lv, lv), msg))
        # 言い方（前段 .json の 言い方。採用シナリオのテーマが対象のもの）
        for w in self.wording:
            for x in re.findall(r'([^（、。／]+?)は使わない', w['言い方']):
                bad = [y.get('本文ID') or y.get('ID') for y in self.texts + self.ins if x.strip() in y['本文']]
                chk(f"言い方 {w['ID']}：{x.strip()}は使わない", not bad, '・'.join(bad))
        for t in self.scen:
            for w in self.wording_for(t):
                chk(f"言い方 {w['ID']}（対象 {w['対象']}）を {t} の本文で守っているか", False, w['言い方'], '人が確認')
        pv = self.R.get('診断の前の表示', '')
        for x in self.texts:
            if x['段階'] == '0' and x['入口'] == '診断':
                chk(f"{x['本文ID']} に回答の利用目的", pv and pv in x['本文'], pv)
        # 分岐
        for b in self.d['分岐']:
            bid = b['分岐ID']
            if bid == 'B02':
                w = next((p for p in self.pages.values() if p['種類'] == '購入ページ'), {})
                chk('B02 購入ページのURL', w and '要確認' not in w.get('URL', '') and w.get('URL'), w.get('ページID', ''), '警告')
            if bid == 'B05':
                w = next((p for p in self.pages.values() if p['種類'] == '購入完了'), {})
                chk('B05 購入完了のURL', w and '要確認' not in w.get('URL', '') and w.get('URL'), '購入者に配信が続く', '警告')
            if bid == 'B03':
                chk('B03 テーマの付いたページ', any(p.get('テーマID') for p in self.pages.values()), '今は動かない', '警告')
        if self.v2:   # 版2：段階4（選ぶ理由）と差し込み「重視」「タイプ」の根拠に条件ID、優先の条件、セグメント・タイプの差し込み
            cid_re = re.compile('|'.join(sorted(map(re.escape, self.kub), key=len, reverse=True))) if self.kub else None
            def cited(txt): return sorted(set(cid_re.findall(txt or ''))) if cid_re else []
            for x in [x for x in self.texts if x['段階'] == '4' and x['テーマID'] in self.scen] + [i for i in self.ins if i['種類'] in ('重視', 'タイプ')]:
                xid = x.get('本文ID') or x.get('ID'); cs = cited(x.get('根拠', '') + ' ' + x.get('メモ', ''))
                chk(f'版2：{xid} の根拠に条件ID', bool(cs), '段階4・差し込み（重視・タイプ）は根拠（なければメモ）に条件IDを書く')
                if cs: chk(f'版2：{xid} の根拠に優先の条件', any(self.kub.get(c) == '優先寄り' for c in cs), '根拠の条件：' + '・'.join(f'{c}（{self.kub.get(c)}）' for c in cs), '警告')
            for q, kind in (('Q2', 'セグメント'), ('Q3', 'タイプ')):
                r = self.slot_sel.get(kind)
                if not r or r['採用'] != '○': continue
                on = [o for qq, o, txt, tag, memo in self.diagnosis()[1] if qq == q and '使わない' not in memo]
                have = {t for i in self.ins if i['種類'] == kind for t in self.tags_of(i)}
                miss = [o for o in on if f'{kind}:{o}' not in have and o != 'SEG00']   # 共通（SEG00）は出し分けないので差し込みは要らない
                chk(f'版2：{kind}の差し込みが診断{q}の選択肢にそろっている', not miss, 'ない：' + '・'.join(miss))
        if self.scale_out: C.append(('規模の設定「LINEのメッセージの上限」で外したメッセージ', '参考', '・'.join(f'{a}（{b}・段階{c}）' for a, b, c in self.scale_out)))
        self.checks = C
        return C

    def switch_to(self, t):
        for x in re.findall(r'([CS]\d\d)（', self.TH[t]['次の行動']):
            if x in self.scen and x != t: return x
        return None


# ======================= Excel
HF = Font(name='Arial', bold=True, color='FFFFFF'); BF = Font(name='Arial')
HFILL = PatternFill('solid', fgColor='1F4E78'); WARN = PatternFill('solid', fgColor='FFF2CC')
NGF = PatternFill('solid', fgColor='F8CBAD'); GRAY = PatternFill('solid', fgColor='EDEDED')


def build(argv, write=True):
    if opt(argv, '--bdb'): print('注意：--bdb は使わない（LPのパーツは前段の .json から読む）')
    js, sel, conf = argv[:3]; out = argv[3] if write else None
    M = Model(js, sel, conf)
    C = M.run_checks()
    ng = [c for c in C if c[1] == 'NG']; wn = [c for c in C if c[1] == '警告']
    print(f'検査 {len(C)} ／NG {len(ng)} ／警告 {len(wn)}')
    for c in ng: print('NG', c[0], c[2])
    if not write: return 1 if ng else 0
    wb = Workbook(); first = [True]

    def sheet(title, header, rows, widths, colorcol=None):
        ws = wb.active if first[0] else wb.create_sheet(); first[0] = False
        ws.title = title; ws.append(header)
        for c in ws[1]: c.font, c.fill = HF, HFILL; c.alignment = Alignment(vertical='center', wrap_text=True)
        for r in rows: ws.append(list(r))
        for row in ws.iter_rows(min_row=2):
            for c in row: c.font = BF; c.alignment = Alignment(vertical='top', wrap_text=True)
            if colorcol is not None:
                v = str(row[colorcol].value or '')
                if v.startswith('NG'): row[colorcol].fill = NGF
                elif v.startswith(('注意', '警告')): row[colorcol].fill = WARN
        for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w
        ws.freeze_panes = 'A2'; return ws

    qtext, Q = M.diagnosis()
    T = M.texts
    # 概要
    sc = M.scen; st0 = M.stages(sc[0]) if sc else []
    blanks = sorted({b for x in T + M.ins + list(M.cont.values()) for b in split_list(M.R.get('空欄の印', '')) if b.strip('【】') in (x.get('本文') or x.get('中身') or '')})
    summ = [
        ('案件', M.case), ('元の前段', M.js), ('元の選択', M.selp), ('前段から受け取ったもの', f"LPのパーツ{len(M.parts)}・事実{len(M.facts)}・言い方{len(M.wording)}・禁止語{len(M.ng_case)}・トーン{len(M.tone)}（事業者側DB・strategy/add は読まない）"),
        ('目的', 'LP→離脱時のポップアップ→LINE友だち追加→友だち特典（診断・Q&Aなど）→シナリオ→LP→購入。流入元は分からないので、ポップアップのテーマと診断の回答で出し分ける'),
        ('分岐の軸', f"シナリオのテーマ（{'・'.join(sc)}）×入口。診断でペルソナ・重視・悩みのタグを足し、差し込み吹き出しで中身を変える"),
        ('規模', f"ポップアップ{len(M.pop)}・メッセージ{len(T)}・差し込み{len(M.ins)}・遷移先{len({x.get('遷移先') for x in T + M.ins if x.get('遷移先')})}"),
        ('診断の型', M.R.get('診断の役割', '')),
        ('配信する段階', '・'.join(f"{n}（{M.STG[n]['目的']}）{M.when(n)}" for n in st0)),
        ('送らない段階', '・'.join(f"{n}（{M.STG[n]['目的']}）" for n in range(7) if n not in st0) + '：次の段階へ進む（日数は詰めない）'),
        ('CV', 'KUZENタグで購入完了ページの到達を取り、シナリオを止める（購入後のシナリオは別途）'),
        ('空欄・要決定', '・'.join(blanks) or 'なし'),
        ('読む順番', '①体験の流れ（例）→②シナリオ骨格・メッセージ・差し込み吹き出し→③遷移先コンテンツ・LPとの対応→④流入経路・タグ設計・診断アンケート・分岐（KUZENの設定）→⑤確認事項・検査'),
    ] + [('警告', f'{c[0]}：{c[2]}') for c in wn][:12]
    ws = sheet('概要', ['項目', '内容'], summ, [16, 120])
    for row in ws.iter_rows(min_row=2):
        if row[0].value == '警告': row[1].fill = WARN
    # 体験の流れ
    sheet('体験の流れ（例）', ['例', 'タイミング', 'ユーザーの行動・状況', '送るもの（ID）', '付くタグ', '次に起きること'],
          [[e.get(k, '') for k in ['例', 'タイミング', 'ユーザーの行動・状況', '送るもの（ID）', '付くタグ', '次に起きること']] for e in M.example], [16, 14, 40, 30, 30, 34])
    # ポップアップ
    rows = []
    for r in M.pop:
        t = r['ID']; th = M.TH[t]; ec = ENTRY_CODE.get(r['値'], 'x')
        sub = M.popup_sub.get(t, '')
        rows.append((f'pp_{ec}_{t.lower()}', r['値'], f"{t} {th['テーマ名']}", th['見出し案'], len(th['見出し案']), sub, len(sub), th['ボタン案'], f'ln_{ec}_{t.lower()}', th['ニーズ'], M.pop_mode, M.R.get('ポップアップの表示条件', '')))
    ws = sheet('ポップアップ', ['ポップアップID', '入口', 'テーマ', '見出し（22字以内）', '字数', 'サブ（70字以内）', '字数', 'ボタン', '友だち追加先（流入経路）', 'ニーズ（最大100）', '出し方', '表示条件'], rows, [18, 10, 22, 34, 6, 50, 6, 16, 18, 10, 18, 50])
    for row in ws.iter_rows(min_row=2):
        if (row[4].value or 0) > 22: row[4].fill = NGF
        if (row[6].value or 0) > 70 or not row[5].value: row[6].fill = WARN
    # 流入経路
    rows = [(f"ln_{ENTRY_CODE.get(r['値'], 'x')}_{r['ID'].lower()}", f"入口:{r['値']}", f"テーマ:{r['ID']}", f"段階0（{r['値']}×{r['ID']}）", '診断の回答でテーマ（Q1）を上書きし、ペルソナ・重視・悩みのタグを足す') for r in M.pop]
    sheet('流入経路', ['流入経路名', '付けるタグ（入口）', '付けるタグ（テーマ）', '開始するシナリオ', '補足'], rows, [22, 20, 16, 30, 50])
    # タグ設計
    rows = [('入口', f"入口:{e}", '流入経路', '段階0の出し分け') for e in dict.fromkeys(r['値'] for r in M.pop)]
    rows += [('テーマ', f'テーマ:{t}（{M.TH[t]["テーマ名"]}）', '流入経路、診断Q1（Q1の回答で上書き）', 'シナリオの振り分け、リッチメニュー') for t in sc]
    for q, o, txt, tag, memo in Q:
        if q == 'Q1': continue
        use = '、'.join(sorted({f"{i['ID']}（{i['種類']}）" for i in M.ins if tag in M.tags_of(i)})) or (memo if '使わない' in memo else '（使い道なし）')
        rows.append(({'Q2': 'ペルソナ', 'Q3': '重視', 'Q4': '悩み'}[q], tag, f'診断{q}「{txt}」', use))
    srcs = {}
    for x in T + M.ins:
        k = M.click_tag(x.get('遷移先'))
        if k: srcs.setdefault(k, []).append(x.get('本文ID') or x.get('ID'))
    for k in sorted(srcs):
        use = '、'.join(sorted({i['ID'] for i in M.ins if k in M.tags_of(i)})) or '（使い道なし）'
        rows.append(('関心', k, 'URLクリック（' + '、'.join(srcs[k]) + '）。最後にクリックしたもので上書き（1つだけ持つ）', use + '。' + M.R.get('差し込みの選び方', '')))
    rows += [('段階', f'段階:{n}', 'ステップ配信の進行', '次の段階の送る条件、今どこまで進んだか') for n in st0]
    rows += [('行動', '行動:診断完了', 'アンケート完了', '診断への誘いを止める、診断の完了率'),
             ('行動', '行動:リンククリック', 'URLクリック測定（ボタン）', 'B01 前倒し・B04 反応なしの判定'),
             ('行動', '行動:購入ページ閲覧', 'KUZENタグ（購入ページ）', 'B02'),
             ('行動', '行動:購入完了', 'KUZENタグ（購入完了ページ）', 'B05 シナリオを止め、購入後のシナリオへ'),
             ('状態', '段階6切り替え', 'B04の判定時', 'どのテーマに切り替えたかの記録')]
    ws = sheet('タグ設計', ['分類', 'タグ', '付けるタイミング', '使い道'], rows, [10, 36, 40, 50])
    for row in ws.iter_rows(min_row=2):
        if '使い道なし' in str(row[3].value): row[3].fill = NGF
    # 診断アンケート
    rows = []
    for q in ('Q1', 'Q2', 'Q3', 'Q4'):
        for qq, o, txt, tag, memo in Q:
            if qq == q: rows.append((f"{q} {qtext.get(q, '')}", txt, tag, memo))
    sheet('診断アンケート', ['設問', '選択肢（ボタン）', '付けるタグ', 'メモ'], rows, [36, 40, 26, 40])
    # シナリオ骨格
    rows = []
    def how(t, n):
        r = M.stage_sel.get(f'{t}-{n}', {})
        if n >= M.stop_at.get(t, 7) and r.get('採用') == '○': return '送らない（手前の段階でシナリオを止めた）'
        return r.get('値') or '次の段階へ進む'
    for n in range(7):
        s = M.STG[n]; on_t = [t for t in sc if M.adopted(t, n)]; off_t = [t for t in sc if t not in on_t]; a = bool(on_t)
        ref = on_t[0] if on_t else (sc[0] if sc else '')
        cond = '友だち追加直後' if n == 0 else (f"段階{M.prev(ref, n)}の配信後、日数" + ('、またはリンククリック（B01）' if n < 6 else '') if a else '')
        if a and any(M.resolve(t, 5) == n for t in on_t): cond += '、または購入ページ閲覧（B02）'
        if not off_t: kind = '配信'
        elif not on_t: kind = '・'.join(dict.fromkeys(how(t, n) for t in off_t)) if len({how(t, n) for t in off_t}) == 1 else '／'.join(f'{t}：{how(t, n)}' for t in off_t)
        else: kind = '配信：' + '・'.join(on_t) + '／' + '／'.join(f'{t}：{how(t, n)}' for t in off_t)
        rows.append((n, s['目的'], s['タイミング'] if a else '（送らない）', kind, cond, '購入完了、ブロック' if a else ''))
    ws = sheet('シナリオ骨格', ['段階', '目的', 'タイミング', '扱い', '進む条件', '止める条件'], rows, [6, 12, 26, 14, 50, 20])
    for row in ws.iter_rows(min_row=2):
        if not str(row[3].value).startswith('配信'):
            for c in row: c.fill = GRAY
    # メッセージ
    rows = []
    for x in T:
        t = x['テーマID']; n = int(x['段階']) if x['段階'].isdigit() else 0
        if x['入口'] == '診断結果': cond = f'診断Q1の回答＝{t}'
        elif n == 0: cond = f"流入経路 ln_{ENTRY_CODE.get(x['入口'], 'x')}_{t.lower()} で友だち追加した直後"
        else: cond = f"タグ「テーマ:{t}」かつ 段階:{M.prev(t, n)} を配信済み、購入完了なし"
        rows.append((x['本文ID'], x['段階'], x['入口'], t, x['本文'], len(x['本文'].replace('\n', '')), x['ボタン'], x['遷移先'], M.link(x['遷移先'], t, n), x['目的'], x['根拠'], cond, M.when(n) if n else '友だち追加直後', x['形式'], M.click_tag(x['遷移先']), M.text_check(x['本文'])))
    sheet('メッセージ', ['メッセージID', '段階', '入口', 'テーマ', '本文（テキスト）', '文字数', 'ボタン', '遷移先ID', 'リンク', '目的', '根拠にしたデータ', '送る条件（KUZEN）', '配信日', '形式', 'クリックで付くタグ', '検査'], rows,
          [12, 6, 10, 7, 60, 7, 14, 12, 40, 10, 26, 34, 14, 22, 14, 24], colorcol=15)
    # 差し込み
    rows = []
    for i in M.ins:
        res = []
        for t in sc:
            n, r = M.ins_stage(i, t)
            res.append(f'{t}：段階{r}（{t}-{r}）の直後' if r is not None else f'{t}：送らない（段階{n}以降に採用なし）')
        n0 = M.ins_stage(i, sc[0])[0] if sc else ''
        rows.append((i['ID'], i['種類'], M.cond_text(i), (f"{M.ins_src(i)} 段階{n0}" if n0 is not None else '送らない（枠が不採用）'), '／'.join(res), i['本文'], i['ボタン'], i['遷移先'], M.link(i['遷移先'], '{テーマ}', n0 or 0), i.get('メモ', ''), M.text_check(i['本文'])))
    sheet('差し込み吹き出し', ['ID', '種類', '送る条件（タグ）', '段階', '送るタイミング', '本文', 'ボタン', '遷移先ID', 'リンク', 'メモ', '検査'], rows, [10, 8, 36, 10, 40, 56, 14, 12, 34, 30, 24], colorcol=10)
    # 遷移先
    users = {}
    for x in T + M.ins:
        if x.get('遷移先'): users.setdefault(x['遷移先'], []).append(x.get('本文ID') or x.get('ID'))
    rows = []
    for cid, c in M.cont.items():
        if cid.startswith('LP-') and cid not in users and cid != 'LP-TOP' and not c.get('補う条件'): continue
        how = c['作り方']
        if c.get('LPパーツ'):
            p = M.parts.get(c['LPパーツ'], {})
            how += f"（パーツ{c['LPパーツ']}：{p.get('見出し', '')}）" if p else f"（パーツ{c['LPパーツ']}）"
        rows.append((cid, c['コンテンツ'] + (f"（クリックで {c['関心タグ']}）" if c.get('関心タグ') else ''), how, M.link(cid, '{テーマ}', '{段階}') if c.get('ページID') else f'ポストバック → Flex（flex/{cid}.json）', '、'.join(users.get(cid, [])) or '（使っていない）', c.get('補う条件', ''), c['中身'], M.text_check(c['中身'])))
    sheet('遷移先コンテンツ', ['ID', 'コンテンツ', '作り方', 'リンク（雛形）', '使うメッセージ', '補う条件', '中身（下書き）', '検査'], rows, [14, 26, 40, 40, 24, 14, 60, 22], colorcol=7)
    # LPとの対応
    rows = []
    use_by_part = {}
    for cid, c in M.cont.items():
        if c.get('LPパーツ'): use_by_part.setdefault(c['LPパーツ'], []).append(f"{cid}（{'、'.join(users.get(cid, [])) or '未使用'}）")
    for k, p in sorted(M.parts.items(), key=lambda kv: int(kv[0])):
        txt = f"{p.get('見出し') or ''} {p.get('要点') or ''}"
        ngw = [w for w in M.ng_words() if w in txt]
        rows.append((int(k), p.get('種別', ''), '・'.join(p.get('テーマID') or []), p.get('関心', ''), (p.get('見出し') or '')[:60], (p.get('要点') or '')[:120], '、'.join(use_by_part.get(k, [])) or '—', ('LINEでは使わない語：' + '・'.join(ngw)) if ngw else ''))
    ws = sheet('LPとの対応', ['LPのパーツ', 'パーツ種別', 'テーマ', '関心タグ', '見出し（原文）', '要点（原文）', 'LINEでの使い道', '注意'], rows, [8, 14, 14, 10, 40, 60, 40, 30])
    for row in ws.iter_rows(min_row=2):
        if row[7].value: row[7].fill = WARN
    # LPの不足
    gap_sel = {r['ID']: r for r in M.by('不足')}
    supp = {}
    for cid, c in M.cont.items():
        for k in split_list(c.get('補う条件', '').replace('、', '／')): supp.setdefault(k, []).append(cid)
    prop = {'情報': '情報を足すパーツ・ページを作る', 'オファー': 'オファー（返品・お試しなど）の見直しを事業者と検討', '価格': '価格（単品）を表示する', '商品': '商品の改善（見送り）', '実績': '根拠のある実績を載せる'}
    rows = []
    for t in sc:
        for c in M.TH[t]['条件']:
            if c['LP対応'] == '今のLPで受けられる': continue
            g = gap_sel.get(c['条件ID'], {})
            memo = M.gap_memo.get(c['条件ID'], '') if g.get('値') == M.d.get('メモを採用する対応', 'メモ欄を採用する') else ''
            rows.append((c['条件ID'], f"{t} {M.TH[t]['テーマ名']}", M.TH[t]['ニーズ'], c['条件'], f"自社 {c['自社']}・{c['比較の区分']}", c['LP対応'], ('メモの対応：' + memo) if memo else ('、'.join(supp.get(c['条件ID'], [])) or (g.get('値') or 'LINEでも補わない')), prop.get(c['種類'], '')))
    sheet('LPの不足', ['条件ID', 'テーマ', 'ニーズ', '条件', '自社・区分', 'LPでの扱い', 'LINEで補うこと', 'LP改善の提案'], rows, [10, 22, 7, 50, 18, 18, 30, 34])
    # 分岐
    rows = []
    b04 = int(M.R.get('B04の判定段階', '3'))
    for b in M.d['分岐']:
        bid = b['分岐ID']; kz = res = ''
        if bid == 'B01': kz, res = 'URLクリック測定 → 次の段階の配信日を翌日20時に', '次に採用している段階を翌日に'
        if bid == 'B02':
            w = next((p for p in M.pages.values() if p['種類'] == '購入ページ'), {})
            d = {t: M.resolve(t, 5) for t in sc}
            kz = f"KUZENタグ（{w.get('ページID', '')}）→ 行動:購入ページ閲覧 → ステップを移動"
            res = '行き先：' + '・'.join(f'{t}→段階{v}' if v is not None else f'{t}→なし（シナリオを止めた）' for t, v in d.items()) + ('。URL未確定のあいだは設定しない' if '要確認' in w.get('URL', '要確認') else '')
        if bid == 'B03':
            th = [p['ページID'] for p in M.pages.values() if p.get('テーマID')]
            kz, res = 'KUZENタグ（テーマの付いたページ）→ 段階6の切り替え先のタグ（切替:テーマ）を付ける', ('対象：' + '・'.join(th)) if th else 'テーマの付いたページがない → 今は動かない'
        if bid == 'B04':
            kz = 'タグ「行動:リンククリック」なしの人を抽出 → 段階6の本文を切り替え'
            res = '・'.join(f"{t}：段階{M.resolve(t, b04)}の配信前に判定→{M.switch_to(t) or '自分のテーマのまま'}" for t in sc)
        if bid == 'B05':
            w = next((p for p in M.pages.values() if p['種類'] == '購入完了'), {})
            kz = f"KUZENタグ（{w.get('ページID', '')}）→ 行動:購入完了 → シナリオ停止、購入後のシナリオへ"
            res = 'URL未確定のあいだは自動で止まらない。注文データの取り込みなど別の方法を事業者と決める' if '要確認' in w.get('URL', '要確認') else ''
        if bid == 'B06': kz = 'ブロックで自動停止'
        rows.append((bid, b['きっかけ'], b['動き'], M.br_sel.get(bid, {}).get('採用', ''), kz, res))
    ws = sheet('分岐', ['分岐ID', 'きっかけ', '動き', '採用', 'KUZENでの設定', 'この案件での扱い'], rows, [8, 26, 36, 6, 46, 60])
    for row in ws.iter_rows(min_row=2):
        if 'ない' in str(row[5].value) or '未確定' in str(row[5].value): row[5].fill = WARN
    # リッチメニュー
    sheet('リッチメニュー', ['テーマID', 'エリア1', 'エリア2', 'エリア3', 'エリア4', 'エリア5', 'エリア6'], [[m.get(k, '') for k in ['テーマID', 'エリア1', 'エリア2', 'エリア3', 'エリア4', 'エリア5', 'エリア6']] for m in M.menu], [10] + [22] * 6)
    # KPI
    rows = [tuple((k.split('=') + [''] * 4)[:4]) + ('テーマ×段階別。低いところから直す' if '段階' in k else '',) for k in split_list(M.R.get('KPI', ''))]
    sheet('計測とKPI', ['段階', '指標', '計算', 'どこで測るか', '見方'], rows, [14, 20, 24, 30, 30])
    # 表現チェック
    rows = [(w, '効能・安全性・比較の断定のおそれ（共通）') for w in split_list(M.R.get('NG語', ''))]
    rows += [(x['語'], f"案件の禁止語：{x['理由']}（出典：{x['出典']}）") for x in M.ng_case]
    rows += [(w['ID'], f"言い方（対象 {w['対象']}）：{w['言い方']}（出典：{w['出典']}）") for w in M.wording]
    rows += [(t['ID'], f"トーン（{t['項目']}・{t['扱い']}）：{t['トーン']}" + (f"｜検査語：{'・'.join(t['検査語'])}" if t['検査語'] else '') + f"（出典：{t['出典']}）") for t in M.tone]
    rows += [('数字', '本文の数字（円・枚・着・日・hPa・%・cm・名）は事実の一覧にあるものだけ。事実の一覧は下の行')]
    rows += [(f"事実：{f['項目']}", f"{f['値']}（{f.get('注記', '')}／{f.get('元', '')}）") for f in M.facts]
    rows += [('hPa', '数値は測定条件とあわせて示す'), ('補整', '「着用中の補整」の注記を同じ文か直後に付ける'), ('取得する情報', '診断の前に利用目的を表示する：' + M.R.get('診断の前の表示', ''))]
    rows += [(b, '配信前に埋める') for b in split_list(M.R.get('空欄の印', ''))]
    sheet('表現チェック', ['語', '理由'], rows, [24, 70])
    # トーン
    if M.tone:
        tc, tr = TONE.sheet_rows(M.tone)
        sheet('トーン', tc, tr, [6, 14, 10, 60, 40, 16, 10, 8, 20, 30, 20])
    # 確認事項
    rows = []
    for x in T + M.ins + list(M.cont.values()):
        s = x.get('本文') or x.get('中身') or ''
        for b in re.findall(r'【[^】]+】', s):
            rows.append(('空欄', x.get('本文ID') or x.get('ID'), b))
    for c in wn: rows.append(('警告', c[0], c[2]))
    for g in M.by('不足'):
        if g['値'] == '事業者に確認': rows.append(('事業者に確認', g['ID'], g['メモ']))
        elif g['値'] == M.d.get('メモを採用する対応', 'メモ欄を採用する'): rows.append(('不足（メモ欄の対応を採用）', g['ID'], (g['メモ'].split('｜', 1)[1] if '｜' in g['メモ'] else '（メモが空）') + '／' + g['メモ'].split('｜', 1)[0]))
        elif g['メモ'] and '｜' in g['メモ']: rows.append((f"不足（{g['値']}）", g['ID'], g['メモ'].split('｜', 1)[1]))
    for r in M.by('段階'):
        if r['ID'].split('-')[0] not in sc: continue
        if r['採用'] != '○' and r['値'] != '材料なし':
            rows.append(('送らない段階', r['ID'], f"対応：{r['値']}" + (f"／申し送り：{r['メモ']}" if r['メモ'] and r['メモ'] not in [s_['目的'] for s_ in M.STG.values()] else '')))
        elif '使える条件0件' in r.get('メモ', ''):
            rows.append(('使える条件0件', r['ID'], '前段で条件をすべて「使わない」にした段階。本文は条件に触れず、ブリーフの材料で書くか、前段で不採用にする'))
    for a, b, c in M.scale_out: rows.append(('規模で外したもの', a, f'{b}・段階{c}（規模の設定「LINEのメッセージの上限」。上限を戻せば送る）'))
    sheet('確認事項', ['区分', '対象', '内容'], rows, [12, 30, 80])
    if M.v2:   # 版2：本文・差し込みが根拠にした条件の区分（遷移マップが段階4のパネルに出す）
        cid_re = re.compile('|'.join(sorted(map(re.escape, M.kub), key=len, reverse=True))) if M.kub else None
        cr = []
        for x in T + M.ins:
            for c in (sorted(set(cid_re.findall((x.get('根拠', '') or '') + ' ' + (x.get('メモ', '') or '')))) if cid_re else []):
                cr.append((x.get('本文ID') or x.get('ID'), x.get('段階', ''), x.get('テーマID', x.get('種類', '')), c, M.kub.get(c, '不明')))
        sheet('条件の区分', ['本文ID', '段階', 'テーマ・種類', '条件ID', '区分'], cr, [14, 6, 14, 12, 10])
    conf_rows = list(rows)
    # 選択
    head = list(M.sel[0].keys()) if M.sel else []
    sheet('選択', head, [[r.get(h, '') for h in head] for r in M.sel], [14, 10, 6, 40, 50])
    # 検査
    sheet('検査', ['検査', '結果', 'メモ'], C, [50, 8, 60], colorcol=1)
    wb.save(out)
    print('saved', out)
    md = write_summary(out, M, summ, C, conf_rows)
    print('saved', md)
    fx = write_flex(out, M)
    if fx: print('saved', fx)
    return 1 if ng else 0


FLEX_README = """# LINE内カード（Flexメッセージの下書き）

line_post.py build が line_post_content.tsv の「中身」から作る（ページIDのない遷移先コンテンツ）。手でJSONだけを直さず、tsv を直して build し直す。

- 呼び出し：このカードを遷移先にするメッセージのボタンをポストバックにし、押されたらKUZENでこのカードを返す（URLには飛ばさない）。
- 形式：LINE Messaging API の Flexメッセージ（bubble：見出し＝コンテンツ名、本文＝中身の1行ごと。「※」で始まる注記は小さく灰色）。画像は任意（入れるなら hero に足す）。
- altText は見出しと同じ。KUZENにそのまま読み込めないときは、見出しと本文を画面で組む。
"""


def flex_card(title, body):
    """LINE内カード1枚の Flex（bubble）"""
    rows = []
    for x in [y for y in nl(body).split('\n') if y.strip()]:
        note = x.startswith('※')
        rows.append({'type': 'text', 'text': x, 'wrap': True, 'size': 'xs' if note else 'sm', 'color': '#888888' if note else '#333333', 'margin': 'md'})
    return {'type': 'flex', 'altText': title[:400], 'contents': {'type': 'bubble',
            'header': {'type': 'box', 'layout': 'vertical', 'contents': [{'type': 'text', 'text': title, 'weight': 'bold', 'size': 'md', 'wrap': True}]},
            'body': {'type': 'box', 'layout': 'vertical', 'contents': rows}}}


def write_flex(out, M):
    """遷移先コンテンツのうち LINE内カード（ページIDなし・LP-以外）を flex/<ID>.json に出す"""
    cards = [(cid, c) for cid, c in M.cont.items() if not c.get('ページID') and not cid.startswith('LP-') and (c.get('中身') or '').strip()]
    if not cards: return None
    d = os.path.join(os.path.dirname(os.path.abspath(out)), 'flex'); os.makedirs(d, exist_ok=True)
    for cid, c in cards:
        title = re.sub(r'^[^：]+：', '', c['コンテンツ']) or cid
        with open(os.path.join(d, f'{cid}.json'), 'w', encoding='utf-8') as f:
            json.dump(flex_card(title, c['中身']), f, ensure_ascii=False, indent=2)
    open(os.path.join(d, 'README.md'), 'w', encoding='utf-8').write(FLEX_README)
    return f'{d}/（{len(cards)}枚）'


def write_summary(out, M, summ, C, conf_rows):
    """次の会話で読む短い要約（xlsx・.json を開かずに続きを始めるため）。出力.xlsx と同じ名前の _要約.md"""
    from collections import Counter, OrderedDict
    md = os.path.splitext(out)[0] + '_要約.md'
    cnt = Counter(c[1] for c in C)
    L = [f"# {os.path.basename(os.path.splitext(out)[0])} の要約", '',
         '次の会話はこの要約と進捗.md だけを読む。直す行は `tone.py texts <conf> --channel LINE --ids …` で本文だけ出し、直したら `line_post.py check` で確かめる（xlsx・.json は開かない）。', '',
         '## 概要']
    L += [f"- {k}：{v}" for k, v in summ if k != '警告']
    def grouped(items):
        """似た行（数字だけ違う）を1行にまとめる"""
        g = OrderedDict()
        for name, msg in items: g.setdefault(re.sub(r'\d+', 'N', name), []).append((name, msg))
        out = []
        for k, xs in g.items():
            if len(xs) > 3: out.append(f"- {k}（{len(xs)}件）：" + '・'.join(re.sub(r'\D', '', n) or n for n, _ in xs))
            else: out += [f"- {n}" + (f"：{m[:80]}" if m else '') for n, m in xs]
        return out
    L += ['', f"## 検査（{len(C)}件：" + '・'.join(f'{k} {v}' for k, v in sorted(cnt.items())) + '）']
    for lv in ('NG', '警告', '人が確認'):
        xs = [c for c in C if c[1] == lv]
        if not xs: continue
        L.append(f'### {lv}（{len(xs)}）')
        L += grouped([(c[0], '' if lv == '人が確認' else c[2]) for c in xs])
    g = OrderedDict()
    for k, t, v in conf_rows:
        if k == '警告': continue
        g.setdefault(k, []).append((t, v))
    L += ['', f"## 確認事項（警告は検査に出したので除く：{sum(len(x) for x in g.values())}件）"]
    for k, xs in g.items():
        L.append(f'### {k}（{len(xs)}）')
        L += [f"- {t}：{str(v)[:80]}" for t, v in xs]
    if M.tone:
        L += ['', f'## トーン（{len(M.tone)}行。前段 .json から）'] + [f"- {t['ID']} {t['項目']}（{t['扱い']}）" + (f"：検査語 {'・'.join(t['検査語'])}" if t['検査語'] else '') for t in M.tone]
    open(md, 'w', encoding='utf-8').write('\n'.join(L) + '\n')
    return md


if __name__ == '__main__':
    m, a = sys.argv[1], sys.argv[2:]
    if m == 'build': sys.exit(build(a))
    if m == 'check': sys.exit(build(a, write=False))
    raise SystemExit(__doc__)
