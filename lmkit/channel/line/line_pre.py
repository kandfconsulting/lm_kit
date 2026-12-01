# 工程07 LINE（CRM）前段：施策機会DB・照合・共通ブリーフ → 遷移図のデータ（テーマ・入口・診断・段階0〜6・分岐）と前段のExcel
# 使い方:
#   python line_pre.py build 施策機会DB.xlsx 照合_訴求.xlsx 共通ブリーフ.xlsx ペルソナCEP.xlsx 設定フォルダ 出力.xlsx [--bdb 事業者側DB.xlsx] [--strategy strategy_channel_*.tsv] [--case 案件フォルダ]
#       --case があれば strategy/add の LINE 向けの行（offer・price・wording・tone）を読む（tone＝LPのトーン、2026.11.30p〜）
#       案件の attrs/ に属性表（cond_p3・theme_p2。lmkit/attrs.py）があれば、条件の属性（テーマID・条件・種類・比較の区分）と
#       テーマの名前・種別・規模はそこから読む（案件フォルダは --case、なければ照合ファイルが p3/ にあればその上）
#       → 出力.xlsx と 出力.json（遷移図のデータ）
#   python line_pre.py page 出力.json 遷移図.html          ← page_template.html にデータを入れる
#   python line_pre.py check 出力.json 選択.tsv            ← 遷移図で書き出した選択TSVの検査
# 設定フォルダ（雛形は conf_template）：line_rules.tsv／line_text.tsv・line_parts.tsv・line_links.tsv・line_ng.tsv（Claudeが書く）／lp_pages.tsv（URLの一覧）
# 仕様：docs/07_line_前段_仕様.md
# 版2（購買セグメントと選び方のタイプ）：属性表（cond の区分・対象のタイプ、seg のセグメント・タイプ、opp の主軸の条件）があるとき（V2）だけ：
#   診断 Q2＝購買セグメント（下限未満のセグメントは既定で使わない。選択肢に出すかは遷移図で選ぶ）、Q3＝選び方のタイプ（優先寄りの条件で自社○がないタイプは使わない）。
#   段階の条件に区分。段階4は必須寄りの条件を入れず、必須の同質は段階3へ。必須で自社×は不足「商品課題（必須）」。差し込みの枠に「セグメント」（Q2）・「タイプ」（Q3）。
#   後段・遷移マップは .json の「版2」と後段のExcelだけを読む。なければ出力は前の版と同じ
import sys, os, re, json, pandas as pd
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..')); import attrs  # noqa: E402
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..'))
import gap
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'strategy'))

HERE = os.path.dirname(os.path.abspath(__file__))
s = lambda v: '' if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()
sp = lambda v: [w.strip() for w in re.split('[／]', s(v)) if w.strip()]


def opt(argv, key):
    if key in argv:
        i = argv.index(key); v = argv[i + 1]; del argv[i:i + 2]; return v
    return ''


def read_tsv(p):
    return pd.read_csv(p, sep='\t', dtype=str).fillna('') if os.path.exists(p) else pd.DataFrame()


def rel(v, m):
    """最大＝100の相対値。10以上は整数、10未満は小数1桁。"""
    x = v / m * 100 if m else 0
    return round(x) if x >= 10 else round(x, 1)


def build(argv):
    BDB = opt(argv, '--bdb'); STRAT = opt(argv, '--strategy'); CASE = opt(argv, '--case')
    OPP, USP, BRIEF, PCEP, CONF, OUT = argv[:6]
    RU = read_tsv(os.path.join(CONF, 'line_rules.tsv')); RU = dict(zip(RU['項目'], RU['値']))
    STAGES = []
    for x in sp(RU['段階']):
        n, p, t = x.split('=', 2); STAGES.append({'段階': int(n), '目的': p, 'タイミング': t})
    ST_TYPE = {int(k): v for k, v in (x.split('=') for x in sp(RU['段階の変化の型']))}
    NO_TYPE = sp(RU.get('使わない変化の型', 'O5'))
    COMMON = s(RU.get('共通テーマ', 'S01'))
    ENTRIES = sp(RU['入口'])
    STRONG = sp(RU.get('入口の推奨_不安Q&Aの語', ''))
    ENT_ST = dict(x.split('=') for x in sp(RU['入口の推奨_段階']))
    LP_NOW = sp(RU['今のLPで受ける区分']); LP_NEW = sp(RU['新規にする区分'])
    BUY_PG = sp(RU.get('購入系のページの種類', '購入ページ'))
    SKIP_ACT = sp(RU.get('不採用の対応', '次の段階へ進む／共通テーマの材料で送る／シナリオを止める'))
    BR = []
    for x in sp(RU['分岐']):
        i, k, a = x.split('=', 2); BR.append({'分岐ID': i, 'きっかけ': k, '動き': a})
    MODES = sp(RU['ポップアップの出し方'])
    LACK_ACT = {k[3:]: sp(v) for k, v in RU.items() if k.startswith('対応_')}
    LT = read_tsv(os.path.join(CONF, 'line_text.tsv'))
    if len(LT) and '診断の選択肢' not in LT.columns and 'Q1の選択肢' in LT.columns: LT = LT.rename(columns={'Q1の選択肢': '診断の選択肢'})
    LT = LT.set_index('テーマID') if len(LT) else pd.DataFrame()
    SENS = sp(RU.get('診断で使わない語', ''))
    def ltxt(i): return s(LT.loc[i]['診断の選択肢']) if len(LT) and i in LT.index and '診断の選択肢' in LT.columns else ''
    def opt_(i, txt):
        bad = [w for w in SENS if w in txt]
        return {'ID': i, '文': txt, '使わない理由': ('性別の語：' + '・'.join(bad)) if bad else ''}
    LPG = read_tsv(os.path.join(CONF, 'lp_pages.tsv'))

    O = pd.read_excel(OPP, sheet_name='施策機会一覧').fillna('')
    CL = pd.read_excel(OPP, sheet_name='施策機会_条件対応').fillna('')
    UN = pd.read_excel(OPP, sheet_name='未対応ニーズ').fillna('')
    TH = pd.read_excel(USP, sheet_name='テーマ一覧').fillna('')
    CP = pd.read_excel(USP, sheet_name='比較').fillna('')
    AP = pd.read_excel(USP, sheet_name='訴求').fillna('')
    BF = pd.read_excel(BRIEF, sheet_name='ブリーフ一覧').fillna('')
    A = attrs.load(CASE or attrs.case_of(USP)) if attrs.has(CASE or attrs.case_of(USP)) else None
    if A:   # 属性表があれば条件・テーマの属性はそこから（Excel と同じ値なら触らない）
        CM = {'theme_id': 'テーマID', '条件': '条件', '種類': '種類', '比較の区分': '比較の区分'}
        attrs.overlay(CP, A, 'cond', '条件ID', CM)
        attrs.overlay(CL, A, 'cond', '条件ID', {k: v for k, v in CM.items() if k != 'theme_id'})
        attrs.overlay(BF, A, 'theme', 'ID', {'テーマ名': '名前', 'テーマの種類': '種別', '規模': '規模（月の検索回数の推計）'})
    PL = pd.read_excel(PCEP, sheet_name='ペルソナ一覧').fillna('')
    # 版2：区分・セグメント・タイプ（属性表）
    CA = A.get('cond', {}) if A else {}; SA = A.get('seg', {}) if A else {}; OA = A.get('opp', {}) if A else {}
    SEGS = [dict(ID=k, **v) for k, v in SA.items() if v.get('層') == 'セグメント']; TYPS = [dict(ID=k, **v) for k, v in SA.items() if v.get('層') == 'タイプ']
    V2 = any(v.get('区分', '不明') not in ('', '不明') for v in CA.values()) or any(g['ID'] != 'SEG00' for g in SEGS) or bool(TYPS) or any(v.get('主軸の条件') for v in OA.values())
    KUB = {k: (v.get('区分') or '不明') for k, v in CA.items()}
    kub = lambda cid: KUB.get(str(cid), '不明')
    CE = pd.concat([pd.read_excel(PCEP, sheet_name='CEP').fillna(''),
                    pd.read_excel(PCEP, sheet_name='選び方・手段の入口').fillna('')], ignore_index=True).set_index('ID')
    O['型'] = O['変化の型'].str[:2]
    warn = []

    # 戦略番号（表示だけ）
    SN = {}
    if STRAT:
        SC = pd.read_csv(STRAT, sep='\t', dtype=str).fillna('')
        for tid, g in SC.groupby('theme_id'):
            SN[tid] = '／'.join(dict.fromkeys(g['戦略番号']))
        if not (SC['施策'].str.contains('LINE')).any():
            warn.append('戦略判断の割当に LINE の行がない（方針A：前段で変化の型から割り当てた）')
    if 'LINE' not in ' '.join(O.columns):
        warn.append('06の初期適性に LINE の列がない（方針A：前段で変化の型から割り当てた）')

    # ページ（URL単位）
    pages = [{k: s(r[k]) for k in ['ページID', 'URL', '種類', 'テーマID', 'メモ']} for _, r in LPG.iterrows()] if len(LPG) else []
    if BDB and not any(p['種類'] == 'LP' for p in pages):
        LPL = pd.read_excel(BDB, sheet_name='LP一覧').fillna('')
        for _, r in LPL[LPL['ブランド'].astype(str).str.contains('自社')].iterrows():
            pages.append({'ページID': s(r['LP_ID']), 'URL': s(r['URL']), '種類': 'LP', 'テーマID': '', 'メモ': '事業者側DBのLP一覧から'})
    for p in pages:
        if not p['URL'].startswith('http'):
            warn.append(f"URLが未確定のページ：{p['ページID']}（{p['種類']}）")
    # テーマ
    maxsc = float(BF['規模（月の検索回数の推計）'].astype(float).max())
    matched = set(TH['テーマID'])
    themes = []
    for _, b in BF.iterrows():
        tid = s(b['ID']); sc = float(b['規模（月の検索回数の推計）'] or 0)
        conds = CP[CP['テーマID'] == tid]
        cnt = conds['比較の区分'].value_counts().to_dict() if len(conds) else {}
        ce = CE.loc[tid] if tid in CE.index else None
        ops = O[O['テーマID'] == tid]
        # 入口の推奨
        o2 = ops[ops['型'] == 'O2']
        txt = ' '.join(CL[CL['施策機会ID'].isin(o2['施策機会ID'])]['条件'])
        main = ops.sort_values('施策機会規模（紐づくKWの検索数）', ascending=False)
        first_st = sp(main['対象の段階'].iloc[0])[0] if len(main) else ''
        if STRONG and any(w in txt for w in STRONG):
            ent, why = '不安Q&A', 'O2の条件に「' + '・'.join(w for w in STRONG if w in txt) + '」'
        else:
            ent = ENT_ST.get(first_st, ENTRIES[0]); why = f'主な施策機会の段階：{first_st}' if first_st else '施策機会なし'
        lt = LT.loc[tid] if len(LT) and tid in LT.index else None
        th = {
            'テーマID': tid, '種別': s(b['種別']), 'テーマ名': s(b['名前']), '規模': int(sc),
            'ニーズ': rel(sc, maxsc), '戦略': SN.get(tid, ''),
            '照合': '照合済み' if tid in matched else '未照合',
            '合致の件数': cnt, '入口の推奨': ent if ops.shape[0] else '', '推奨の理由': why,
            'インサイト': s(b['07 インサイト仮説']), '期待する変化': s(b['12 期待する変化']),
            '生の声': s(ce['生の声の要点']) if ce is not None else '', '時期': s(ce['時期（カテゴリ比の指数1.2以上の月）']) if ce is not None else '',
            '次の行動': s(ce['次の行動（上位3・割合）']) if ce is not None else '',
            '注意': s(b['注意（医療・安全）']),
            '見出し案': s(lt['ポップアップ見出し']) if lt is not None else '', 'サブ案': s(lt['サブ']) if lt is not None else '',
            'ボタン案': s(lt['ボタン']) if lt is not None else '', 'Q1の選択肢': ltxt(tid) or s(b['名前']),
            '条件': [{'条件ID': s(c['条件ID']), '条件': s(c['条件']), '種類': s(c['種類']), '自社': s(c['自社']),
                      '比較の区分': s(c['比較の区分']), 'LP対応': s(c['LP対応'])} for _, c in conds.iterrows()],
            '訴求': [{'番号': s(a['番号']), '訴求の型': s(a['訴求の型']), '訴求ポイント': s(a['訴求ポイント']), '比較の区分': s(a['比較の区分'])}
                     for _, a in AP[AP['テーマID'] == tid].iterrows()],
            '段階': [], 'ページ': [p['ページID'] for p in pages if p['テーマID'] == tid],
        }
        # 段階0〜6
        move3, st3 = [], None
        for stg in STAGES:
            n = stg['段階']; mat, srcs, cs, note, state = [], [], [], '', '材料あり'
            if n == 3: st3 = len(th['段階'])
            if n == 0:
                mat = [x.strip('・ ') for x in re.split('\n', s(b['11 提供情報の候補'])) if x.strip()][:4]
                srcs = ['ブリーフ11・12']
            elif n == 1:
                mat = [x for x in [th['インサイト'], th['生の声']] if x]; srcs = ['ブリーフ07', 'CEP 生の声']
            elif n == 6:
                mat = [x for x in ['切り替え先（B04）：次の行動のテーマのうち採用しているもの。なければ自分のテーマ',
                                   ('時期：' + th['時期']) if th['時期'] else '', ('次の行動：' + th['次の行動']) if th['次の行動'] else ''] if x]
                srcs = ['CEP 時期・次の行動']
            if n in ST_TYPE:
                t = ST_TYPE[n]
                oo = ops[(ops['型'] == t) & (~ops['型'].isin(NO_TYPE))]
                if oo.empty and n in (4, 5) and tid != COMMON:
                    oo = O[(O['テーマID'] == COMMON) & (O['型'] == t)]
                    if len(oo): state = f'共通で受ける（{COMMON}）'
                if n == 2:
                    mat = mat + ([('次の行動：' + th['次の行動'])] if th['次の行動'] else [])
                    srcs = ['CEP 次の行動']
                for _, o in oo.iterrows():
                    srcs.append(o['施策機会ID'])
                    mat.append(s(o['提供情報（訴求ポイント）']) or s(o['理想の状態']))
                    note = '／'.join(x for x in [note, s(o['表現の注意'])] if x)
                    for _, c in CL[CL['施策機会ID'] == o['施策機会ID']].iterrows():
                        lp = s(c['LP対応'])
                        cc = {'条件ID': s(c['条件ID']), '条件': s(c['条件']), '種類': s(c['種類']), '比較の区分': s(c['比較の区分']), '自社': s(c['自社']),
                              'リンク先': '今のLP' if lp in LP_NOW else '新規（LINE内のカード）' if lp in LP_NEW else lp or '－'}
                        if V2:
                            cc['区分'] = kub(cc['条件ID'])
                            if n == 4 and cc['区分'] == '必須寄り':   # 段階4（選ぶ理由）は優先の条件。必須の同質は段階3（不安を解く）へ回す
                                if cc['比較の区分'] == '同質': move3.append(dict(cc, 移した元='段階4（必須の同質）'))
                                continue
                        cs.append(cc)
                if oo.empty and n != 2:
                    state = '材料なし'
            if not mat and state == '材料あり':
                state = '材料なし'
            sz = 0
            for x in srcs:
                r = O[O['施策機会ID'] == x]
                if len(r): sz = max(sz, float(r['施策機会規模（紐づくKWの検索数）'].iloc[0]))
            th['段階'].append({'段階': n, '目的': stg['目的'], 'タイミング': stg['タイミング'], '状態': state,
                              '材料元': '／'.join(srcs), '材料': mat, '条件': cs, '表現の注意': note,
                              'ニーズ': rel(sz, maxsc) if sz else None})
        if move3 and st3 is not None:   # 版2：必須の同質を段階3に足す
            x3 = th['段階'][st3]; have = {c['条件ID'] for c in x3['条件']}
            x3['条件'] += [c for c in move3 if c['条件ID'] not in have]
            if x3['状態'] == '材料なし': x3['状態'] = '材料あり'
        themes.append(th)
    themes.sort(key=lambda t: -t['規模'])

    # 不足（条件ごと。遷移図で採用した段階に出るものだけを画面で出す）
    lack = {}
    def add_lack(i, kind, txt, where, extra=''):
        x = lack.setdefault(i, {'ID': i, '種類': kind, '内容': txt, '補足': extra, '出現': [], '選択肢': LACK_ACT.get(kind, [])})
        if where and where not in x['出現']: x['出現'].append(where)
    for t in themes:
        for st in t['段階']:
            if st['状態'] == '材料なし': continue
            w = f"{t['テーマID']}-{st['段階']}"
            for c in st['条件']:
                if V2 and c.get('区分') == '必須寄り' and c['自社'] == '×' and c['種類'] != '情報':
                    add_lack(c['条件ID'], '商品課題（必須）', c['条件'], w, f"自社 {c['自社']}・必須寄り（必須の条件を満たさないので、この条件で人を集めない）")
                elif c['比較の区分'] == '自社が不明':
                    add_lack(c['条件ID'], '自社の情報が不明', c['条件'], w, f"自社 {c['自社']}")
                elif c['比較の区分'] == '弱み' and c['種類'] in ('オファー', '価格'):
                    add_lack(c['条件ID'], 'オファー・価格が弱み', c['条件'], w, f"自社 {c['自社']}")
                elif c['リンク先'].startswith('新規'):
                    add_lack(c['条件ID'], 'ページ・コンテンツがない', c['条件'], w, f"自社 {c['自社']}・{c['比較の区分']}")
    for pg in pages:
        if not pg['URL'].startswith('http'):
            add_lack(pg['ページID'], 'URLが未確定', f"{pg['種類']}のURL（{pg['メモ']}）", '', '分岐：' + '・'.join(b['分岐ID'] for b in BR if pg['種類'] in b['きっかけ']))
    lack = list(lack.values())
    if V2 and '商品課題（必須）' not in LACK_ACT:   # line_rules に対応がなければ既定
        LACK_ACT['商品課題（必須）'] = ['事業側に返す（この条件は送らない）', 'この条件は使わない']
        for x in lack:
            if x['種類'] == '商品課題（必須）': x['選択肢'] = LACK_ACT['商品課題（必須）']
    for x in lack:
        if not x['選択肢']: warn.append(f"line_rules.tsv に 対応_{x['種類']} がない")

    # 診断（参考事例の型：Q1 テーマ／Q2 ペルソナ／Q3 重視／Q4 悩み）
    LTR = read_tsv(os.path.join(CONF, 'line_text.tsv'))
    def lrows(k):
        if not len(LTR): return []
        r = LTR[LTR['テーマID'].str.startswith(k + '-')]
        return [{'ID': s(x['テーマID'])[3:], '文': s(x.get('診断の選択肢', '')), 'タグ名': s(x.get('タグ名', '')) or s(x['テーマID'])[3:], '根拠': s(x.get('メモ', ''))} for _, x in r.iterrows()]
    q1 = [dict(opt_(t['テーマID'], t['Q1の選択肢']), タグ名=t['テーマID'], 根拠='') for t in themes]
    q2 = [dict(opt_(s(p['ペルソナ']), ltxt(s(p['ペルソナ'])) or s(p['名前'])), タグ名=s(p['ペルソナ']), 根拠='') for _, p in PL.iterrows()]
    q3 = [dict(opt_(o['ID'], o['文']), タグ名=o['タグ名'], 根拠=o['根拠']) for o in lrows('Q3')]
    q4 = [dict(opt_(o['ID'], o['文']), タグ名=o['タグ名'], 根拠=o['根拠']) for o in lrows('Q4')]
    if q4: q4.append({'ID': 'NONE', '文': s(RU.get('Q4の自動の選択肢', '特にない')), 'タグ名': 'なし', '根拠': '自動', '使わない理由': ''})
    if V2:   # 版2：Q2＝購買セグメント、Q3＝選び方のタイプ
        q2 = [dict(opt_(g['ID'], ltxt(g['ID']) or g.get('名前', '') or g['ID']), タグ名=g['ID'], 根拠=g.get('必須の条件', ''),
                   下限未満='○' if g.get('下限未満') == '○' else '') for g in SEGS]
        for o in q2:
            if o['下限未満']: o['既定で使わない'] = '下限未満（共通の中の印）。選択肢に出すかを遷移図で選ぶ'
        okt = {t for c, v in CA.items() for t in str(v.get('対象のタイプ', '')).split('・') if t and v.get('区分') == '優先寄り'
               and (CP.loc[CP['条件ID'].astype(str) == c, '自社'] == '○').any()}
        q3 = [dict(opt_(t['ID'], ltxt(t['ID']) or t.get('名前', '') or t['ID']), タグ名=t['ID'], 根拠=t.get('優先の条件', ''),
                   下限未満='○' if t.get('下限未満') == '○' else '') for t in TYPS]
        for o in q3:
            if o['ID'] not in okt: o['使わない理由'] = '優先寄りの条件で自社○がない（選ぶ理由を伝えられない）'
    diag = [{'設問': 'Q1 いちばん気になること', 'キー': 'Q1', 'タグ': 'テーマ', '選択肢': q1, '元': 'シナリオのテーマ'},
            {'設問': 'Q2 あなたに近いもの', 'キー': 'Q2', 'タグ': 'セグメント' if V2 else 'ペルソナ', '選択肢': q2, '元': '購買セグメント（属性表 seg）' if V2 else 'ペルソナ一覧'},
            {'設問': 'Q3 選ぶときに重視すること', 'キー': 'Q3', 'タグ': 'タイプ' if V2 else '重視', '選択肢': q3, '元': '選び方のタイプ（属性表 seg。優先寄りで自社○の条件があるもの）' if V2 else 'line_text（照合で自社○の条件・LPのパーツが根拠）'},
            {'設問': 'Q4 今の悩み', 'キー': 'Q4', 'タグ': '悩み', '選択肢': q4, '元': 'line_text（CEP 生の声が根拠）'}]
    if V2 and len(q2) <= 1: warn.append('診断Q2（購買セグメント）が共通だけ：下限未満のセグメントを出すかを遷移図で選ぶ（なければ Q2 はスキップ）')
    if not q3: warn.append('診断Q3（重視）の選択肢がない：line_text.tsv に Q3-<ID> の行を書く（候補は 診断の候補 シート）')
    if not q4: warn.append('診断Q4（悩み）の選択肢がない：line_text.tsv に Q4-<ID> の行を書く（候補は 診断の候補 シート）')
    cids = set(CP['条件ID'].astype(str))
    # 診断の候補（Claudeが選択肢を書く材料）
    cand3 = [{'条件ID': s(c['条件ID']), 'テーマID': s(c['テーマID']), '条件': s(c['条件']), '種類': s(c['種類']), '自社': s(c['自社']), '比較の区分': s(c['比較の区分'])}
             for _, c in CP.iterrows() if s(c['自社']) == '○']
    cand4 = [{'テーマID': t['テーマID'], 'テーマ名': t['テーマ名'], '生の声': t['生の声'], 'インサイト': t['インサイト']} for t in themes if t['照合'] == '照合済み']

    # LPのパーツ（事業者側DBの自社LP）・関心のタグ
    parts, own_lp, own_pid = [], '', ''
    if BDB:
        LPL = pd.read_excel(BDB, sheet_name='LP一覧').fillna('')
        own = LPL[LPL['ブランド'].astype(str).str.contains('自社')]
        own_lp = s(own['LP_ID'].iloc[0]) if len(own) else ''
        try:
            LPS = pd.read_excel(BDB, sheet_name='LP').fillna('')
            own_pid = s(LPS[LPS['LP_ID'] == own_lp]['商品ID'].iloc[0]) if own_lp and len(LPS[LPS['LP_ID'] == own_lp]) else ''
        except Exception: LPS = pd.DataFrame()
        try:
            PD = pd.read_excel(BDB, sheet_name=f'パーツDB_{own_lp}').fillna('')
            ML = pd.read_excel(BDB, sheet_name='メッセージ_LPパーツ').fillna('')
            tmap = {s(r['no']): s(r['テーマID']) for _, r in ML[ML['LP_ID'] == own_lp].iterrows()}
        except Exception: PD, tmap = pd.DataFrame(), {}
        LPA = read_tsv(os.path.join(CONF, 'line_parts.tsv'))
        kan = {s(r['パーツ番号']): (s(r['関心タグ']), s(r.get('根拠', ''))) for _, r in LPA.iterrows()} if len(LPA) else {}
        for _, r in PD.iterrows():
            n = s(r['順番']).split('.')[0]
            if not n: continue
            parts.append({'番号': n, '種別': s(r['パーツ種別']), '見出し': s(r['見出し・キャッチ（原文）']), '要点': s(r['本文・要点（原文）'])[:200],
                          'テーマID': [x for x in sp(tmap.get(n, '')) if x != 'None'], '関心': kan.get(n, ('', ''))[0], '関心の根拠': kan.get(n, ('', ''))[1]})
    pnums = {p['番号'] for p in parts}
    for o in ([] if V2 else q3):
        bad = [x for x in re.split('[／・、 ]', o['根拠']) if x and not (x in cids or (x.startswith('パーツ') and x[3:] in pnums))]
        if bad or not o['根拠']: warn.append(f"診断Q3「{o['文']}」の根拠が条件IDかパーツ番号でない：{o['根拠'] or '空'}")
    q3names = {o['タグ名'] for o in q3}
    for p_ in parts:
        if p_['関心'] and p_['関心'] not in q3names: warn.append(f"line_parts のパーツ{p_['番号']}の関心タグ「{p_['関心']}」が診断Q3のタグ名にない")

    # 遷移先の推奨（Claudeが書く：テーマ×段階 → パーツN／LPトップ／カード／なし）
    LKS = read_tsv(os.path.join(CONF, 'line_links.tsv'))
    LINKV = sp(RU.get('遷移先の種類', 'パーツ／LPトップ／カード／なし'))
    for t in themes:
        for st in t['段階']:
            st['遷移先の推奨'] = {'値': '', 'メモ': ''}
    if len(LKS):
        TI = {t['テーマID']: t for t in themes}
        for _, r in LKS.iterrows():
            t = TI.get(s(r['テーマID'])); v = s(r['遷移先'])
            if not t: warn.append(f"line_links のテーマ {s(r['テーマID'])} がない"); continue
            if not (v in LINKV or (v.startswith('パーツ') and v[3:] in pnums)): warn.append(f"line_links の遷移先が不明：{s(r['テーマID'])}-{s(r['段階'])} {v}")
            for st in t['段階']:
                if str(st['段階']) == s(r['段階']): st['遷移先の推奨'] = {'値': v, 'メモ': s(r.get('メモ', ''))}

    # 差し込みの枠
    slots = []
    for x in sp(RU.get('差し込みの枠', '')):
        k, n, q, note_ = (x.split('=') + ['', '', ''])[:4]
        slots.append({'種類': k, '既定の段階': int(n), '元': q, '説明': note_})
    if not slots: warn.append('line_rules.tsv に 差し込みの枠 がない')
    if V2:   # 版2：差し込みの枠に「セグメント」（Q2）・「タイプ」（Q3）。Q2 を元にした枠（ペルソナ）はセグメントに置き換える
        for x in slots:
            if x['元'] == 'Q2': x['種類'], x['説明'] = 'セグメント', '購買セグメント別の一言（Q2）'
        if not any(x['種類'] == 'セグメント' for x in slots): slots.append({'種類': 'セグメント', '既定の段階': 5, '元': 'Q2', '説明': '購買セグメント別の一言（Q2）'})
        if not any(x['種類'] == 'タイプ' for x in slots): slots.append({'種類': 'タイプ', '既定の段階': 4, '元': 'Q3', '説明': '選び方のタイプ別に、そのタイプの優先の条件を伝える（Q3）'})

    # 事実の一覧・言い方・禁止語（後段が本文を書く材料）
    facts, wording = [], []
    if BDB and own_pid:
        try:
            FE = pd.read_excel(BDB, sheet_name='特徴').fillna('')
            for _, r in FE[FE['対象ID'] == own_pid].iterrows():
                facts.append({'項目': s(r['項目名']), '値': s(r['値']), '注記': s(r['情報の性質']), '出典': s(r['出典']), '原文': s(r['短い原文']), '元': '事業者側DB 特徴'})
            PR = pd.read_excel(BDB, sheet_name='価格').fillna('')
            for _, r in PR[PR['LP_ID'] == own_lp].iterrows():
                if s(r['税込価格']): facts.append({'項目': f"価格（{s(r['購入形態'])}）", '値': f"{int(float(r['税込価格'])):,}円（税込）・{s(r['換算の分母'])}着", '注記': s(r['条件']), '出典': s(r['出典']), '原文': '', '元': '事業者側DB 価格'})
                else: facts.append({'項目': f"価格（{s(r['購入形態'])}）", '値': '不明', '注記': s(r['条件']), '出典': s(r['出典']), '原文': '', '元': '事業者側DB 価格'})
            if len(LPS):
                for _, r in LPS[LPS['LP_ID'] == own_lp].iterrows():
                    facts.append({'項目': 'オファー', '値': s(r['オファー']), '注記': '', '出典': s(r['URL']), '原文': '', '元': '事業者側DB LP'})
        except Exception as e:
            warn.append(f'事業者側DBから事実を読めない：{e}')
    if CASE:
        try:
            import add as ADD
            types, rows, aw = ADD.load(CASE); live, _ = ADD.latest(rows)
            for r in live:
                if 'LINE' not in types[r['kind']]['channels']: continue
                if r['kind'] in ('offer', 'price'):
                    v = '・'.join(f'{k}：{x}' for k, x in r['values'].items() if x)
                    facts.append({'項目': r['kind'], '値': v, '注記': '追加データ（事業者側DBより優先）', '出典': r['add_id'], '原文': '', '元': 'strategy/add'})
                    warn.append(f"追加データ {r['add_id']}（{r['kind']}）を事実の一覧に入れた。事業者側DBと重なる項目は add を優先")
                elif r['kind'] == 'wording':
                    wording.append({'ID': r['add_id'], '対象': '・'.join(r['targets']), '言い方': r['values'].get('言い方', ''), '出典': r['meta'].get('出典', '') if 'meta' in r else ''})
            if not any('LINE' in v['channels'] for v in types.values()):
                warn.append('strategy/add の台帳（types.tsv）の 使う施策 に LINE がない：offer・price・wording に LINE を足す')
        except Exception as e:
            warn.append(f'strategy/add を読めない：{e}')
    if STRAT:
        SC2 = pd.read_csv(STRAT, sep='\t', dtype=str).fillna('')
        for _, r in SC2[SC2['施策'].str.contains('LINE')].iterrows():
            wording.append({'ID': f"割当 {s(r.get('施策機会ID', ''))}", '対象': s(r.get('theme_id', '')), '言い方': s(r.get('言い方', '')), '出典': os.path.basename(STRAT)})
    tone = []
    if CASE:
        import tone as TONE
        tone, tw = TONE.load(CASE, 'LINE')
        warn += [f'トーン：{x}' for x in tw]
    NGT = read_tsv(os.path.join(CONF, 'line_ng.tsv'))
    ngs = [{'語': s(r['語']), '理由': s(r.get('理由', '')), '出典': s(r.get('出典', ''))} for _, r in NGT.iterrows()] if len(NGT) else []
    for n_ in ngs:
        if not n_['出典']: warn.append(f"禁止語「{n_['語']}」に出典がない（line_ng.tsv）")
    notes = sorted({st['表現の注意'] for t in themes for st in t['段階'] if st['表現の注意']})
    if BDB:
        try:
            EX = pd.read_excel(BDB, sheet_name='表現の制約').fillna('')
            notes += [f"表現の制約（{s(r['商品ID'])}）：{s(r['注意点'])}" for _, r in EX[EX['商品ID'] == own_pid].iterrows()]
        except Exception: pass

    nsens = [f"{q['設問'][:2]}-{o['ID']}" for q in diag for o in q['選択肢'] if o['使わない理由']]
    if nsens: warn.append('診断で使わない選択肢（性別の語）：' + '・'.join(dict.fromkeys(nsens)))

    # 充足判定
    unk = UN[UN['区分'].astype(str).str.contains('要確認')] if len(UN) else UN
    def g_price(t):
        cs = [c for st in t['段階'] if st['段階'] == 5 for c in st['条件']]
        bad = [c['条件ID'] for c in cs if c['比較の区分'] in ('自社が不明', '弱み')]
        return ('不足', '価格・オファーが不明・弱み：' + '・'.join(bad)) if bad else ('充足', '')
    def g_offer(t): return ('不足', f"入口（推奨：{t['入口の推奨']}）の特典の中身") if t['入口の推奨'] == '友だち限定特典' else ('充足', '特典は診断・ガイド・Q&A（中身は後段で作る）')
    miss = [p['種類'] for p in pages if not p['URL'].startswith('http')]
    def g_track(t): return ('不足', '購入ページ・購入完了のURLとKUZENタグの設置の可否' + ('（未確定：' + '・'.join(miss) + '）' if miss else '')) if miss or not pages else ('充足', 'URLは lp_pages.tsv')
    def g_test(t): return ('不足', 'どの入口・訴求が友だち追加とCVにつながるか', '実行しないと分からない')
    def g_o5(t):
        r = O[(O['テーマID'] == t['テーマID']) & (O['型'].isin(NO_TYPE))]
        return ('見送り', '商品の改善：' + '・'.join(r['施策機会ID'])) if len(r) else ('充足', '')
    ITEMS = [{'項目': '価格・オファー', '取得元': '照合（段階5の条件）', 'ないときの分類': gap.CATS[1], '判定': g_price},
             {'項目': '特典の内容', '取得元': '事業者', 'ないときの分類': gap.CATS[1], '判定': g_offer},
             {'項目': 'LP閲覧・購入完了の計測', '取得元': '事業者（KUZENタグ）', 'ないときの分類': gap.CATS[1], '判定': g_track},
             {'項目': '入口の効き', '取得元': '配信の結果', 'ないときの分類': gap.CATS[2], '判定': g_test},
             {'項目': '商品課題（O5）', '取得元': '06', 'ないときの分類': gap.CATS[3], '判定': g_o5}]
    units = [{'ID': t['テーマID'], **t} for t in themes if t['照合'] == '照合済み']
    GP = gap.evaluate(units, ITEMS)
    REQ = GP[GP['分類'] == gap.CATS[1]].groupby('項目')['ID'].apply(lambda x: '・'.join(x)).reset_index()
    REQ.columns = ['項目', '対象のテーマ']

    # 検査
    chk = []
    chk.append(('照合したテーマがテーマ候補にある', f"{len(matched & {t['テーマID'] for t in themes})}／{len(matched)}", 'OK' if matched <= {t['テーマID'] for t in themes} else 'NG'))
    chk.append(('ニーズの大きさの最大', str(max(t['ニーズ'] for t in themes)), 'OK' if max(t['ニーズ'] for t in themes) == 100 else 'NG'))
    miss = [t['テーマID'] for t in themes if t['照合'] == '照合済み'
            and all(st['状態'] == '材料なし' for st in t['段階'] if st['段階'] in (3, 4, 5))]
    chk.append(('段階3〜5がすべて材料なしの照合済みテーマ', 'なし' if not miss else '・'.join(miss), 'OK' if not miss else '注意（段階3〜5を送れない）'))
    st_cnt = pd.Series([st['状態'] for t in themes if t['照合'] == '照合済み' for st in t['段階']]).value_counts().to_dict()
    chk.append(('段階の状態（照合済みテーマ）', '／'.join(f'{k} {v}' for k, v in st_cnt.items()), '参考'))
    chk.append(('ページ（URL単位）', f"{len(pages)}（購入系 {sum(1 for p in pages if p['種類'] in BUY_PG)}・テーマ付き {sum(1 for p in pages if p['テーマID'])}）", 'OK' if pages else '注意（lp_pages.tsv なし）'))
    chk.append(('ポップアップの見出し案', f"{sum(1 for t in themes if t['見出し案'])}／{len(themes)}", '参考'))
    long = [t['テーマID'] for t in themes if len(t['見出し案']) > 22]
    chk.append(('見出し案22字以内', '超過なし' if not long else '・'.join(long), 'OK' if not long else 'NG'))
    for w in warn: chk.append(('警告', w, '注意'))

    data = {'案件': os.path.splitext(os.path.basename(OUT))[0], 'ニーズの基準': f"最大のテーマ規模（{int(maxsc):,}）＝100",
            '入口': ENTRIES, 'ポップアップの出し方': MODES, '不足': lack, '不足の対応': LACK_ACT, '使わない対応': s(RU.get('使わない対応', 'この条件は使わない')), 'メモを採用する対応': s(RU.get('メモを採用する対応', 'メモ欄を採用する')), '入口の流れ': dict(x.split('=', 1) for x in sp(RU.get('入口の流れ', ''))), '条件0件を警告する段階': [int(x) for x in sp(RU.get('条件0件を警告する段階', '3／4／5'))], '段階': STAGES, '分岐': BR, '診断': diag,
            'テーマ': themes, 'ページ': pages, '不採用の対応': SKIP_ACT, '購入系のページ': BUY_PG, '充足判定': GP.to_dict('records'), '警告': warn,
            '差し込みの枠': slots, '遷移先の種類': LINKV, 'LPのパーツ': parts, '自社LP': own_lp, '診断の候補': {'Q3': cand3, 'Q4': cand4},
            '事実': facts, '言い方': wording, '禁止語': ngs, '表現の材料': notes, 'トーン': tone}
    # 規模の設定（lmkit/scale.py）：遷移図の既定のテーマ数。標準（6・2）と違うときだけ .json に入れる（標準なら前の版と同じ）
    import scale as SCALE
    SCC = CASE or attrs.case_of(USP) or os.path.join(HERE, '（案件なし）')
    scv = {k: SCALE.get(SCC, k) for k in ('LINEのテーマ数', 'LINEのポップアップのテーマ数')}
    if scv != {'LINEのテーマ数': 6, 'LINEのポップアップのテーマ数': 2}:
        data['規模'] = scv
        mt = [t['テーマID'] for t in themes if t['照合'] == '照合済み']
        data['規模で外したもの'] = {'シナリオ（遷移図の既定）': mt[scv['LINEのテーマ数']:], 'ポップアップ（遷移図の既定）': mt[scv['LINEのポップアップのテーマ数']:]}
    if V2:
        data['版2'] = {'条件の区分': {str(k): v for k, v in KUB.items()}, 'セグメント': SEGS, 'タイプ': TYPS,
                       '主軸の条件': {k: v.get('主軸の条件', '') for k, v in OA.items() if v.get('主軸の条件')}}
    with open(os.path.splitext(OUT)[0] + '.json', 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=1)

    # Excel
    rows_t = [{'テーマID': t['テーマID'], '種別': t['種別'], 'テーマ名': t['テーマ名'], 'ニーズの大きさ（最大100）': t['ニーズ'], '規模（月の検索数）': t['規模'],
               '戦略番号': t['戦略'], '照合': t['照合'], '合致度（比較の区分：件数）': '／'.join(f'{k}：{v}' for k, v in t['合致の件数'].items()),
               '入口の推奨': t['入口の推奨'], '推奨の理由': t['推奨の理由'], 'ポップアップ見出し案': t['見出し案'], 'インサイト': t['インサイト'],
               '時期': t['時期'], '注意（医療・安全）': t['注意']} for t in themes]
    rows_c = [{'テーマID': t['テーマID'], 'テーマ名': t['テーマ名'], **c, **({'区分': kub(c['条件ID'])} if V2 else {})} for t in themes for c in t['条件']]
    rows_s = [{'テーマID': t['テーマID'], 'テーマ名': t['テーマ名'], '段階': st['段階'], '目的': st['目的'], 'タイミング': st['タイミング'],
               '状態': st['状態'], '材料元': st['材料元'], 'ニーズ（最大100）': st['ニーズ'], '材料': '\n'.join(st['材料']),
               '合致度（条件：比較の区分）': '\n'.join(f"{c['条件ID']}：{c['比較の区分']}（{c['リンク先']}）" + (f"［{c['区分']}］" if c.get('区分') else '') for c in st['条件']),
               '表現の注意': st['表現の注意']} for t in themes for st in t['段階']]
    rows_d = [{'設問': q['設問'], 'タグ': f"{q['タグ']}:{o['タグ名']}", '選択肢ID': f"{q['キー']}-{o['ID']}", '選択肢': o['文'], '根拠': o.get('根拠', ''), '使わない理由': o['使わない理由'],
               **({'既定で使わない': o.get('既定で使わない', '')} if V2 else {})} for q in diag for o in q['選択肢']]
    defs = [('ニーズの大きさ', data['ニーズの基準'] + '。テーマ規模＝共通ブリーフの検索規模（直近3か月平均の検索回数の推計）。段階のニーズは材料にした施策機会の規模の最大を同じ基準で割った値'),
            ('合致度', '照合（lm-usp-match）の比較の区分の言葉をそのまま使う。未照合のテーマは「未照合」'),
            ('入口', '／'.join(ENTRIES) + '。推奨はルールで決め、遷移図で変えられる'),
            ('状態', '材料あり／共通で受ける（共通テーマのO3・O4を使う）／材料なし'),
            ('リンク先', '今のLP（LP対応が受けられる）／新規（LINE内のカード）'),
            ('ポップアップとシナリオ', 'ポップアップのテーマ＝クリエイティブを作るテーマ。シナリオのテーマ＝診断Q1・Q2の選択肢になり、段階0〜6を送るテーマ。1対1ではない。ポップアップのテーマはシナリオに含める（診断に答えない人はポップアップのテーマのシナリオへ）'),
            ('不足', '採用したシナリオ・段階で、ページ・コンテンツがない条件／自社の情報が不明な条件／オファー・価格が弱みの条件／未確定のURL／友だち限定特典の中身。対応（既定は先頭）とメモを選択TSVで後段に渡す'),
            ('診断で使わない選択肢', '性別の表現（line_rules の 診断で使わない語）を含む選択肢は使わない。選択肢の文は line_text.tsv の 診断の選択肢（テーマID・ペルソナID）で中立に書き直せる'),
            ('診断のスキップ', '選べる選択肢が1つ以下の設問は出さずに次の設問へ進む（1つのときはそのタグを自動で付ける）。選択TSVの 種類＝設問の扱い で後段に渡す'),
            ('不採用の段階', '送らない。対応（既定：次の段階へ進む）とメモを選択TSVで後段に渡す。残りの段階は友だち追加からの日数のまま。段階0は不採用にできない'),
            ('選択TSV', '遷移図で書き出す。列：種類・ID・採用・値・メモ。後段はこれだけを読む')]
    if V2: defs.append(('版2：セグメントとタイプ', '診断Q2＝購買セグメント（属性表 seg。下限未満は既定で使わず、出すかを遷移図で選ぶ）、Q3＝選び方のタイプ（優先寄りの条件で自社○があるタイプだけ使える）。段階の条件に区分（必須寄り／優先寄り／不明）。段階4（選ぶ理由）には必須寄りの条件を入れず、必須の同質は段階3（不安を解く）へ。必須で自社×は不足「商品課題（必須）」。差し込みの枠にセグメント（Q2）・タイプ（Q3）'))
    info = [('ファイルの種類', 'LINE・前段（工程07）。遷移図のデータと材料。後段は選択TSVで選んだ分だけ作る'),
            ('入力', ' ／ '.join(os.path.basename(x) for x in [OPP, USP, BRIEF, PCEP, BDB, STRAT] if x)),
            ('kitの版', open(os.path.join(HERE, '..', '..', 'VERSION')).read().strip()),
            ('前提', '流入元は分からない。ポップアップは運用側が1テーマ共通かローテーションで決める。分岐は診断の回答・LINE内のクリック・見たページ（URL単位。LP内のパーツは判別できない）・購入完了')]
    with pd.ExcelWriter(OUT, engine='openpyxl') as w:
        pd.DataFrame(info, columns=['項目', '内容']).to_excel(w, '引き継ぎ情報', index=False)
        pd.DataFrame(rows_t).to_excel(w, 'テーマ候補', index=False)
        pd.DataFrame(rows_c).to_excel(w, '合致度_条件', index=False)
        pd.DataFrame(rows_s).to_excel(w, '段階の材料', index=False)
        pd.DataFrame(rows_d).to_excel(w, '診断', index=False)
        pd.DataFrame(cand3).to_excel(w, '診断の候補_Q3', index=False)
        pd.DataFrame(cand4).to_excel(w, '診断の候補_Q4', index=False)
        pd.DataFrame(slots).to_excel(w, '差し込みの枠', index=False)
        pd.DataFrame([{'テーマID': t['テーマID'], '段階': st['段階'], '遷移先': st['遷移先の推奨']['値'], 'メモ': st['遷移先の推奨']['メモ']} for t in themes for st in t['段階'] if st['遷移先の推奨']['値']]).to_excel(w, '遷移先の推奨', index=False)
        pd.DataFrame([{**p_, 'テーマID': '／'.join(p_['テーマID'])} for p_ in parts]).to_excel(w, 'LPのパーツ', index=False)
        pd.DataFrame(facts, columns=['項目', '値', '注記', '出典', '原文', '元']).to_excel(w, '事実の一覧', index=False)
        pd.DataFrame(wording, columns=['ID', '対象', '言い方', '出典']).to_excel(w, '言い方', index=False)
        pd.DataFrame(ngs, columns=['語', '理由', '出典']).to_excel(w, '禁止語', index=False)
        if CASE:
            import tone as TONE
            tc, tr = TONE.sheet_rows(tone)
            pd.DataFrame(tr, columns=tc).to_excel(w, 'トーン', index=False)
        pd.DataFrame({'表現の材料': notes}).to_excel(w, '表現の材料', index=False)
        pd.DataFrame(BR).to_excel(w, '分岐', index=False)
        pd.DataFrame(pages, columns=['ページID', 'URL', '種類', 'テーマID', 'メモ']).to_excel(w, 'ページ', index=False)
        GP.to_excel(w, '充足判定', index=False)
        REQ.to_excel(w, '事業者への入力依頼', index=False)
        pd.DataFrame([{**{k: x[k] for k in ['ID', '種類', '内容', '補足']}, '出現（テーマ-段階）': '・'.join(x['出現']), '既定の対応': (x['選択肢'] or [''])[0], '対応の選択肢': '／'.join(x['選択肢'])} for x in lack]).to_excel(w, '不足_対応', index=False)
        pd.DataFrame(list(RU.items()), columns=['項目', '値']).to_excel(w, 'ルール', index=False)
        pd.DataFrame(defs, columns=['項目', '内容']).to_excel(w, '定義', index=False)
        pd.DataFrame(chk, columns=['検査', '結果', '判定']).to_excel(w, '検査', index=False)
    for c in chk: print('\t'.join(c))


def page(argv):
    js, out = argv[:2]
    d = open(js, encoding='utf-8').read()
    t = open(os.path.join(HERE, 'page_template.html'), encoding='utf-8').read()
    open(out, 'w', encoding='utf-8').write(t.replace('/*DATA*/null', d.replace('</', '<\\/')))
    print('書き出し', out)


def check(argv):
    js, sel = argv[:2]
    d = json.load(open(js, encoding='utf-8')); S = read_tsv(sel)
    tids = {t['テーマID'] for t in d['テーマ']}; ng = []
    for _, r in S.iterrows():
        if r['種類'] in ('ポップアップ', 'シナリオ', '段階') and r['ID'].split('-')[0] not in tids: ng.append(f"不明のID {r['ID']}")
    pop = set(S[(S['種類'] == 'ポップアップ') & (S['採用'] == '○')]['ID'])
    scn = set(S[(S['種類'] == 'シナリオ') & (S['採用'] == '○')]['ID'])
    if not pop: ng.append('ポップアップのテーマがない')
    if pop - scn: ng.append('シナリオにないポップアップのテーマ：' + '・'.join(sorted(pop - scn)))
    q1 = S[(S['種類'] == '設問') & S['ID'].str.startswith('Q1-') & (S['採用'] == '○')]
    sens = {f"{q['設問'][:2]}-{o['ID']}" for q in d['診断'] for o in q['選択肢'] if o.get('使わない理由')}
    bads = S[(S['種類'] == '設問') & S['ID'].isin(sens) & (S['採用'] == '○')]
    if len(bads): ng.append('性別の語を含む選択肢を使っている：' + '・'.join(bads['ID']))
    qh = S[S['種類'] == '設問の扱い']
    for _, r in qh.iterrows():
        n = int((S['種類'] == '設問').__and__(S['ID'].str.startswith(r['ID'] + '-')).__and__(S['採用'] == '○').sum())
        if (r['採用'] == 'スキップ') != (n <= 1): ng.append(f"設問の扱いが選択肢の数と合わない：{r['ID']}（{r['採用']}・選択肢{n}）")
    if len(qh) == 0: ng.append('設問の扱いの行がない')
    st0 = S[(S['種類'] == '段階') & S['ID'].str.endswith('-0') & (S['採用'] != '○')]
    if len(st0): ng.append('段階0が不採用：' + '・'.join(st0['ID']))
    bad = S[(S['種類'] == '段階') & (S['採用'] == '×') & ~S['値'].isin(d.get('不採用の対応', [])) & (S['値'] != '材料なし')]
    if len(bad): ng.append('不採用の対応が不明：' + '・'.join(bad['ID']))
    # 新しい型（2026.12〜）：設問のID・差し込みの枠・遷移先
    if any('キー' not in q for q in d['診断']): ng.append('前段の .json が前の型（診断にキーがない）：前段を作り直す')
    valid = {f"{q.get('キー', q['設問'][:2])}-{o['ID']}" for q in d['診断'] for o in q['選択肢']}
    thid = {t['テーマID'] for t in d['テーマ']}
    old = S[(S['種類'] == '設問') & S['ID'].str.match(r'^Q2-') & S['ID'].str[3:].isin(thid)]
    if len(old): ng.append('前の型の選択TSV（Q2がテーマ）：新しい遷移図で選び直す')
    badq = S[(S['種類'] == '設問') & ~S['ID'].isin(valid)]
    if len(badq) and not len(old): ng.append('不明の設問ID：' + '・'.join(badq['ID']))
    kinds = {x['種類'] for x in d.get('差し込みの枠', [])}
    sl = S[S['種類'] == '差し込み']
    if kinds and not len(sl): ng.append('差し込みの行がない')
    for _, r in sl.iterrows():
        if r['ID'] not in kinds: ng.append(f"不明の差し込み：{r['ID']}")
        elif r['採用'] == '○' and not (r['値'].isdigit() and 0 <= int(r['値']) <= 6): ng.append(f"差し込みの段階が不明：{r['ID']}（{r['値']}）")
    pn = {p_['番号'] for p_ in d.get('LPのパーツ', [])}; kinds_v = set(d.get('遷移先の種類', []))
    lk_ = S[S['種類'] == '遷移先']
    lkv = {r['ID']: r['値'] for _, r in lk_.iterrows() if r['採用'] == '○'}
    unset = [r['ID'] for _, r in S[(S['種類'] == '段階') & (S['採用'] == '○')].iterrows() if r['値'] != '材料なし' and r['ID'].split('-')[0] in scn and not lkv.get(r['ID'])]
    if unset: ng.append('遷移先が未設定（採用した段階はメッセージごとにリンク先が要る）：' + '・'.join(unset))
    for _, r in lk_.iterrows():
        v = r['値']
        if not v: continue
        if not (v in kinds_v or (v.startswith('パーツ') and v[3:] in pn)): ng.append(f"遷移先が不明：{r['ID']}（{v}）")
        if r['ID'].split('-')[0] not in scn: ng.append(f"採用していないシナリオの遷移先：{r['ID']}")
    # 段階4（重視）の前に付けられる関心（参考）
    kan = {p_['番号']: p_['関心'] for p_ in d.get('LPのパーツ', []) if p_.get('関心')}
    on = {r['ID']: int(r['値']) for _, r in sl.iterrows() if r['採用'] == '○' and r['値'].isdigit()}
    reach = {}
    for t in sorted(scn):
        st_on = sorted(int(x.split('-')[1]) for x in S[(S['種類'] == '段階') & (S['採用'] == '○') & S['ID'].str.startswith(t + '-')]['ID'])
        def res(n): return next((m for m in st_on if m >= n), None)
        r4 = res(on['重視']) if '重視' in on else None
        got = {kan.get(r['値'][3:]) for _, r in lk_.iterrows() if r['ID'].startswith(t + '-') and r['値'].startswith('パーツ') and r4 is not None and int(r['ID'].split('-')[1]) < r4} - {None}
        if '結果（重視）' in on and r4 is not None and (res(on['結果（重視）']) or 0) < r4: got |= set(kan.values())
        reach[t] = sorted(got)
    mode = S[S['種類'] == 'ポップアップの出し方']['値'].tolist()
    lk = {x['ID']: x for x in d.get('不足', [])}
    for _, r in S[S['種類'] == '不足'].iterrows():
        ch = lk[r['ID']]['選択肢'] if r['ID'] in lk else d.get('不足の対応', {}).get('特典の内容', [])
        if r['値'] not in ch: ng.append(f"不足の対応が不明：{r['ID']}（{r['値']}）")
        elif r['値'] == d.get('メモを採用する対応', 'メモ欄を採用する') and not (r['メモ'].split('｜', 1)[1].strip() if '｜' in r['メモ'] else ''):
            ng.append(f"不足 {r['ID']}：メモ欄を採用するのにメモが空")
    print('スキップ', '・'.join(S[(S['種類'] == '設問の扱い') & (S['採用'] == 'スキップ')]['ID']) or 'なし', '／不足', int((S['種類'] == '不足').sum()), '／ポップアップ', len(pop), '／シナリオ', len(scn), '／Q1', len(q1), '／出し方', mode, '／差し込み', len(sl), '／遷移先', len(lk_), '／重視の前に付く関心', reach, '／NG', ng or 'なし')
    return 1 if ng else 0


if __name__ == '__main__':
    m, a = sys.argv[1], sys.argv[2:]
    sys.exit({'build': build, 'page': page, 'check': check}[m](a) or 0)
