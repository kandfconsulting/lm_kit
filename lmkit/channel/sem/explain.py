# 工程07 検索広告：説明資料のための要約（数字と理由だけ）と図を、各工程の出力から作る
# 使い方:
#   python explain.py 案件フォルダ 検索広告フォルダ 出力フォルダ
#     例：python explain.py cases/<案件> cases/<案件>/ch/sem cases/<案件>/ch/sem/explain
# 読むファイル（フォルダの中で日付が最も新しいもの）：p1/基本データベース_*.xlsx、p2/ペルソナCEP_*.xlsx、p3/照合_訴求_*.xlsx、
#   p4/施策機会DB_*.xlsx、<検索広告>/SEM前段_*.xlsx、<検索広告>/SEM後段_*.xlsx
# 出力：説明サマリー.md（説明資料はこれだけを読んで書く）、図データ.json、fig1〜fig5.png
# 説明資料の数字はこの要約から取る。要約にない数字は書かない。
import sys, os, re, glob, json, pandas as pd

CASE, SEM, OUT = sys.argv[1:4]
os.makedirs(OUT, exist_ok=True)
s = lambda v: '' if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()
sp = lambda v: [w for w in re.split('[／/]', s(v)) if w]
def latest(pat):
    fs = sorted(glob.glob(pat))
    if not fs: sys.exit(f'ファイルがない：{pat}')
    return fs[-1]
F = {'p1': latest(os.path.join(CASE, 'p1', '基本データベース_*.xlsx')), 'p2': latest(os.path.join(CASE, 'p2', 'ペルソナCEP_*.xlsx')),
     'p3': latest(os.path.join(CASE, 'p3', '照合_訴求_*.xlsx')), 'p4': latest(os.path.join(CASE, 'p4', '施策機会DB_*.xlsx')),
     'pre': latest(os.path.join(SEM, 'SEM前段_*.xlsx')), 'post': latest(os.path.join(SEM, 'SEM後段_*.xlsx'))}
rd = lambda k, sh: pd.read_excel(F[k], sheet_name=sh).fillna('')
man = lambda v: f"{v/10000:.1f}万" if v >= 10000 else f"{int(v):,}"
def fmt(c, v):
    if isinstance(v, (int, float)) and not isinstance(v, bool) and not pd.isna(v):
        if any(w in c for w in ('割合', '比率')) and abs(v) <= 1: return f"{v:.0%}" if v >= 0.01 or v == 0 else f"{v:.1%}"
        if float(v).is_integer(): return f"{int(v):,}"
        return f"{v:,.2f}"
    return s(v).replace('\n', ' ／ ').replace('|', '／')[:80]
def tbl(df, cols, n=None):
    d = df[cols].head(n) if n else df[cols]
    out = ['| ' + ' | '.join(cols) + ' |', '|' + '---|' * len(cols)]
    for _, r in d.iterrows():
        out.append('| ' + ' | '.join(fmt(c, r[c]) for c in cols) + ' |')
    return out
L = ['# 説明サマリー（検索広告・新規アカウント）', '', '説明資料はこの要約だけを読んで書く。数字はここから取り、ない数字は書かない。', '',
     '## 0. 元のファイル'] + [f"- {k}：{os.path.basename(v)}" for k, v in F.items()] + ['']
J = {}

# ---------- 1. 前提（プロセス1） ----------
info = rd('p1', '基本情報'); iv = dict(zip(info['項目'], info['内容']))
db = rd('p1', '基本DB'); db['検索数'] = pd.to_numeric(db['検索数（直近3ヶ月平均）'], errors='coerce').fillna(0)
ok = db[db['⑤ 対象外'] == '']
L += ['## 1. 前提（プロセス1：検索の土台）'] + [f"- {k}：{s(iv.get(k))}" for k in ['商材名', 'LPのURL', '対象カテゴリ', 'ターゲット', 'ゴール（CVの定義）', '新規・既存・両方', '自社ブランド', '直接競合', '量販ブランド'] if k in iv]
L += [f"- 基本DB：{len(db):,}語（対象 {len(ok):,}・対象外 {len(db)-len(ok):,}）。経路 {len(rd('p1', '経路_RAW')):,}本"]
by_k = ok.groupby('区分')['検索数'].agg(['count', 'sum']).sort_values('sum', ascending=False)
L += ['- 区分別：' + '／'.join(f"{k} {int(r['count'])}語・{man(r['sum'])}" for k, r in by_k.iterrows())]
by_j = ok.groupby('② ジャーニー')['検索数'].agg(['count', 'sum']).sort_values('sum', ascending=False)
L += ['- ジャーニー別：' + '／'.join(f"{k or '－'} {int(r['count'])}語・{man(r['sum'])}" for k, r in by_j.iterrows()), '']
J['p1'] = {'語数': len(db), '対象': len(ok), '区分': {k: int(r['sum']) for k, r in by_k.iterrows()}}

# ---------- 2. 消費者（プロセス2） ----------
pe = rd('p2', 'ペルソナ一覧'); cep = rd('p2', 'CEP'); sel = rd('p2', '選び方・手段の入口'); reach = rd('p2', 'CEPの到達率'); gr = rd('p2', 'CEPの伸び')
L += ['## 2. 消費者（プロセス2：ペルソナ・CEP）'] + tbl(pe, ['ペルソナ', '名前', '合計検索数', '有効な検索数に対する割合'])
cep2 = cep.merge(reach[['ID', '自社に届く割合', '競合だけに届く割合（自社の取りこぼし）']], on='ID', how='left').merge(gr[['ID', '判定']], on='ID', how='left')
L += ['', '### CEP（購入のきっかけ）'] + tbl(cep2, ['ID', '名前', '規模（合計検索数）', '自社に届く割合', '競合だけに届く割合（自社の取りこぼし）', '判定'])
L += ['', '### 選び方・手段の入口'] + tbl(sel, ['ID', '名前', '規模（合計検索数）']) + ['']
J['cep'] = [{'ID': r['ID'], '名前': r['名前'], '規模': float(r['規模（合計検索数）'] or 0)} for _, r in cep.iterrows()]

# ---------- 3. 事業者（プロセス3） ----------
th = rd('p3', 'テーマ一覧'); ap = rd('p3', '訴求')
L += ['## 3. 事業者（プロセス3：自社・競合の照合）'] + tbl(th, ['テーマID', 'テーマ名', '規模', '差別化の候補', '同質', '弱み', '共通の空白'])
L += ['', '### 訴求ポイント（照合の案）'] + [f"- {r['テーマID']}#{r['番号']}（{r['訴求の型']}・{r['比較の区分']}・{r['使うLP']}）：{s(r['訴求ポイント'])[:70]}" for _, r in ap.iterrows()] + ['']

# ---------- 4. 施策機会（プロセス4） ----------
op = rd('p4', '施策機会一覧'); fit = rd('p4', '初期適性'); un = rd('p4', '未対応ニーズ')
if '初期適性_SEM' not in op: op = op.merge(fit[['施策機会ID', '初期適性_SEM']], on='施策機会ID', how='left')
op['規模'] = pd.to_numeric(op['施策機会規模（紐づくKWの検索数）'], errors='coerce').fillna(0); op['型'] = op['変化の型'].str[:2]
L += ['## 4. 施策機会（プロセス4）', f"- 施策機会 {len(op)}（" + '・'.join(f"{k} {v}" for k, v in op['型'].value_counts().sort_index().items()) + f"）。未対応ニーズ {len(un)}",
      '- 初期適性_SEM：' + '・'.join(f"{k or '－'} {v}" for k, v in op['初期適性_SEM'].value_counts().items()), '', '### 規模の上位10'] + \
     tbl(op.sort_values('規模', ascending=False), ['施策機会ID', 'テーマ名', '変化の型', '規模', '初期適性_SEM'], 10) + ['']

# ---------- 5. 戦略（検索広告・前段） ----------
G = rd('pre', '広告グループ候補'); G['規模'] = pd.to_numeric(G['施策対象規模（検索数）'], errors='coerce').fillna(0)
RU = rd('pre', '対応方針のルール')
L += ['## 5. 戦略（検索広告・前段：どこで戦うか）', f"- 広告グループ候補 {len(G)}（" + '・'.join(f"{k} {v}" for k, v in G['キャンペーン'].value_counts().items()) + '）']
pv = G.groupby(['キャンペーン', '採否'])['規模'].agg(['count', 'sum']).reset_index()
L += ['- キャンペーン×採否（候補数・検索数）：' + '／'.join(f"{r['キャンペーン']}×{r['採否']} {int(r['count'])}・{man(r['sum'])}" for _, r in pv.iterrows())]
hold = G[G['採否'] == '保留'].groupby('採否の理由')['規模'].agg(['count', 'sum']).sort_values('sum', ascending=False)
L += ['- 保留の理由（候補数・検索数）：' + '／'.join(f"{k} {int(r['count'])}・{man(r['sum'])}" for k, r in hold.iterrows())]
L += ['- 採否のルール：' + '／'.join(f"{r['項目']}＝{r['値']}" for _, r in RU.iterrows() if r['項目'] in ('採用のKWの関連性', '採用のジャーニー', '慎重の変化の型', '表現の注意が強い語', '小さい候補の検索数'))]
L += ['', '### 一般の候補（規模順）'] + tbl(G[G['キャンペーン'] == '一般'].sort_values('規模', ascending=False), ['広告グループ候補ID', '名前', 'テーマ名', '変化の型', '規模', '採否', '採否の理由'], 15) + ['']
J['hold'] = [{'理由': k, '候補数': int(r['count']), '検索数': int(r['sum'])} for k, r in hold.iterrows()]

# ---------- 6. 戦術（検索広告・後段） ----------
CS = rd('post', 'キャンペーン'); AG = rd('post', '広告グループ'); KW = rd('post', 'キーワード（入稿用）'); NG = rd('post', '除外キーワード'); PR = rd('post', '後段のルール')
prv = dict(zip(PR['項目'], PR['値']))
L += ['## 6. 戦術（検索広告・後段：どう戦うか）'] + tbl(CS, ['キャンペーン', '設計の状態', '広告グループ数', '配信候補の広告グループ', '配分の比率', '入札（開始時）'])
L += ['', f"- キャンペーン共通：{s(CS['ネットワーク'].iloc[0])}／{s(CS['地域・言語'].iloc[0])}／AI Max {s(CS['AI Max'].iloc[0])}・検索語句のマッチング {s(CS['検索語句のマッチング'].iloc[0])}・テキストのカスタマイズ {s(CS['テキストのカスタマイズ'].iloc[0])}",
      f"- 予算の比率：{s(prv.get('キャンペーンの予算比率'))}（配信候補がないキャンペーンの分は他に配り直す）",
      f"- マッチタイプ：指名 {s(prv.get('指名のマッチタイプ'))}／競合 {s(prv.get('競合のマッチタイプ'))}／比較検討 {s(prv.get('比較検討のマッチタイプ'))}／テスト {s(prv.get('テストのマッチタイプ'))}。部分一致は使わない（月{s(prv.get('部分一致を試す月間CV'))}CVで試す）",
      f"- 登録KW {KW['NO'].nunique():,}語・{len(KW):,}行（マッチタイプ込み）。下限：語の検索数 {s(prv.get('登録の検索数の下限'))}・広告グループの検索数 {s(prv.get('広告グループの検索数の下限'))}",
      '- 除外KW：' + '・'.join(f"{k} {v}" for k, v in NG['種類'].value_counts().items()), '']

# ---------- 7. 具体 ----------
AG['登録KWの検索数'] = pd.to_numeric(AG['登録KWの検索数'], errors='coerce').fillna(0)
L += ['## 7. 具体（広告グループ・広告文・アセット）'] + tbl(AG, ['広告グループ候補ID', '広告グループ名', 'キャンペーン名', '状態', '登録KW数', '登録KWの検索数', '配分の比率'])
AD = rd('post', '広告文（RSA）'); AS = rd('post', 'アセット')
top = AG[AG['状態'] == '配信候補'].sort_values('登録KWの検索数', ascending=False).head(3)['広告グループ候補ID'].tolist()
L += ['', '### 広告文の例（配信候補の検索数上位3）']
for g in top:
    a = AD[AD['広告グループID'] == g]
    L += [f"- {g}：見出し「" + '」「'.join(a[a['種類'] == '見出し']['文'].head(4)) + '」／説明文「' + s(a[a['種類'] == '説明文']['文'].head(1).squeeze()) + '」']
L += ['', '### アセット'] + [f"- {k}：" + '／'.join(AS[AS['種類'] == k]['文']) for k in AS['種類'].unique()] if len(AS) else ['- アセット：なし']
L += ['', '- 表現の管理：禁止語＝' + s(prv.get('禁止語')) + ('／案件：' + s(prv.get('禁止語（案件）')) if s(prv.get('禁止語（案件）')) else '') + '。他社名は全キャンペーンで使わない。累計は時点を併記。価格は税込', '']

# ---------- 8. 未確定・テスト ----------
RQ = rd('post', '事業者への入力依頼'); TP = rd('post', 'テスト計画')
L += ['## 8. 未確定のこと・テスト計画'] + [f"- {r['番号']} {r['項目']}（{r['区分']}）" for _, r in RQ.iterrows()]
L += ['', '### テスト計画'] + [f"- {r['広告グループ名']}：{s(r['仮説'])[:80]}｜指標 {r['見る指標']}｜{r['期間']}" for _, r in TP.iterrows()]
L += ['', '### 保留が解ける条件', '- 遷移先が新しいLP → LP施策が済む（前段から作り直す）', '- 自社が不明の条件がある → 価格などの回答（前段から作り直す）', '- 表現の注意が強い → 表現の確認（前段から作り直す）', '- 競合の方針待ち → 競合名での出稿の方針の回答（後段だけ作り直す）', '']

# ---------- 図 ----------
import matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt, matplotlib.ticker, logging
logging.getLogger('matplotlib.font_manager').setLevel(logging.ERROR)
from matplotlib import font_manager
for fp in glob.glob('/usr/share/fonts/**/NotoSansCJK-Regular.ttc', recursive=True) + glob.glob('/usr/share/fonts/**/*CJK*JP*', recursive=True):
    font_manager.fontManager.addfont(fp)
plt.rcParams['font.family'] = ['Noto Sans CJK JP', 'sans-serif']
C = {'採用候補': '#2E7D6B', '慎重（テスト）': '#E0A100', '保留': '#9AA5B1', '除外候補': '#D9534F', '配信候補': '#2E7D6B', '方針待ち': '#9AA5B1', '見送り': '#D9DEE3'}
def save(fig, name): fig.savefig(os.path.join(OUT, name), dpi=150, bbox_inches='tight'); plt.close(fig)
# fig1 流れ
steps = [('プロセス1\n検索の土台', f"{len(ok):,}語\n経路{len(rd('p1', '経路_RAW')):,}本"), ('プロセス2\n消費者', f"ペルソナ{len(pe)}\nCEP{len(cep)}・選び方{len(sel)}"),
         ('プロセス3\n事業者', f"テーマ{len(th)}\n訴求{len(ap)}"), ('プロセス4\n施策機会', f"{len(op)}件"),
         ('検索広告・前段\n戦略', f"候補{len(G)}\n採用{(G['採否']=='採用候補').sum()}・慎重{(G['採否']=='慎重（テスト）').sum()}・保留{(G['採否']=='保留').sum()}"),
         ('検索広告・後段\n戦術・具体', f"キャンペーン{len(CS)}\n広告グループ{(AG['状態']!='見送り').sum()}・KW{KW['NO'].nunique():,}")]
fig, ax = plt.subplots(figsize=(13, 2.6)); ax.axis('off')
for i, (t, v) in enumerate(steps):
    col = '#1F3A5F' if i < 4 else '#2E7D6B'
    ax.add_patch(plt.Rectangle((i * 2, 0), 1.8, 1.6, color=col)); ax.text(i * 2 + .9, 1.15, t, ha='center', va='center', color='white', fontsize=10, weight='bold')
    ax.text(i * 2 + .9, .45, v.replace('・', '\n'), ha='center', va='center', color='white', fontsize=8.5, linespacing=1.3)
    if i < len(steps) - 1: ax.annotate('', xy=(i * 2 + 1.99, .8), xytext=(i * 2 + 1.81, .8), arrowprops=dict(arrowstyle='->', lw=1.5))
ax.set_xlim(-.1, len(steps) * 2); ax.set_ylim(-.1, 1.7); save(fig, 'fig1_flow.png')
# fig2 テーマ×変化の型（前段の採否）
gen = G[G['キャンペーン'] == '一般'].copy()
rows = []
for _, r in gen.iterrows():
    for oid in sp(r['施策機会ID']):
        rows.append({'テーマ': s(op.set_index('施策機会ID').at[oid, 'テーマ名']) if oid in set(op['施策機会ID']) else r['テーマ名'], '型': oid.split('-')[-1] if '-O' in oid else '', '採否': r['採否'], '規模': r['規模']})
M = pd.DataFrame(rows)
if len(M):
    M = M[M['型'] != '']
    order = M.groupby('テーマ')['規模'].sum().sort_values(ascending=False).index.tolist(); types = ['O1', 'O2', 'O3', 'O4', 'O5']
    fig, ax = plt.subplots(figsize=(8, .45 * len(order) + 1))
    for yi, t in enumerate(order):
        for xi, ty in enumerate(types):
            c = M[(M['テーマ'] == t) & (M['型'] == ty)]
            if c.empty: ax.add_patch(plt.Rectangle((xi, yi), .95, .9, color='#F2F4F6')); continue
            best = c.sort_values('規模', ascending=False).iloc[0]; v = c['規模'].sum()
            ax.add_patch(plt.Rectangle((xi, yi), .95, .9, color=C.get(best['採否'], '#ccc'), alpha=1 if v > 0 else .35))
            ax.text(xi + .47, yi + .45, man(v) if v > 0 else '検索数0', ha='center', va='center', color='white' if v > 0 else '#555', fontsize=8)
    ax.set_xlim(0, 5); ax.set_ylim(len(order), 0); ax.set_xticks([i + .47 for i in range(5)]); ax.set_xticklabels(['O1 認知', 'O2 理解・不安', 'O3 比較', 'O4 後押し', 'O5 商品'])
    ax.set_yticks([i + .45 for i in range(len(order))]); ax.set_yticklabels(order); ax.tick_params(length=0)
    for k in ['採用候補', '慎重（テスト）', '保留']: ax.bar(0, 0, color=C[k], label=k)
    ax.legend(loc='upper center', bbox_to_anchor=(.5, -.06), ncol=3, frameon=False); [sp_.set_visible(False) for sp_ in ax.spines.values()]
    save(fig, 'fig2_theme_matrix.png')
# fig3 キャンペーンと広告グループ
A3 = AG[AG['状態'] != '見送り'].copy(); A3['ラベル'] = A3['キャンペーン名'] + '｜' + A3['広告グループ名']
co = {'指名': 0, '競合': 1, '一般_比較検討・購入': 2, '一般_課題認知テスト': 3}
A3 = A3.sort_values(['キャンペーン名', '登録KWの検索数'], key=lambda c: c.map(co) if c.name == 'キャンペーン名' else c, ascending=[False, True])
fig, ax = plt.subplots(figsize=(9, .32 * len(A3) + 1))
ax.barh(A3['ラベル'], A3['登録KWの検索数'], color=[C.get(x, '#ccc') for x in A3['状態']]); ax.set_xscale('log'); ax.set_xlabel('登録KWの月間検索数（対数）')
for k in ['配信候補', '方針待ち']: ax.barh([A3['ラベル'].iloc[0]], [0], color=C[k], label=k)
ax.legend(frameon=False, loc='lower right'); ax.tick_params(axis='y', labelsize=8); [ax.spines[k].set_visible(False) for k in ('top', 'right')]; save(fig, 'fig3_structure.png')
# fig4 予算の比率
B = AG[pd.to_numeric(AG['配分の比率'], errors='coerce').fillna(0) > 0].copy(); B['比率'] = pd.to_numeric(B['配分の比率'])
fig, ax = plt.subplots(figsize=(9, 2.6)); left = 0
pal = ['#1F3A5F', '#2E7D6B', '#E0A100', '#5B7FA6', '#8FB9A8', '#F2C45A']
for ci, (c, g) in enumerate(B.groupby('キャンペーン名', sort=False)):
    w = g['比率'].sum(); ax.barh(0, w, left=left, color=pal[ci % len(pal)]); ax.text(left + w / 2, 0, f"{c}\n{w:.0%}", ha='center', va='center', color='white', fontsize=9); left += w
ax.set_xlim(0, 1); ax.axis('off'); ax.set_title('キャンペーンごとの予算の比率（仮）', fontsize=10); save(fig, 'fig4_budget.png')
# fig5 保留
if len(hold):
    fig, ax = plt.subplots(figsize=(8, .6 * len(hold) + .8))
    ax.barh([k for k in hold.index][::-1], hold['sum'][::-1], color='#9AA5B1')
    for i, (k, r) in enumerate(list(hold.iterrows())[::-1]): ax.text(r['sum'], i, f"  {man(r['sum'])}（{int(r['count'])}候補）", va='center', fontsize=8)
    ax.set_xlabel('月間検索数'); ax.set_title('保留している検索の量と理由', fontsize=10); ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda x, p: man(x)))
    [ax.spines[k].set_visible(False) for k in ('top', 'right')]; save(fig, 'fig5_hold.png')
FIGS = [('fig1_flow.png', 'プロセス1から検索広告・後段までの流れと件数'), ('fig2_theme_matrix.png', 'テーマ×変化の型ごとの採否（色）と検索数'),
        ('fig3_structure.png', 'キャンペーンと広告グループ（検索数・状態）'), ('fig4_budget.png', 'キャンペーンごとの予算の比率（仮）'), ('fig5_hold.png', '保留している検索の量と理由')]
L += ['## 9. 図'] + [f"- {f}：{c}" for f, c in FIGS if os.path.exists(os.path.join(OUT, f))]
open(os.path.join(OUT, '説明サマリー.md'), 'w').write('\n'.join(L) + '\n')
json.dump(J, open(os.path.join(OUT, '図データ.json'), 'w'), ensure_ascii=False, indent=1)
print(os.path.join(OUT, '説明サマリー.md'), len('\n'.join(L)), '文字')
