# P7 外部データを取る単位（規模の設定「AIOを取るテーマ数」「知恵袋を取るテーマ数」）
# 使い方: python targets.py ペルソナCEP.xlsx [--case 案件フォルダ]
#   取る単位と、規模で外した単位（あとで足せるように）を表示する。案件フォルダは --case、なければ ペルソナCEP が p2/ にあればその上。わからなければ「標準」
# 決まり（persona_cep/docs/P7_AIO.md・P7_知恵袋.md）：AIO＝CEP・選び方・手段の入口の全単位、知恵袋＝CEPの全単位と購買セグメント（旧ペルソナ）。
#   数のときは規模（合計検索数）の大きい順に、その数だけ取る。購買セグメント・旧ペルソナは数に入れず全部取る
import sys, os, pandas as pd
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__)))); import scale, attrs
HERE = os.path.dirname(os.path.abspath(__file__))


def plan(X, case):
    """X：ペルソナCEP の {シート: DataFrame}。返り値 {'AIO': (取る, 外す), '知恵袋': (取る, 外す), 'changed': [(項目, 値, 元)]}（単位は (ID, 名前, 規模)）"""
    c = case or os.path.join(HERE, '（案件なし）')
    sz = '規模（合計検索数）'
    cep = X['CEP'][['ID', '名前', sz]].sort_values([sz, 'ID'], ascending=[False, True])
    allu = pd.concat([X['CEP'][['ID', '名前', sz]], X['選び方・手段の入口'][['ID', '名前', sz]]]).sort_values([sz, 'ID'], ascending=[False, True])
    out = {}
    for item, name, U in [('AIOを取るテーマ数', 'AIO', allu), ('知恵袋を取るテーマ数', '知恵袋', cep)]:
        n = scale.get(c, item); rows = list(U.itertuples(index=False, name=None))
        out[name] = (rows, []) if not isinstance(n, int) else (rows[:n], rows[n:])
    out['changed'] = [(r['項目'], r['値'], r['元']) for r in scale.report(c) if r['工程'] == 'P2' and r['値'] != r['標準']]
    return out


def main():
    a = sys.argv[1:]; case = None
    if '--case' in a: i = a.index('--case'); case = a[i + 1]; del a[i:i + 2]
    if not a: print(__doc__ or open(__file__).read().split('\nimport')[0]); sys.exit(1)
    case = case or attrs.case_of(a[0])
    X = pd.read_excel(a[0], sheet_name=['CEP', '選び方・手段の入口'])
    P = plan(X, case)
    print(f'規模の設定：{scale.preset(case) if case else "標準（案件がわからない）"}' + ('（' + '／'.join(f'{k}＝{v}' for k, v, _ in P['changed']) + '）' if P['changed'] else ''))
    for name in ['AIO', '知恵袋']:
        take, drop = P[name]
        print(f'\n## {name}を取る単位 {len(take)}' + ('（＋購買セグメント・旧ペルソナは全部）' if name == '知恵袋' else ''))
        for I, nm, v in take: print(f'- {I} {nm}（月{v:,.0f}）')
        if drop:
            print(f'規模で外した単位 {len(drop)}（外部未検証（規模で外した）として残る）：' + '、'.join(f'{I} {nm}' for I, nm, _ in drop))


if __name__ == '__main__':
    main()
