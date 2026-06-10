# -*- coding: utf-8 -*-
from pathlib import Path
import sys

try:
    import pandas as pd
    import matplotlib.pyplot as plt
    from matplotlib import font_manager
    from openpyxl import load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError as e:
    print('缺少依赖，请先安装：pip install pandas openpyxl matplotlib')
    print('原始错误：', e)
    sys.exit(1)

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / 'output'
CHARTS = ROOT / 'charts'
XLSX = ROOT / '20241120280-王薰悦-数据.xlsx'
CSV_ORDER = [
    'sort_random_100_A.csv','sort_random_100_B.csv','sort_100_compare_result.csv',
    'sort_compare_count.csv','merge_recursion_sizes.csv','quick_recursion_sizes.csv',
    'knapsack_items_1000.csv','knapsack_correctness_sample.csv','knapsack_small_result.csv',
    'knapsack_large_result.csv','experiment_summary.csv'
]
written, made, skipped = [], [], []


def font_setup():
    names = {f.name for f in font_manager.fontManager.ttflist}
    for f in ['Microsoft YaHei','SimHei','Noto Sans CJK SC','Source Han Sans SC','Arial Unicode MS']:
        if f in names:
            plt.rcParams['font.sans-serif'] = [f]
            break
    plt.rcParams['axes.unicode_minus'] = False


def load_data():
    if not OUT.exists():
        raise FileNotFoundError(f'未找到 output 目录：{OUT}')
    data = {}
    for fn in CSV_ORDER:
        p = OUT / fn
        sheet = p.stem[:31]
        if p.exists():
            data[sheet] = pd.read_csv(p)
        else:
            written.append((sheet, 'missing_csv_skipped'))
    return data


def blank_join(frames):
    parts = []
    for df in frames:
        if df is not None and not df.empty:
            if parts:
                parts.append(pd.DataFrame([{}]))
            parts.append(df)
    return pd.concat(parts, ignore_index=True, sort=False) if parts else pd.DataFrame()


def report_sort(data):
    frames = []
    if 'sort_100_compare_result' in data:
        df = data['sort_100_compare_result'].copy(); df.insert(0, 'summary_section', '两组 n=100 随机数据排序比较次数'); frames.append(df)
    if 'sort_compare_count' in data:
        df = data['sort_compare_count'].copy(); df.insert(0, 'summary_section', '不同输入规模下排序比较次数'); frames.append(df)
    return blank_join(frames)


def report_knapsack(data):
    frames = []
    if 'knapsack_correctness_sample' in data:
        df = data['knapsack_correctness_sample'].copy(); df.insert(0, 'summary_section', '题目样例正确性验证结果'); frames.append(df)
    if 'knapsack_small_result' in data:
        cols = ['experiment_type','algorithm','n','capacity','total_weight','total_value','selected_count','time_ms','status','remark','selected_items']
        df = data['knapsack_small_result'].copy(); df = df[[c for c in cols if c in df.columns]]; df.insert(0, 'summary_section', '小规模背包四算法运行结果摘要'); frames.append(df)
    if 'knapsack_large_result' in data:
        g = data['knapsack_large_result'].groupby(['algorithm','status']).size().reset_index(name='count')
        g = g.pivot(index='algorithm', columns='status', values='count').fillna(0).reset_index()
        for c in ['success','skipped','failed']:
            if c not in g.columns: g[c] = 0
        g.insert(0, 'summary_section', '大规模背包算法适用性摘要')
        frames.append(g[['summary_section','algorithm','success','skipped','failed']])
    return blank_join(frames)


def guide():
    rows = [('Word 正文建议放', x) for x in ['两组 n=100 随机数据排序比较次数表','不同输入规模下三种排序算法比较次数表','合并排序与快速排序递归规模摘要表','题目样例正确性验证表','1000 个物品数据样例表','小规模 0-1 背包四算法运行结果摘要表','大规模 0-1 背包算法适用性对比表']]
    rows += [('Excel 附件保留', x) for x in ['两组 100 个随机数完整数据','合并排序递归规模完整记录','快速排序递归规模完整记录','1000 个物品完整数据','小规模背包完整结果','大规模背包完整结果','实验汇总表']]
    return pd.DataFrame(rows, columns=['用途','表格或数据内容'])


def style_excel(path):
    wb = load_workbook(path)
    fill = PatternFill('solid', fgColor='D9EAF7')
    for ws in wb.worksheets:
        ws.freeze_panes = 'A2'
        for cell in ws[1]:
            cell.font = Font(bold=True); cell.fill = fill; cell.alignment = Alignment(horizontal='center')
        for col in ws.columns:
            letter = get_column_letter(col[0].column); width = 10
            for cell in col:
                if cell.value is not None:
                    width = max(width, min(len(str(cell.value)) + 2, 60))
                if isinstance(cell.value, float): cell.number_format = '0.00'
                elif isinstance(cell.value, int): cell.number_format = '0'
            ws.column_dimensions[letter].width = width
    wb.save(path)


def write_excel(data):
    with pd.ExcelWriter(XLSX, engine='openpyxl') as writer:
        for sheet, df in data.items():
            df.to_excel(writer, sheet_name=sheet[:31], index=False); written.append((sheet[:31], 'written'))
        report_sort(data).to_excel(writer, sheet_name='report_sort_summary', index=False); written.append(('report_sort_summary','written'))
        report_knapsack(data).to_excel(writer, sheet_name='report_knapsack_summary', index=False); written.append(('report_knapsack_summary','written'))
        guide().to_excel(writer, sheet_name='report_table_guide', index=False); written.append(('report_table_guide','written'))
    style_excel(XLSX)


def save(name):
    p = CHARTS / name; plt.tight_layout(); plt.savefig(p, dpi=300, bbox_inches='tight'); plt.close(); made.append(p)


def charts(data):
    CHARTS.mkdir(exist_ok=True)
    if 'sort_compare_count' in data:
        df = data['sort_compare_count']
        for name, log in [('图1_排序比较次数增长趋势.png', False), ('图2_排序比较次数对数坐标.png', True)]:
            plt.figure(figsize=(10,6))
            for c, lab in [('bubble_compare','冒泡排序'),('merge_compare','合并排序'),('quick_compare','快速排序')]:
                plt.plot(df['n'], df[c], marker='o', label=lab)
            if log: plt.xscale('log'); plt.yscale('log')
            plt.title('对数坐标下排序算法比较次数对比' if log else '三种排序算法比较次数增长趋势')
            plt.xlabel('输入规模 n'); plt.ylabel('比较次数'); plt.grid(True, which='both', ls='--', alpha=.4); plt.legend(); save(name)
    else:
        skipped += [('图1_排序比较次数增长趋势.png','缺少数据'),('图2_排序比较次数对数坐标.png','缺少数据')]
    if 'knapsack_small_result' in data:
        df = data['knapsack_small_result']; df = df[df['status']=='success'].copy()
        if df.empty: skipped.append(('图3_小规模背包四算法运行时间对比.png','无 success 数据'))
        else:
            df['case'] = df.apply(lambda r: f"n={int(r['n'])},C={int(r['capacity'])}", axis=1)
            order = df[['case','n','capacity']].drop_duplicates().sort_values(['n','capacity'])['case']
            pv = df.pivot_table(index='case', columns='algorithm', values='time_ms', aggfunc='mean').reindex(order)
            ax = pv.plot(kind='bar', figsize=(13,7), width=.82); ax.set_title('小规模背包四算法运行时间对比'); ax.set_xlabel('实验规模'); ax.set_ylabel('运行时间 / ms'); ax.grid(axis='y', ls='--', alpha=.4); plt.xticks(rotation=45, ha='right'); save('图3_小规模背包四算法运行时间对比.png')
            ax = pv.plot(kind='bar', figsize=(13,7), width=.82); ax.set_title('小规模背包四算法运行时间对比（对数坐标）'); ax.set_xlabel('实验规模'); ax.set_ylabel('运行时间 / ms'); ax.set_yscale('log'); ax.grid(axis='y', which='both', ls='--', alpha=.4); plt.xticks(rotation=45, ha='right'); plt.legend(title='算法'); save('图3_小规模背包四算法运行时间对数坐标.png')
            keep = [c for c in ['dynamic_programming','greedy','backtracking'] if c in pv.columns]
            if keep:
                ax = pv[keep].plot(kind='bar', figsize=(13,7), width=.82); ax.set_title('小规模背包非蛮力算法运行时间对比'); ax.set_xlabel('实验规模'); ax.set_ylabel('运行时间 / ms'); ax.grid(axis='y', ls='--', alpha=.4); plt.xticks(rotation=45, ha='right'); plt.legend(title='算法'); save('图4_小规模背包非蛮力算法运行时间对比.png')
            else:
                skipped.append(('图4_小规模背包非蛮力算法运行时间对比.png','缺少非蛮力算法 success 数据'))
    if 'knapsack_large_result' in data:
        df = data['knapsack_large_result']
        d = df[(df['status']=='success') & (df['algorithm'].isin(['greedy','dynamic_programming'])) & (df['capacity']==10000)]
        if d.empty: skipped.append(('图4_大规模背包贪心与动态规划运行时间对比.png','capacity=10000 无 success 数据'))
        else:
            cnt = len(d[d['algorithm']=='dynamic_programming'])
            if cnt < 3: print(f'提示：dynamic_programming 在 capacity=10000 下可用数据较少，仅 {cnt} 条，将绘制已有数据。')
            plt.figure(figsize=(10,6))
            for alg, lab in [('greedy','贪心法'),('dynamic_programming','动态规划')]:
                sub = d[d['algorithm']==alg].sort_values('n')
                if not sub.empty: plt.plot(sub['n'], sub['time_ms'], marker='o', label=lab)
            plt.title('大规模背包贪心法与动态规划运行时间对比'); plt.xlabel('物品数量 n'); plt.ylabel('运行时间 / ms'); plt.grid(True, ls='--', alpha=.4); plt.legend(); save('图4_大规模背包贪心与动态规划运行时间对比.png')
        counts = df.groupby(['algorithm','status']).size().unstack(fill_value=0)
        for c in ['success','skipped']:
            if c not in counts.columns: counts[c] = 0
        ax = counts[['success','skipped']].plot(kind='bar', figsize=(10,6)); ax.set_title('大规模背包实验中各算法运行状态统计'); ax.set_xlabel('算法'); ax.set_ylabel('记录数量'); ax.grid(axis='y', ls='--', alpha=.4); plt.xticks(rotation=0); save('图5_大规模背包算法成功与跳过情况统计.png')
        gd = df[(df['algorithm']=='greedy') & (df['status']=='success')].copy()
        if gd.empty:
            skipped.append(('图6_大规模背包贪心法运行时间趋势.png','无 greedy success 数据'))
        else:
            plt.figure(figsize=(10,6))
            for cap in sorted(gd['capacity'].unique()):
                sub = gd[gd['capacity']==cap].sort_values('n')
                plt.plot(sub['n'], sub['time_ms'], marker='o', label=f'C={int(cap)}')
            plt.title('大规模背包贪心法运行时间趋势'); plt.xlabel('物品数量 n'); plt.ylabel('运行时间 / ms'); plt.grid(True, ls='--', alpha=.4); plt.legend(title='背包容量'); save('图6_大规模背包贪心法运行时间趋势.png')


def main():
    font_setup(); data = load_data(); write_excel(data); charts(data)
    print('\nExcel 文件生成路径：'); print(XLSX)
    print('\nSheet 写入状态：')
    for s, st in written: print(f'- {s}: {st}')
    print('\n图表生成路径：')
    for p in made: print(f'- {p}')
    if skipped:
        print('\n因数据不足或字段缺失而跳过的图：')
        for n, r in skipped: print(f'- {n}: {r}')
    else:
        print('\n是否有图因为数据不足而跳过：否')

if __name__ == '__main__':
    main()
