import pandas as pd
import numpy as np
import os
from openpyxl.styles import Font  # 新增导入

# 导入穿刺分析模块
try:
    from 穿刺分析模块 import run_all_drill_analyses, export_drill_to_excel_horizontal

    DRILL_ANALYSIS_AVAILABLE = True
except ImportError:
    DRILL_ANALYSIS_AVAILABLE = False
    print("警告：穿刺分析模块未找到，将跳过穿刺分析")

# ==========================================
# 第一部分：配置与读取数据
# ==========================================
# 模式选择：'single' 单文件模式，'batch' 批量处理模式
PROCESS_MODE = 'batch'  # 改为 'single' 可以单文件处理

# 单文件模式配置
SINGLE_FILE_PATH = r"C:\Users\Administrator.DESKTOP-F7F1M37\PycharmProjects\PythonProject2\工伤数据_处理结果_许昌.xlsx"
SINGLE_OUTPUT_PATH = r'D:\邓杰\工伤综合分析报告-许昌市0204.xlsx'

# 批量处理模式配置

BATCH_INPUT_FOLDER = r"D:\邓杰\2022-2024代跑"  # 包含所有"xx工伤数据.xlsx"文件的文件夹
BATCH_OUTPUT_FOLDER = r"D:\邓杰\2022-2024数据分析分析结果"  # 输出文件夹

# 单独输出路径（保留用于调试）
new_enterprise_output_path = r'D:\邓杰\新发工伤企业分析.xlsx'
top_50_list_output_path = r'D:\邓杰\贡献前50%工伤企业名单.xlsx'
rising_enterprise_output_path = r'D:\邓杰\工伤数量上升型企业名单.xlsx'


def get_year_range():
    """获取年份范围（从终端输入）"""
    print("\n" + "=" * 60)
    print("请输入分析年份范围")
    print("=" * 60)

    while True:
        try:
            start_year = int(input("请输入开始年份（如2022）: "))
            end_year = int(input("请输入截止年份（如2024）: "))

            if start_year > end_year:
                print("错误：开始年份不能大于截止年份，请重新输入！")
                continue

            if end_year - start_year > 10:
                print("警告：年份跨度较大，可能影响分析效果")
                confirm = input("是否继续？(y/n): ")
                if confirm.lower() != 'y':
                    continue

            print(f"\n已设置分析年份范围: {start_year}年 - {end_year}年")
            return start_year, end_year

        except ValueError:
            print("错误：请输入有效的年份数字！")


def load_data(file_path):
    print(f"正在读取文件: {file_path} ...")
    try:
        # 读取Excel文件
        df = pd.read_excel(file_path)
        # df = df[~df['伤害类型'].isin(['厂外车辆伤害', '突发疾病', ''])]
        # 清理列名空格
        df.columns = df.columns.str.strip()
        print("文件读取成功！")
        print(f"包含列名: {list(df.columns)}")
        return df
    except FileNotFoundError:
        print(f"错误: 找不到文件 {file_path}")
        return pd.DataFrame()
    except Exception as e:
        print(f"读取文件时发生错误: {e}")
        return pd.DataFrame()


# ==========================================
# 第二部分：核心分析函数 (集中度)
# ==========================================

def calculate_concentration(df, year_label):
    """
    增强版集中度分析：包含工伤数和基金支出两个维度，以及前3行业分布
    """
    if df.empty:
        return pd.DataFrame()

    if '工作单位' not in df.columns:
        return pd.DataFrame()

    # 按企业统计工伤数和基金支出
    company_stats = df.groupby('工作单位').agg({
        '工作单位': 'size',
        '基金总支出': 'sum' if '基金总支出' in df.columns else lambda x: 0,
        '行业': 'first'
    }).rename(columns={'工作单位': '工伤数'})

    total_injuries = company_stats['工伤数'].sum()
    total_fund = company_stats['基金总支出'].sum()
    total_companies = len(company_stats)

    if total_injuries == 0:
        return pd.DataFrame()

    print(f"正在分析: {year_label} (总工伤: {total_injuries}, 总企业: {total_companies}, 总基金: {total_fund:.0f})")

    thresholds = [0.1, 0.2, 0.3, 0.4, 0.5]
    results = []

    # 工伤数集中度分析
    company_stats_injury = company_stats.sort_values(by='工伤数', ascending=False).reset_index()
    company_stats_injury['累计工伤占比'] = company_stats_injury['工伤数'].cumsum() / total_injuries

    # 基金支出集中度分析
    company_stats_fund = company_stats.sort_values(by='基金总支出', ascending=False).reset_index()
    company_stats_fund['累计基金占比'] = company_stats_fund['基金总支出'].cumsum() / total_fund if total_fund > 0 else 0

    for t in thresholds:
        # 工伤数集中度
        cutoff_injury = np.searchsorted(company_stats_injury['累计工伤占比'], t)
        if cutoff_injury >= len(company_stats_injury):
            cutoff_injury = len(company_stats_injury) - 1

        subset_injury = company_stats_injury.iloc[:cutoff_injury + 1]
        injury_companies = subset_injury['工作单位'].tolist()

        # 基金支出集中度
        cutoff_fund = np.searchsorted(company_stats_fund['累计基金占比'], t)
        if cutoff_fund >= len(company_stats_fund):
            cutoff_fund = len(company_stats_fund) - 1

        subset_fund = company_stats_fund.iloc[:cutoff_fund + 1]
        fund_companies = subset_fund['工作单位'].tolist()

        # 工伤数维度的前3行业
        injury_industry_dist = df[df['工作单位'].isin(injury_companies)].groupby('行业').size().sort_values(
            ascending=False).head(3)
        injury_industry_str = "、".join(
            [f"{ind}({cnt}起,{cnt / subset_injury['工伤数'].sum():.1%})" for ind, cnt in injury_industry_dist.items()])
        injury_industry_fund = df[df['工作单位'].isin(injury_companies)].groupby('行业')[
            '基金总支出'].sum().sort_values(ascending=False).head(3)
        injury_fund_str = "、".join([f"{ind}({fund:.0f},{fund / subset_injury['基金总支出'].sum():.1%})" for ind, fund in
                                    injury_industry_fund.items()])

        # 基金支出维度的前3行业
        fund_industry_dist = df[df['工作单位'].isin(fund_companies)].groupby('行业')['基金总支出'].sum().sort_values(
            ascending=False).head(3)
        fund_industry_str = "、".join([f"{ind}({fund:.0f},{fund / subset_fund['基金总支出'].sum():.1%})" for ind, fund in
                                      fund_industry_dist.items()])

        row = {
            '工伤占比': f"{t * 100:.0f}%",
            '工伤数': subset_injury['工伤数'].sum(),
            '企业家数': len(subset_injury),
            '企业家数占比': f"{len(subset_injury) / total_companies:.2%}",
            '基金总支出': subset_injury['基金总支出'].sum(),
            '基金总支出占比': f"{subset_injury['基金总支出'].sum() / total_fund:.2%}" if total_fund > 0 else "0.00%",
            '行业分布': injury_industry_str
        }
        results.append(row)

    result_df = pd.DataFrame(results)
    result_df.insert(0, '统计年份', year_label)
    # 调整列顺序
    result_df = result_df[
        ['统计年份', '工伤占比', '工伤数', '企业家数', '企业家数占比', '基金总支出', '基金总支出占比', '行业分布']]

    return result_df


def calculate_concentration_trend_analysis(df, years):
    """
    计算集中度趋势分析：分析每年工伤占比50%企业的企业家数占比的变化趋势
    """
    if df.empty or '年份' not in df.columns:
        return pd.DataFrame()

    print("正在计算集中度趋势分析...")

    trend_results = []
    yearly_data = {}

    # 计算每年的50%工伤占比企业家数占比
    for year in sorted(years):
        df_year = df[df['年份'] == year]
        if df_year.empty:
            continue

        # 按企业统计工伤数
        company_stats = df_year.groupby('工作单位').agg({
            '工作单位': 'size'
        }).rename(columns={'工作单位': '工伤数'})

        total_injuries = company_stats['工伤数'].sum()
        total_companies = len(company_stats)

        if total_injuries == 0:
            continue

        # 按工伤数排序，计算累计占比
        company_stats_sorted = company_stats.sort_values(by='工伤数', ascending=False).reset_index()
        company_stats_sorted['累计工伤占比'] = company_stats_sorted['工伤数'].cumsum() / total_injuries

        # 找到50%阈值对应的企业数量
        cutoff_50 = np.searchsorted(company_stats_sorted['累计工伤占比'], 0.5)
        if cutoff_50 >= len(company_stats_sorted):
            cutoff_50 = len(company_stats_sorted) - 1

        companies_50_count = cutoff_50 + 1
        companies_50_ratio = companies_50_count / total_companies

        yearly_data[year] = {
            '年份': year,
            '总企业数': total_companies,
            '50%工伤企业数': companies_50_count,
            '企业家数占比': companies_50_ratio,
            '总工伤数': total_injuries
        }

        print(f"  {year}年: {companies_50_count}家企业({companies_50_ratio:.2%})贡献50%工伤")

    # 计算同比变化率
    sorted_years = sorted(yearly_data.keys())
    for i, year in enumerate(sorted_years):
        current_data = yearly_data[year]

        if i == 0:
            # 第一年没有同比数据
            yoy_change = None
            yoy_change_str = "基准年"
            trend_direction = "基准年"
        else:
            prev_year = sorted_years[i - 1]
            prev_ratio = yearly_data[prev_year]['企业家数占比']
            current_ratio = current_data['企业家数占比']

            yoy_change = (current_ratio - prev_ratio) / prev_ratio if prev_ratio > 0 else 0
            yoy_change_str = f"{yoy_change:+.2%}"

            # 判断趋势方向
            if yoy_change > 0.02:  # 增长超过2%认为是分散
                trend_direction = "趋向分散"
            elif yoy_change < -0.02:  # 下降超过2%认为是集中
                trend_direction = "趋向集中"
            else:
                trend_direction = "基本稳定"

        trend_results.append({
            '年份': year,
            '总企业数': current_data['总企业数'],
            '总工伤数': current_data['总工伤数'],
            '50%工伤企业数': current_data['50%工伤企业数'],
            '企业家数占比': f"{current_data['企业家数占比']:.2%}",
            '同比变化率': yoy_change_str,
            '趋势方向': trend_direction
        })

    trend_df = pd.DataFrame(trend_results)

    # 添加总体趋势分析
    if len(sorted_years) >= 2:
        first_year_ratio = yearly_data[sorted_years[0]]['企业家数占比']
        last_year_ratio = yearly_data[sorted_years[-1]]['企业家数占比']
        total_change = (last_year_ratio - first_year_ratio) / first_year_ratio if first_year_ratio > 0 else 0

        if total_change > 0.05:
            overall_trend = "整体趋向分散"
        elif total_change < -0.05:
            overall_trend = "整体趋向集中"
        else:
            overall_trend = "整体基本稳定"

        # 添加汇总行
        summary_row = {
            '年份': f"{sorted_years[0]}-{sorted_years[-1]}年趋势",
            '总企业数': '',
            '总工伤数': '',
            '50%工伤企业数': '',
            '企业家数占比': f"{first_year_ratio:.2%}→{last_year_ratio:.2%}",
            '同比变化率': f"{total_change:+.2%}",
            '趋势方向': overall_trend
        }
        trend_df = pd.concat([trend_df, pd.DataFrame([summary_row])], ignore_index=True)

    return trend_df


# ==========================================
# 第三部分：深度分析函数 (5+3矩阵)
# ==========================================

def get_top_50_percent_companies(df):
    """提取贡献前50%工伤的企业名单，返回企业列表和详细DataFrame"""
    if df.empty: return [], pd.DataFrame()

    grouped = df.groupby('工作单位').size().reset_index(name='工伤数')
    grouped = grouped.sort_values(by='工伤数', ascending=False).reset_index(drop=True)

    total_injuries = grouped['工伤数'].sum()
    grouped['累计工伤占比'] = grouped['工伤数'].cumsum() / total_injuries

    # 找到50%切点
    cutoff_index = np.searchsorted(grouped['累计工伤占比'], 0.50)
    if cutoff_index >= len(grouped):
        cutoff_index = len(grouped) - 1

    top_df = grouped.iloc[:cutoff_index + 1].copy()
    top_companies = top_df['工作单位'].tolist()
    print(f"\n[深度分析] 已锁定前50%工伤占比的企业，共 {len(top_companies)} 家。")
    return top_companies, top_df


def analyze_dimension_5plus3(df_subset, dimension_col, years, is_industry=False, critical_companies=None,
                             global_total_accidents=None, global_total_fund=None):
    """
    生成单个维度的 6+3 分析表
    修改：前20家企业改为前20%企业；行业分析增加集中度；异常识别与深度关联
    新增：使用全市总数计算占比
    新增：生成企业明细表
    """
    if dimension_col not in df_subset.columns:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    pivot_counts = df_subset.pivot_table(
        index=dimension_col, columns='年份', values='工作单位', aggfunc='count', fill_value=0
    )
    # 动态处理年份列
    for y in years:
        if y not in pivot_counts.columns: pivot_counts[y] = 0
    pivot_counts = pivot_counts[years].copy()
    pivot_counts['总计'] = pivot_counts.sum(axis=1)

    company_counts = df_subset.groupby(dimension_col)['工作单位'].nunique()

    if '基金总支出' in df_subset.columns:
        fund_sum = df_subset.groupby(dimension_col)['基金总支出'].sum()
    else:
        fund_sum = pd.Series(0, index=pivot_counts.index)

    insured_sums = {}

    for item in pivot_counts.index:
        sub_df = df_subset[df_subset[dimension_col] == item]

        # 1. 计算参保人数
        unique_company_years = sub_df.drop_duplicates(subset=['工作单位', '年份'])
        val = unique_company_years['参保人数'].sum() if '参保人数' in unique_company_years.columns else 0
        insured_sums[item] = val

        # 不再需要前20%企业贡献的工伤数量

    insured_series = pd.Series(insured_sums)

    result = pd.DataFrame(index=pivot_counts.index)
    result.index.name = dimension_col
    result['企业家数'] = company_counts
    # 动态添加年份列
    for year in years:
        result[f'{year}年'] = pivot_counts[year]
    result['总计'] = pivot_counts['总计']

    # 使用全市总数计算占比（如果提供了全市总数）
    if global_total_accidents is not None and global_total_accidents > 0:
        result['事故数占比'] = result['总计'] / global_total_accidents
    else:
        # 兼容旧逻辑：使用当前维度的总数
        total_acc = result['总计'].sum()
        result['事故数占比'] = result['总计'] / total_acc if total_acc > 0 else 0

    result['参保人数'] = insured_series
    result['事故率'] = result.apply(lambda r: r['总计'] / r['参保人数'] if r['参保人数'] > 0 else 0, axis=1)
    result['基金总支出'] = fund_sum

    if global_total_fund is not None and global_total_fund > 0:
        result['基金总支出占比'] = fund_sum / global_total_fund
    else:
        # 兼容旧逻辑：使用当前维度的总数
        total_fund = fund_sum.sum()
        result['基金总支出占比'] = fund_sum / total_fund if total_fund > 0 else 0

    result = result.sort_values(by='总计', ascending=False)

    # 格式化百分比列
    for col in ['事故数占比', '事故率', '基金总支出占比']:
        result[col] = result[col].apply(lambda x: f"{x:.2%}")

    main_result = result.reset_index()

    # 生成企业明细表（新增）
    company_details_df = generate_company_details_for_analysis(df_subset, main_result, dimension_col, years)

    # 如果是行业分析，生成集中度分析表（包含基金支出集中度）
    concentration_result = pd.DataFrame()
    if is_industry:
        concentration_result = calculate_industry_concentration_with_fund(df_subset)

    # 识别异常项并生成深度关联分析（所有维度都做）
    deep_analysis_result = pd.DataFrame()
    # 新增：行业关联分析表
    industry_injury_type_df = pd.DataFrame()
    industry_injury_type_job_df = pd.DataFrame()
    industry_hazard_df = pd.DataFrame()
    industry_hazard_job_df = pd.DataFrame()

    # 深度关联分析的企业明细表
    deep_analysis_company_details_df = pd.DataFrame()
    industry_injury_type_company_details_df = pd.DataFrame()
    industry_hazard_company_details_df = pd.DataFrame()

    abnormal_items = identify_abnormal_items(main_result, dimension_col)

    if abnormal_items:
        if is_industry:
            # 行业分析：
            # 1. 主表保留所有行业（不过滤）
            # 2. 生成企业穿透分析（只针对异常行业）+ 关联分析
            deep_analysis_result, industry_injury_type_df, industry_injury_type_job_df, industry_hazard_df, industry_hazard_job_df = industry_penetration_analysis(
                df_subset, abnormal_items, critical_companies, global_total_accidents, global_total_fund)
            # 3. 集中度分析也只保留异常行业
            if not concentration_result.empty:
                concentration_result = concentration_result[concentration_result['行业'].isin(abnormal_items)]

            # 4. 为行业关联分析表生成企业明细
            if not industry_injury_type_df.empty:
                industry_injury_type_company_details_df = generate_company_details_for_analysis(df_subset,
                                                                                                industry_injury_type_df,
                                                                                                '行业', years)
            if not industry_hazard_df.empty:
                industry_hazard_company_details_df = generate_company_details_for_analysis(df_subset,
                                                                                           industry_hazard_df, '行业',
                                                                                           years)
        else:
            # 其他维度：深度关联分析（伤害类型分析时传入重中之重企业名单）
            deep_analysis_result = deep_association_analysis(df_subset, dimension_col, abnormal_items,
                                                             critical_companies, global_total_accidents,
                                                             global_total_fund)

            # 为深度关联分析生成企业明细
            if not deep_analysis_result.empty:
                deep_analysis_company_details_df = generate_company_details_for_analysis(df_subset,
                                                                                         deep_analysis_result,
                                                                                         dimension_col, years)

    return main_result, concentration_result, deep_analysis_result, industry_injury_type_df, industry_injury_type_job_df, industry_hazard_df, industry_hazard_job_df, company_details_df, deep_analysis_company_details_df, industry_injury_type_company_details_df, industry_hazard_company_details_df


def calculate_industry_concentration_with_fund(df):
    """计算每个行业内部的集中度（工伤数和基金支出两个维度），按行业总计工伤数排序"""
    if df.empty or '行业' not in df.columns:
        return pd.DataFrame()

    # 定义集中度阈值
    thresholds = [0.1, 0.2, 0.3, 0.4, 0.5]
    all_results = []

    # 获取所有行业并按总工伤数排序
    industry_totals = df.groupby('行业').size().sort_values(ascending=False)
    industries = industry_totals.index.tolist()

    for industry in industries:
        # 筛选该行业数据
        df_industry = df[df['行业'] == industry]

        # 按企业统计工伤数和基金支出
        company_stats = df_industry.groupby('工作单位').agg({
            '工作单位': 'size',
            '基金总支出': 'sum' if '基金总支出' in df_industry.columns else lambda x: 0
        }).rename(columns={'工作单位': '工伤数'})

        total_injuries = company_stats['工伤数'].sum()
        total_fund = company_stats['基金总支出'].sum()
        total_companies = len(company_stats)

        if total_injuries == 0:
            continue

        # 工伤数集中度
        company_stats_injury = company_stats.sort_values(by='工伤数', ascending=False).reset_index()
        company_stats_injury['累计工伤占比'] = company_stats_injury['工伤数'].cumsum() / total_injuries

        # 基金支出集中度
        company_stats_fund = company_stats.sort_values(by='基金总支出', ascending=False).reset_index()
        company_stats_fund['累计基金占比'] = company_stats_fund[
                                                 '基金总支出'].cumsum() / total_fund if total_fund > 0 else 0

        # 对每个阈值计算
        for t in thresholds:
            # 工伤数维度
            cutoff_injury = np.searchsorted(company_stats_injury['累计工伤占比'], t)
            if cutoff_injury >= len(company_stats_injury):
                cutoff_injury = len(company_stats_injury) - 1
            subset_injury = company_stats_injury.iloc[:cutoff_injury + 1]

            # 基金支出维度
            cutoff_fund = np.searchsorted(company_stats_fund['累计基金占比'], t)
            if cutoff_fund >= len(company_stats_fund):
                cutoff_fund = len(company_stats_fund) - 1
            subset_fund = company_stats_fund.iloc[:cutoff_fund + 1]

            row = {
                '行业': industry,
                '工伤占比': f"{t * 100:.0f}%",
                '工伤数': subset_injury['工伤数'].sum(),
                '企业家数': len(subset_injury),
                '企业家数占比': f"{len(subset_injury) / total_companies:.2%}",
                '基金总支出占比': f"{t * 100:.0f}%",
                '基金总支出': subset_fund['基金总支出'].sum(),
                '企业家数_基金': len(subset_fund),
                '企业家数占比_基金': f"{len(subset_fund) / total_companies:.2%}"
            }
            all_results.append(row)

    result_df = pd.DataFrame(all_results)
    return result_df


def highlight_gray_columns(worksheet, df, gray_cols=None):
    """
    辅助函数：将指定列标记为灰色
    """
    from openpyxl.styles import Font

    if gray_cols is None:
        gray_cols = ['参保人数', '事故率']

    gray_font = Font(color="808080")  # 灰色

    for col_name in gray_cols:
        if col_name in df.columns:
            col_idx = df.columns.get_loc(col_name) + 1  # 1-based
            # 标记表头
            worksheet.cell(row=1, column=col_idx).font = gray_font
            # 标记数据
            for row in range(2, worksheet.max_row + 1):
                worksheet.cell(row=row, column=col_idx).font = gray_font


def highlight_top3_in_sheet(worksheet, df):
    """
    辅助函数：在Excel Sheet中将特定列的前三名标红，4-6名标黄
    """
    from openpyxl.styles import Font

    # 需要标记的列名
    target_cols = ['事故数占比', '事故率', '基金总支出占比']

    # 找到这些列在Excel中的索引 (1-based)
    col_indices = {}
    for col_name in target_cols:
        if col_name in df.columns:
            col_idx = df.columns.get_loc(col_name) + 1
            col_indices[col_name] = col_idx

    # 对每一列分别处理
    for col_name, col_idx in col_indices.items():
        # 获取该列所有数值（从第2行开始，第1行是表头）
        values = []
        for row in range(2, worksheet.max_row + 1):
            cell_val = worksheet.cell(row=row, column=col_idx).value
            try:
                # 去掉百分号转浮点
                float_val = float(str(cell_val).strip('%'))
                values.append((row, float_val))
            except:
                values.append((row, -1.0))  # 无法解析则忽略

        # 排序找出前6大的值
        values.sort(key=lambda x: x[1], reverse=True)

        # 取前3名标红
        top3_rows = [item[0] for item in values[:3] if item[1] >= 0]
        red_font = Font(color="FF0000", bold=True)
        for r in top3_rows:
            worksheet.cell(row=r, column=col_idx).font = red_font

        # 取4-6名标黄
        top4_6_rows = [item[0] for item in values[3:6] if item[1] >= 0]
        yellow_font = Font(color="FFA500", bold=True)  # 橙黄色
        for r in top4_6_rows:
            worksheet.cell(row=r, column=col_idx).font = yellow_font


def highlight_threshold_cells(worksheet, df, start_col=0):
    """
    辅助函数：对符合阈值条件的单元格填充黄色背景
    - 动态计算每列的2倍均值作为阈值

    参数:
    - worksheet: openpyxl的worksheet对象
    - df: 对应的DataFrame
    - start_col: 该表格在sheet中的起始列（0-based）
    """
    from openpyxl.styles import PatternFill

    # 黄色背景填充
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 定义需要检查的列名关键词（包含这些关键词的列会被检查）
    target_keywords = [
        '事故数占比', '工伤数量占比', '基金支出占比', '基金总支出占比',
        '企业家数占比', '事故率', '占比', '比例'
    ]

    # 遍历DataFrame的列
    for col_name in df.columns:
        # 检查是否是需要处理的列
        is_target_col = any(keyword in col_name for keyword in target_keywords)

        if not is_target_col:
            continue

        # 提取该列的数值数据
        col_values = []
        for _, row in df.iterrows():
            cell_val = row[col_name]
            if cell_val is None or pd.isna(cell_val):
                continue

            try:
                # 去掉百分号转浮点
                float_val = float(str(cell_val).strip('%').strip())
                col_values.append(float_val)
            except (ValueError, AttributeError):
                continue

        # 如果没有有效数值，跳过该列
        if not col_values:
            continue

        # 计算该列的均值和2倍均值阈值
        mean_val = sum(col_values) / len(col_values)
        threshold = mean_val * 2

        # 如果阈值为0或负数，跳过
        if threshold <= 0:
            continue

        # 获取该列在Excel中的索引 (1-based)
        col_idx = df.columns.get_loc(col_name) + 1 + start_col

        # 遍历数据行（从第2行开始，第1行是表头）
        for row_idx in range(2, len(df) + 2):
            cell = worksheet.cell(row=row_idx, column=col_idx)
            cell_val = cell.value

            if cell_val is None:
                continue

            try:
                # 去掉百分号转浮点
                float_val = float(str(cell_val).strip('%').strip())

                # 检查是否超过2倍均值阈值
                if float_val > threshold:
                    cell.fill = yellow_fill
            except (ValueError, AttributeError):
                continue


def highlight_all_sheets_threshold(writer):
    """
    对Excel文件中所有sheet的所有表格应用阈值高亮
    使用动态2倍均值作为阈值，在写入完成后调用此函数

    参数:
    - writer: pd.ExcelWriter对象
    """
    from openpyxl.styles import PatternFill

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 定义需要检查的列名关键词（包含这些关键词的列会被检查）
    target_keywords = [
        '事故数占比', '工伤数量占比', '基金支出占比', '基金总支出占比',
        '企业家数占比', '事故率', '占比', '比例'
    ]

    workbook = writer.book

    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]

        # 获取所有列的表头（第1行）
        header_row = {}
        for col_idx in range(1, worksheet.max_column + 1):
            header_val = worksheet.cell(row=1, column=col_idx).value
            if header_val:
                header_row[col_idx] = str(header_val)

        # 检查每一列是否需要应用动态阈值
        for col_idx, header_name in header_row.items():
            # 检查是否是需要处理的列
            is_target_col = any(keyword in header_name for keyword in target_keywords)

            if not is_target_col:
                continue

            # 提取该列的数值数据
            col_values = []
            for row_idx in range(2, worksheet.max_row + 1):
                cell_val = worksheet.cell(row=row_idx, column=col_idx).value
                if cell_val is None:
                    continue

                try:
                    # 去掉百分号转浮点
                    float_val = float(str(cell_val).strip('%').strip())
                    col_values.append(float_val)
                except (ValueError, AttributeError):
                    continue

            # 如果没有有效数值，跳过该列
            if not col_values:
                continue

            # 计算该列的均值和2倍均值阈值
            mean_val = sum(col_values) / len(col_values)
            threshold = mean_val * 2

            # 如果阈值为0或负数，跳过
            if threshold <= 0:
                continue

            # 遍历该列的所有数据行，应用阈值高亮
            for row_idx in range(2, worksheet.max_row + 1):
                cell = worksheet.cell(row=row_idx, column=col_idx)
                cell_val = cell.value

                if cell_val is None:
                    continue

                try:
                    # 去掉百分号转浮点
                    float_val = float(str(cell_val).strip('%').strip())

                    # 检查是否超过2倍均值阈值
                    if float_val > threshold:
                        cell.fill = yellow_fill
                except (ValueError, AttributeError):
                    continue


def format_all_sheets_center_align(writer):
    """
    对Excel文件中所有sheet的所有表格应用居中对齐和表头换行格式
    在写入完成后调用此函数

    参数:
    - writer: pd.ExcelWriter对象
    """
    from openpyxl.styles import Alignment

    # 居中对齐样式
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)
    # 表头居中且换行样式
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    workbook = writer.book

    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]

        # 设置表头格式（第1行）- 居中且换行
        for col_idx in range(1, worksheet.max_column + 1):
            header_cell = worksheet.cell(row=1, column=col_idx)
            if header_cell.value:  # 只处理有内容的单元格
                header_cell.alignment = header_alignment

        # 设置数据行格式（从第2行开始）- 居中对齐
        for row_idx in range(2, worksheet.max_row + 1):
            for col_idx in range(1, worksheet.max_column + 1):
                data_cell = worksheet.cell(row=row_idx, column=col_idx)
                if data_cell.value is not None:  # 只处理有内容的单元格
                    data_cell.alignment = center_alignment


# ==========================================
# 第三部分：企业明细提取函数（新增）
# ==========================================

def add_company_info_to_details(df_original, company_details_df):
    """
    为企业明细表添加企业规模和参保人数信息

    参数:
    - df_original: 原始完整数据
    - company_details_df: 企业明细DataFrame

    返回:
    - DataFrame: 添加了企业规模和参保人数的企业明细表
    """
    if company_details_df.empty:
        return company_details_df

    # 复制一份，避免修改原数据
    result_df = company_details_df.copy()

    # 直接在原DataFrame上添加企业规模和参保人数列
    company_sizes = []
    insured_counts = []

    for _, row in result_df.iterrows():
        company = row['工作单位']

        # 从原始数据中获取该企业的信息（取最新记录）
        df_company = df_original[df_original['工作单位'] == company]

        if not df_company.empty:
            latest_record = df_company.sort_values('年份', ascending=False).iloc[0]
            company_size = latest_record.get('企业规模', '') if '企业规模' in df_company.columns else ''
            insured_count = latest_record.get('参保人数', 0) if '参保人数' in df_company.columns else 0
        else:
            company_size = ''
            insured_count = 0

        company_sizes.append(company_size if company_size else '未知')
        insured_counts.append(int(insured_count) if insured_count > 0 else 0)

    # 添加新列
    result_df['企业规模'] = company_sizes
    result_df['参保人数'] = insured_counts

    # 调整列顺序：将企业规模和参保人数放在所属行业之后
    cols = result_df.columns.tolist()

    # 重新排列列顺序
    new_cols = []
    for col in cols:
        if col in ['企业规模', '参保人数']:
            continue
        new_cols.append(col)

        # 在所属行业之后插入企业规模和参保人数
        if col == '所属行业':
            new_cols.append('企业规模')
            new_cols.append('参保人数')

    result_df = result_df[new_cols]

    return result_df


def extract_high_risk_companies_from_analysis_results(df_original, analysis_results, dimension_col, years,
                                                      threshold_multiplier=2):
    """
    从分析结果中提取超过阈值的企业明细
    根据分析结果表中每行的维度值，提取对应的超过阈值企业

    参数:
    - df_original: 原始完整数据
    - analysis_results: 分析结果DataFrame（包含企业集中统计列）
    - dimension_col: 主维度列名
    - years: 年份列表
    - threshold_multiplier: 阈值倍数，默认为2（即平均每年2起）

    返回:
    - DataFrame: 包含超过阈值的企业明细
    """
    if analysis_results.empty or df_original.empty:
        return pd.DataFrame()

    # 计算阈值：年份数 * 倍数（例如3年*2=6起）
    threshold = len(years) * threshold_multiplier

    all_company_details = []

    # 确定维度列（从表头中识别，事故数前的所有维度列）
    dimension_cols = []
    for col in analysis_results.columns:
        if col in df_original.columns and col not in ['事故数', '企业家数', '参保人数',
                                                      '基金总支出'] and not col.endswith('占比') and not col.endswith(
            '率') and not col.endswith('年'):
            dimension_cols.append(col)
        elif col == '事故数' or col == '总计':  # 遇到事故数列或总计列就停止
            break

    print(f"    维度列识别: {dimension_cols}")

    # 遍历分析结果的每一行
    for _, row in analysis_results.iterrows():
        # 构建筛选条件
        df_filtered = df_original.copy()

        # 构建类型标识
        type_parts = []
        for dim_col in dimension_cols:
            if dim_col in row and pd.notna(row[dim_col]):
                dim_value = row[dim_col]
                df_filtered = df_filtered[df_filtered[dim_col] == dim_value]
                type_parts.append(str(dim_value))

        if df_filtered.empty or not type_parts:
            continue

        # 生成类型标识
        type_label = '→'.join(type_parts)

        # 按企业统计事故数
        company_stats = df_filtered.groupby('工作单位').size().reset_index(name='事故数')

        # 筛选超过阈值的企业
        high_risk_companies = company_stats[company_stats['事故数'] >= threshold]

        if high_risk_companies.empty:
            continue

        print(f"    {type_label}: 找到{len(high_risk_companies)}家企业≥{threshold}起")

        # 为每个企业添加详细信息
        for _, comp_row in high_risk_companies.iterrows():
            company = comp_row['工作单位']
            accident_count = comp_row['事故数']

            # 获取该企业的记录
            df_company = df_filtered[df_filtered['工作单位'] == company]
            company_info = df_company.iloc[0]

            # 获取基金支出
            fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0

            # 获取行业信息
            industry = company_info.get('行业', '未知')

            # 按年份统计事故数
            yearly_stats = {}
            for year in years:
                yearly_count = len(df_company[df_company['年份'] == year])
                yearly_stats[f'{year}年'] = yearly_count

            all_company_details.append({
                '类型': type_label,
                '工作单位': company,
                '所属行业': industry,
                '事故数': accident_count,
                **yearly_stats,
                '基金总支出': fund_total,
                '平均每年事故数': round(accident_count / len(years), 1)
            })

    # 转换为DataFrame
    if all_company_details:
        result_df = pd.DataFrame(all_company_details)
        # 按类型和事故数排序
        result_df = result_df.sort_values(['类型', '事故数'], ascending=[True, False])
        return result_df

    return pd.DataFrame()


def generate_company_details_for_analysis(df_analysis, analysis_results, dimension_col, years):
    """
    为分析结果生成企业明细表
    从分析结果中的每一行提取超过阈值的企业明细

    参数:
    - df_analysis: 原始数据
    - analysis_results: 分析结果DataFrame
    - dimension_col: 主维度列名
    - years: 年份列表

    返回:
    - DataFrame: 企业明细表
    """
    if analysis_results.empty or dimension_col not in df_analysis.columns:
        return pd.DataFrame()

    print(f"  正在生成{dimension_col}的企业明细表...")

    # 使用新的提取函数
    company_details = extract_high_risk_companies_from_analysis_results(
        df_analysis, analysis_results, dimension_col, years
    )

    if not company_details.empty:
        # 添加企业规模和参保人数列
        company_details = add_company_info_to_details(df_analysis, company_details)
        print(f"  {dimension_col}分析 - 企业明细表生成: {len(company_details)} 条记录")
    else:
        print(f"  {dimension_col}分析 - 未找到超过阈值的企业")

    return company_details


# ==========================================
# 第四部分：异常识别与深度关联分析函数（新增）
# ==========================================

def identify_abnormal_items(main_df, dimension_col):
    """
    识别异常项：综合多种方法识别异常值
    方法1：加权评分（事故数占比45%、事故率1%、基金支出占比54%）
    方法2：3σ法则（超过均值±3倍标准差）
    方法3：均值两倍法（超过均值的2倍）
    """
    if main_df.empty:
        return []

    # 解析百分比字符串为数值
    def parse_percent(val):
        try:
            return float(str(val).strip('%'))
        except:
            return 0.0

    # 计算加权分数和各项指标
    scores = []
    for idx, row in main_df.iterrows():
        accident_ratio = parse_percent(row.get('事故数占比', 0))
        accident_rate = parse_percent(row.get('事故率', 0))
        fund_ratio = parse_percent(row.get('基金总支出占比', 0))

        # 加权计算
        weighted_score = accident_ratio * 0.45 + accident_rate * 0.01 + fund_ratio * 0.54

        scores.append({
            'item': row[dimension_col],
            'score': weighted_score,
            'accident_ratio': accident_ratio,
            'accident_rate': accident_rate,
            'fund_ratio': fund_ratio
        })

    scores_df = pd.DataFrame(scores)

    # 方法1：加权评分排序（前10名）
    top10_by_score = scores_df.nlargest(10, 'score')['item'].tolist()

    # 方法2：3σ法则检验
    abnormal_3sigma = set()
    for metric in ['accident_ratio', 'accident_rate', 'fund_ratio']:
        values = scores_df[metric]
        mean_val = values.mean()
        std_val = values.std()

        if std_val > 0:  # 避免标准差为0的情况
            # 超过均值+3σ的为异常值
            threshold_upper = mean_val + 2 * std_val
            abnormal_mask = values > threshold_upper
            abnormal_items_3sigma = scores_df[abnormal_mask]['item'].tolist()
            abnormal_3sigma.update(abnormal_items_3sigma)

    # 方法3：均值两倍法
    abnormal_2x_mean = set()
    for metric in ['accident_ratio', 'accident_rate', 'fund_ratio']:
        values = scores_df[metric]
        mean_val = values.mean()

        if mean_val > 0:  # 避免均值为0的情况
            # 超过均值2倍的为异常值
            threshold_2x = mean_val * 2.0
            abnormal_mask = values > threshold_2x
            abnormal_items_2x = scores_df[abnormal_mask]['item'].tolist()
            abnormal_2x_mean.update(abnormal_items_2x)

    # 综合三种方法的结果
    # 优先级：3σ法则 > 均值两倍 > 加权评分前10
    abnormal_items = list(abnormal_3sigma | abnormal_2x_mean)

    # 如果综合方法识别的异常项少于10个，补充加权评分前10的项
    if len(abnormal_items) < 10:
        for item in top10_by_score:
            if item not in abnormal_items:
                abnormal_items.append(item)
            if len(abnormal_items) >= 10:
                break

    # 按加权分数排序（保持一致性）
    scores_dict = dict(zip(scores_df['item'], scores_df['score']))
    abnormal_items.sort(key=lambda x: scores_dict.get(x, 0), reverse=True)

    # 最终只取前10项（如果不足10项，有多少取多少）
    abnormal_items = abnormal_items[:10]

    print(f"  识别出异常{dimension_col}: {abnormal_items}")
    print(f"    - 3σ法则识别: {len(abnormal_3sigma)} 项")
    print(f"    - 均值2倍法识别: {len(abnormal_2x_mean)} 项")
    print(f"    - 综合识别（最终输出）: {len(abnormal_items)} 项")

    return abnormal_items


def industry_penetration_analysis(df_subset, abnormal_industries, critical_companies=None, global_total_accidents=None,
                                  global_total_fund=None):
    """
    行业穿透分析：识别异常企业
    - 事故占比高：超过行业企业平均发生工伤数200%的企业
    - 基金支出高：超过行业企业平均基金支出200%的企业
    返回：主表、行业-伤害类型分析、行业-伤害类型-工种关联、行业-致害源分析、行业-致害源-工种关联
    修改：使用全市总数计算占比
    """
    if df_subset.empty or not abnormal_industries:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    if critical_companies is None:
        critical_companies = []

    results = []
    # 新增：关联分析结果
    injury_type_results = []  # 行业→伤害类型
    injury_type_job_results = []  # 行业→伤害类型→标准工种
    hazard_results = []  # 行业→标准致害源
    hazard_job_results = []  # 行业→标准致害源→标准工种

    # 计算全样本基金总支出（用于基金支出占比）
    if global_total_fund is None:
        global_total_fund = df_subset['基金总支出'].sum() if '基金总支出' in df_subset.columns else 0

    # 计算全样本总事故数（用于事故数占比）
    if global_total_accidents is None:
        global_total_accidents = len(df_subset)

    for industry in abnormal_industries:
        df_ind = df_subset[df_subset['行业'] == industry]

        if df_ind.empty:
            continue

        # 计算行业平均值
        company_stats = df_ind.groupby('工作单位').agg({
            '工作单位': 'size',
            '基金总支出': 'sum' if '基金总支出' in df_ind.columns else lambda x: 0
        }).rename(columns={'工作单位': '工伤数'})

        avg_injuries = company_stats['工伤数'].mean()
        avg_fund = company_stats['基金总支出'].mean()

        # 识别异常企业（超过200%）
        threshold_injuries = avg_injuries * 2.0
        threshold_fund = avg_fund * 2.0

        high_injury_companies = company_stats[company_stats['工伤数'] > threshold_injuries]
        high_fund_companies = company_stats[company_stats['基金总支出'] > threshold_fund]

        # 统计
        total_companies = len(company_stats)
        total_injuries = company_stats['工伤数'].sum()
        total_fund = company_stats['基金总支出'].sum()

        # 企业集中统计（动态展示有多少情况就展示多少，包含1起）
        injury_counts = company_stats['工伤数'].value_counts().sort_index(ascending=False)
        concentration_parts = []
        for count, num_companies in injury_counts.items():
            concentration_parts.append(f"{int(count)}起:{num_companies}家")
        concentration_str = "、".join(concentration_parts) if concentration_parts else "无"

        # 企业集中统计汇总（只统计≥2起的企业数，排除偶发因素）
        companies_over_2 = len(company_stats[company_stats['工伤数'] >= 2])

        row = {
            '行业': industry,
            '企业总数': total_companies,
            '行业平均工伤数': f"{avg_injuries:.1f}",
            '超200%阈值': f"{threshold_injuries:.1f}",
            '高工伤企业数': len(high_injury_companies),
            '高工伤企业占比': f"{len(high_injury_companies) / total_companies:.2%}" if total_companies > 0 else "0.00%",
            '高工伤企业贡献工伤数': high_injury_companies['工伤数'].sum(),
            '高工伤企业贡献占比': f"{high_injury_companies['工伤数'].sum() / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
            '行业平均基金支出': f"{avg_fund:.0f}",
            '超200%阈值_基金': f"{threshold_fund:.0f}",
            '高基金企业数': len(high_fund_companies),
            '高基金企业占比': f"{len(high_fund_companies) / total_companies:.2%}" if total_companies > 0 else "0.00%",
            '高基金企业贡献基金': high_fund_companies['基金总支出'].sum(),
            '高基金企业贡献占比': f"{high_fund_companies['基金总支出'].sum() / total_fund:.2%}" if total_fund > 0 else "0.00%",
            '企业集中统计': concentration_str,
            '企业集中统计汇总(≥2起)': companies_over_2
        }
        results.append(row)

        # ========== 行业→伤害类型分析（每个行业取前5）==========
        if '伤害类型' in df_ind.columns:
            injury_type_stats = df_ind.groupby('伤害类型').agg({
                '工作单位': ['count', 'nunique'],
                '基金总支出': 'sum'
            }).reset_index()
            injury_type_stats.columns = ['伤害类型', '事故数', '企业家数', '基金总支出']
            injury_type_stats = injury_type_stats.sort_values('事故数', ascending=False)

            # 每个行业只取前5的伤害类型
            injury_type_stats_top5 = injury_type_stats.head(5)

            # 识别异常（使用均值2倍法）
            mean_accidents = injury_type_stats['事故数'].mean()

            for rank_idx, (_, it_row) in enumerate(injury_type_stats_top5.iterrows()):
                abnormal_source = []
                if it_row['事故数'] > mean_accidents * 2:
                    abnormal_source.append('均值2倍')
                # 前3也标记
                if rank_idx < 3:
                    abnormal_source.append('前3')

                # 计算该行业+伤害类型的企业集中统计
                df_it_for_conc = df_ind[df_ind['伤害类型'] == it_row['伤害类型']]
                it_company_counts = df_it_for_conc.groupby('工作单位').size()
                it_injury_counts = it_company_counts.value_counts().sort_index(ascending=False)
                it_conc_parts = [f"{int(c)}起:{n}家" for c, n in it_injury_counts.items()]
                it_conc_str = "、".join(it_conc_parts) if it_conc_parts else "无"
                it_companies_over_2_list = it_company_counts[it_company_counts >= 2].index.tolist()
                it_companies_over_2 = len(it_companies_over_2_list)
                # 重中之重企业匹配
                it_overlap = len(set(it_companies_over_2_list) & set(critical_companies))
                it_non_overlap = it_companies_over_2 - it_overlap

                injury_type_results.append({
                    '行业': industry,
                    '伤害类型': it_row['伤害类型'],
                    '事故数': it_row['事故数'],
                    '事故数占比': f"{it_row['事故数'] / global_total_accidents:.2%}" if global_total_accidents > 0 else "0.00%",
                    '企业家数': it_row['企业家数'],
                    '基金总支出': it_row['基金总支出'],
                    '基金支出占比': f"{it_row['基金总支出'] / global_total_fund:.2%}" if global_total_fund > 0 else "0.00%",
                    '异常来源': '、'.join(abnormal_source) if abnormal_source else '',
                    '企业集中统计': it_conc_str,
                    '企业集中统计汇总(≥2起)': it_companies_over_2,
                    '重中之重企业重合家数': it_overlap,
                    '不重合家数': it_non_overlap
                })

                # ========== 行业→伤害类型→标准工种关联（每个行业伤害类型取前5工种）==========
                if '标准工种' in df_ind.columns:
                    df_it = df_ind[df_ind['伤害类型'] == it_row['伤害类型']]
                    job_stats = df_it.groupby('标准工种').agg({
                        '工作单位': ['count', 'nunique'],
                        '基金总支出': 'sum'
                    }).reset_index()
                    job_stats.columns = ['标准工种', '事故数', '企业家数', '基金总支出']
                    job_stats = job_stats.nlargest(5, '事故数')

                    for _, job_row in job_stats.iterrows():
                        # 计算该行业+伤害类型+工种的企业集中统计
                        df_itj = df_it[df_it['标准工种'] == job_row['标准工种']]
                        itj_company_counts = df_itj.groupby('工作单位').size()
                        itj_injury_counts = itj_company_counts.value_counts().sort_index(ascending=False)
                        itj_conc_parts = [f"{int(c)}起:{n}家" for c, n in itj_injury_counts.items()]
                        itj_conc_str = "、".join(itj_conc_parts) if itj_conc_parts else "无"
                        itj_companies_over_2_list = itj_company_counts[itj_company_counts >= 2].index.tolist()
                        itj_companies_over_2 = len(itj_companies_over_2_list)
                        itj_overlap = len(set(itj_companies_over_2_list) & set(critical_companies))
                        itj_non_overlap = itj_companies_over_2 - itj_overlap

                        injury_type_job_results.append({
                            '行业': industry,
                            '伤害类型': it_row['伤害类型'],
                            '标准工种': job_row['标准工种'],
                            '事故数': job_row['事故数'],
                            '事故数占比': f"{job_row['事故数'] / global_total_accidents:.2%}" if global_total_accidents > 0 else "0.00%",
                            '企业家数': job_row['企业家数'],
                            '基金总支出': job_row['基金总支出'],
                            '基金支出占比': f"{job_row['基金总支出'] / global_total_fund:.2%}" if global_total_fund > 0 else "0.00%",
                            '企业集中统计': itj_conc_str,
                            '企业集中统计汇总(≥2起)': itj_companies_over_2,
                            '重中之重企业重合家数': itj_overlap,
                            '不重合家数': itj_non_overlap
                        })

        # ========== 行业→标准致害源分析（每个行业取前10）==========
        if '标准致害源' in df_ind.columns:
            hazard_stats = df_ind.groupby('标准致害源').agg({
                '工作单位': ['count', 'nunique'],
                '基金总支出': 'sum'
            }).reset_index()
            hazard_stats.columns = ['标准致害源', '事故数', '企业家数', '基金总支出']
            hazard_stats = hazard_stats.sort_values('事故数', ascending=False)

            # 每个行业只取前10的标准致害源
            hazard_stats_top10 = hazard_stats.head(10)

            # 识别异常（使用均值2倍法）
            mean_accidents = hazard_stats['事故数'].mean()

            for rank_idx, (_, hz_row) in enumerate(hazard_stats_top10.iterrows()):
                abnormal_source = []
                if hz_row['事故数'] > mean_accidents * 2:
                    abnormal_source.append('均值2倍')
                # 前3也标记
                if rank_idx < 3:
                    abnormal_source.append('前3')

                # 计算该行业+致害源的企业集中统计
                df_hz_for_conc = df_ind[df_ind['标准致害源'] == hz_row['标准致害源']]
                hz_company_counts = df_hz_for_conc.groupby('工作单位').size()
                hz_injury_counts = hz_company_counts.value_counts().sort_index(ascending=False)
                hz_conc_parts = [f"{int(c)}起:{n}家" for c, n in hz_injury_counts.items()]
                hz_conc_str = "、".join(hz_conc_parts) if hz_conc_parts else "无"
                hz_companies_over_2_list = hz_company_counts[hz_company_counts >= 2].index.tolist()
                hz_companies_over_2 = len(hz_companies_over_2_list)
                hz_overlap = len(set(hz_companies_over_2_list) & set(critical_companies))
                hz_non_overlap = hz_companies_over_2 - hz_overlap

                hazard_results.append({
                    '行业': industry,
                    '标准致害源': hz_row['标准致害源'],
                    '事故数': hz_row['事故数'],
                    '事故数占比': f"{hz_row['事故数'] / global_total_accidents:.2%}" if global_total_accidents > 0 else "0.00%",
                    '企业家数': hz_row['企业家数'],
                    '基金总支出': hz_row['基金总支出'],
                    '基金支出占比': f"{hz_row['基金总支出'] / global_total_fund:.2%}" if global_total_fund > 0 else "0.00%",
                    '异常来源': '、'.join(abnormal_source) if abnormal_source else '',
                    '企业集中统计': hz_conc_str,
                    '企业集中统计汇总(≥2起)': hz_companies_over_2,
                    '重中之重企业重合家数': hz_overlap,
                    '不重合家数': hz_non_overlap
                })

                # ========== 行业→标准致害源→标准工种关联（每个行业标准致害源取前10工种）==========
                if '标准工种' in df_ind.columns:
                    df_hz = df_ind[df_ind['标准致害源'] == hz_row['标准致害源']]
                    job_stats = df_hz.groupby('标准工种').agg({
                        '工作单位': ['count', 'nunique'],
                        '基金总支出': 'sum'
                    }).reset_index()
                    job_stats.columns = ['标准工种', '事故数', '企业家数', '基金总支出']
                    job_stats = job_stats.nlargest(10, '事故数')

                    for _, job_row in job_stats.iterrows():
                        # 计算该行业+致害源+工种的企业集中统计
                        df_hzj = df_hz[df_hz['标准工种'] == job_row['标准工种']]
                        hzj_company_counts = df_hzj.groupby('工作单位').size()
                        hzj_injury_counts = hzj_company_counts.value_counts().sort_index(ascending=False)
                        hzj_conc_parts = [f"{int(c)}起:{n}家" for c, n in hzj_injury_counts.items()]
                        hzj_conc_str = "、".join(hzj_conc_parts) if hzj_conc_parts else "无"
                        hzj_companies_over_2_list = hzj_company_counts[hzj_company_counts >= 2].index.tolist()
                        hzj_companies_over_2 = len(hzj_companies_over_2_list)
                        hzj_overlap = len(set(hzj_companies_over_2_list) & set(critical_companies))
                        hzj_non_overlap = hzj_companies_over_2 - hzj_overlap

                        hazard_job_results.append({
                            '行业': industry,
                            '标准致害源': hz_row['标准致害源'],
                            '标准工种': job_row['标准工种'],
                            '事故数': job_row['事故数'],
                            '事故数占比': f"{job_row['事故数'] / global_total_accidents:.2%}" if global_total_accidents > 0 else "0.00%",
                            '企业家数': job_row['企业家数'],
                            '基金总支出': job_row['基金总支出'],
                            '基金支出占比': f"{job_row['基金总支出'] / global_total_fund:.2%}" if global_total_fund > 0 else "0.00%",
                            '企业集中统计': hzj_conc_str,
                            '企业集中统计汇总(≥2起)': hzj_companies_over_2,
                            '重中之重企业重合家数': hzj_overlap,
                            '不重合家数': hzj_non_overlap
                        })

    result_df = pd.DataFrame(results)
    injury_type_df = pd.DataFrame(injury_type_results)
    injury_type_job_df = pd.DataFrame(injury_type_job_results)
    hazard_df = pd.DataFrame(hazard_results)
    hazard_job_df = pd.DataFrame(hazard_job_results)

    return result_df, injury_type_df, injury_type_job_df, hazard_df, hazard_job_df


def deep_association_analysis(df_subset, dimension_col, abnormal_items, critical_companies=None,
                              global_total_accidents=None, global_total_fund=None):
    """
    深度关联分析：对异常项进行维度-行业关联分析
    新增：基金总支出、基金总支出占比、企业集中统计、重中之重企业匹配
    修改：使用全市总数计算占比
    """
    if df_subset.empty or not abnormal_items:
        return pd.DataFrame()

    if critical_companies is None:
        critical_companies = []

    results = []

    for item_value in abnormal_items:
        # 筛选该维度值的数据
        df_item = df_subset[df_subset[dimension_col] == item_value]

        if df_item.empty:
            continue

        # 找出前5高发行业
        top5_industries = df_item['行业'].value_counts().head(5).index.tolist()

        for industry in top5_industries:
            df_ind = df_item[df_item['行业'] == industry]

            accident_count = len(df_ind)
            company_count = df_ind['工作单位'].nunique()
            fund_sum = df_ind['基金总支出'].sum() if '基金总支出' in df_ind.columns else 0

            # 计算占比（使用全市总数）
            if global_total_accidents is not None and global_total_accidents > 0:
                accident_ratio_str = f"{accident_count / global_total_accidents:.2%}"
            else:
                # 兼容旧逻辑：使用维度值内的总数
                total_accidents_in_item = len(df_item)
                accident_ratio_str = f"{accident_count / total_accidents_in_item:.2%}" if total_accidents_in_item > 0 else "0.00%"

            total_companies_in_industry = df_subset[df_subset['行业'] == industry]['工作单位'].nunique()

            if global_total_fund is not None and global_total_fund > 0:
                fund_ratio_str = f"{fund_sum / global_total_fund:.2%}"
            else:
                # 兼容旧逻辑：使用维度值内的总数
                total_fund_in_item = df_item['基金总支出'].sum() if '基金总支出' in df_item.columns else 0
                fund_ratio_str = f"{fund_sum / total_fund_in_item:.2%}" if total_fund_in_item > 0 else "0.00%"

            # 企业集中统计（动态展示有多少情况就展示多少，包含1起）
            company_accident_counts = df_ind.groupby('工作单位').size()
            injury_counts = company_accident_counts.value_counts().sort_index(ascending=False)
            concentration_parts = []
            for count, num_companies in injury_counts.items():
                concentration_parts.append(f"{int(count)}起:{num_companies}家")
            concentration_str = "、".join(concentration_parts) if concentration_parts else "无"

            # 企业集中统计汇总（只统计≥2起的企业数，排除偶发因素）
            companies_over_2_list = company_accident_counts[company_accident_counts >= 2].index.tolist()
            companies_over_2 = len(companies_over_2_list)

            # 重中之重企业匹配（仅伤害类型分析时使用）
            if dimension_col == '伤害类型' and critical_companies:
                overlap_count = len(set(companies_over_2_list) & set(critical_companies))
                non_overlap_count = companies_over_2 - overlap_count
            else:
                overlap_count = None
                non_overlap_count = None

            row = {
                dimension_col: item_value,
                '行业': industry,
                '事故数': accident_count,
                '事故数占比': accident_ratio_str,
                '企业家数': company_count,
                '企业家数占比': f"{company_count / total_companies_in_industry:.2%}" if total_companies_in_industry > 0 else "0.00%",
                '基金总支出': fund_sum,
                '基金总支出占比': fund_ratio_str,
                '企业集中统计': concentration_str,
                '企业集中统计汇总(≥2起)': companies_over_2
            }

            # 添加重中之重企业匹配列（仅伤害类型分析）
            if dimension_col == '伤害类型' and critical_companies:
                row['重中之重企业重合家数'] = overlap_count
                row['不重合家数'] = non_overlap_count

            results.append(row)

    result_df = pd.DataFrame(results)
    return result_df


# ==========================================
# 伤害表现三维度分析函数
# ==========================================

def analyze_injury_manifestation_3d(df_subset, years, critical_companies=None):
    """
    伤害表现三维度分析：
    1. 伤害表现聚类（能善后的伤害表现 vs 其他伤害表现）
    2. 行业聚类（每个伤害表现只展示前5的行业）
    3. 企业聚类（每个伤害表现一行，汇总企业集中统计）
    4. 死亡细分分析（新增）：区分生产性死亡、厂外车辆伤害死亡、突发疾病死亡
    """
    if df_subset.empty or '伤害表现' not in df_subset.columns:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    # 能善后的伤害表现
    recoverable_types = ['骨折', '离断伤', '颅脑损伤', '烧灼烫伤', '眼损伤', '中毒', '休克', '电击伤']

    # 计算全局总量
    total_accidents = len(df_subset)
    total_fund = df_subset['基金总支出'].sum() if '基金总支出' in df_subset.columns else 0
    total_companies = df_subset['工作单位'].nunique()

    # 辅助函数：判断是否为能善后的伤害表现
    def is_recoverable_type(manifestation):
        return any(rt in str(manifestation) for rt in recoverable_types)

    # ========== 维度1：伤害表现聚类 ==========
    manifestation_results = []
    for manifestation in df_subset['伤害表现'].unique():
        df_man = df_subset[df_subset['伤害表现'] == manifestation]

        # 判断类型
        type_label = '能善后的伤害表现' if is_recoverable_type(manifestation) else '其他伤害表现'

        company_count = df_man['工作单位'].nunique()
        accident_count = len(df_man)
        fund_sum = df_man['基金总支出'].sum() if '基金总支出' in df_man.columns else 0

        # 参保人数
        unique_company_years = df_man.drop_duplicates(subset=['工作单位', '年份'])
        insured_count = unique_company_years['参保人数'].sum() if '参保人数' in unique_company_years.columns else 0

        row = {
            '类型': type_label,
            '伤害表现': manifestation,
            '企业家数': company_count
        }
        # 动态添加年份
        for year in years:
            row[f'{year}年'] = len(df_man[df_man['年份'] == year])
        row.update({
            '总计': accident_count,
            '事故数占比': f"{accident_count / total_accidents:.2%}" if total_accidents > 0 else "0.00%",
            '参保人数': insured_count,
            '事故率': f"{accident_count / insured_count:.2%}" if insured_count > 0 else "0.00%",
            '基金总支出': fund_sum,
            '基金总支出占比': f"{fund_sum / total_fund:.2%}" if total_fund > 0 else "0.00%"
        })
        manifestation_results.append(row)

    df_manifestation = pd.DataFrame(manifestation_results)
    if not df_manifestation.empty:
        # 按类型排序：能善后的在前面，然后按总计降序
        type_order = {'能善后的伤害表现': 0, '其他伤害表现': 1}
        df_manifestation['_type_order'] = df_manifestation['类型'].map(type_order)
        df_manifestation = df_manifestation.sort_values(['_type_order', '总计'], ascending=[True, False])
        df_manifestation = df_manifestation.drop(columns=['_type_order'])

    # ========== 维度2：行业聚类（每个伤害表现只展示前5的行业）==========
    industry_results = []
    for manifestation in df_subset['伤害表现'].unique():
        df_man = df_subset[df_subset['伤害表现'] == manifestation]
        type_label = '能善后的伤害表现' if is_recoverable_type(manifestation) else '其他伤害表现'

        total_accidents_in_man = len(df_man)
        total_fund_in_man = df_man['基金总支出'].sum() if '基金总支出' in df_man.columns else 0

        # 按行业统计事故数，取前5
        industry_accident_counts = df_man.groupby('行业').size().sort_values(ascending=False)
        top5_industries = industry_accident_counts.head(5).index.tolist()

        for industry in top5_industries:
            df_ind = df_man[df_man['行业'] == industry]
            accident_count = len(df_ind)
            company_count = df_ind['工作单位'].nunique()
            fund_sum = df_ind['基金总支出'].sum() if '基金总支出' in df_ind.columns else 0

            total_companies_in_industry = df_subset[df_subset['行业'] == industry]['工作单位'].nunique()

            # 企业集中统计
            company_accident_counts = df_ind.groupby('工作单位').size()
            injury_counts = company_accident_counts.value_counts().sort_index(ascending=False)
            concentration_parts = [f"{int(c)}起:{n}家" for c, n in injury_counts.items()]
            concentration_str = "、".join(concentration_parts) if concentration_parts else "无"
            companies_over_6 = len(company_accident_counts[company_accident_counts >= 6])

            industry_results.append({
                '类型': type_label,
                '伤害表现': manifestation,
                '行业': industry,
                '事故数': accident_count,
                '事故数占比': f"{accident_count / total_accidents_in_man:.2%}" if total_accidents_in_man > 0 else "0.00%",
                '企业家数': company_count,
                '企业家数占比': f"{company_count / total_companies_in_industry:.2%}" if total_companies_in_industry > 0 else "0.00%",
                '基金总支出': fund_sum,
                '基金总支出占比': f"{fund_sum / total_fund_in_man:.2%}" if total_fund_in_man > 0 else "0.00%",
                '企业集中统计': concentration_str,
                '企业集中统计汇总(≥6起)': companies_over_6
            })

    df_industry = pd.DataFrame(industry_results)
    if not df_industry.empty:
        # 按类型排序：能善后的在前面
        type_order = {'能善后的伤害表现': 0, '其他伤害表现': 1}
        df_industry['_type_order'] = df_industry['类型'].map(type_order)
        df_industry = df_industry.sort_values(['_type_order', '伤害表现', '事故数'], ascending=[True, True, False])
        df_industry = df_industry.drop(columns=['_type_order'])

    # ========== 维度3：企业聚类（每个伤害表现一行，汇总企业集中统计）==========
    enterprise_results = []
    for manifestation in df_subset['伤害表现'].unique():
        df_man = df_subset[df_subset['伤害表现'] == manifestation]
        type_label = '能善后的伤害表现' if is_recoverable_type(manifestation) else '其他伤害表现'

        total_accidents_in_man = len(df_man)
        total_fund_in_man = df_man['基金总支出'].sum() if '基金总支出' in df_man.columns else 0
        company_count_in_man = df_man['工作单位'].nunique()

        # 按企业工伤数分组统计
        company_accident_counts = df_man.groupby('工作单位').size()
        injury_counts = company_accident_counts.value_counts().sort_index(ascending=False)

        # 生成企业集中统计字符串（如：37起:1家、20起:1家、...）
        concentration_parts = [f"{int(c)}起:{n}家" for c, n in injury_counts.items()]
        concentration_str = "、".join(concentration_parts) if concentration_parts else "无"

        # 统计≥6起的企业数
        companies_over_6 = len(company_accident_counts[company_accident_counts >= 6])

        enterprise_results.append({
            '类型': type_label,
            '伤害表现': manifestation,
            '企业集中统计': concentration_str,
            '事故数': total_accidents_in_man,
            '事故数占比': f"{total_accidents_in_man / total_accidents:.2%}" if total_accidents > 0 else "0.00%",
            '企业家数': company_count_in_man,
            '企业家数占比': f"{company_count_in_man / total_companies:.2%}" if total_companies > 0 else "0.00%",
            '基金总支出': total_fund_in_man,
            '基金总支出占比': f"{total_fund_in_man / total_fund:.2%}" if total_fund > 0 else "0.00%",
            '企业集中统计汇总(≥6起)': companies_over_6
        })

    df_enterprise = pd.DataFrame(enterprise_results)
    if not df_enterprise.empty:
        # 按类型排序：能善后的在前面，然后按事故数降序
        type_order = {'能善后的伤害表现': 0, '其他伤害表现': 1}
        df_enterprise['_type_order'] = df_enterprise['类型'].map(type_order)
        df_enterprise = df_enterprise.sort_values(['_type_order', '事故数'], ascending=[True, False])
        df_enterprise = df_enterprise.drop(columns=['_type_order'])

    # ========== 维度4：死亡细分分析（新增）==========
    death_analysis_results = []

    # 筛选死亡案例
    if '伤害表现' in df_subset.columns and '伤害类型' in df_subset.columns:
        df_death = df_subset[df_subset['伤害表现'].str.contains('死亡', na=False, regex=False)]

        if not df_death.empty:
            print(f"  发现死亡案例 {len(df_death)} 起，开始细分分析...")

            # 定义死亡类型分类规则
            def classify_death_type(row):
                injury_type = str(row.get('伤害类型', ''))
                if '厂外车辆伤害' in injury_type:
                    return '厂外车辆伤害死亡'
                elif '突发疾病' in injury_type:
                    return '突发疾病死亡'
                else:
                    return '生产性死亡'

            # 为每个死亡案例分类
            df_death_copy = df_death.copy()
            df_death_copy['死亡类型'] = df_death_copy.apply(classify_death_type, axis=1)

            # 按死亡类型和行业统计
            death_type_industry_stats = df_death_copy.groupby(['死亡类型', '行业']).agg({
                '工作单位': ['count', 'nunique'],
                '基金总支出': 'sum'
            }).reset_index()
            death_type_industry_stats.columns = ['死亡类型', '行业', '死亡人数', '涉及企业数', '基金总支出']

            # 计算各死亡类型的总数（用于占比计算）
            death_type_totals = df_death_copy.groupby('死亡类型').size()

            # 为每个死亡类型生成行业分布
            for death_type in ['生产性死亡', '厂外车辆伤害死亡', '突发疾病死亡']:
                df_type = df_death_copy[df_death_copy['死亡类型'] == death_type]

                if df_type.empty:
                    continue

                type_total = len(df_type)
                type_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0
                type_companies = df_type['工作单位'].nunique()

                # 按行业统计该死亡类型
                industry_stats = df_type.groupby('行业').agg({
                    '工作单位': ['count', 'nunique'],
                    '基金总支出': 'sum'
                }).reset_index()
                industry_stats.columns = ['行业', '死亡人数', '涉及企业数', '基金总支出']
                industry_stats = industry_stats.sort_values('死亡人数', ascending=False)

                # 取前5个行业
                top5_industries = industry_stats.head(5)

                for _, ind_row in top5_industries.iterrows():
                    industry = ind_row['行业']
                    deaths = ind_row['死亡人数']
                    companies = ind_row['涉及企业数']
                    fund = ind_row['基金总支出']

                    # 计算该行业在该死亡类型中的占比
                    death_ratio = deaths / type_total if type_total > 0 else 0
                    fund_ratio = fund / type_fund if type_fund > 0 else 0

                    # 计算该行业在全部死亡中的占比
                    total_deaths = len(df_death)
                    total_death_fund = df_death['基金总支出'].sum() if '基金总支出' in df_death.columns else 0
                    global_death_ratio = deaths / total_deaths if total_deaths > 0 else 0
                    global_fund_ratio = fund / total_death_fund if total_death_fund > 0 else 0

                    # 计算企业集中统计（该死亡类型+该行业）
                    df_type_industry = df_type[df_type['行业'] == industry]
                    company_death_counts = df_type_industry.groupby('工作单位').size()
                    death_counts = company_death_counts.value_counts().sort_index(ascending=False)
                    concentration_parts = [f"{int(c)}起:{n}家" for c, n in death_counts.items()]
                    concentration_str = "、".join(concentration_parts) if concentration_parts else "无"

                    # 统计高发致害源（前3）
                    top3_hazards = ""
                    if '标准致害源' in df_type_industry.columns:
                        hazard_counts = df_type_industry['标准致害源'].value_counts().head(3)
                        top3_hazards = "、".join([f"{h}({c}起)" for h, c in hazard_counts.items()])

                    # 统计二级场所（前3）
                    top3_locations = ""
                    if '二级场所' in df_type_industry.columns:
                        location_counts = df_type_industry['二级场所'].value_counts().head(3)
                        top3_locations = "、".join([f"{loc}({c}起)" for loc, c in location_counts.items()])

                    # 统计标准作业（前3）
                    top3_operations = ""
                    if '标准作业' in df_type_industry.columns:
                        operation_counts = df_type_industry['标准作业'].value_counts().head(3)
                        top3_operations = "、".join([f"{op}({c}起)" for op, c in operation_counts.items()])

                    death_analysis_results.append({
                        '死亡类型': death_type,
                        '行业': industry,
                        '死亡人数': deaths,
                        '类型内占比': f"{death_ratio:.2%}",
                        '全部死亡占比': f"{global_death_ratio:.2%}",
                        '涉及企业数': companies,
                        '企业集中统计': concentration_str,
                        '基金总支出': fund,
                        '类型内基金占比': f"{fund_ratio:.2%}",
                        '全部死亡基金占比': f"{global_fund_ratio:.2%}",
                        '高发致害源': top3_hazards,
                        '二级场所': top3_locations,
                        '标准作业': top3_operations
                    })

            # 添加汇总行
            total_deaths = len(df_death)
            total_death_fund = df_death['基金总支出'].sum() if '基金总支出' in df_death.columns else 0
            total_death_companies = df_death['工作单位'].nunique()

            # 各类型汇总
            for death_type in ['生产性死亡', '厂外车辆伤害死亡', '突发疾病死亡']:
                df_type = df_death_copy[df_death_copy['死亡类型'] == death_type]
                if not df_type.empty:
                    type_deaths = len(df_type)
                    type_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0
                    type_companies = df_type['工作单位'].nunique()

                    # 计算该类型的企业集中统计
                    company_death_counts = df_type.groupby('工作单位').size()
                    death_counts = company_death_counts.value_counts().sort_index(ascending=False)
                    concentration_parts = [f"{int(c)}起:{n}家" for c, n in death_counts.items()]
                    concentration_str = "、".join(concentration_parts) if concentration_parts else "无"

                    # 统计高发致害源（前3）
                    top3_hazards = ""
                    if '标准致害源' in df_type.columns:
                        hazard_counts = df_type['标准致害源'].value_counts().head(3)
                        top3_hazards = "、".join([f"{h}({c}起)" for h, c in hazard_counts.items()])

                    # 统计二级场所（前3）
                    top3_locations = ""
                    if '二级场所' in df_type.columns:
                        location_counts = df_type['二级场所'].value_counts().head(3)
                        top3_locations = "、".join([f"{loc}({c}起)" for loc, c in location_counts.items()])

                    # 统计标准作业（前3）
                    top3_operations = ""
                    if '标准作业' in df_type.columns:
                        operation_counts = df_type['标准作业'].value_counts().head(3)
                        top3_operations = "、".join([f"{op}({c}起)" for op, c in operation_counts.items()])

                    death_analysis_results.append({
                        '死亡类型': f"{death_type}(汇总)",
                        '行业': '全部行业',
                        '死亡人数': type_deaths,
                        '类型内占比': '100.00%',
                        '全部死亡占比': f"{type_deaths / total_deaths:.2%}" if total_deaths > 0 else "0.00%",
                        '涉及企业数': type_companies,
                        '企业集中统计': concentration_str,
                        '基金总支出': type_fund,
                        '类型内基金占比': '100.00%',
                        '全部死亡基金占比': f"{type_fund / total_death_fund:.2%}" if total_death_fund > 0 else "0.00%",
                        '高发致害源': top3_hazards,
                        '二级场所': top3_locations,
                        '标准作业': top3_operations
                    })

            # 总汇总
            # 计算全部死亡的企业集中统计
            company_death_counts_all = df_death.groupby('工作单位').size()
            death_counts_all = company_death_counts_all.value_counts().sort_index(ascending=False)
            concentration_parts_all = [f"{int(c)}起:{n}家" for c, n in death_counts_all.items()]
            concentration_str_all = "、".join(concentration_parts_all) if concentration_parts_all else "无"

            # 统计全部死亡的高发致害源（前3）
            top3_hazards_all = ""
            if '标准致害源' in df_death.columns:
                hazard_counts_all = df_death['标准致害源'].value_counts().head(3)
                top3_hazards_all = "、".join([f"{h}({c}起)" for h, c in hazard_counts_all.items()])

            # 统计全部死亡的二级场所（前3）
            top3_locations_all = ""
            if '二级场所' in df_death.columns:
                location_counts_all = df_death['二级场所'].value_counts().head(3)
                top3_locations_all = "、".join([f"{loc}({c}起)" for loc, c in location_counts_all.items()])

            # 统计全部死亡的标准作业（前3）
            top3_operations_all = ""
            if '标准作业' in df_death.columns:
                operation_counts_all = df_death['标准作业'].value_counts().head(3)
                top3_operations_all = "、".join([f"{op}({c}起)" for op, c in operation_counts_all.items()])

            death_analysis_results.append({
                '死亡类型': '全部死亡(总汇总)',
                '行业': '全部行业',
                '死亡人数': total_deaths,
                '类型内占比': '100.00%',
                '全部死亡占比': '100.00%',
                '涉及企业数': total_death_companies,
                '企业集中统计': concentration_str_all,
                '基金总支出': total_death_fund,
                '类型内基金占比': '100.00%',
                '全部死亡基金占比': '100.00%',
                '高发致害源': top3_hazards_all,
                '二级场所': top3_locations_all,
                '标准作业': top3_operations_all
            })

    df_death_analysis = pd.DataFrame(death_analysis_results)

    return df_manifestation, df_industry, df_enterprise, df_death_analysis


# ==========================================
# 第五部分：维度-行业关联分析函数
# ==========================================

def analyze_dimension_industry_association(df_subset, dimension_col):
    """
    生成维度-行业关联分析表
    逻辑：锁定总计前20的维度值，每个维度值找前5高发行业
    事故数占比 = 该行事故数 / 该维度值的总事故数
    """
    if dimension_col not in df_subset.columns or '行业' not in df_subset.columns:
        return pd.DataFrame()

    # 1. 找出该维度总计前20的值
    top20_dims = df_subset[dimension_col].value_counts().head(20).index.tolist()

    results = []

    for dim_value in top20_dims:
        # 筛选该维度值的数据
        df_dim = df_subset[df_subset[dimension_col] == dim_value]

        # 该维度值的总事故数（用于计算事故数占比）
        total_accidents_in_dim = len(df_dim)

        # 找出前5高发行业
        top5_industries = df_dim['行业'].value_counts().head(5).index.tolist()

        for industry in top5_industries:
            df_ind = df_dim[df_dim['行业'] == industry]

            accident_count = len(df_ind)
            company_count = df_ind['工作单位'].nunique()

            # 计算该维度值下所有企业数（用于企业家数占比）
            total_companies_in_dim = df_dim['工作单位'].nunique()

            row = {
                dimension_col: dim_value,
                '行业': industry,
                '事故数': accident_count,
                '事故数占比': f"{accident_count / total_accidents_in_dim:.2%}" if total_accidents_in_dim > 0 else "0.00%",
                '企业家数': company_count,
                '企业家数占比': f"{company_count / total_companies_in_dim:.2%}" if total_companies_in_dim > 0 else "0.00%"
            }
            results.append(row)

    result_df = pd.DataFrame(results)
    return result_df


# ==========================================
# 第五部分：关联分析函数
# ==========================================

def run_association_analysis(df_analysis, years):
    print("\n" + "=" * 40)
    print("启动 关联分析 (行业 -> 岗位 -> 细节)")
    print("=" * 40)

    # 检查必要列
    required_cols = ['行业', '标准工种', '伤害类型', '标准致害源', '伤害表现', '年份']
    missing_cols = [c for c in required_cols if c not in df_analysis.columns]
    if missing_cols:
        print(f"错误: 数据缺失以下关联分析所需的列: {missing_cols}")
        return {}

    # 0. 计算全局总量 (作为占比的分母)
    global_total_accidents = len(df_analysis)
    global_total_fund = df_analysis['基金总支出'].sum() if '基金总支出' in df_analysis.columns else 0
    print(f"  -> 全局总事故数: {global_total_accidents}, 全局总基金支出: {global_total_fund}")

    # 1. 找出排名前2的行业
    top_industries = df_analysis['行业'].value_counts().head(2).index.tolist()
    print(f"锁定前2高发行业: {top_industries}")

    results_injury_type = []  # 存储表1数据
    results_hazard_source = []  # 存储表2数据
    results_manifestation = []  # 存储表3数据

    for industry in top_industries:
        # 筛选该行业数据
        df_ind = df_analysis[df_analysis['行业'] == industry]

        # 2. 找出该行业排名前5的标准工种
        top_jobs = df_ind['标准工种'].value_counts().head(5).index.tolist()

        for job in top_jobs:
            # 筛选该岗位数据
            df_job = df_ind[df_ind['标准工种'] == job]

            # --- 关联分析 A: 伤害类型 (Top 5) ---
            top_types = df_job['伤害类型'].value_counts().head(5).index.tolist()
            for t_type in top_types:
                df_type = df_job[df_job['伤害类型'] == t_type]
                counts = df_type['年份'].value_counts()

                # 计算新指标
                current_count = len(df_type)
                current_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0

                # 参保人数 (去重计算)
                unique_company_years = df_type.drop_duplicates(subset=['工作单位', '年份'])
                insured_count = unique_company_years[
                    '参保人数'].sum() if '参保人数' in unique_company_years.columns else 0

                # 企业家数（占比分母为该行业总企业数）
                company_count = df_type['工作单位'].nunique()
                total_companies_in_industry = df_ind['工作单位'].nunique()

                row = {
                    '行业': industry,
                    '标准工种': job,
                    '伤害类型': t_type,
                }
                # 动态添加年份数据
                for year in years:
                    row[str(year)] = counts.get(year, 0)

                row.update({
                    '总计': current_count,
                    '事故数占比': f"{current_count / global_total_accidents:.2%}" if global_total_accidents > 0 else "0.00%",
                    '企业家数': company_count,
                    '企业家数占比': f"{company_count / total_companies_in_industry:.2%}" if total_companies_in_industry > 0 else "0.00%",
                    '参保人数': insured_count,
                    '事故率': f"{current_count / insured_count:.2%}" if insured_count > 0 else "0.00%",
                    '基金总支出': current_fund,
                    '基金总支出占比': f"{current_fund / global_total_fund:.2%}" if global_total_fund > 0 else "0.00%"
                })
                results_injury_type.append(row)

            # --- 关联分析 B: 标准致害源 (Top 5) ---
            top_hazards = df_job['标准致害源'].value_counts().head(5).index.tolist()
            for hazard in top_hazards:
                df_hazard = df_job[df_job['标准致害源'] == hazard]
                counts = df_hazard['年份'].value_counts()

                # 计算新指标
                current_count = len(df_hazard)
                current_fund = df_hazard['基金总支出'].sum() if '基金总支出' in df_hazard.columns else 0

                unique_company_years = df_hazard.drop_duplicates(subset=['工作单位', '年份'])
                insured_count = unique_company_years[
                    '参保人数'].sum() if '参保人数' in unique_company_years.columns else 0

                # 企业家数（占比分母为该行业总企业数）
                company_count = df_hazard['工作单位'].nunique()
                total_companies_in_industry = df_ind['工作单位'].nunique()

                row = {
                    '行业': industry,
                    '标准工种': job,
                    '标准致害源': hazard,
                }
                # 动态添加年份数据
                for year in years:
                    row[str(year)] = counts.get(year, 0)

                row.update({
                    '总计': current_count,
                    '事故数占比': f"{current_count / global_total_accidents:.2%}" if global_total_accidents > 0 else "0.00%",
                    '企业家数': company_count,
                    '企业家数占比': f"{company_count / total_companies_in_industry:.2%}" if total_companies_in_industry > 0 else "0.00%",
                    '参保人数': insured_count,
                    '事故率': f"{current_count / insured_count:.2%}" if insured_count > 0 else "0.00%",
                    '基金总支出': current_fund,
                    '基金总支出占比': f"{current_fund / global_total_fund:.2%}" if global_total_fund > 0 else "0.00%"
                })
                results_hazard_source.append(row)

            # --- 关联分析 C: 事故类型 + 伤害表现 (Top 5 组合) ---
            combo_counts = df_job.groupby(['伤害类型', '伤害表现']).size().nlargest(5)

            for (t_type, manifestation), count in combo_counts.items():
                df_combo = df_job[(df_job['伤害类型'] == t_type) & (df_job['伤害表现'] == manifestation)]
                year_counts = df_combo['年份'].value_counts()

                # 计算新指标
                current_count = len(df_combo)  # 实际上等于 count
                current_fund = df_combo['基金总支出'].sum() if '基金总支出' in df_combo.columns else 0

                unique_company_years = df_combo.drop_duplicates(subset=['工作单位', '年份'])
                insured_count = unique_company_years[
                    '参保人数'].sum() if '参保人数' in unique_company_years.columns else 0

                # 企业家数（占比分母为该行业总企业数）
                company_count = df_combo['工作单位'].nunique()
                total_companies_in_industry = df_ind['工作单位'].nunique()

                row = {
                    '行业': industry,
                    '标准工种': job,
                    '事故类型': t_type,
                    '伤害表现': manifestation,
                }
                # 动态添加年份数据
                for year in years:
                    row[str(year)] = year_counts.get(year, 0)

                row.update({
                    '总计': current_count,
                    '事故数占比': f"{current_count / global_total_accidents:.2%}" if global_total_accidents > 0 else "0.00%",
                    '企业家数': company_count,
                    '企业家数占比': f"{company_count / total_companies_in_industry:.2%}" if total_companies_in_industry > 0 else "0.00%",
                    '参保人数': insured_count,
                    '事故率': f"{current_count / insured_count:.2%}" if insured_count > 0 else "0.00%",
                    '基金总支出': current_fund,
                    '基金总支出占比': f"{current_fund / global_total_fund:.2%}" if global_total_fund > 0 else "0.00%"
                })
                results_manifestation.append(row)

    # 3. 转换为DataFrame并导出
    df_res1 = pd.DataFrame(results_injury_type)
    df_res2 = pd.DataFrame(results_hazard_source)
    df_res3 = pd.DataFrame(results_manifestation)

    # 动态生成列顺序
    year_cols = [str(y) for y in years]
    cols1 = ['行业', '标准工种', '伤害类型'] + year_cols + ['总计', '事故数占比', '企业家数', '企业家数占比',
                                                            '参保人数', '事故率', '基金总支出', '基金总支出占比']
    cols2 = ['行业', '标准工种', '标准致害源'] + year_cols + ['总计', '事故数占比', '企业家数', '企业家数占比',
                                                              '参保人数', '事故率', '基金总支出', '基金总支出占比']
    cols3 = ['行业', '标准工种', '事故类型', '伤害表现'] + year_cols + ['总计', '事故数占比', '企业家数',
                                                                        '企业家数占比',
                                                                        '参保人数', '事故率', '基金总支出',
                                                                        '基金总支出占比']

    if not df_res1.empty: df_res1 = df_res1[cols1]
    if not df_res2.empty: df_res2 = df_res2[cols2]
    if not df_res3.empty: df_res3 = df_res3[cols3]

    print("关联分析完成！")

    # 返回结果字典
    return {
        '岗位-伤害类型关联': df_res1,
        '岗位-致害源关联': df_res2,
        '岗位-伤害表现关联': df_res3
    }


# ==========================================
# 第六部分：工伤数量上升型企业分析（新增）
# ==========================================

def run_rising_enterprise_analysis(df, start_year, end_year):
    """
    工伤数量上升型企业分析
    逻辑：截止年份工伤数相比开始年份增长的企业
    """
    print("\n" + "=" * 40)
    print(f"启动 工伤数量上升型企业分析（{start_year}年 vs {end_year}年）")
    print("=" * 40)

    # 分别统计开始年份和截止年份各企业工伤数
    df_start = df[df['年份'] == start_year]
    df_end = df[df['年份'] == end_year]

    count_start = df_start.groupby('工作单位').size().to_frame(f'{start_year}年工伤数')
    count_end = df_end.groupby('工作单位').size().to_frame(f'{end_year}年工伤数')

    # 合并
    merged = count_end.join(count_start, how='left').fillna(0)
    merged[f'{start_year}年工伤数'] = merged[f'{start_year}年工伤数'].astype(int)

    # 筛选上升的企业（增长数≥2）
    merged['增长数'] = merged[f'{end_year}年工伤数'] - merged[f'{start_year}年工伤数']
    rising = merged[merged['增长数'] >= 2].copy()

    if rising.empty:
        print(f"未发现工伤数量上升的企业（增长数≥2）。")
        return pd.DataFrame()

    # 添加行业信息
    company_industry = df.drop_duplicates('工作单位')[['工作单位', '行业']].set_index('工作单位')
    rising = rising.join(company_industry, how='left')

    rising = rising.reset_index()
    rising = rising.sort_values(by='增长数', ascending=False)

    print(f"发现 {len(rising)} 家工伤数量上升的企业（{end_year}年相比{start_year}年，增长数≥2）。")

    # 导出
    try:
        with pd.ExcelWriter(rising_enterprise_output_path, engine='openpyxl') as writer:
            rising.to_excel(writer, sheet_name='上升型企业名单', index=False)
            # 应用格式化
            format_all_sheets_center_align(writer)
        print(f"上升型企业名单已保存至: {rising_enterprise_output_path}")
    except Exception as e:
        print(f"导出失败: {e}")

    return rising


# ==========================================
# 第七部分：新发工伤企业分析
# ==========================================

def run_new_enterprise_analysis(df, start_year, end_year):
    """
    新发工伤企业分析逻辑：
    1. 之前年份没有工伤记录且当年工伤数大于等于2起的企业；
    2. 之前年份没有工亡记录且当年工亡数大于等于1起的企业；
    3. 之前年份没有职业病记录且当年职业病数大于等于1起的企业。
    """
    print("\n" + "=" * 40)
    print(f"启动 新发工伤企业分析 ({start_year}年为基期，分析{start_year + 1}-{end_year}年)")
    print("=" * 40)

    # 确保有伤害表现和伤害类型列
    if '伤害表现' not in df.columns or '伤害类型' not in df.columns:
        print("错误: 缺少 '伤害表现' 或 '伤害类型' 列，无法进行新发企业分析。")
        return

    # 分析年份（从开始年份的下一年到截止年份）
    analysis_years = list(range(start_year + 1, end_year + 1))

    # 存储结果列表
    all_new_companies_list = []  # 用于存储名单
    all_accidents_of_new_companies = pd.DataFrame()  # 用于存储这些企业的事故详情，做后续统计

    for year in analysis_years:
        print(f"正在分析 {year} 年的新发企业...")

        # 1. 切分历史数据 (Previous Years) 和 当年数据 (Current Year)
        prev_df = df[df['年份'] < year]
        curr_df = df[df['年份'] == year]

        if curr_df.empty:
            print(f"  -> {year} 年无数据，跳过。")
            continue

        # 2. 准备历史库 (Set用于快速查找)
        # 历史上有过工伤的企业
        history_any = set(prev_df['工作单位'].dropna().unique())
        # 历史上有过工亡的企业 (伤害表现 含 '工亡')
        history_death = set(
            prev_df[prev_df['伤害表现'].str.contains('工亡', na=False, regex=False)]['工作单位'].dropna().unique())
        # 历史上有过职业病的企业 (伤害类型 含 '职业病')
        history_occ = set(
            prev_df[prev_df['伤害类型'].str.contains('职业病', na=False, regex=False)]['工作单位'].dropna().unique())

        # 3. 准备当年统计
        # 当年各企业工伤总数
        curr_counts = curr_df.groupby('工作单位').size()
        # 当年各企业工亡数
        curr_death_counts = curr_df[curr_df['伤害表现'].str.contains('工亡', na=False, regex=False)].groupby(
            '工作单位').size()
        # 当年各企业职业病数
        curr_occ_counts = curr_df[curr_df['伤害类型'].str.contains('职业病', na=False, regex=False)].groupby(
            '工作单位').size()

        # 4. 筛选符合规则的企业
        identified_companies = {}  # Key: Company, Value: List of reasons

        # 规则1: 之前无记录 & 当年 >= 2
        for company, count in curr_counts.items():
            if count >= 2 and company not in history_any:
                if company not in identified_companies: identified_companies[company] = []
                identified_companies[company].append(f"新增突发(工伤{count}起)")

        # 规则2: 之前无工亡 & 当年工亡 >= 1
        for company, count in curr_death_counts.items():
            if count >= 1 and company not in history_death:
                if company not in identified_companies: identified_companies[company] = []
                identified_companies[company].append(f"新增工亡({count}起)")

        # 规则3: 之前无职业病 & 当年职业病 >= 1
        for company, count in curr_occ_counts.items():
            if count >= 1 and company not in history_occ:
                if company not in identified_companies: identified_companies[company] = []
                identified_companies[company].append(f"新增职业病({count}起)")

        # 5. 整合该年的结果
        for company, reasons in identified_companies.items():
            # 获取该企业该年的基本信息 (取第一条记录的行业等信息)
            comp_info = curr_df[curr_df['工作单位'] == company].iloc[0]

            row = {
                '分析年份': year,
                '工作单位': company,
                '认定原因': "; ".join(reasons),
                '所属行业': comp_info.get('行业', '未知'),
                '当年工伤总数': curr_counts.get(company, 0),
                '当年工亡数': curr_death_counts.get(company, 0),
                '当年职业病数': curr_occ_counts.get(company, 0)
            }
            all_new_companies_list.append(row)

        # 6. 提取这些新发企业当年的所有事故记录，用于后续统计
        if identified_companies:
            new_comps = list(identified_companies.keys())
            accidents = curr_df[curr_df['工作单位'].isin(new_comps)].copy()
            accidents['归属新发年份'] = year  # 标记这些事故属于哪一年的新发分析
            all_accidents_of_new_companies = pd.concat([all_accidents_of_new_companies, accidents], ignore_index=True)

        print(f"  -> {year} 年发现 {len(identified_companies)} 家新发工伤企业。")

    # 转换为DataFrame
    df_list = pd.DataFrame(all_new_companies_list)

    if df_list.empty:
        print("未发现符合条件的新发工伤企业。")
        return pd.DataFrame()

    # 7. 生成统计表 (基于 all_accidents_of_new_companies)
    # 统计维度：[所属行业，伤害类型、伤害表现]
    print("正在生成统计报表...")

    # 统计A: 行业分布 (按企业数量统计，还是按事故数？通常新发企业分析看企业数分布，也可以看事故数)
    # 题目隐含 "新发工伤企业名单，后统计..."，这里分别统计。

    # 行业统计 (基于企业名单)
    stat_industry = df_list['所属行业'].value_counts().reset_index()
    stat_industry.columns = ['所属行业', '涉及新发企业数量']

    # 伤害类型统计 (基于事故详情)
    if not all_accidents_of_new_companies.empty:
        stat_injury_type = all_accidents_of_new_companies['伤害类型'].value_counts().reset_index()
        stat_injury_type.columns = ['伤害类型', '相关事故数量']

        stat_manifestation = all_accidents_of_new_companies['伤害表现'].value_counts().reset_index()
        stat_manifestation.columns = ['伤害表现', '相关事故数量']
    else:
        stat_injury_type = pd.DataFrame()
        stat_manifestation = pd.DataFrame()

    # 8. 导出结果
    print(f"准备导出新发企业分析结果到: {new_enterprise_output_path}")
    try:
        with pd.ExcelWriter(new_enterprise_output_path, engine='openpyxl') as writer:
            # Sheet 1: 名单
            df_list.to_excel(writer, sheet_name='新发工伤企业名单', index=False)

            # Sheet 2: 行业统计
            if not stat_industry.empty:
                stat_industry.to_excel(writer, sheet_name='统计_所属行业', index=False)

            # Sheet 3: 伤害类型统计
            if not stat_injury_type.empty:
                stat_injury_type.to_excel(writer, sheet_name='统计_伤害类型', index=False)

            # Sheet 4: 伤害表现统计
            if not stat_manifestation.empty:
                stat_manifestation.to_excel(writer, sheet_name='统计_伤害表现', index=False)

            # 应用格式化
            format_all_sheets_center_align(writer)

        print("新发工伤企业分析导出成功！")

    except Exception as e:
        print(f"导出失败: {e}")

    return df_list


# ==========================================
# 第八部分：重点企业综合分析（新增）
# ==========================================

def run_key_enterprise_analysis(df, top50_df, new_df, rising_df):
    """
    重点企业综合分析（重新设计的选取逻辑）

    选取逻辑：
    1. 加法：重点企业合并去重（前50%企业 + 新发企业 + 上升型企业）
    2. 减法1：排除特定伤害类型
    3. 减法2：行业风险分析，识别高风险和低风险行业
    4. 减法3：去除低风险行业的企业
    5. 减法4：在高风险行业中剔除低风险企业
       - 剔除工伤数连续三年下降超过15%的企业
       - 剔除上年度没有发生事故的企业
    6. 筛选重中之重：综合考虑工伤数(80%)和基金总支出(20%)，超过2倍阈值
    7. 重点治理企业 = 重点企业 - 重中之重企业
    """
    print("\n" + "=" * 40)
    print("启动 重点企业综合分析（新逻辑）")
    print("=" * 40)

    # 获取年份列表
    years = sorted(df['年份'].unique())
    latest_year = years[-1] if years else None

    # ========== 步骤1：加法 - 重点企业合并去重 ==========
    print("\n【步骤1】加法：重点企业合并去重")
    top50_companies = set(top50_df['工作单位'].tolist()) if not top50_df.empty else set()
    new_companies = set(new_df['工作单位'].tolist()) if not new_df.empty else set()
    rising_companies = set(rising_df['工作单位'].tolist()) if not rising_df.empty else set()

    # 合并去重
    all_key_companies = top50_companies | new_companies | rising_companies

    print(f"  前50%企业: {len(top50_companies)} 家")
    print(f"  新发企业: {len(new_companies)} 家")
    print(f"  上升型企业: {len(rising_companies)} 家")
    print(f"  合并去重后: {len(all_key_companies)} 家")

    if not all_key_companies:
        print("未找到重点企业。")
        return {}

    # 全市基础数据
    total_companies_city = df['工作单位'].nunique()
    total_city_injuries = len(df)
    total_city_fund = df['基金总支出'].sum() if '基金总支出' in df.columns else 0
    total_city_injuries_latest = len(df[df['年份'] == latest_year]) if latest_year else 0

    # ========== 步骤2：减法1 - 排除特定伤害类型 ==========
    print("\n【步骤2】减法1：排除特定伤害类型")
    exclude_injury_types = ['团体运动', '生物致伤', '人身攻击', '厂外车辆伤害', '突发疾病']

    # 筛选重点企业的数据
    df_key_raw = df[df['工作单位'].isin(all_key_companies)]
    injuries_before_exclude = len(df_key_raw)

    # 排除特定伤害类型
    df_key_filtered = df_key_raw[~df_key_raw['伤害类型'].isin(exclude_injury_types)]
    injuries_after_exclude = len(df_key_filtered)

    # 统计各伤害类型排除的工伤数
    exclude_stats = []
    for injury_type in exclude_injury_types:
        excluded_count = len(df_key_raw[df_key_raw['伤害类型'] == injury_type])
        if excluded_count > 0:
            exclude_stats.append({'伤害类型': injury_type, '排除工伤数': excluded_count})
    df_exclude_stats = pd.DataFrame(exclude_stats) if exclude_stats else pd.DataFrame()

    print(f"  排除伤害类型: {', '.join(exclude_injury_types)}")
    print(f"  排除前工伤数: {injuries_before_exclude}")
    print(f"  排除后工伤数: {injuries_after_exclude}")

    # 更新重点企业名单（排除后仍有工伤的企业）
    companies_after_exclude = set(df_key_filtered['工作单位'].unique())
    print(f"  排除后企业数: {len(companies_after_exclude)} 家")

    # ========== 步骤3：减法2 - 行业风险分析 ==========
    print("\n【步骤3】减法2：行业风险分析")

    # 行业固有风险权重（基于行业特性）
    industry_inherent_weights = {
        '采矿业': 0.20,
        '建筑业': 0.19,
        '制造业': 0.18,
        '交通运输、仓储和邮政业': 0.15,
        '交通运输业': 0.15,  # 兼容简称
        '电力、热力、燃气及水生产和供应业': 0.14,
        '批发和零售业': 0.13,
        '农、林、牧、渔业': 0.10,
        '住宿和餐饮业': 0.09,
        '信息传输、软件和信息技术服务业': 0.08,
        '房地产业': 0.07,
        '水利、环境和公共设施管理业': 0.06,
        '文化、体育和娱乐业': 0.05,
        '金融业': 0.04,
        '租赁和商务服务业': 0.03,
        '科学研究和技术服务业': 0.025,
        '居民服务、修理和其他服务业': 0.02,
        '教育': 0.015,
        '卫生和社会工作': 0.015,
        '公共管理、社会保障和社会组织': 0.01
    }

    # 默认权重（未在列表中的行业）
    default_industry_weight = 0.05

    # 对全量数据进行行业分析
    industry_risk_analysis = []

    for industry in df['行业'].unique():
        df_ind = df[df['行业'] == industry]

        # 获取行业固有权重
        inherent_weight = industry_inherent_weights.get(industry, default_industry_weight)

        # 逐年统计
        yearly_injuries = {}
        yearly_fund = {}
        for year in years:
            df_year = df_ind[df_ind['年份'] == year]
            yearly_injuries[year] = len(df_year)
            yearly_fund[year] = df_year['基金总支出'].sum() if '基金总支出' in df_year.columns else 0

        # 计算总数和占比
        total_injuries = len(df_ind)
        total_fund = df_ind['基金总支出'].sum() if '基金总支出' in df_ind.columns else 0
        injury_ratio = total_injuries / total_city_injuries if total_city_injuries > 0 else 0
        fund_ratio = total_fund / total_city_fund if total_city_fund > 0 else 0

        # 计算变化趋势（最近两年）
        if len(years) >= 2:
            latest_injuries = yearly_injuries.get(years[-1], 0)
            prev_injuries = yearly_injuries.get(years[-2], 0)
            injury_trend = (latest_injuries - prev_injuries) / prev_injuries if prev_injuries > 0 else 0

            latest_fund = yearly_fund.get(years[-1], 0)
            prev_fund = yearly_fund.get(years[-2], 0)
            fund_trend = (latest_fund - prev_fund) / prev_fund if prev_fund > 0 else 0
        else:
            injury_trend = 0
            fund_trend = 0

        # 计算风险评分（综合考虑行业固有权重、事故数占比、基金支出占比、变化趋势）
        # 数据风险评分：事故数占比35%、基金支出占比10%、变化趋势15%
        # 综合风险评分：行业固有权重40%、数据风险评分60%
        data_risk_score = injury_ratio * 0.6 + fund_ratio * 0.25 + max(0, injury_trend) * 0.15
        risk_score = inherent_weight * 0.55 + data_risk_score * 0.45

        industry_risk_analysis.append({
            '行业': industry,
            '行业固有权重': inherent_weight,
            '企业家数': df_ind['工作单位'].nunique(),
            **{f'{year}年工伤数': yearly_injuries.get(year, 0) for year in years},
            '事故数': total_injuries,
            '事故数占比': injury_ratio,
            **{f'{year}年基金支出': yearly_fund.get(year, 0) for year in years},
            '基金支出总计': total_fund,
            '基金支出占比': fund_ratio,
            '事故数变化趋势': injury_trend,
            '基金支出变化趋势': fund_trend,
            '数据风险评分': data_risk_score,
            '综合风险评分': risk_score
        })

    df_industry_risk = pd.DataFrame(industry_risk_analysis)
    df_industry_risk = df_industry_risk.sort_values('综合风险评分', ascending=False)

    # 识别高风险和低风险行业
    # 方法：使用综合风险评分的中位数作为分界线
    # 取综合风险评分前3的行业作为高风险行业
    top3_risk_industries = df_industry_risk.nlargest(4, '综合风险评分')['行业'].tolist()
    other_industries = [ind for ind in df_industry_risk['行业'].tolist() if ind not in top3_risk_industries]

    # 标记风险等级
    df_industry_risk['风险等级'] = df_industry_risk['行业'].apply(
        lambda x: '高风险' if x in top3_risk_industries else '低风险'
    )

    print(f"  风险评分公式: 行业固有权重×40% + (事故数占比×35% + 基金支出占比×10% + 变化趋势×15%)×60%")
    print(f"  高风险行业(前3): {', '.join(top3_risk_industries)}")
    print(
        f"  低风险行业({len(other_industries)}个): {', '.join(other_industries[:5])}{'...' if len(other_industries) > 5 else ''}")

    # ========== 步骤4：减法3 - 只保留高风险行业（前3），排除特定行业 ==========
    print("\n【步骤4】减法3：只保留综合风险评分前3的行业，排除特定行业")

    # 排除的行业列表
    excluded_industries = [
        '公共管理、社会保障和社会组织',
        '教育',
        '卫生和社会工作',
        '金融业',
        '文化、体育和娱乐业'
    ]

    # 从高风险行业中排除特定行业
    top3_risk_industries_filtered = [ind for ind in top3_risk_industries if ind not in excluded_industries]

    # 如果排除后不足3个行业，从其他行业中补充（排除特定行业）
    if len(top3_risk_industries_filtered) < 3:
        remaining_industries = [ind for ind in df_industry_risk['行业'].tolist() 
                               if ind not in top3_risk_industries and ind not in excluded_industries]
        needed_count = 3 - len(top3_risk_industries_filtered)
        top3_risk_industries_filtered.extend(remaining_industries[:needed_count])

    # 筛选高风险行业（前3，排除特定行业）的企业
    df_high_risk = df_key_filtered[df_key_filtered['行业'].isin(top3_risk_industries_filtered)]
    companies_high_risk = set(df_high_risk['工作单位'].unique())

    # 被去除的低风险行业企业
    companies_low_risk_removed = companies_after_exclude - companies_high_risk

    print(f"  排除行业: {', '.join(excluded_industries)}")
    print(f"  高风险行业(前3，排除后): {', '.join(top3_risk_industries_filtered)}")
    print(f"  高风险行业企业数: {len(companies_high_risk)} 家")
    print(f"  去除其他行业企业: {len(companies_low_risk_removed)} 家")

    # ========== 步骤5：减法4 - 剔除低风险企业 ==========
    print("\n【步骤5】减法4：剔除低风险企业")

    # 在高风险行业中识别低风险企业
    low_risk_companies = set()
    declining_companies = set()  # 连续三年下降超过15%
    no_accident_companies = set()  # 上年度没有发生事故

    for company in companies_high_risk:
        df_comp = df_high_risk[df_high_risk['工作单位'] == company]

        # 检查上年度是否有事故
        if latest_year:
            latest_year_injuries = len(df_comp[df_comp['年份'] == latest_year])
            if latest_year_injuries == 0:
                no_accident_companies.add(company)
                low_risk_companies.add(company)
                continue

        # 检查是否连续三年下降超过15%
        if len(years) >= 3:
            yearly_counts = []
            for year in years[-3:]:  # 取最近3年
                yearly_counts.append(len(df_comp[df_comp['年份'] == year]))

            # 检查是否连续下降超过15%
            if len(yearly_counts) == 3 and yearly_counts[0] > 0 and yearly_counts[1] > 0:
                decline_1 = (yearly_counts[0] - yearly_counts[1]) / yearly_counts[0] if yearly_counts[0] > 0 else 0
                decline_2 = (yearly_counts[1] - yearly_counts[2]) / yearly_counts[1] if yearly_counts[1] > 0 else 0

                if decline_1 > 0.15 and decline_2 > 0.15:
                    declining_companies.add(company)
                    low_risk_companies.add(company)

    # 剔除低风险企业后的重点企业
    key_companies_final = companies_high_risk - low_risk_companies

    print(f"  上年度无事故企业: {len(no_accident_companies)} 家")
    print(f"  连续三年下降>15%企业: {len(declining_companies)} 家")
    print(f"  低风险企业合计: {len(low_risk_companies)} 家")
    print(f"  剔除后重点企业: {len(key_companies_final)} 家")

    # ========== 步骤6：筛选重中之重企业 ==========
    print("\n【步骤6】筛选重中之重企业")

    # 获取重点企业的数据
    df_key_final = df[df['工作单位'].isin(key_companies_final)]
    df_key_final = df_key_final[~df_key_final['伤害类型'].isin(exclude_injury_types)]

    # 计算每家企业的综合评分（工伤数80% + 基金支出20%）
    company_scores = []
    for company in key_companies_final:
        df_comp = df_key_final[df_key_final['工作单位'] == company]
        injuries = len(df_comp)
        fund = df_comp['基金总支出'].sum() if '基金总支出' in df_comp.columns else 0
        company_scores.append({
            '企业': company,
            '工伤数': injuries,
            '基金支出': fund
        })

    df_company_scores = pd.DataFrame(company_scores)

    if not df_company_scores.empty:
        # 归一化
        max_injuries = df_company_scores['工伤数'].max()
        max_fund = df_company_scores['基金支出'].max()

        df_company_scores['工伤数归一化'] = df_company_scores['工伤数'] / max_injuries if max_injuries > 0 else 0
        df_company_scores['基金支出归一化'] = df_company_scores['基金支出'] / max_fund if max_fund > 0 else 0

        # 综合评分（工伤数80% + 基金支出20%）
        df_company_scores['综合评分'] = df_company_scores['工伤数归一化'] * 0.8 + df_company_scores[
            '基金支出归一化'] * 0.2

        # 计算阈值（平均值的2倍）
        avg_score = df_company_scores['综合评分'].mean()
        threshold_critical = avg_score * 2

        # 筛选重中之重企业
        critical_companies = df_company_scores[df_company_scores['综合评分'] > threshold_critical]['企业'].tolist()

        print(f"  综合评分权重: 工伤数80% + 基金支出20%")
        print(f"  平均综合评分: {avg_score:.4f}")
        print(f"  重中之重阈值(2倍): {threshold_critical:.4f}")
        print(f"  重中之重企业: {len(critical_companies)} 家")
    else:
        critical_companies = []
        print("  无法计算综合评分（无企业数据）")

    # ========== 步骤7：重点治理企业 ==========
    print("\n【步骤7】重点治理企业 = 重点企业 - 重中之重企业")
    key_treatment_companies = [c for c in key_companies_final if c not in critical_companies]
    print(f"  重点治理企业: {len(key_treatment_companies)} 家")

    # ========== 生成输出数据 ==========
    print("\n生成输出数据...")

    # 构建企业详情表
    company_details = []
    for company in all_key_companies:
        types = []
        if company in new_companies:
            types.append('新增')
        if company in rising_companies:
            types.append('上升')
        if company in top50_companies:
            types.append('50%')
        type_str = '、'.join(types)

        df_company = df[df['工作单位'] == company]
        total_injuries = len(df_company)
        injuries_latest = len(df_company[df_company['年份'] == latest_year]) if latest_year else 0

        company_details.append({
            '企业名称': company,
            '类型': type_str,
            '合计工伤数': total_injuries,
            f'{latest_year}年工伤数': injuries_latest
        })
    df_details = pd.DataFrame(company_details)

    # 汇总统计
    summary_rows = []

    # 1. 新增企业
    if new_companies:
        df_new = df[df['工作单位'].isin(new_companies)]
        new_injuries = len(df_new)
        new_injuries_latest = len(df_new[df_new['年份'] == latest_year]) if latest_year else 0
        new_fund = df_new['基金总支出'].sum() if '基金总支出' in df_new.columns else 0
        summary_rows.append({
            '类型': '新增企业',
            '企业家数': len(new_companies),
            '企业家数占比': f"{len(new_companies) / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
            '合计工伤数': new_injuries,
            '工伤数量占比全市': f"{new_injuries / total_city_injuries:.2%}" if total_city_injuries > 0 else "0.00%",
            '基金总支出': new_fund,
            '基金支出占比': f"{new_fund / total_city_fund:.2%}" if total_city_fund > 0 else "0.00%",
            f'{latest_year}年工伤数': new_injuries_latest
        })

    # 2. 上升企业
    if rising_companies:
        df_rising = df[df['工作单位'].isin(rising_companies)]
        rising_injuries = len(df_rising)
        rising_injuries_latest = len(df_rising[df_rising['年份'] == latest_year]) if latest_year else 0
        rising_fund = df_rising['基金总支出'].sum() if '基金总支出' in df_rising.columns else 0
        summary_rows.append({
            '类型': '上升企业',
            '企业家数': len(rising_companies),
            '企业家数占比': f"{len(rising_companies) / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
            '合计工伤数': rising_injuries,
            '工伤数量占比全市': f"{rising_injuries / total_city_injuries:.2%}" if total_city_injuries > 0 else "0.00%",
            '基金总支出': rising_fund,
            '基金支出占比': f"{rising_fund / total_city_fund:.2%}" if total_city_fund > 0 else "0.00%",
            f'{latest_year}年工伤数': rising_injuries_latest
        })

    # 3. 50%企业
    if top50_companies:
        df_top50 = df[df['工作单位'].isin(top50_companies)]
        top50_injuries = len(df_top50)
        top50_injuries_latest = len(df_top50[df_top50['年份'] == latest_year]) if latest_year else 0
        top50_fund = df_top50['基金总支出'].sum() if '基金总支出' in df_top50.columns else 0
        summary_rows.append({
            '类型': '50%企业',
            '企业家数': len(top50_companies),
            '企业家数占比': f"{len(top50_companies) / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
            '合计工伤数': top50_injuries,
            '工伤数量占比全市': f"{top50_injuries / total_city_injuries:.2%}" if total_city_injuries > 0 else "0.00%",
            '基金总支出': top50_fund,
            '基金支出占比': f"{top50_fund / total_city_fund:.2%}" if total_city_fund > 0 else "0.00%",
            f'{latest_year}年工伤数': top50_injuries_latest
        })

    # 4. 汇总
    df_key_all = df[df['工作单位'].isin(all_key_companies)]
    total_key_injuries = len(df_key_all)
    total_key_injuries_latest = len(df_key_all[df_key_all['年份'] == latest_year]) if latest_year else 0
    total_key_fund = df_key_all['基金总支出'].sum() if '基金总支出' in df_key_all.columns else 0
    summary_rows.append({
        '类型': '汇总（去重）',
        '企业家数': len(all_key_companies),
        '企业家数占比': f"{len(all_key_companies) / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
        '合计工伤数': total_key_injuries,
        '工伤数量占比全市': f"{total_key_injuries / total_city_injuries:.2%}" if total_city_injuries > 0 else "0.00%",
        '基金总支出': total_key_fund,
        '基金支出占比': f"{total_key_fund / total_city_fund:.2%}" if total_city_fund > 0 else "0.00%",
        f'{latest_year}年工伤数': total_key_injuries_latest
    })

    df_summary = pd.DataFrame(summary_rows)

    # 格式化行业风险分析表
    df_industry_risk_output = df_industry_risk.copy()
    df_industry_risk_output['行业固有权重'] = df_industry_risk_output['行业固有权重'].apply(lambda x: f"{x:.1%}")
    df_industry_risk_output['事故数占比'] = df_industry_risk_output['事故数占比'].apply(lambda x: f"{x:.2%}")
    df_industry_risk_output['基金支出占比'] = df_industry_risk_output['基金支出占比'].apply(lambda x: f"{x:.2%}")
    df_industry_risk_output['事故数变化趋势'] = df_industry_risk_output['事故数变化趋势'].apply(lambda x: f"{x:+.1%}")
    df_industry_risk_output['基金支出变化趋势'] = df_industry_risk_output['基金支出变化趋势'].apply(
        lambda x: f"{x:+.1%}")
    df_industry_risk_output['数据风险评分'] = df_industry_risk_output['数据风险评分'].apply(lambda x: f"{x:.4f}")
    df_industry_risk_output['综合风险评分'] = df_industry_risk_output['综合风险评分'].apply(lambda x: f"{x:.4f}")

    # 重中之重企业统计
    critical_industry_stats = pd.DataFrame()
    df_critical_summary = pd.DataFrame()

    if critical_companies:
        df_critical = df[df['工作单位'].isin(critical_companies)]
        df_critical = df_critical[~df_critical['伤害类型'].isin(exclude_injury_types)]

        critical_injuries_total = len(df_critical)
        critical_injuries_latest = len(df_critical[df_critical['年份'] == latest_year]) if latest_year else 0
        critical_fund_total = df_critical['基金总支出'].sum() if '基金总支出' in df_critical.columns else 0

        df_critical_summary = pd.DataFrame([{
            '企业家数': len(critical_companies),
            '企业家数占比': f"{len(critical_companies) / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
            '合计工伤数': critical_injuries_total,
            '工伤数量占比全市': f"{critical_injuries_total / total_city_injuries:.2%}" if total_city_injuries > 0 else "0.00%",
            '基金总支出': critical_fund_total,
            '基金支出占比': f"{critical_fund_total / total_city_fund:.2%}" if total_city_fund > 0 else "0.00%",
            f'{latest_year}年工伤数': critical_injuries_latest
        }])

        # 按行业统计
        critical_industry_rows = []
        for industry in df_critical['行业'].unique():
            df_crit_ind = df_critical[df_critical['行业'] == industry]
            critical_industry_rows.append({
                '行业': industry,
                '企业家数': df_crit_ind['工作单位'].nunique(),
                '合计工伤数': len(df_crit_ind),
                '基金总支出': df_crit_ind['基金总支出'].sum() if '基金总支出' in df_crit_ind.columns else 0,
                f'{latest_year}年工伤数': len(df_crit_ind[df_crit_ind['年份'] == latest_year]) if latest_year else 0
            })
        critical_industry_stats = pd.DataFrame(critical_industry_rows)
        if not critical_industry_stats.empty:
            critical_industry_stats = critical_industry_stats.sort_values('合计工伤数', ascending=False)

    # 重点治理企业统计
    key_treatment_stats = pd.DataFrame()
    if key_treatment_companies:
        df_treatment = df[df['工作单位'].isin(key_treatment_companies)]
        df_treatment = df_treatment[~df_treatment['伤害类型'].isin(exclude_injury_types)]

        treatment_industry_rows = []
        for industry in df_treatment['行业'].unique():
            df_treat_ind = df_treatment[df_treatment['行业'] == industry]
            treatment_industry_rows.append({
                '行业': industry,
                '企业家数': df_treat_ind['工作单位'].nunique(),
                '合计工伤数': len(df_treat_ind),
                '基金总支出': df_treat_ind['基金总支出'].sum() if '基金总支出' in df_treat_ind.columns else 0,
                f'{latest_year}年工伤数': len(df_treat_ind[df_treat_ind['年份'] == latest_year]) if latest_year else 0
            })
        key_treatment_stats = pd.DataFrame(treatment_industry_rows)
        if not key_treatment_stats.empty:
            key_treatment_stats = key_treatment_stats.sort_values('合计工伤数', ascending=False)

    # 生成重中之重企业名单（新增参保人数和工伤率）
    critical_company_list = []
    if critical_companies:
        for company in critical_companies:
            df_comp = df[df['工作单位'] == company]
            df_comp_filtered = df_comp[~df_comp['伤害类型'].isin(exclude_injury_types)]
            comp_injuries = len(df_comp_filtered)
            comp_injuries_latest = len(df_comp_filtered[df_comp_filtered['年份'] == latest_year]) if latest_year else 0
            comp_fund = df_comp_filtered['基金总支出'].sum() if '基金总支出' in df_comp_filtered.columns else 0
            comp_industry = df_comp['行业'].iloc[0] if not df_comp.empty else '未知'
            
            # 获取参保人数（取最新记录）
            latest_record = df_comp.sort_values('年份', ascending=False).iloc[0] if not df_comp.empty else None
            insured_count = 0
            if latest_record is not None and '参保人数' in df_comp.columns:
                insured_val = latest_record.get('参保人数', 0)
                if pd.notna(insured_val):
                    try:
                        insured_count = int(insured_val)
                    except (ValueError, TypeError):
                        insured_count = 0
            
            # 计算工伤率（2024年工伤数/参保人数）
            injury_rate = 0
            if insured_count > 0 and comp_injuries_latest > 0:
                injury_rate = comp_injuries_latest / insured_count
            
            critical_company_list.append({
                '企业名称': company,
                '所属行业': comp_industry,
                '参保人数': insured_count,
                '合计工伤数': comp_injuries,
                f'{latest_year}年工伤数': comp_injuries_latest,
                '工伤率': f"{injury_rate:.2%}",
                '基金总支出': comp_fund,
                '基金总支出占比全市': f"{comp_fund / total_city_fund:.2%}" if total_city_fund > 0 else "0.00%"
            })
    df_critical_company_list = pd.DataFrame(critical_company_list)
    if not df_critical_company_list.empty:
        df_critical_company_list = df_critical_company_list.sort_values('合计工伤数', ascending=False)

    # 生成重点治理企业名单（新增参保人数和工伤率）
    treatment_company_list = []
    if key_treatment_companies:
        for company in key_treatment_companies:
            df_comp = df[df['工作单位'] == company]
            df_comp_filtered = df_comp[~df_comp['伤害类型'].isin(exclude_injury_types)]
            comp_injuries = len(df_comp_filtered)
            comp_injuries_latest = len(df_comp_filtered[df_comp_filtered['年份'] == latest_year]) if latest_year else 0
            comp_fund = df_comp_filtered['基金总支出'].sum() if '基金总支出' in df_comp_filtered.columns else 0
            comp_industry = df_comp['行业'].iloc[0] if not df_comp.empty else '未知'
            
            # 获取参保人数（取最新记录）
            latest_record = df_comp.sort_values('年份', ascending=False).iloc[0] if not df_comp.empty else None
            insured_count = 0
            if latest_record is not None and '参保人数' in df_comp.columns:
                insured_val = latest_record.get('参保人数', 0)
                if pd.notna(insured_val):
                    try:
                        insured_count = int(insured_val)
                    except (ValueError, TypeError):
                        insured_count = 0
            
            # 计算工伤率（2024年工伤数/参保人数）
            injury_rate = 0
            if insured_count > 0 and comp_injuries_latest > 0:
                injury_rate = comp_injuries_latest / insured_count
            
            treatment_company_list.append({
                '企业名称': company,
                '所属行业': comp_industry,
                '参保人数': insured_count,
                '合计工伤数': comp_injuries,
                f'{latest_year}年工伤数': comp_injuries_latest,
                '工伤率': f"{injury_rate:.2%}",
                '基金总支出': comp_fund,
                '基金总支出占比全市': f"{comp_fund / total_city_fund:.2%}" if total_city_fund > 0 else "0.00%"
            })
    df_treatment_company_list = pd.DataFrame(treatment_company_list)
    if not df_treatment_company_list.empty:
        df_treatment_company_list = df_treatment_company_list.sort_values('合计工伤数', ascending=False)

    # 选取逻辑说明
    selection_logic = pd.DataFrame([
        {'步骤': '1',
         '说明': f'加法：重点企业合并去重 = 前50%企业({len(top50_companies)}家) + 新发企业({len(new_companies)}家) + 上升型企业({len(rising_companies)}家) = {len(all_key_companies)}家'},
        {'步骤': '2',
         '说明': f'减法1：排除特定伤害类型({", ".join(exclude_injury_types)})，排除{injuries_before_exclude - injuries_after_exclude}起工伤'},
        {'步骤': '3', '说明': f'减法2：行业风险分析，综合风险评分前3行业为高风险行业'},
        {'步骤': '4',
         '说明': f'减法3：只保留高风险行业(前3，排除公共管理/社会保障/社会组织、教育、卫生/社会工作、金融业、文化/体育/娱乐业): {", ".join(top3_risk_industries_filtered)}，剩余{len(companies_high_risk)}家'},
        {'步骤': '5',
         '说明': f'减法4：剔除低风险企业（上年度无事故{len(no_accident_companies)}家 + 连续三年下降>15%{len(declining_companies)}家），剩余重点企业{len(key_companies_final)}家'},
        {'步骤': '6', '说明': f'筛选重中之重：综合评分(工伤数80%+基金支出20%)超过2倍阈值，共{len(critical_companies)}家'},
        {'步骤': '7', '说明': f'重点治理企业 = 重点企业 - 重中之重企业 = {len(key_treatment_companies)}家'}
    ])

    print("\n重点企业综合分析完成！")

    # 返回结果字典
    return {
        '重点企业汇总': df_summary,
        '重点企业明细': df_details,
        '行业风险分析': df_industry_risk_output,
        '选取逻辑说明': selection_logic,
        '排除伤害类型统计': df_exclude_stats,
        '重中之重企业统计': df_critical_summary,
        '重中之重企业按行业': critical_industry_stats,
        '重中之重企业名单': df_critical_company_list,
        '重点治理企业按行业': key_treatment_stats,
        '重点治理企业名单': df_treatment_company_list
    }


# ==========================================
# 第九部分：数智人产品匹配分析（新增）
# ==========================================

def match_digital_human_product(df):
    """
    数智人产品数据特征匹配

    产品定义：
    一款整合工伤安抚咨询、事故认定、待遇支付等流程的智能化、一体化服务产品

    核心价值：
    - 对企业：将工伤申报与处理流程极大简化、简便化，提升效率，降低管理成本
    - 对人社部门：优化内部处理流程，提升行政效能

    筛选逻辑（分层带权重）：
    1. 排除偶发性企业：过去三年内仅发生1起工伤事故的企业
    2. 三类企业分层筛选：
       - A类：连续3年每年均发生工伤（权重60%）
       - B类：近两年连续发生且工伤总数≥3起（权重25%）
       - C类：近一年发生超过2起（权重15%）
    3. 年度偏离度：(max-min)/平均值
    4. 排序：按类别权重、基金支出、企业规模排序
    """
    print("\n" + "=" * 60)
    print("启动 数智人产品匹配分析")
    print("=" * 60)

    # 获取年份列表
    years = sorted(df['年份'].unique())
    if len(years) < 3:
        print("  警告：数据年份不足3年，无法进行完整分析")
        return {}

    # 取最近3年
    recent_3_years = years[-3:]
    recent_2_years = years[-2:]  # 近两年
    latest_year = years[-1]

    print(f"  分析年份范围: {recent_3_years[0]}年 - {recent_3_years[-1]}年")

    # 全市基础数据
    total_companies = df['工作单位'].nunique()
    total_injuries = len(df)
    total_fund = df['基金总支出'].sum() if '基金总支出' in df.columns else 0

    # 获取所有企业
    all_companies = df['工作单位'].unique()

    matching_results = []
    excluded_count = 0  # 偶发性企业计数

    # 分类统计
    category_counts = {'A类(连续3年)': 0, 'B类(近两年连续)': 0, 'C类(近一年高发)': 0}

    for company in all_companies:
        df_company = df[df['工作单位'] == company]

        # 获取企业基本信息
        latest_record = df_company.sort_values('年份', ascending=False).iloc[0]
        insured_count = latest_record.get('参保人数', 0) if '参保人数' in df_company.columns else 0
        company_size = latest_record.get('企业规模', '') if '企业规模' in df_company.columns else ''
        industry = latest_record.get('行业', '未知')

        # 计算近3年每年的工伤数
        yearly_injuries = {}
        for year in recent_3_years:
            yearly_injuries[year] = len(df_company[df_company['年份'] == year])

        total_injuries_3y = sum(yearly_injuries.values())

        # ========== 步骤1：排除偶发性企业 ==========
        # 过去三年内仅发生1起工伤事故的企业
        if total_injuries_3y <= 1:
            excluded_count += 1
            continue

        # ========== 步骤2：分类判断 ==========
        # 计算平均每年工伤数
        avg_injuries_per_year = total_injuries_3y / 3

        # 计算年度偏离度 = (max-min)/平均值
        min_injuries = min(yearly_injuries.values())
        max_injuries = max(yearly_injuries.values())
        if avg_injuries_per_year > 0:
            deviation_ratio = (max_injuries - min_injuries) / avg_injuries_per_year
        else:
            deviation_ratio = 0

        # 近两年工伤数
        injuries_recent_2y = sum(yearly_injuries[year] for year in recent_2_years)
        # 近一年工伤数
        latest_year_injuries = yearly_injuries[latest_year]

        # 判断企业类别
        # A类：连续3年每年均发生工伤（权重60%）
        is_continuous_3y = all(yearly_injuries[year] > 0 for year in recent_3_years)

        # B类：近两年连续发生且工伤总数≥3起（权重25%）
        # 排除已经是A类的企业
        is_continuous_2y = all(yearly_injuries[year] > 0 for year in recent_2_years) and total_injuries_3y >= 3

        # C类：近一年发生超过2起（权重15%）
        # 排除已经是A类和B类的企业
        is_high_recent = latest_year_injuries > 2

        # 确定企业类别（互斥，优先级A>B>C）
        category = None
        weight = 0

        if is_continuous_3y:
            category = 'A类(连续3年)'
            weight = 60
            category_counts['A类(连续3年)'] += 1
        elif is_continuous_2y and not is_continuous_3y:
            category = 'B类(近两年连续)'
            weight = 25
            category_counts['B类(近两年连续)'] += 1
        elif is_high_recent and not is_continuous_3y and not is_continuous_2y:
            category = 'C类(近一年高发)'
            weight = 15
            category_counts['C类(近一年高发)'] += 1
        else:
            # 不符合任何类别，跳过
            continue

        # 计算基金支出
        fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0

        # 生成匹配理由
        match_reasons = []
        if category == 'A类(连续3年)':
            match_reasons.append(f"连续3年发生工伤(权重60%)")
        elif category == 'B类(近两年连续)':
            match_reasons.append(f"近两年连续发生且总数≥3起(权重25%)")
        elif category == 'C类(近一年高发)':
            match_reasons.append(f"近一年发生{latest_year_injuries}起(权重15%)")

        match_reasons.append(f"年度偏离度{deviation_ratio:.1f}")

        matching_results.append({
            '企业名称': company,
            '所属行业': industry,
            '参保人数': int(insured_count) if insured_count > 0 else 0,
            '企业规模': company_size if company_size else '未知',
            f'{recent_3_years[0]}年工伤数': yearly_injuries[recent_3_years[0]],
            f'{recent_3_years[1]}年工伤数': yearly_injuries[recent_3_years[1]],
            f'{recent_3_years[2]}年工伤数': yearly_injuries[recent_3_years[2]],
            '三年合计工伤数': total_injuries_3y,
            '年均工伤数': round(avg_injuries_per_year, 1),
            '年度偏离度': round(deviation_ratio, 2),
            '基金总支出': fund_total,
            '企业类别': category,
            '权重': weight,
            '匹配理由': '、'.join(match_reasons)
        })

    # 转换为DataFrame
    df_matching = pd.DataFrame(matching_results)

    if df_matching.empty:
        print("  未找到符合数智人产品匹配条件的企业")
        return {}

    # ========== 步骤3：排序 ==========
    # 按权重（类别优先级）、基金总支出、参保人数排序
    df_matching = df_matching.sort_values(
        by=['权重', '基金总支出', '参保人数'],
        ascending=[False, False, False]
    )

    # 统计
    total_matched = len(df_matching)

    print(f"\n  筛选结果:")
    print(f"    排除偶发性企业(仅1起): {excluded_count} 家")
    print(f"    A类企业(连续3年,权重60%): {category_counts['A类(连续3年)']} 家")
    print(f"    B类企业(近两年连续,权重25%): {category_counts['B类(近两年连续)']} 家")
    print(f"    C类企业(近一年高发,权重15%): {category_counts['C类(近一年高发)']} 家")
    print(f"    匹配企业总数: {total_matched} 家")

    # 生成统计分析
    # 按行业统计
    industry_stats = df_matching.groupby('所属行业').agg({
        '企业名称': 'count',
        '三年合计工伤数': 'sum',
        '基金总支出': 'sum'
    }).reset_index()
    industry_stats.columns = ['行业', '企业数', '合计工伤数', '基金总支出']
    industry_stats['平均工伤数'] = (industry_stats['合计工伤数'] / industry_stats['企业数']).round(1)
    industry_stats = industry_stats.sort_values('合计工伤数', ascending=False)

    # 按企业规模统计
    size_stats = df_matching.groupby('企业规模').agg({
        '企业名称': 'count',
        '三年合计工伤数': 'sum',
        '基金总支出': 'sum'
    }).reset_index()
    size_stats.columns = ['企业规模', '企业数', '合计工伤数', '基金总支出']
    size_stats = size_stats.sort_values('合计工伤数', ascending=False)

    # 按类别统计
    category_stats = df_matching.groupby('企业类别').agg({
        '企业名称': 'count',
        '三年合计工伤数': 'sum',
        '基金总支出': 'sum',
        '权重': 'first'
    }).reset_index()
    category_stats.columns = ['企业类别', '企业数', '合计工伤数', '基金总支出', '权重']
    category_stats['企业数占比'] = category_stats['企业数'].apply(
        lambda x: f"{x / total_matched:.2%}" if total_matched > 0 else "0.00%"
    )
    category_stats = category_stats.sort_values('权重', ascending=False)
    # 添加合计行
    category_stats = pd.concat([category_stats, pd.DataFrame([{
        '企业类别': '合计',
        '企业数': total_matched,
        '合计工伤数': df_matching['三年合计工伤数'].sum(),
        '基金总支出': df_matching['基金总支出'].sum(),
        '权重': '-',
        '企业数占比': '100.00%'
    }])], ignore_index=True)

    # 筛选逻辑说明
    selection_logic = pd.DataFrame([
        {'步骤': '1', '说明': f'排除偶发性企业：过去三年仅发生1起工伤的企业，排除{excluded_count}家'},
        {'步骤': '2', '说明': f'A类企业：连续3年每年均发生工伤，权重60%，共{category_counts["A类(连续3年)"]}家'},
        {'步骤': '3', '说明': f'B类企业：近两年连续发生且工伤总数≥3起，权重25%，共{category_counts["B类(近两年连续)"]}家'},
        {'步骤': '4', '说明': f'C类企业：近一年发生超过2起，权重15%，共{category_counts["C类(近一年高发)"]}家'},
        {'步骤': '5', '说明': f'年度偏离度计算公式：(max-min)/平均值'},
        {'步骤': '6', '说明': f'排序：按类别权重、基金支出、企业规模排序，最终匹配{total_matched}家'}
    ])

    print("\n数智人产品匹配分析完成！")

    return {
        '数智人匹配企业名单': df_matching,
        '数智人_按行业统计': industry_stats,
        '数智人_按企业规模统计': size_stats,
        '数智人_按类别统计': category_stats,
        '数智人_筛选逻辑说明': selection_logic
    }


# ==========================================
# 第十部分：智查自纠产品匹配分析
# ==========================================

def match_self_inspection_product(df, critical_companies=None):
    """
    智查自纠产品数据特征匹配

    筛选逻辑：
    步骤一：确定重点行业
        - 按行业聚合，计算总事故数和总基金支出
        - 筛选：事故数权重70% + 基金总支出权重30%
        - 选取排名前5的行业

    步骤二：筛选"长尾"企业
        - 范围：仅针对重点行业中的企业
        - 计算每家企业的年度平均事故数
        - 排除头部企业：剔除工伤贡献度前20%的企业
        - 保留长尾企业：事故偶发（如年均1-2起）的企业

    步骤三：计算核心指标
        - 风险数(Risk_Metric)：mean(历史隐患数量) + 近三年工伤事故总数
        - 致害源集中度：该企业历史事故中涉及的致害源种类数量（越少越集中）
        - 基金占比：该企业主要致害源的基金支出 / 该企业总基金支出

    步骤四：加权评分与排序
        - Score = w1 * Normalize(Risk_Metric) + w2 * Normalize(Source_Count) + w3 * Normalize(Fund_Ratio)
        - 按Score降序排列
    """
    print("\n" + "=" * 60)
    print("启动 智查自纠产品匹配分析")
    print("=" * 60)

    if critical_companies is None:
        critical_companies = []

    # ========== 权重配置 ==========
    w1 = 0.4  # 风险数权重
    w2 = 0.3  # 致害源集中度权重
    w3 = 0.3  # 基金占比权重

    # ========== 步骤一：确定重点行业 ==========
    print("\n步骤一：确定重点行业...")

    # 按行业聚合，计算总事故数和总基金支出
    industry_stats = df.groupby('行业').agg({
        '工作单位': 'size',  # 事故数
        '基金总支出': 'sum'
    }).reset_index()
    industry_stats.columns = ['行业', '事故数', '基金总支出']

    # 计算归一化分数
    total_accidents = industry_stats['事故数'].sum()
    total_fund = industry_stats['基金总支出'].sum()

    industry_stats['事故数归一化'] = industry_stats['事故数'] / total_accidents if total_accidents > 0 else 0
    industry_stats['基金归一化'] = industry_stats['基金总支出'] / total_fund if total_fund > 0 else 0

    # 综合评分：事故数70% + 基金支出30%
    industry_stats['综合评分'] = industry_stats['事故数归一化'] * 0.7 + industry_stats['基金归一化'] * 0.3
    industry_stats = industry_stats.sort_values('综合评分', ascending=False)

    # 选取前5行业
    top5_industries = industry_stats.head(5)['行业'].tolist()
    print(f"  重点行业（前5）: {', '.join(top5_industries)}")

    # ========== 步骤二：筛选"长尾"企业 ==========
    print("\n步骤二：筛选长尾企业...")

    # 仅针对重点行业中的企业
    df_key_industries = df[df['行业'].isin(top5_industries)]

    # 计算每家企业的年度平均事故数
    company_stats = df_key_industries.groupby('工作单位').agg({
        '工作单位': 'size',  # 事故数
        '基金总支出': 'sum',
        '行业': 'first',
        '年份': lambda x: len(x.unique())  # 有数据的年份数
    }).reset_index(drop=True)

    # 重新计算，因为上面的聚合有问题
    company_stats = df_key_industries.groupby('工作单位').agg(
        事故数=('工作单位', 'size'),
        基金总支出=('基金总支出', 'sum'),
        行业=('行业', 'first'),
        年份数=('年份', 'nunique')
    ).reset_index()

    company_stats['年均事故数'] = company_stats['事故数'] / company_stats['年份数']

    # 排除头部企业：剔除工伤贡献度前20%的企业
    total_injuries_in_key = company_stats['事故数'].sum()
    company_stats = company_stats.sort_values('事故数', ascending=False)
    company_stats['累计事故占比'] = company_stats['事故数'].cumsum() / total_injuries_in_key

    # 找到累计占比达到20%的分界点
    head_companies = company_stats[company_stats['累计事故占比'] <= 0.20]['工作单位'].tolist()

    # 保留长尾企业（排除头部）
    longtail_companies = company_stats[~company_stats['工作单位'].isin(head_companies)]

    print(f"  重点行业企业总数: {len(company_stats)}")
    print(f"  排除头部企业（前20%贡献度）: {len(head_companies)} 家")
    print(f"  保留长尾企业: {len(longtail_companies)} 家")

    # ========== 步骤三：计算核心指标 ==========
    print("\n步骤三：计算核心指标...")

    # 获取长尾企业列表
    longtail_company_list = longtail_companies['工作单位'].tolist()

    matching_results = []

    for company in longtail_company_list:
        df_company = df[df['工作单位'] == company]

        if len(df_company) == 0:
            continue

        # 获取企业基本信息
        latest_record = df_company.sort_values('年份', ascending=False).iloc[0]
        insured_count = latest_record.get('参保人数', 0) if '参保人数' in df_company.columns else 0
        company_size = latest_record.get('企业规模', '') if '企业规模' in df_company.columns else ''
        industry = latest_record.get('行业', '未知')

        total_injuries = len(df_company)
        fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0

        # 指标1：风险数 (Risk_Metric)
        # 公式：mean(历史隐患数量) + 近三年工伤事故总数
        # 检查是否有隐患数列（可能的列名：隐患数、隐患数量、历史隐患数）
        hazard_col = None
        for col_name in ['隐患数', '隐患数量', '历史隐患数', '隐患']:
            if col_name in df_company.columns:
                hazard_col = col_name
                break

        if hazard_col:
            mean_hazard = df_company[hazard_col].mean()
        else:
            mean_hazard = 0  # 如果没有隐患数列，默认为0

        risk_metric = mean_hazard + total_injuries

        # 指标2：致害源集中度 (Source_Count)
        # 统计该企业历史事故中涉及的致害源种类数量（种类越少越集中）
        if '标准致害源' in df_company.columns:
            source_count = df_company['标准致害源'].nunique()
        else:
            source_count = 1  # 默认值

        # 指标3：基金占比 (Fund_Ratio)
        # 公式：该企业主要致害源的基金支出 / 该企业总基金支出
        if '标准致害源' in df_company.columns and '基金总支出' in df_company.columns and fund_total > 0:
            # 找到主要致害源（事故数最多的）
            main_hazard = df_company['标准致害源'].value_counts().index[0]
            main_hazard_fund = df_company[df_company['标准致害源'] == main_hazard]['基金总支出'].sum()
            fund_ratio = main_hazard_fund / fund_total
        else:
            fund_ratio = 0

        # 获取年均事故数
        company_info = longtail_companies[longtail_companies['工作单位'] == company].iloc[0]
        avg_injuries = company_info['年均事故数']

        # 获取主要致害源信息
        if '标准致害源' in df_company.columns:
            hazard_dist = df_company['标准致害源'].value_counts()
            main_hazard_name = hazard_dist.index[0] if len(hazard_dist) > 0 else '未知'
            main_hazard_ratio = hazard_dist.iloc[0] / total_injuries if len(hazard_dist) > 0 else 0
        else:
            main_hazard_name = '未知'
            main_hazard_ratio = 0

        matching_results.append({
            '企业名称': company,
            '所属行业': industry,
            '参保人数': int(insured_count) if insured_count > 0 else 0,
            '企业规模': company_size if company_size else '未知',
            '合计工伤数': total_injuries,
            '年均事故数': round(avg_injuries, 2),
            '基金总支出': fund_total,
            '风险数': round(risk_metric, 2),
            '致害源种类数': source_count,
            '主要致害源': main_hazard_name,
            '主要致害源占比': round(main_hazard_ratio, 4),
            '主要致害源基金占比': round(fund_ratio, 4)
        })

    # 转换为DataFrame
    df_matching = pd.DataFrame(matching_results)

    if df_matching.empty:
        print("未找到符合智查自纠产品匹配条件的企业")
        return {}

    # ========== 步骤四：加权评分与排序 ==========
    print("\n步骤四：加权评分与排序...")

    # 归一化处理（Min-Max归一化到0-100）
    def normalize(series):
        min_val = series.min()
        max_val = series.max()
        if max_val == min_val:
            return pd.Series([50] * len(series), index=series.index)  # 如果所有值相同，返回50
        return ((series - min_val) / (max_val - min_val)) * 100

    # 风险数：越高越危险，正向归一化
    df_matching['风险数_归一化'] = normalize(df_matching['风险数'])

    # 致害源种类数：越少越集中，需要反向归一化（种类少=分数高）
    df_matching['致害源集中度_归一化'] = 100 - normalize(df_matching['致害源种类数'])

    # 基金占比：越高说明主要致害源贡献越大，正向归一化
    df_matching['基金占比_归一化'] = normalize(df_matching['主要致害源基金占比'])

    # 计算综合得分
    # Score = w1 * Normalize(Risk) + w2 * Normalize(Source) + w3 * Normalize(Fund)
    df_matching['匹配分数'] = (
            w1 * df_matching['风险数_归一化'] +
            w2 * df_matching['致害源集中度_归一化'] +
            w3 * df_matching['基金占比_归一化']
    ).round(1)

    # 按分数降序排列
    df_matching = df_matching.sort_values('匹配分数', ascending=False)

    # 筛选逻辑：保留匹配分数≥35的企业
    df_matching = df_matching[df_matching['匹配分数'] >= 35]

    # 取前20%作为智查自纠的企业清单
    top_20_percent_count = max(1, int(len(df_matching) * 0.2))  # 至少保留1家
    df_matching = df_matching.head(top_20_percent_count)

    # 推荐等级（基于最终筛选结果）
    def get_recommend_level(score):
        if score >= 70:
            return "强烈推荐"
        elif score >= 50:
            return "推荐"
        else:
            return "一般"

    df_matching['推荐等级'] = df_matching['匹配分数'].apply(get_recommend_level)

    # 生成匹配理由
    def generate_reason(row):
        reasons = []
        if row['风险数_归一化'] >= 60:
            reasons.append(f"高风险数({row['风险数']:.1f})")
        if row['致害源集中度_归一化'] >= 60:
            reasons.append(f"致害源集中({row['主要致害源']}占{row['主要致害源占比']:.1%})")
        if row['基金占比_归一化'] >= 60:
            reasons.append(f"主要致害源基金占比高({row['主要致害源基金占比']:.1%})")
        if not reasons:
            reasons.append("综合指标达标")
        return '，'.join(reasons)

    df_matching['匹配理由'] = df_matching.apply(generate_reason, axis=1)

    # 整理输出列
    output_cols = [
        '企业名称', '所属行业', '参保人数', '企业规模', '合计工伤数', '年均事故数',
        '基金总支出', '风险数', '致害源种类数', '主要致害源', '主要致害源占比',
        '主要致害源基金占比', '匹配分数', '推荐等级', '匹配理由'
    ]
    df_matching = df_matching[output_cols]

    print(f"\n共匹配到 {len(df_matching)} 家企业（匹配分数≥35，取前20%）")
    print(f"  强烈推荐(≥70分): {len(df_matching[df_matching['推荐等级'] == '强烈推荐'])} 家")
    print(f"  推荐(≥50分): {len(df_matching[df_matching['推荐等级'] == '推荐'])} 家")
    print(f"  一般(≥35分): {len(df_matching[df_matching['推荐等级'] == '一般'])} 家")

    # 生成统计分析
    # 按行业统计
    industry_match_stats = df_matching.groupby('所属行业').agg({
        '企业名称': 'count',
        '合计工伤数': 'sum',
        '基金总支出': 'sum',
        '匹配分数': 'mean'
    }).reset_index()
    industry_match_stats.columns = ['行业', '匹配企业数', '合计工伤数', '基金总支出', '平均匹配分数']
    industry_match_stats = industry_match_stats.sort_values('匹配企业数', ascending=False)
    industry_match_stats['平均匹配分数'] = industry_match_stats['平均匹配分数'].round(1)

    # 按推荐等级统计
    level_stats = df_matching.groupby('推荐等级').agg({
        '企业名称': 'count',
        '合计工伤数': 'sum',
        '基金总支出': 'sum'
    }).reset_index()
    level_stats.columns = ['推荐等级', '企业数', '合计工伤数', '基金总支出']
    level_order = {'强烈推荐': 0, '推荐': 1}
    level_stats['_order'] = level_stats['推荐等级'].map(level_order)
    level_stats = level_stats.sort_values('_order').drop(columns=['_order'])

    # 生成筛选逻辑说明
    selection_logic = pd.DataFrame([
        {'步骤': '1', '说明': f'确定重点行业：按事故数70%+基金支出30%综合评分，选取前5行业：{", ".join(top5_industries)}'},
        {'步骤': '2',
         '说明': f'筛选长尾企业：排除工伤贡献度前20%的头部企业（{len(head_companies)}家），保留{len(longtail_companies)}家长尾企业'},
        {'步骤': '3', '说明': '计算核心指标：风险数=mean(隐患数)+事故总数、致害源种类数、主要致害源基金占比'},
        {'步骤': '4', '说明': f'加权评分：Score = {w1}×风险数 + {w2}×致害源集中度 + {w3}×基金占比（归一化处理）'},
        {'步骤': '5', '说明': f'筛选条件：保留匹配分数≥35分的企业'},
        {'步骤': '6', '说明': f'最终筛选：按匹配分数降序排序，取前20%作为智查自纠企业清单，最终匹配{len(df_matching)}家'}
    ])

    # 重点行业统计表
    top5_industry_stats = industry_stats[industry_stats['行业'].isin(top5_industries)].copy()
    top5_industry_stats['综合评分'] = top5_industry_stats['综合评分'].round(4)
    top5_industry_stats = top5_industry_stats[['行业', '事故数', '基金总支出', '综合评分']]

    print("\n智查自纠产品匹配分析完成！")

    return {
        '智查自纠匹配企业名单': df_matching,
        '智查自纠_按行业统计': industry_match_stats,
        '智查自纠_按推荐等级统计': level_stats,
        '智查自纠_重点行业': top5_industry_stats,
        '智查自纠_筛选逻辑说明': selection_logic
    }


# ==========================================
# 第十部分：智助转训产品匹配分析（新增）
# ==========================================

def match_external_training_product(df_total, cluster_file_path):
    """
    外训产品数据特征匹配（优化版：5大类聚合，企业去重）

    产品定位：
    - 针对特定直接原因导致工伤的企业进行大型外训
    - 从聚类汇总表中提取前3簇的企业作为备选名单
    - 将13个维度聚合为5大类：人、物、环、管、其他
    - 每个大类内企业去重，但展示包含的具体维度

    参数:
    - df_total: 工伤数据DataFrame
    - cluster_file_path: 聚类汇总表文件路径

    返回:
    - dict: 包含各外训类型的企业名单和统计信息
    """
    print("\n" + "=" * 60)
    print("启动 外训产品匹配分析（5大类聚合，企业去重）")
    print("=" * 60)

    # ========== 维度分类（5大类）==========
    DIMENSION_GROUPS = {
        '人因类': ['人与作业的直接原因', '教育培训原因'],
        '物因类': ['设备设施的直接原因', '物料与危险源的直接原因', '能量释放直接原因'],
        '环境类': ['建筑、布置与环境原因'],
        '管理类': ['职责与目标原因', '机构与投入原因', '制度操作规程与文档管理原因',
                   '变更管理原因', '应急与处置原因', '风险管理原因', '隐患排查治理原因']
    }

    print(f"  维度分类:")
    for category, dimensions in DIMENSION_GROUPS.items():
        print(f"    {category}: {len(dimensions)}个维度")

    # ========== 步骤1：读取13个维度的前3簇企业 ==========
    print("\n步骤1：读取聚类汇总表...")

    if not os.path.exists(cluster_file_path):
        print(f"  错误: 找不到聚类汇总表文件 {cluster_file_path}")
        return {}

    # 计算全市总数（用于计算占比）
    total_companies = df_total['工作单位'].nunique()
    total_accidents = len(df_total)
    total_fund = df_total['基金总支出'].sum() if '基金总支出' in df_total.columns else 0

    print(f"  全市统计: {total_companies}家企业, {total_accidents}起工伤, 基金支出{total_fund:.0f}元")

    dimension_companies = {}  # {维度名: [企业列表]}
    dimension_stats = {}  # {维度名: {'企业数': x, '事故数': y, '基金': z}}

    try:
        xl = pd.ExcelFile(cluster_file_path)

        # 遍历每个sheet
        for sheet_name in xl.sheet_names:
            if not sheet_name.endswith('_聚类汇总'):
                continue

            dimension_name = sheet_name.replace('_聚类汇总', '')
            df_cluster = pd.read_excel(cluster_file_path, sheet_name=sheet_name)

            if '簇包含数据行数' not in df_cluster.columns or '工作单位_列表' not in df_cluster.columns:
                continue

            # 取前3簇
            df_top3 = df_cluster.nlargest(3, '簇包含数据行数')

            # 提取企业名单
            companies = []
            for _, row in df_top3.iterrows():
                companies_str = row['工作单位_列表']
                if pd.notna(companies_str):
                    try:
                        if isinstance(companies_str, str):
                            if companies_str.startswith('['):
                                companies_list = eval(companies_str)
                            else:
                                companies_list = [c.strip() for c in companies_str.split(',') if c.strip()]
                        else:
                            companies_list = []
                        companies.extend(companies_list)
                    except:
                        if isinstance(companies_str, str):
                            companies_list = [c.strip() for c in companies_str.split(',') if c.strip()]
                            companies.extend(companies_list)

            # 去重
            companies = list(set(companies))
            dimension_companies[dimension_name] = companies

            # 统计信息
            df_matched = df_total[df_total['工作单位'].isin(companies)]
            dimension_stats[dimension_name] = {
                '企业数': len(companies),
                '事故数': len(df_matched),
                '基金总支出': df_matched['基金总支出'].sum() if '基金总支出' in df_matched.columns else 0
            }

            print(f"  {dimension_name}: {len(companies)}家企业")

        # ========== 步骤2：按5大类聚合，企业去重 ==========
        print(f"\n步骤2：按5大类聚合，企业去重...")

        category_results = []

        for category_name, dimension_list in DIMENSION_GROUPS.items():
            # 收集该大类下所有维度的企业（去重）
            category_companies = set()
            included_dimensions = []  # 实际包含的维度（有数据的）
            dimension_company_counts = {}  # 记录每个维度的企业数

            for dimension_name in dimension_list:
                if dimension_name in dimension_companies:
                    companies = dimension_companies[dimension_name]
                    if companies:  # 只统计有企业的维度
                        category_companies.update(companies)
                        included_dimensions.append(dimension_name)
                        dimension_company_counts[dimension_name] = len(companies)

            if not category_companies:
                print(f"  ✗ {category_name}: 无数据")
                continue

            category_companies = list(category_companies)

            # 统计该大类的数据
            df_category = df_total[df_total['工作单位'].isin(category_companies)]

            category_results.append({
                '大类': category_name,
                '培训班名称': f'{category_name}大型外训',
                '包含维度': included_dimensions,
                '维度详情': '、'.join([f"{d}({dimension_company_counts[d]}家)" for d in included_dimensions]),
                '企业名单': category_companies,
                '企业数（去重）': len(category_companies),
                '事故数': len(df_category),
                '基金总支出': df_category['基金总支出'].sum() if '基金总支出' in df_category.columns else 0
            })

            print(f"  ✓ {category_name}: {len(category_companies)}家企业（去重）")
            print(f"    包含维度: {', '.join([f'{d}({dimension_company_counts[d]}家)' for d in included_dimensions])}")

        # ========== 步骤3：生成汇总表和企业明细表 ==========
        print("\n步骤3：生成汇总表和企业明细表...")

        training_summary = []
        enterprise_details = []
        dimension_detail_list = []  # 新增：13个维度的详细统计

        for category_result in category_results:
            # 计算24年工伤数
            df_category_2024 = df_total[
                (df_total['工作单位'].isin(category_result['企业名单'])) & (df_total['年份'] == 2024)]
            accidents_2024 = len(df_category_2024)

            training_summary.append({
                '大类': category_result['大类'],
                '培训班名称': category_result['培训班名称'],
                '包含维度数': len(category_result['包含维度']),
                '维度详情': category_result['维度详情'],
                '企业家数（去重）': category_result['企业数（去重）'],
                '企业家数占比全市': f"{category_result['企业数（去重）'] / total_companies:.2%}" if total_companies > 0 else "0.00%",
                '合计工伤数': category_result['事故数'],
                '24年工伤数': accidents_2024,
                '合计工伤数占比全市': f"{category_result['事故数'] / total_accidents:.2%}" if total_accidents > 0 else "0.00%",
                '基金总支出': category_result['基金总支出'],
                '基金总支出占比全市': f"{category_result['基金总支出'] / total_fund:.2%}" if total_fund > 0 else "0.00%"
            })

            # 生成企业明细
            for company in category_result['企业名单']:
                df_company = df_total[df_total['工作单位'] == company]
                if not df_company.empty:
                    latest_record = df_company.sort_values('年份', ascending=False).iloc[0]

                    # 安全获取企业规模
                    company_size = latest_record.get('企业规模', '未知') if '企业规模' in df_company.columns else '未知'
                    if pd.isna(company_size) or company_size == '':
                        company_size = '未知'

                    # 安全获取参保人数
                    insured_count = 0
                    if '参保人数' in df_company.columns:
                        insured_val = latest_record.get('参保人数', 0)
                        if pd.notna(insured_val):
                            try:
                                insured_count = int(insured_val)
                            except (ValueError, TypeError):
                                insured_count = 0

                    # 计算24年工伤数
                    df_company_2024 = df_company[df_company['年份'] == 2024]
                    accidents_2024 = len(df_company_2024)

                    enterprise_details.append({
                        '大类': category_result['大类'],
                        '培训班名称': category_result['培训班名称'],
                        '企业名称': company,
                        '所属行业': latest_record.get('行业', '未知'),
                        '企业规模': company_size,
                        '参保人数': insured_count,
                        '合计工伤数': len(df_company),
                        '24年工伤数': accidents_2024,
                        '基金总支出': df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0
                    })

            # 生成13个维度的详细统计（展示每个维度的数据）
            for dimension_name in category_result['包含维度']:
                if dimension_name in dimension_stats:
                    # 计算该维度24年工伤数
                    dimension_companies_list = dimension_companies.get(dimension_name, [])
                    df_dimension_2024 = df_total[
                        (df_total['工作单位'].isin(dimension_companies_list)) & (df_total['年份'] == 2024)]
                    dimension_accidents_2024 = len(df_dimension_2024)

                    dimension_detail_list.append({
                        '所属大类': category_result['大类'],
                        '维度名称': dimension_name,
                        '企业家数': dimension_stats[dimension_name]['企业数'],
                        '企业家数占比全市': f"{dimension_stats[dimension_name]['企业数'] / total_companies:.2%}" if total_companies > 0 else "0.00%",
                        '合计工伤数': dimension_stats[dimension_name]['事故数'],
                        '24年工伤数': dimension_accidents_2024,
                        '合计工伤数占比全市': f"{dimension_stats[dimension_name]['事故数'] / total_accidents:.2%}" if total_accidents > 0 else "0.00%",
                        '基金总支出': dimension_stats[dimension_name]['基金总支出'],
                        '基金总支出占比全市': f"{dimension_stats[dimension_name]['基金总支出'] / total_fund:.2%}" if total_fund > 0 else "0.00%"
                    })

        df_training_summary = pd.DataFrame(training_summary)
        df_enterprise_details = pd.DataFrame(enterprise_details)
        df_dimension_details = pd.DataFrame(dimension_detail_list)

        if not df_enterprise_details.empty:
            df_enterprise_details = df_enterprise_details.sort_values(['大类', '合计工伤数'], ascending=[True, False])

        if not df_dimension_details.empty:
            df_dimension_details = df_dimension_details.sort_values(['所属大类', '合计工伤数'], ascending=[True, False])

        # ========== 汇总统计 ==========
        print("\n" + "=" * 60)
        print("外训产品匹配分析完成")
        print("=" * 60)
        print(f"  培训班总数: {len(category_results)} 场（5大类）")
        total_unique_companies = len(set().union(*[set(r['企业名单']) for r in category_results]))
        print(f"  覆盖企业总数（全局去重）: {total_unique_companies} 家")
        print(f"  包含维度总数: {len(dimension_detail_list)} 个")

        # 生成筛选逻辑说明
        selection_logic = pd.DataFrame([
            {'步骤': '数据来源', '说明': '从聚类汇总表中提取13个维度的前3簇企业'},
            {'步骤': '大类聚合', '说明': '将13个维度聚合为5大类：人因类、物因类、环境类、管理类、其他类'},
            {'步骤': '企业去重', '说明': '每个大类内的企业去重（同一企业在多个维度出现只计算一次）'},
            {'步骤': '维度展示', '说明': '在汇总表中展示每个大类包含的具体维度及其企业数'},
            {'步骤': '13维度明细', '说明': '单独输出13个维度的详细统计表，展示每个维度的数据'},
            {'步骤': '占比计算', '说明': '计算企业家数占比全市、合计工伤数占比全市、基金总支出占比全市'}
        ])

        return {
            '外训类型汇总统计（5大类）': df_training_summary,
            '外训13维度详细统计': df_dimension_details,
            '外训企业明细': df_enterprise_details,
            '外训_筛选逻辑说明': selection_logic
        }

        if not all_training_types:
            print("\n未找到符合外训产品匹配条件的数据")
            return {}

        # 生成汇总表
        df_training_summary = pd.DataFrame(all_training_types)
        df_company_details = pd.DataFrame(all_company_details)

        # 调整列顺序（确保按要求的顺序）
        summary_cols = ['维度', '外训类型', '企业家数', '企业家数占比全市', '合计工伤数', '合计工伤数占比全市',
                        '基金总支出', '基金总支出占比全市']
        df_training_summary = df_training_summary[summary_cols]

        # 调试信息：打印DataFrame的列名和前几行
        print(f"\n  外训类型汇总统计表列名: {df_training_summary.columns.tolist()}")
        print(f"  外训类型汇总统计表行数: {len(df_training_summary)}")
        if not df_training_summary.empty:
            print(f"  外训类型汇总统计表前3行:")
            print(df_training_summary.head(3).to_string())

        # 按企业家数排序
        df_training_summary = df_training_summary.sort_values('企业家数', ascending=False)
        df_company_details = df_company_details.sort_values(['外训类型', '合计工伤数'], ascending=[True, False])

        print("\n" + "=" * 60)
        print("外训产品匹配分析完成")
        print("=" * 60)
        print(f"  共识别 {len(all_training_types)} 种外训类型")
        print(f"  涉及企业 {len(df_company_details)} 家次")

        # 生成筛选逻辑说明
        selection_logic = pd.DataFrame([
            {'步骤': '数据来源', '说明': '从聚类汇总表中提取数据'},
            {'步骤': '外训类型',
             '说明': '根据sheet名称确定外训类型（如"设备设施的直接原因"对应"设备设施导致工伤大型外训"）'},
            {'步骤': '企业筛选', '说明': '每个外训类型取"簇包含数据行数"列前3簇'},
            {'步骤': '企业提取', '说明': '从"工作单位_列表"中提取前3簇的所有企业'},
            {'步骤': '去重合并', '说明': '合并前3簇的企业名单并去重'},
            {'步骤': '数据匹配', '说明': '与工伤数据表匹配，计算事故数、基金支出等指标'},
            {'步骤': '占比计算', '说明': '计算企业家数占比全市、合计工伤数占比全市、基金总支出占比全市'},
            {'步骤': '排序规则', '说明': '按企业家数降序排序'}
        ])
        return {
            '外训类型汇总统计': df_training_summary,
            '13维度外训企业明细表': df_company_details,
            '外训_筛选逻辑说明': selection_logic
        }

    except FileNotFoundError:
        print(f"  错误: 找不到聚类汇总表文件 {cluster_file_path}")
        return {}
    except Exception as e:
        print(f"  处理聚类汇总表时发生错误: {e}")
        import traceback
        traceback.print_exc()
        return {}


def get_dimension_category(dimension_name, dimension_groups):
    """获取维度所属的大类"""
    for category, dimensions in dimension_groups.items():
        if dimension_name in dimensions:
            return category
    return '其他类'


# ==========================================

def match_training_transfer_product(df, years, critical_companies=None):
    """
    智助转训产品数据特征匹配（新逻辑-无评分制）

    产品定位：
    - 针对伤害事故频发、人员伤亡率高的重点企业
    - 通过培训企业安全管理人员，再由他们转训企业员工

    行业限制：
    只关注重点行业【制造业、建筑业、采矿业、交通运输业、交通运输/仓储/邮政业、
    水利/环境/公共设施管理业、电力/热力/燃气/水生产和供应业】

    维度一：人伤因素高发企业
    ①操作路径：
      先按"人伤"指标（最主要原因列中的人与作业的直接原因）对企业进行排序
      （人与作业的直接原因在该企业的占比≥30%的然后排序）
      → 聚类分析其行业分布
      → 叠加规模筛选
      → 得出目标企业清单与数量
    ②筛选指标：
      A."人伤"高：以"人伤"导致的事故事件数量为核心指标，同时参考"人伤"相关的基金支出金额
      B.行业归属：分析这些"人伤"高发企业集中在哪些行业
      C.企业规模：重点关注有一定规模（不低于150人）的企业或企业规模为中型、大型的企业
                  若规模小，人数少则开展此培训意义有限

    维度二：能善后的伤害表现的企业
    ①操作路径：
      能善后的伤害表现占比≥40%且≥3起识别企业 → 得出另一份目标企业清单
    ②筛选指标：
      A.伤害表现：特定伤害类型（如需要急救的创伤、骨折等）的事故起数
      B.基金支出：相关伤害类型的基金支出情况
      C.企业规模：重点关注有一定规模（不低于150人）的企业或企业规模为中型、大型的企业
                  若规模小，人数少则开展此培训意义有限
    """
    print("\n" + "=" * 60)
    print("启动 智助转训产品匹配分析（新逻辑-无评分制）")
    print("=" * 60)

    # 计算年份数
    year_count = len(years)
    print(f"  分析年份: {years[0]}-{years[-1]}年，共{year_count}年")

    # 重点行业
    focus_industries = [
        '制造业', '建筑业', '采矿业',
        '交通运输业', '交通运输、仓储和邮政业',
        '水利、环境和公共设施管理业',
        '电力、热力、燃气及水生产和供应业'
    ]

    print(f"  重点行业: {', '.join(focus_industries)}")
    print(f"  规模筛选: 参保人数≥150人 或 企业规模为中型/大型")

    # 先筛选重点行业的数据
    df_focus = df[df['行业'].apply(lambda x: any(ind in str(x) for ind in focus_industries))]

    if df_focus.empty:
        print("  未找到重点行业的数据")
        return {}

    print(f"  重点行业企业数: {df_focus['工作单位'].nunique()} 家")
    print(f"  重点行业工伤数: {len(df_focus)} 起")

    # ========== 维度一：人伤因素高发企业 ==========
    print("\n" + "=" * 60)
    print("维度一：人伤因素高发企业")
    print("=" * 60)

    dimension1_results = []

    # 检查是否有"最主要原因"列
    if '最主要原因' in df_focus.columns:
        # 筛选"人与作业的直接原因"
        df_human_factor = df_focus[df_focus['最主要原因'].str.contains('人与作业的直接原因', na=False)]

        if not df_human_factor.empty:
            print(f"  人伤因素工伤数: {len(df_human_factor)} 起")

            # 按企业统计，计算人伤占比
            company_human_stats = []
            for company in df_human_factor['工作单位'].unique():
                df_company = df_focus[df_focus['工作单位'] == company]
                df_company_human = df_human_factor[df_human_factor['工作单位'] == company]

                total_injuries = len(df_company)
                human_injuries = len(df_company_human)
                human_ratio = human_injuries / total_injuries if total_injuries > 0 else 0

                # 只保留人伤占比≥30%的企业
                if human_ratio < 0.3:
                    continue

                # 获取企业信息
                latest_record = df_company.sort_values('年份', ascending=False).iloc[0]
                insured_count = latest_record.get('参保人数', 0) if '参保人数' in df_company.columns else 0
                company_size = latest_record.get('企业规模', '') if '企业规模' in df_company.columns else ''
                industry = latest_record.get('行业', '未知')

                # 规模筛选：参保人数≥150人 或 企业规模为中型/大型
                # 即使企业规模为小型或空，但参保人数≥150人也要保留
                # 同样参保人数<150人但企业规模为中型/大型也要保留
                meets_size_requirement = (insured_count >= 150) or (company_size in ['中型', '大型'])

                if not meets_size_requirement:
                    continue

                # 计算基金支出
                fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0
                human_fund = df_company_human['基金总支出'].sum() if '基金总支出' in df_company_human.columns else 0

                company_human_stats.append({
                    'company': company,
                    'industry': industry,
                    'insured_count': insured_count,
                    'company_size': company_size,
                    'total_injuries': total_injuries,
                    'human_injuries': human_injuries,
                    'human_ratio': human_ratio,
                    'fund_total': fund_total,
                    'human_fund': human_fund
                })

            # 按人伤工伤数排序
            company_human_stats.sort(key=lambda x: x['human_injuries'], reverse=True)

            # 行业聚类分析
            industry_distribution = {}
            for stat in company_human_stats:
                ind = stat['industry']
                if ind not in industry_distribution:
                    industry_distribution[ind] = {
                        'count': 0,
                        'total_human_injuries': 0,
                        'total_human_fund': 0
                    }
                industry_distribution[ind]['count'] += 1
                industry_distribution[ind]['total_human_injuries'] += stat['human_injuries']
                industry_distribution[ind]['total_human_fund'] += stat['human_fund']

            print(f"\n  行业分布分析（人伤占比≥30%且规模达标）:")
            for ind, stats in sorted(industry_distribution.items(), key=lambda x: x[1]['total_human_injuries'],
                                     reverse=True):
                print(
                    f"    {ind}: {stats['count']}家企业, {stats['total_human_injuries']}起人伤, 基金{stats['total_human_fund']:.0f}元")

            # 生成结果
            for stat in company_human_stats:
                # 计算24年工伤数
                df_company_all = df_focus[df_focus['工作单位'] == stat['company']]
                df_company_2024 = df_company_all[df_company_all['年份'] == 2024]
                accidents_2024 = len(df_company_2024)

                dimension1_results.append({
                    '维度': '维度一-人伤因素',
                    '企业名称': stat['company'],
                    '所属行业': stat['industry'],
                    '参保人数': int(stat['insured_count']) if stat['insured_count'] > 0 else 0,
                    '企业规模': stat['company_size'] if stat['company_size'] else '未知',
                    '合计工伤数': stat['total_injuries'],
                    '24年工伤数': accidents_2024,
                    '人伤工伤数': stat['human_injuries'],
                    '人伤占比': f"{stat['human_ratio']:.2%}",
                    '基金总支出': stat['fund_total'],
                    '人伤基金支出': stat['human_fund'],
                    '人伤基金占比': f"{stat['human_fund'] / stat['fund_total']:.2%}" if stat[
                                                                                            'fund_total'] > 0 else "0.00%"
                })

            print(f"\n  维度一筛选完成: {len(dimension1_results)} 家企业")
        else:
            print("  未找到人伤因素的工伤数据")
    else:
        print("  警告：数据中缺少'最主要原因'列，跳过维度一分析")

    # ========== 维度二：能善后伤害表现集中企业 ==========
    print("\n" + "=" * 60)
    print("维度二：能善后伤害表现集中企业")
    print("=" * 60)

    dimension2_results = []

    # 能善后的伤害表现
    recoverable_types = ['骨折', '离断伤', '颅脑损伤', '烧灼烫伤', '眼损伤', '中毒', '休克', '电击伤']

    if '伤害表现' in df_focus.columns:
        # 筛选能善后的伤害表现
        df_recoverable = df_focus[df_focus['伤害表现'].apply(
            lambda x: any(rt in str(x) for rt in recoverable_types)
        )]

        if not df_recoverable.empty:
            print(f"  能善后伤害工伤数: {len(df_recoverable)} 起")

            # 按企业统计
            for company in df_recoverable['工作单位'].unique():
                df_company = df_focus[df_focus['工作单位'] == company]
                df_company_recoverable = df_recoverable[df_recoverable['工作单位'] == company]

                total_injuries = len(df_company)
                recoverable_injuries = len(df_company_recoverable)
                recoverable_ratio = recoverable_injuries / total_injuries if total_injuries > 0 else 0

                # 只保留能善后伤害占比≥35%且事故数≥3起的企业
                if recoverable_ratio < 0.35 or recoverable_injuries < 3:
                    continue

                # 获取企业信息
                latest_record = df_company.sort_values('年份', ascending=False).iloc[0]
                insured_count = latest_record.get('参保人数', 0) if '参保人数' in df_company.columns else 0
                company_size = latest_record.get('企业规模', '') if '企业规模' in df_company.columns else ''
                industry = latest_record.get('行业', '未知')

                # 规模筛选：参保人数≥150人 或 企业规模为中型/大型
                # 即使企业规模为小型或空，但参保人数≥150人也要保留
                # 同样参保人数<150人但企业规模为中型/大型也要保留
                meets_size_requirement = (insured_count >= 150) or (company_size in ['中型', '大型'])

                if not meets_size_requirement:
                    continue

                # 计算基金支出
                fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0
                recoverable_fund = df_company_recoverable[
                    '基金总支出'].sum() if '基金总支出' in df_company_recoverable.columns else 0

                # 统计伤害表现类型
                manifestations = df_company_recoverable['伤害表现'].value_counts().head(3)
                manifestation_str = '、'.join([f"{m}({c}起)" for m, c in manifestations.items()])

                # 计算24年工伤数
                df_company_2024 = df_company[df_company['年份'] == 2024]
                accidents_2024 = len(df_company_2024)

                dimension2_results.append({
                    '维度': '维度二-能善后伤害',
                    '企业名称': company,
                    '所属行业': industry,
                    '参保人数': int(insured_count) if insured_count > 0 else 0,
                    '企业规模': company_size if company_size else '未知',
                    '合计工伤数': total_injuries,
                    '24年工伤数': accidents_2024,
                    '能善后工伤数': recoverable_injuries,
                    '能善后占比': f"{recoverable_ratio:.2%}",
                    '基金总支出': fund_total,
                    '能善后基金支出': recoverable_fund,
                    '能善后基金占比': f"{recoverable_fund / fund_total:.2%}" if fund_total > 0 else "0.00%",
                    '主要伤害表现': manifestation_str
                })

            print(f"  维度二筛选完成: {len(dimension2_results)} 家企业（能善后占比≥35%且≥3起，规模达标）")
        else:
            print("  未找到能善后伤害的工伤数据")
    else:
        print("  警告：数据中缺少'伤害表现'列，跳过维度二分析")

    # ========== 合并两个维度的结果 ==========
    all_results = dimension1_results + dimension2_results

    if not all_results:
        print("\n未找到符合智助转训产品匹配条件的企业")
        return {}

    df_matching = pd.DataFrame(all_results)

    # 按人伤工伤数（维度一）或能善后工伤数（维度二）降序排序
    df_matching = df_matching.sort_values(['维度', '合计工伤数'], ascending=[True, False])

    # 拆分为两张表
    df_dimension1 = pd.DataFrame(dimension1_results) if dimension1_results else pd.DataFrame()
    df_dimension2 = pd.DataFrame(dimension2_results) if dimension2_results else pd.DataFrame()

    # 维度一排序
    if not df_dimension1.empty:
        df_dimension1 = df_dimension1.sort_values('人伤工伤数', ascending=False)

    # 维度二排序
    if not df_dimension2.empty:
        df_dimension2 = df_dimension2.sort_values('能善后工伤数', ascending=False)

    print("\n" + "=" * 60)
    print("智助转训产品匹配分析完成")
    print("=" * 60)
    print(f"  维度一（人伤因素）: {len(dimension1_results)} 家企业")
    print(f"  维度二（能善后伤害）: {len(dimension2_results)} 家企业")
    print(f"  合计: {len(df_matching)} 家企业")

    # 生成统计分析
    # 按维度统计
    dimension_stats = df_matching.groupby('维度').agg({
        '企业名称': 'count',
        '合计工伤数': 'sum',
        '基金总支出': 'sum'
    }).reset_index()
    dimension_stats.columns = ['维度', '企业数', '合计工伤数', '基金总支出']

    # 按行业统计
    industry_stats = df_matching.groupby('所属行业').agg({
        '企业名称': 'count',
        '合计工伤数': 'sum',
        '基金总支出': 'sum'
    }).reset_index()
    industry_stats.columns = ['行业', '匹配企业数', '合计工伤数', '基金总支出']
    industry_stats = industry_stats.sort_values('匹配企业数', ascending=False)

    # 按行业生成培训需求分析
    training_demand = []
    for industry in df_matching['所属行业'].unique():
        df_ind = df_matching[df_matching['所属行业'] == industry]

        # 统计该行业需要培训的企业数和人数
        total_companies = len(df_ind)
        total_trainees = total_companies  # 每家企业至少1名培训师

        # 估算培训场次（每场60人）
        training_sessions = (total_trainees + 59) // 60  # 向上取整

        training_demand.append({
            '行业': industry,
            '匹配企业数': total_companies,
            '需培训人数': total_trainees,
            '建议培训场次': training_sessions,
            '合计工伤数': df_ind['合计工伤数'].sum(),
            '基金总支出': df_ind['基金总支出'].sum()
        })

    df_training_demand = pd.DataFrame(training_demand) if training_demand else pd.DataFrame()
    if not df_training_demand.empty:
        df_training_demand = df_training_demand.sort_values('匹配企业数', ascending=False)

    # 生成筛选逻辑说明
    selection_logic = pd.DataFrame([
        {'步骤': '行业限制', '说明': f'只关注重点行业：{", ".join(focus_industries)}'},
        {'步骤': '规模筛选', '说明': '参保人数≥150人 或 企业规模为中型/大型（两个条件满足其一即可）'},
        {'步骤': '维度一-操作路径', '说明': '按"人伤"指标对企业排序（人伤占比≥30%）→ 聚类分析行业分布 → 叠加规模筛选'},
        {'步骤': '维度一-筛选指标', '说明': 'A."人伤"高：人伤事故数量+基金支出；B.行业归属；C.企业规模≥150人或中型/大型'},
        {'步骤': '维度二-操作路径', '说明': '能善后伤害表现占比≥35%且≥3起 → 得出目标企业清单'},
        {'步骤': '维度二-筛选指标', '说明': 'A.伤害表现：特定伤害类型事故起数；B.基金支出；C.企业规模≥150人或中型/大型'},
        {'步骤': '维度二-能善后伤害', '说明': '骨折、离断伤、颅脑损伤、烧灼烫伤、眼损伤、中毒、休克、电击伤'},
        {'步骤': '排序规则', '说明': '维度一按人伤工伤数降序，维度二按能善后工伤数降序'}
    ])

    return {
        '智助转训匹配企业名单_维度一': df_dimension1,
        '智助转训匹配企业名单_维度二': df_dimension2,
        '智助转训_按维度统计': dimension_stats,
        '智助转训_按行业统计': industry_stats,
        '智助转训_培训需求分析': df_training_demand,
        '智助转训_筛选逻辑说明': selection_logic
    }


def generate_product_summary(df_total, concentration_df, critical_companies, key_treatment_companies,
                             self_inspection_results, training_transfer_results, digital_human_results=None,
                             internal_training_df=None, external_training_results=None):
    """
    生成产品清单汇总表及各产品筛选步骤说明

    参数:
    - df_total: 全量数据
    - concentration_df: 集中度分析结果
    - critical_companies: 重中之重企业名单
    - key_treatment_companies: 重点治理企业名单
    - self_inspection_results: 智查自纠产品匹配结果
    - training_transfer_results: 智助转训产品匹配结果
    - digital_human_results: 数智人产品匹配结果
    - internal_training_df: 内训企业名单
    - external_training_results: 外训产品匹配结果

    返回:
    - dict: 包含产品清单汇总表和各产品筛选步骤说明
    """
    print("\n" + "=" * 60)
    print("生成产品清单汇总")
    print("=" * 60)

    # 计算全市总数
    total_companies = df_total['工作单位'].nunique()
    total_injuries = len(df_total)
    total_fund = df_total['基金总支出'].sum() if '基金总支出' in df_total.columns else 0

    product_summary = []

    # 1. 数智人（使用新的匹配函数结果）
    if digital_human_results and '数智人匹配企业名单' in digital_human_results:
        df_digital = digital_human_results['数智人匹配企业名单']
        if not df_digital.empty:
            digital_companies_list = df_digital['企业名称'].unique().tolist()  # 使用unique()去重
            df_digital_data = df_total[df_total['工作单位'].isin(digital_companies_list)]

            digital_count = len(digital_companies_list)  # 统计去重后的企业数
            digital_injuries = len(df_digital_data)
            digital_fund = df_digital_data['基金总支出'].sum() if '基金总支出' in df_digital_data.columns else 0

            product_summary.append({
                '产品名称': '数智人',
                '企业家数': digital_count,
                '企业家数占比': f"{digital_count / total_companies:.2%}" if total_companies > 0 else "0.00%",
                '合计工伤数': digital_injuries,
                '工伤数量占比全市': f"{digital_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
                '基金总支出': digital_fund,
                '基金支出占比全市': f"{digital_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
                '带动全市下降工伤数': '',
                '成本': '',
                '投资回报': ''
            })
            print(f"  数智人: {digital_count}家企业, {digital_injuries}起工伤")
    else:
        # 兼容旧逻辑：如果没有数智人匹配结果，使用集中度分析
        if not concentration_df.empty:
            concentration_total = concentration_df[concentration_df['统计年份'].str.contains('合计数据集')]
            if not concentration_total.empty:
                row_50 = concentration_total[concentration_total['工伤占比'] == '50%']
                if not row_50.empty:
                    shuzhiren_companies = int(row_50.iloc[0]['企业家数'])
                    shuzhiren_injuries = int(row_50.iloc[0]['工伤数'])
                    shuzhiren_fund = float(row_50.iloc[0]['基金总支出'])

                    product_summary.append({
                        '产品名称': '数智人',
                        '企业家数': shuzhiren_companies,
                        '企业家数占比': f"{shuzhiren_companies / total_companies:.2%}" if total_companies > 0 else "0.00%",
                        '合计工伤数': shuzhiren_injuries,
                        '工伤数量占比全市': f"{shuzhiren_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
                        '基金总支出': shuzhiren_fund,
                        '基金支出占比全市': f"{shuzhiren_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
                        '带动全市下降工伤数': '',
                        '成本': '',
                        '投资回报': ''
                    })
                    print(f"  数智人(集中度): {shuzhiren_companies}家企业, {shuzhiren_injuries}起工伤")

    # 2. 工伤预防管家服务（重中之重企业）
    if critical_companies:
        df_critical = df_total[df_total['工作单位'].isin(critical_companies)]
        critical_count = len(critical_companies)
        critical_injuries = len(df_critical)
        critical_fund = df_critical['基金总支出'].sum() if '基金总支出' in df_critical.columns else 0

        product_summary.append({
            '产品名称': '工伤预防管家服务',
            '企业家数': critical_count,
            '企业家数占比': f"{critical_count / total_companies:.2%}" if total_companies > 0 else "0.00%",
            '合计工伤数': critical_injuries,
            '工伤数量占比全市': f"{critical_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
            '基金总支出': critical_fund,
            '基金支出占比全市': f"{critical_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
            '带动全市下降工伤数': '',
            '成本': '',
            '投资回报': ''
        })
        print(f"  工伤预防管家服务: {critical_count}家企业, {critical_injuries}起工伤")

    # 3. 动态精准治理（重点治理企业）
    if key_treatment_companies:
        df_treatment = df_total[df_total['工作单位'].isin(key_treatment_companies)]
        treatment_count = len(key_treatment_companies)
        treatment_injuries = len(df_treatment)
        treatment_fund = df_treatment['基金总支出'].sum() if '基金总支出' in df_treatment.columns else 0

        product_summary.append({
            '产品名称': '动态精准治理',
            '企业家数': treatment_count,
            '企业家数占比': f"{treatment_count / total_companies:.2%}" if total_companies > 0 else "0.00%",
            '合计工伤数': treatment_injuries,
            '工伤数量占比全市': f"{treatment_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
            '基金总支出': treatment_fund,
            '基金支出占比全市': f"{treatment_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
            '带动全市下降工伤数': '',
            '成本': '',
            '投资回报': ''
        })
        print(f"  动态精准治理: {treatment_count}家企业, {treatment_injuries}起工伤")

    # 4. 智助转训（合并两个维度）
    if training_transfer_results:
        # 合并维度一和维度二的企业名单
        training_companies_list = []

        if '智助转训匹配企业名单_维度一' in training_transfer_results:
            df_training_d1 = training_transfer_results['智助转训匹配企业名单_维度一']
            if not df_training_d1.empty:
                training_companies_list.extend(df_training_d1['企业名称'].unique().tolist())

        if '智助转训匹配企业名单_维度二' in training_transfer_results:
            df_training_d2 = training_transfer_results['智助转训匹配企业名单_维度二']
            if not df_training_d2.empty:
                training_companies_list.extend(df_training_d2['企业名称'].unique().tolist())

        # 去重
        training_companies_list = list(set(training_companies_list))

        if training_companies_list:
            df_training_data = df_total[df_total['工作单位'].isin(training_companies_list)]

            training_count = len(training_companies_list)  # 统计去重后的企业数
            training_injuries = len(df_training_data)
            training_fund = df_training_data['基金总支出'].sum() if '基金总支出' in df_training_data.columns else 0

            product_summary.append({
                '产品名称': '智助转训',
                '企业家数': training_count,
                '企业家数占比': f"{training_count / total_companies:.2%}" if total_companies > 0 else "0.00%",
                '合计工伤数': training_injuries,
                '工伤数量占比全市': f"{training_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
                '基金总支出': training_fund,
                '基金支出占比全市': f"{training_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
                '带动全市下降工伤数': '',
                '成本': '',
                '投资回报': ''
            })
            print(f"  智助转训: {training_count}家企业, {training_injuries}起工伤")

    # 5. 智查自纠
    if self_inspection_results and '智查自纠匹配企业名单' in self_inspection_results:
        df_inspection = self_inspection_results['智查自纠匹配企业名单']
        if not df_inspection.empty:
            inspection_companies_list = df_inspection['企业名称'].unique().tolist()  # 使用unique()去重
            df_inspection_data = df_total[df_total['工作单位'].isin(inspection_companies_list)]

            inspection_count = len(inspection_companies_list)  # 统计去重后的企业数
            inspection_injuries = len(df_inspection_data)
            inspection_fund = df_inspection_data[
                '基金总支出'].sum() if '基金总支出' in df_inspection_data.columns else 0

            product_summary.append({
                '产品名称': '智查自纠',
                '企业家数': inspection_count,
                '企业家数占比': f"{inspection_count / total_companies:.2%}" if total_companies > 0 else "0.00%",
                '合计工伤数': inspection_injuries,
                '工伤数量占比全市': f"{inspection_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
                '基金总支出': inspection_fund,
                '基金支出占比全市': f"{inspection_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
                '带动全市下降工伤数': '',
                '成本': '',
                '投资回报': ''
            })
            print(f"  智查自纠: {inspection_count}家企业, {inspection_injuries}起工伤")

    # 6. 内训企业（新增）
    if internal_training_df is not None and not internal_training_df.empty:
        internal_training_companies_list = internal_training_df['工作单位'].unique().tolist()  # 使用unique()去重
        df_internal_training_data = df_total[df_total['工作单位'].isin(internal_training_companies_list)]

        internal_training_count = len(internal_training_companies_list)  # 统计去重后的企业数
        internal_training_injuries = len(df_internal_training_data)
        internal_training_fund = df_internal_training_data[
            '基金总支出'].sum() if '基金总支出' in df_internal_training_data.columns else 0

        product_summary.append({
            '产品名称': '内训企业',
            '企业家数': internal_training_count,
            '企业家数占比': f"{internal_training_count / total_companies:.2%}" if total_companies > 0 else "0.00%",
            '合计工伤数': internal_training_injuries,
            '工伤数量占比全市': f"{internal_training_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
            '基金总支出': internal_training_fund,
            '基金支出占比全市': f"{internal_training_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
            '带动全市下降工伤数': '',
            '成本': '',
            '投资回报': ''
        })
        print(f"  内训企业: {internal_training_count}家企业, {internal_training_injuries}起工伤")

    # 7. 外训产品（新增）
    if external_training_results and '外训类型汇总统计' in external_training_results:
        df_external = external_training_results['外训类型汇总统计']

        # 调试信息
        print(f"  外训类型汇总统计表类型: {type(df_external)}")
        print(f"  外训类型汇总统计表是否为DataFrame: {isinstance(df_external, pd.DataFrame)}")

        if isinstance(df_external, pd.DataFrame) and not df_external.empty:
            # 检查列名是否存在
            print(f"  外训类型汇总统计表列名: {df_external.columns.tolist()}")
            print(f"  外训类型汇总统计表前3行:")
            print(df_external.head(3))

            # 外训产品按类型统计，这里汇总所有外训类型
            # 使用安全的方式获取列值
            try:
                external_total_companies = df_external['企业家数'].sum() if '企业家数' in df_external.columns else 0
                external_total_injuries = df_external['合计工伤数'].sum() if '合计工伤数' in df_external.columns else 0
                external_total_fund = df_external['基金总支出'].sum() if '基金总支出' in df_external.columns else 0
            except Exception as e:
                print(f"  警告: 读取外训类型汇总统计表数据时出错: {e}")
                import traceback
                traceback.print_exc()
                external_total_companies = 0
                external_total_injuries = 0
                external_total_fund = 0

            # 注意：由于一家企业可能出现在多个外训类型中，这里的企业家数是累计值
            # 如果需要去重统计，需要从企业明细表中提取
            if '外训企业明细' in external_training_results:
                df_external_detail = external_training_results['外训企业明细']
                if not df_external_detail.empty:
                    external_unique_companies = df_external_detail['企业名称'].unique().tolist()
                    external_unique_count = len(external_unique_companies)

                    # 重新计算去重后的工伤数和基金支出
                    df_external_data = df_total[df_total['工作单位'].isin(external_unique_companies)]
                    external_injuries = len(df_external_data)
                    external_fund = df_external_data[
                        '基金总支出'].sum() if '基金总支出' in df_external_data.columns else 0
                else:
                    external_unique_count = external_total_companies
                    external_injuries = external_total_injuries
                    external_fund = external_total_fund
            else:
                external_unique_count = external_total_companies
                external_injuries = external_total_injuries
                external_fund = external_total_fund

            product_summary.append({
                '产品名称': '外训产品',
                '企业家数': external_unique_count,
                '企业家数占比': f"{external_unique_count / total_companies:.2%}" if total_companies > 0 else "0.00%",
                '合计工伤数': external_injuries,
                '工伤数量占比全市': f"{external_injuries / total_injuries:.2%}" if total_injuries > 0 else "0.00%",
                '基金总支出': external_fund,
                '基金支出占比全市': f"{external_fund / total_fund:.2%}" if total_fund > 0 else "0.00%",
                '带动全市下降工伤数': '',
                '成本': '',
                '投资回报': ''
            })
            print(
                f"  外训产品: {external_unique_count}家企业（去重）, {external_injuries}起工伤, {len(df_external)}种外训类型")

    df_product_summary = pd.DataFrame(product_summary)

    if df_product_summary.empty:
        print("  未生成产品清单（无匹配数据）")
    else:
        print(f"\n产品清单生成完成，共 {len(df_product_summary)} 个产品")

    # ========== 生成各产品筛选步骤说明 ==========
    product_selection_steps = {}

    # 1. 数智人筛选步骤说明
    digital_human_steps = [
        {'步骤': '数智人产品筛选步骤', '说明': ''},
        {'步骤': '产品定义', '说明': '整合工伤安抚咨询、事故认定、待遇支付等流程的智能化、一体化服务产品'},
        {'步骤': '核心价值',
         '说明': '对企业：简化工伤申报与处理流程，提升效率，降低管理成本；对人社部门：优化内部处理流程，提升行政效能'},
        {'步骤': '步骤1', '说明': '排除偶发性企业：过去三年内仅发生1起工伤事故的企业'},
        {'步骤': '步骤2', '说明': 'A类企业：连续3年每年均发生工伤，权重60%'},
        {'步骤': '步骤3', '说明': 'B类企业：近两年连续发生且工伤总数≥3起，权重25%'},
        {'步骤': '步骤4', '说明': 'C类企业：近一年发生超过2起，权重15%'},
        {'步骤': '步骤5', '说明': '年度偏离度计算：(max-min)/平均值'},
        {'步骤': '步骤6', '说明': '排序：按类别权重、基金支出、企业规模排序'}
    ]
    product_selection_steps['数智人'] = pd.DataFrame(digital_human_steps)

    # 2. 智查自纠筛选步骤说明
    self_inspection_steps = [
        {'步骤': '智查自纠产品筛选步骤', '说明': ''},
        {'步骤': '产品定义', '说明': '针对长尾企业的自查自纠产品，帮助企业识别和整改安全隐患'},
        {'步骤': '步骤1', '说明': '确定重点行业：按事故数70%+基金支出30%综合评分，选取前5行业'},
        {'步骤': '步骤2', '说明': '筛选长尾企业：排除工伤贡献度前20%的头部企业'},
        {'步骤': '步骤3', '说明': '计算核心指标：风险数=mean(隐患数)+事故总数、致害源种类数、主要致害源基金占比'},
        {'步骤': '步骤4', '说明': '加权评分：Score = 40%×风险数 + 30%×致害源集中度 + 30%×基金占比（归一化处理）'},
        {'步骤': '步骤5', '说明': '推荐等级：强烈推荐≥70分'}
    ]
    product_selection_steps['智查自纠'] = pd.DataFrame(self_inspection_steps)

    # 3. 工伤预防管家服务（重中之重企业）筛选步骤说明
    prevention_service_steps = [
        {'步骤': '工伤预防管家服务筛选步骤', '说明': ''},
        {'步骤': '产品定义', '说明': '针对重中之重企业的工伤预防管家服务，提供全方位的工伤预防支持'},
        {'步骤': '步骤1', '说明': '加法：重点企业合并去重 = 前50%企业 + 新发企业 + 上升型企业'},
        {'步骤': '步骤2', '说明': '减法1：排除特定伤害类型（团体运动、生物致伤、人身攻击、厂外车辆伤害、突发疾病）'},
        {'步骤': '步骤3', '说明': '减法2：行业风险分析，综合风险评分 = 行业固有权重×40% + 数据风险评分×60%'},
        {'步骤': '步骤4', '说明': '减法3：只保留综合风险评分前3的行业'},
        {'步骤': '步骤5', '说明': '减法4：剔除低风险企业（上年度无事故、连续三年下降>15%）'},
        {'步骤': '步骤6', '说明': '筛选重中之重：综合评分(工伤数80%+基金支出20%)超过2倍阈值'},
        {'步骤': '步骤7', '说明': '重点治理企业 = 重点企业 - 重中之重企业'}
    ]
    product_selection_steps['工伤预防管家服务'] = pd.DataFrame(prevention_service_steps)

    # 4. 智助转训筛选步骤说明（新逻辑-无评分制）
    training_transfer_steps = [
        {'步骤': '智助转训产品筛选步骤', '说明': ''},
        {'步骤': '产品定义',
         '说明': '针对伤害事故频发、人员伤亡率高的重点企业，通过培训企业安全管理人员，再由他们转训企业员工'},
        {'步骤': '行业限制',
         '说明': '只关注重点行业：制造业、建筑业、采矿业、交通运输业、交通运输/仓储/邮政业、水利/环境/公共设施管理业、电力/热力/燃气/水生产和供应业'},
        {'步骤': '规模筛选',
         '说明': '参保人数≥150人 或 企业规模为中型/大型（两个条件满足其一即可，若规模小、人数少则开展此培训意义有限）'},
        {'步骤': '维度一-操作路径',
         '说明': '按"人伤"指标对企业排序（人伤占比≥30%）→ 聚类分析行业分布 → 叠加规模筛选 → 得出目标企业清单'},
        {'步骤': '维度一-筛选指标A',
         '说明': '"人伤"高：以"人伤"导致的事故事件数量为核心指标，同时参考"人伤"相关的基金支出金额'},
        {'步骤': '维度一-筛选指标B', '说明': '行业归属：分析这些"人伤"高发企业集中在哪些行业'},
        {'步骤': '维度一-筛选指标C', '说明': '企业规模：参保人数≥150人 或 企业规模为中型/大型'},
        {'步骤': '维度二-操作路径', '说明': '能善后的伤害表现占比≥35%且≥3起识别企业 → 得出另一份目标企业清单'},
        {'步骤': '维度二-筛选指标A',
         '说明': '伤害表现：特定伤害类型（骨折、离断伤、颅脑损伤、烧灼烫伤、眼损伤、中毒、休克、电击伤）的事故起数'},
        {'步骤': '维度二-筛选指标B', '说明': '基金支出：相关伤害类型的基金支出情况'},
        {'步骤': '维度二-筛选指标C', '说明': '企业规模：参保人数≥150人 或 企业规模为中型/大型'},
        {'步骤': '排序规则', '说明': '维度一按人伤工伤数降序，维度二按能善后工伤数降序'}
    ]
    product_selection_steps['智助转训'] = pd.DataFrame(training_transfer_steps)

    # 5. 内训企业筛选步骤说明（新增）
    internal_training_steps = [
        {'步骤': '内训企业筛选步骤', '说明': ''},
        {'步骤': '产品定义', '说明': '针对超过阈值企业的内部培训产品，帮助企业提升安全管理能力'},
        {'步骤': '数据来源',
         '说明': '从超过阈值企业明细汇总表中筛选（5个维度：伤害类型、伤害表现、标准工种、标准致害源、标准作业）'},
        {'步骤': '加权规则1', '说明': '最近一年事故数 > 0：25分'},
        {'步骤': '加权规则2', '说明': '企业规模：中型或大型 = 20分，其他 = 5分'},
        {'步骤': '加权规则3', '说明': '参保人数：≥150人 = 20分，50-149人 = 10分，<50人 = 5分'},
        {'步骤': '加权规则4', '说明': '基金总支出：>85,000元 = 20分，≤85,000元 = 5分'},
        {'步骤': '加权规则5', '说明': '类型数量：≥2种 = 15分，单一类型 = 5分'},
        {'步骤': '评分范围', '说明': '最低45分，最高100分'},
        {'步骤': '筛选条件', '说明': '排除单类型基金支出 < 85,000元的行'},
        {'步骤': '输出格式', '说明': '按加权分值降序排序，每个企业的每个类型单独一行，包含单类型基金支出'}
    ]
    product_selection_steps['内训企业'] = pd.DataFrame(internal_training_steps)

    # 6. 外训产品筛选步骤说明（新增）
    external_training_steps = [
        {'步骤': '外训产品筛选步骤', '说明': ''},
        {'步骤': '产品定义', '说明': '针对特定直接原因导致工伤的企业进行大型外训'},
        {'步骤': '数据来源', '说明': '从聚类汇总表（D:\\邓杰\\20260123_完整聚类汇总表.xlsx）中提取数据'},
        {'步骤': '外训类型', '说明': '根据sheet名称确定外训类型（如"设备设施的直接原因"对应"设备设施导致工伤大型外训"）'},
        {'步骤': '企业筛选', '说明': '每个外训类型取"簇包含数据行数"列前3簇'},
        {'步骤': '企业提取', '说明': '从"工作单位_列表"中提取前3簇的所有企业'},
        {'步骤': '去重合并', '说明': '合并前3簇的企业名单并去重'},
        {'步骤': '数据匹配', '说明': '与工伤数据表匹配，计算事故数、事故数占比全市、基金总支出、基金总支出占比全市'},
        {'步骤': '排序规则', '说明': '按企业家数降序排序'}
    ]
    product_selection_steps['外训产品'] = pd.DataFrame(external_training_steps)

    return {
        'product_summary': df_product_summary,
        'selection_steps': product_selection_steps
    }


# ==========================================
# 第十二部分：重中之重企业关注内容分析（新增）
# ==========================================

def generate_critical_enterprise_focus_table(critical_companies, all_company_details):
    """
    生成重中之重企业关注内容表
    通过匹配重中之重企业名单和超过阈值企业明细汇总表，得到重中之重企业关注内容表

    参数:
    - critical_companies: 重中之重企业名单列表
    - all_company_details: 所有维度的企业明细字典

    返回:
    - DataFrame: 重中之重企业关注内容表，表头为[工作单位，类型，事故数]
      其中"类型"是具体的类型值（如"厂内车辆伤害"、"骨折"等），而不是分析维度
    """
    if not critical_companies or not all_company_details:
        return pd.DataFrame()

    print("\n生成重中之重企业关注内容表...")

    # 合并所有维度的企业明细（只保留主分析，不包含关联分析）
    all_details_combined = []
    for sheet_name, company_details_df in all_company_details.items():
        if not company_details_df.empty:
            # 添加分析维度列
            company_details_df_copy = company_details_df.copy()
            # 提取分析维度名称（去掉"分析"后缀）
            dimension_name = sheet_name.replace('分析', '')
            company_details_df_copy['分析维度'] = dimension_name
            all_details_combined.append(company_details_df_copy)

    if not all_details_combined:
        print("  未找到企业明细数据")
        return pd.DataFrame()

    # 合并所有企业明细
    combined_details_df = pd.concat(all_details_combined, ignore_index=True)

    # 过滤掉类型列为"缺失"的行
    print(f"  过滤前记录数: {len(combined_details_df)}")
    combined_details_df = combined_details_df[combined_details_df['类型'] != '缺失'].copy()
    print(f"  过滤后记录数: {len(combined_details_df)}")

    # 筛选重中之重企业
    critical_focus_data = []

    for company in critical_companies:
        # 查找该企业在各个维度的记录
        company_records = combined_details_df[combined_details_df['工作单位'] == company]

        if company_records.empty:
            continue

        # 提取该企业涉及的类型和对应的事故数
        for _, record in company_records.iterrows():
            # 获取企业名称
            enterprise_name = record.get('工作单位', company)

            # 获取分析维度
            dimension = record.get('分析维度', '未知')

            # 根据分析维度，获取对应的类型值（具体的伤害类型、工种等）
            type_value = None
            if '伤害类型' in dimension:
                type_value = record.get('伤害类型', None)
            elif '伤害表现' in dimension:
                type_value = record.get('伤害表现', None)
            elif '标准工种' in dimension:
                type_value = record.get('标准工种', None)
            elif '标准致害源' in dimension:
                type_value = record.get('标准致害源', None)
            elif '标准作业' in dimension:
                type_value = record.get('标准作业', None)

            # 如果没有找到类型值，尝试从"类型"列获取
            if not type_value or pd.isna(type_value):
                type_value = record.get('类型', None)

            # 获取事故数（兼容不同列名）
            accident_count = record.get('事故数', record.get('合计工伤数', record.get('总计', 0)))

            # 如果找到了有效的类型值和事故数
            if type_value and not pd.isna(type_value) and accident_count > 0:
                critical_focus_data.append({
                    '工作单位': enterprise_name,
                    '类型': type_value,
                    '事故数': accident_count
                })

    # 转换为DataFrame
    if critical_focus_data:
        df_critical_focus = pd.DataFrame(critical_focus_data)

        # 去重（同一企业同一类型可能有多条记录，取最大值）
        df_critical_focus = df_critical_focus.groupby(['工作单位', '类型']).agg({
            '事故数': 'max'
        }).reset_index()

        # 按企业名称和事故数排序
        df_critical_focus = df_critical_focus.sort_values(['工作单位', '事故数'], ascending=[True, False])

        print(f"  生成重中之重企业关注内容表: {len(df_critical_focus)} 条记录")
        print(f"  涉及重中之重企业: {df_critical_focus['工作单位'].nunique()} 家")

        return df_critical_focus
    else:
        print("  未找到重中之重企业的关注内容")
        return pd.DataFrame()


# ==========================================
# 第十二部分（续）：内训企业筛选分析（新增）
# ==========================================

def generate_internal_training_enterprise_list(combined_details_df, critical_companies, df_total, years):
    """
    生成内训企业名单（使用加权算法，一个企业一行）

    加权规则：
    1. 最近一年事故数 > 0：25分
    2. 企业规模：中型或大型 = 20分，其他 = 5分
    3. 参保人数：≥150人 = 20分，50-149人 = 10分，<50人 = 5分
    4. 基金总支出：>85,000元 = 20分，≤85,000元 = 5分
    5. 类型数量：≥2种 = 15分，单一类型 = 5分

    新增逻辑：
    - 一个企业为一行
    - 培训对象：若包含全体员工和特定工种，显示为"全体员工+特定工种"
    - 培训内容：合并所有培训内容，去重
    - 培训时长：根据培训内容数量计算（一个培训内容对应0.3个学时）

    参数:
    - combined_details_df: 超过阈值企业明细汇总表
    - critical_companies: 重中之重企业名单（不再使用，保留参数兼容性）
    - df_total: 全量数据
    - years: 年份列表

    返回:
    - DataFrame: 内训企业名单，按加权分值排序
    """
    if combined_details_df.empty:
        print("\n未找到超过阈值企业明细数据")
        return pd.DataFrame()

    print("\n" + "=" * 60)
    print("生成内训企业名单（一个企业一行）")
    print("=" * 60)

    # 获取最近一年
    latest_year = max(years) if years else None

    # 只过滤掉类型列为"缺失"的行
    print(f"\n过滤前记录数: {len(combined_details_df)}")

    # 检查是否有"类型"列
    if '类型' not in combined_details_df.columns:
        print("错误：combined_details_df 中缺少'类型'列！")
        print(f"当前列名: {list(combined_details_df.columns)}")
        return pd.DataFrame()

    df_filtered = combined_details_df[combined_details_df['类型'] != '缺失'].copy()
    print(f"过滤后记录数: {len(df_filtered)}")
    print(f"涉及企业数: {df_filtered['工作单位'].nunique()} 家")

    # 按企业聚合，计算加权分值
    print("\n计算加权分值并梳理培训对象和培训内容...")

    total_companies = df_filtered['工作单位'].nunique()
    print(f"开始处理 {total_companies} 家企业...")

    internal_training_results = []
    processed_count = 0

    for company in df_filtered['工作单位'].unique():
        company_records = df_filtered[df_filtered['工作单位'] == company]

        processed_count += 1

        # 获取企业基本信息
        industry = company_records['所属行业'].iloc[0] if '所属行业' in company_records.columns and len(
            company_records) > 0 else '未知'
        company_size = company_records['企业规模'].iloc[0] if '企业规模' in company_records.columns and len(
            company_records) > 0 else '未知'
        insured_count = company_records['参保人数'].iloc[0] if '参保人数' in company_records.columns and len(
            company_records) > 0 else 0

        # 从全量数据获取该企业的数据
        df_company = df_total[df_total['工作单位'] == company]

        # 基金总支出
        fund_total = df_company[
            '基金总支出'].sum() if '基金总支出' in df_company.columns and not df_company.empty else 0

        # 最近一年事故数
        latest_year_accidents = 0
        if latest_year and not df_company.empty:
            latest_year_accidents = len(df_company[df_company['年份'] == latest_year])

        # 类型数量（该企业有多少种不同的类型）
        type_count = company_records['类型'].nunique()

        # ========== 计算加权分值 ==========
        score = 0
        score_details = []

        # 1. 最近一年事故数 > 0：25分
        if latest_year_accidents > 0:
            score += 25
            score_details.append(f"最近一年有事故(25分)")
        else:
            score_details.append(f"最近一年无事故(0分)")

        # 2. 企业规模：中型或大型 = 20分，其他 = 5分
        if company_size in ['中型', '大型']:
            score += 20
            score_details.append(f"企业规模{company_size}(20分)")
        else:
            score += 5
            score_details.append(f"企业规模{company_size}(5分)")

        # 3. 参保人数：≥150人 = 20分，50-149人 = 10分，<50人 = 5分
        if insured_count >= 150:
            score += 20
            score_details.append(f"参保人数≥150(20分)")
        elif insured_count >= 50:
            score += 10
            score_details.append(f"参保人数50-149(10分)")
        else:
            score += 5
            score_details.append(f"参保人数<50(5分)")

        # 4. 基金总支出：>85,000元 = 20分，≤85,000元 = 5分
        if fund_total > 85000:
            score += 20
            score_details.append(f"基金支出>85k(20分)")
        else:
            score += 5
            score_details.append(f"基金支出≤85k(5分)")

        # 5. 类型数量：≥2种 = 15分，单一类型 = 5分
        if type_count >= 2:
            score += 15
            score_details.append(f"类型≥2种(15分)")
        else:
            score += 5
            score_details.append(f"单一类型(5分)")

        # ========== 梳理培训对象和培训内容（一个企业一行）==========
        all_training_targets = set()  # 所有培训对象
        all_training_contents = []  # 所有培训内容
        total_accidents = 0
        total_fund_for_types = 0

        for _, record in company_records.iterrows():
            type_value = record.get('类型', '未知')
            accident_count = record.get('事故数', 0)
            dimension = record.get('分析维度', '未知')

            total_accidents += accident_count

            # 计算该类型的基金支出
            type_fund = 0
            if not df_company.empty:
                if dimension == '伤害类型' and '伤害类型' in df_company.columns:
                    df_type = df_company[df_company['伤害类型'] == type_value]
                    type_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0
                elif dimension == '伤害表现' and '伤害表现' in df_company.columns:
                    df_type = df_company[df_company['伤害表现'] == type_value]
                    type_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0
                elif dimension == '标准工种' and '标准工种' in df_company.columns:
                    df_type = df_company[df_company['标准工种'] == type_value]
                    type_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0
                elif dimension == '标准致害源' and '标准致害源' in df_company.columns:
                    df_type = df_company[df_company['标准致害源'] == type_value]
                    type_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0
                elif dimension == '标准作业' and '标准作业' in df_company.columns:
                    df_type = df_company[df_company['标准作业'] == type_value]
                    type_fund = df_type['基金总支出'].sum() if '基金总支出' in df_type.columns else 0

            total_fund_for_types += type_fund

            # 根据分析维度确定培训对象和培训内容
            if dimension == '标准工种':
                # 若分析维度为标准工种，则该工种为培训对象
                all_training_targets.add(type_value)

                # 培训内容为该工种本身
                all_training_contents.append(type_value)

            else:
                # 若分析维度为其他维度，反查该维度高发的工种作为培训对象
                if not df_company.empty and '标准工种' in df_company.columns:
                    # 筛选该类型的数据
                    df_type_for_job = pd.DataFrame()
                    if dimension == '伤害类型' and '伤害类型' in df_company.columns:
                        df_type_for_job = df_company[df_company['伤害类型'] == type_value]
                    elif dimension == '伤害表现' and '伤害表现' in df_company.columns:
                        df_type_for_job = df_company[df_company['伤害表现'] == type_value]
                    elif dimension == '标准致害源' and '标准致害源' in df_company.columns:
                        df_type_for_job = df_company[df_company['标准致害源'] == type_value]
                    elif dimension == '标准作业' and '标准作业' in df_company.columns:
                        df_type_for_job = df_company[df_company['标准作业'] == type_value]

                    if not df_type_for_job.empty:
                        # 统计该类型下的工种分布
                        job_counts = df_type_for_job['标准工种'].value_counts()
                        unique_jobs = len(job_counts)

                        if unique_jobs < 5:
                            # 工种类型<5个：选占比最高的作为培训对象
                            training_target = job_counts.index[0] if not job_counts.empty else '全体员工'
                            all_training_targets.add(training_target)
                        else:
                            # 工种类型≥5个：培训对象为全体员工
                            all_training_targets.add('全体员工')
                    else:
                        all_training_targets.add('全体员工')
                else:
                    all_training_targets.add('全体员工')

                # 培训内容为该类型本身
                all_training_contents.append(type_value)

        # 合并培训对象（过滤掉"缺失"）
        # 先过滤掉"缺失"
        all_training_targets = {target for target in all_training_targets if target != '缺失'}
        
        # 如果过滤后没有培训对象了，跳过该企业
        if not all_training_targets:
            continue
        
        if '全体员工' in all_training_targets:
            # 如果包含全体员工，其他工种作为补充
            specific_jobs = [job for job in all_training_targets if job != '全体员工']
            if specific_jobs:
                training_target_str = '全体员工+' + '、'.join(sorted(specific_jobs))
            else:
                training_target_str = '全体员工'
        else:
            # 只有特定工种
            training_target_str = '、'.join(sorted(all_training_targets))

        # 合并培训内容（去重）
        unique_contents = list(set(all_training_contents))
        training_content_str = '、'.join(unique_contents)

        # 计算培训时长（一个培训内容对应1个学时）
        num_contents = len(unique_contents)
        training_hours = num_contents * 1
        training_duration = f"{training_hours:.1f}学时"

        # 计算培训内容覆盖的工伤数
        covered_accidents = set()
        covered_accidents_2024 = set()

        for content in unique_contents:
            # 根据内容类型筛选数据
            df_content = pd.DataFrame()
            if not df_company.empty:
                # 尝试在各个维度中查找该内容
                if '伤害类型' in df_company.columns and content in df_company['伤害类型'].values:
                    df_content = df_company[df_company['伤害类型'] == content]
                elif '伤害表现' in df_company.columns and content in df_company['伤害表现'].values:
                    df_content = df_company[df_company['伤害表现'] == content]
                elif '标准工种' in df_company.columns and content in df_company['标准工种'].values:
                    df_content = df_company[df_company['标准工种'] == content]
                elif '标准致害源' in df_company.columns and content in df_company['标准致害源'].values:
                    df_content = df_company[df_company['标准致害源'] == content]
                elif '标准作业' in df_company.columns and content in df_company['标准作业'].values:
                    df_content = df_company[df_company['标准作业'] == content]

            if not df_content.empty:
                covered_accidents.update(df_content.index.tolist())

                # 统计2024年的工伤数
                if '年份' in df_content.columns:
                    df_2024 = df_content[df_content['年份'] == 2024]
                    if not df_2024.empty:
                        covered_accidents_2024.update(df_2024.index.tolist())

        covered_accident_count = len(covered_accidents)
        covered_accident_count_2024 = len(covered_accidents_2024)

        internal_training_results.append({
            '工作单位': company,
            '基金总支出': fund_total,
            '单类型基金支出': total_fund_for_types,
            '所属行业': industry,
            '培训对象': training_target_str,
            '培训内容': training_content_str,
            '培训内容覆盖的工伤数': covered_accident_count,
            '培训内容覆盖2024年的工伤数': covered_accident_count_2024,
            '培训时长': training_duration,
            '事故数': total_accidents,
            '加权分值': score,
            '企业规模': company_size,
            '参保人数': insured_count,
            f'{latest_year}年事故数': latest_year_accidents,
            '类型数量': type_count,
            '评分详情': '、'.join(score_details)
        })

    print(f"\n实际处理了 {processed_count} 家企业")
    print(f"生成了 {len(internal_training_results)} 条记录")

    # 转换为DataFrame
    df_internal_training = pd.DataFrame(internal_training_results)

    if not df_internal_training.empty:
        # 按加权分值降序、事故数降序排序
        df_internal_training = df_internal_training.sort_values(
            ['加权分值', '事故数'],
            ascending=[False, False]
        )

        # 调整列顺序
        output_cols = ['工作单位', '基金总支出', '单类型基金支出', '所属行业', '培训对象', '培训内容',
                       '培训内容覆盖的工伤数', '培训内容覆盖2024年的工伤数', '培训时长', '事故数', '加权分值']
        # 添加其他辅助列
        other_cols = [col for col in df_internal_training.columns if col not in output_cols]
        df_internal_training = df_internal_training[output_cols + other_cols]

        print(f"\n内训企业筛选完成:")
        print(f"  最终筛选出: {len(df_internal_training)} 家企业")
        print(f"  平均加权分值: {df_internal_training['加权分值'].mean():.1f}")
        print(f"  最高分值: {df_internal_training['加权分值'].max()}")
        print(f"  最低分值: {df_internal_training['加权分值'].min()}")

        # 统计分值分布
        score_distribution = df_internal_training['加权分值'].value_counts().sort_index(ascending=False)
        print(f"\n  分值分布:")
        for score, count in score_distribution.items():
            print(f"    {score}分: {count}家企业")

        # 统计培训时长分布
        print(f"\n  培训时长统计:")
        print(f"    平均时长: {df_internal_training['培训时长'].str.replace('学时', '').astype(float).mean():.1f}学时")
        print(f"    最长: {df_internal_training['培训时长'].str.replace('学时', '').astype(float).max():.1f}学时")
        print(f"    最短: {df_internal_training['培训时长'].str.replace('学时', '').astype(float).min():.1f}学时")
    else:
        print("\n未找到符合内训条件的企业")

    return df_internal_training


# ==========================================
# 第十二部分（续）：外训企业筛选分析（新增）
# ==========================================

def generate_external_training_enterprise_list(df_total, years):
    """
    生成外训企业名单（三个维度）- 优化版

    维度1：伤害类型的外训
    - 各伤害类型总的企业家数不低于200家
    - ≥2起的企业不少于60家
    - 企业该维度下事故数 < 动态阈值（年份数*2）

    维度2：能善后的伤害表现
    - 按企业统计，每家企业要≥3起
    - 企业该维度下事故数 < 动态阈值（年份数*2）

    维度3：行业+工种组合（优化：从工种出发整合，减少企业重复参训）
    - 先筛选制造业、建筑业、采矿业
    - 优先从标准工种维度筛选（企业家数≥100家）
    - 如果工种不满足条件，再考虑伤害类型和标准致害源
    - 企业该维度下事故数 < 动态阈值（年份数*2）
    - 同一企业只保留事故数最多的外训类型（让企业少跑路）

    参数:
    - df_total: 全量数据
    - years: 年份列表

    返回:
    - dict: 包含三个维度的外训企业名单
    """
    print("\n" + "=" * 60)
    print("生成外训企业名单（三个维度）- 优化版")
    print("=" * 60)
    print("优化策略：维度3从工种出发整合，同一企业只保留事故数最多的外训类型")

    # 计算动态阈值
    threshold = len(years) * 2
    print(f"\n动态阈值: {len(years)}年 × 2 = {threshold}起")
    print(f"  只筛选事故数 < {threshold}起的企业（排除超过阈值的高风险企业）")

    # 先过滤掉缺失数据
    print("\n过滤缺失数据...")
    df_filtered = df_total.copy()
    original_count = len(df_filtered)

    # 过滤伤害类型、标准工种、标准致害源为'缺失'的数据
    if '伤害类型' in df_filtered.columns:
        df_filtered = df_filtered[df_filtered['伤害类型'] != '缺失']
    if '标准工种' in df_filtered.columns:
        df_filtered = df_filtered[df_filtered['标准工种'] != '缺失']
    if '标准致害源' in df_filtered.columns:
        df_filtered = df_filtered[df_filtered['标准致害源'] != '缺失']

    print(f"  过滤前记录数: {original_count}")
    print(f"  过滤后记录数: {len(df_filtered)}")

    # ========== 维度1：伤害类型的外训 ==========
    print("\n" + "=" * 60)
    print("维度1：伤害类型的外训")
    print("=" * 60)

    dimension1_results = []

    if '伤害类型' in df_filtered.columns:
        # 按伤害类型统计
        for injury_type in df_filtered['伤害类型'].unique():
            df_injury = df_filtered[df_filtered['伤害类型'] == injury_type]

            # 统计企业家数
            total_companies = df_injury['工作单位'].nunique()

            # 统计≥2起的企业数
            company_counts = df_injury.groupby('工作单位').size()
            companies_ge2 = len(company_counts[company_counts >= 2])

            # 判断是否满足条件
            if total_companies >= 200 and companies_ge2 >= 60:
                print(f"  {injury_type}: 总企业{total_companies}家, ≥2起企业{companies_ge2}家 ✓")

                # 只提取事故数≥2起且<阈值的企业的详细信息
                companies_ge2_list = company_counts[(company_counts >= 2) & (company_counts < threshold)].index.tolist()

                excluded_count = len(company_counts[company_counts >= threshold])
                if excluded_count > 0:
                    print(f"    排除≥{threshold}起的企业: {excluded_count}家")

                # 检查过滤后的企业数是否≥60家，不足则不开班
                if len(companies_ge2_list) < 60:
                    print(f"    过滤后企业数{len(companies_ge2_list)}家 < 60家，不开班 ✗")
                    continue

                print(f"    过滤后企业数{len(companies_ge2_list)}家，满足开班条件 ✓")

                for company in companies_ge2_list:
                    df_company = df_injury[df_injury['工作单位'] == company]

                    if df_company.empty:
                        continue

                    accident_count = len(df_company)
                    fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0
                    industry = df_company['行业'].iloc[
                        0] if '行业' in df_company.columns and not df_company.empty else '未知'

                    # 计算24年工伤数
                    df_company_2024 = df_company[df_company['年份'] == 2024]
                    accidents_2024 = len(df_company_2024)

                    dimension1_results.append({
                        '外训类型': f'{injury_type}大型外训',
                        '工作单位': company,
                        '所属行业': industry,
                        '事故数': accident_count,
                        '24年工伤数': accidents_2024,
                        '基金总支出': fund_total
                    })

    df_dimension1 = pd.DataFrame(dimension1_results)
    if not df_dimension1.empty:
        df_dimension1 = df_dimension1.sort_values(['外训类型', '事故数'], ascending=[True, False])
        print(
            f"\n维度1筛选完成: {len(df_dimension1)} 条记录, {df_dimension1['工作单位'].nunique()} 家企业（2起≤事故数<{threshold}起）")
    else:
        print("\n维度1未找到符合条件的外训类型")

    # ========== 维度2：能善后的伤害表现 ==========
    print("\n" + "=" * 60)
    print("维度2：能善后的伤害表现")
    print("=" * 60)

    dimension2_results = []

    # 能善后的伤害表现
    recoverable_types = ['骨折', '离断伤', '颅脑损伤', '烧灼烫伤', '眼损伤', '中毒', '休克', '电击伤']

    if '伤害表现' in df_filtered.columns:
        # 筛选能善后的伤害表现
        df_recoverable = df_filtered[df_filtered['伤害表现'].apply(
            lambda x: any(rt in str(x) for rt in recoverable_types)
        )]

        if not df_recoverable.empty:
            # 按企业统计，筛选≥3起且<阈值的企业
            company_counts = df_recoverable.groupby('工作单位').size()
            companies_ge3 = company_counts[(company_counts >= 3) & (company_counts < threshold)].index.tolist()

            excluded_count = len(company_counts[company_counts >= threshold])

            print(f"  能善后伤害表现企业总数: {len(company_counts)}")
            print(f"  ≥3起的企业: {len(company_counts[company_counts >= 3])} 家")
            print(f"  排除≥{threshold}起的企业: {excluded_count} 家")
            print(f"  最终筛选: {len(companies_ge3)} 家（3起≤事故数<{threshold}起）")

            # 检查过滤后的企业数是否≥60家，不足则不开班
            if len(companies_ge3) < 60:
                print(f"  过滤后企业数{len(companies_ge3)}家 < 60家，不开班 ✗")
            elif companies_ge3:
                print(f"  满足开班条件 ✓")
                # 提取这些企业的详细信息
                for company in companies_ge3:
                    df_company = df_recoverable[df_recoverable['工作单位'] == company]
                    accident_count = len(df_company)
                    fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0
                    industry = df_company['行业'].iloc[0] if '行业' in df_company.columns else '未知'

                    # 统计该企业涉及的能善后伤害表现类型
                    manifestations = df_company['伤害表现'].unique()
                    manifestation_str = '、'.join([str(m) for m in manifestations])

                    # 计算24年工伤数
                    df_company_2024 = df_company[df_company['年份'] == 2024]
                    accidents_2024 = len(df_company_2024)

                    dimension2_results.append({
                        '外训类型': '伤情处置(能善后)大型外训',
                        '工作单位': company,
                        '所属行业': industry,
                        '伤害表现': manifestation_str,
                        '事故数': accident_count,
                        '24年工伤数': accidents_2024,
                        '基金总支出': fund_total
                    })

    df_dimension2 = pd.DataFrame(dimension2_results)
    if not df_dimension2.empty:
        df_dimension2 = df_dimension2.sort_values('事故数', ascending=False)
        print(f"\n维度2筛选完成: {len(df_dimension2)} 家企业")
    else:
        print("\n维度2未找到符合条件的企业")

    # ========== 维度3：行业+工种组合（优化：从工种出发整合，减少企业重复参训）==========
    print("\n" + "=" * 60)
    print("维度3：行业+工种组合（优化版：从工种出发整合）")
    print("=" * 60)
    print("优化策略：优先从标准工种维度筛选，同一企业只保留事故数最多的外训类型")

    dimension3_results = []
    dimension3_company_job_map = {}  # 记录每个企业已分配的工种外训

    # 重点行业
    focus_industries = ['制造业', '建筑业', '采矿业']

    for industry in focus_industries:
        df_industry = df_filtered[df_filtered['行业'] == industry]

        if df_industry.empty:
            continue

        print(f"\n分析行业: {industry}")

        # ========== 优先级1：标准工种维度（核心维度）==========
        if '标准工种' in df_industry.columns:
            print(f"  优先级1：分析标准工种维度")

            for job_type in df_industry['标准工种'].unique():
                df_job = df_industry[df_industry['标准工种'] == job_type]
                total_companies = df_job['工作单位'].nunique()

                # 判断是否满足条件（≥100家）
                if total_companies >= 100:
                    company_counts = df_job.groupby('工作单位').size()
                    companies_below_threshold = company_counts[company_counts < threshold].index.tolist()
                    excluded_count = len(company_counts[company_counts >= threshold])

                    print(f"    标准工种-{job_type}: {total_companies}家企业")
                    if excluded_count > 0:
                        print(f"      排除≥{threshold}起的企业: {excluded_count}家")
                    
                    # 检查过滤后的企业数是否≥60家，不足则不开班
                    if len(companies_below_threshold) < 60:
                        print(f"      过滤后企业数{len(companies_below_threshold)}家 < 60家，不开班 ✗")
                        continue
                    
                    print(f"      最终筛选: {len(companies_below_threshold)}家（事故数<{threshold}起），满足开班条件 ✓")

                    # 提取符合条件的企业
                    for company in companies_below_threshold:
                        df_company = df_job[df_job['工作单位'] == company]
                        accident_count = len(df_company)
                        fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0

                        # 计算24年工伤数
                        df_company_2024 = df_company[df_company['年份'] == 2024]
                        accidents_2024 = len(df_company_2024)

                        # 记录该企业的工种外训（用于后续去重）
                        if company not in dimension3_company_job_map:
                            dimension3_company_job_map[company] = {}

                        dimension3_company_job_map[company][job_type] = {
                            '外训类型': f'{industry}{job_type}大型外训',
                            '维度': '标准工种',
                            '工作单位': company,
                            '所属行业': industry,
                            '类型值': job_type,
                            '事故数': accident_count,
                            '24年工伤数': accidents_2024,
                            '基金总支出': fund_total
                        }

        # ========== 优先级2：伤害类型维度（补充维度）==========
        if '伤害类型' in df_industry.columns:
            print(f"  优先级2：分析伤害类型维度（补充未覆盖的企业）")

            for injury_type in df_industry['伤害类型'].unique():
                df_injury = df_industry[df_industry['伤害类型'] == injury_type]
                total_companies = df_injury['工作单位'].nunique()

                if total_companies >= 100:
                    company_counts = df_injury.groupby('工作单位').size()
                    companies_below_threshold = company_counts[company_counts < threshold].index.tolist()
                    excluded_count = len(company_counts[company_counts >= threshold])

                    # 只处理未被工种维度覆盖的企业
                    new_companies = [c for c in companies_below_threshold if c not in dimension3_company_job_map]

                    # 检查新增企业数是否≥60家，不足则不开班
                    if len(new_companies) < 60:
                        continue

                    if new_companies:
                        print(f"    伤害类型-{injury_type}: {total_companies}家企业，新增{len(new_companies)}家，满足开班条件 ✓")

                        for company in new_companies:
                            df_company = df_injury[df_injury['工作单位'] == company]
                            accident_count = len(df_company)
                            fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0

                            # 计算24年工伤数
                            df_company_2024 = df_company[df_company['年份'] == 2024]
                            accidents_2024 = len(df_company_2024)

                            if company not in dimension3_company_job_map:
                                dimension3_company_job_map[company] = {}

                            dimension3_company_job_map[company][injury_type] = {
                                '外训类型': f'{industry}{injury_type}大型外训',
                                '维度': '伤害类型',
                                '工作单位': company,
                                '所属行业': industry,
                                '类型值': injury_type,
                                '事故数': accident_count,
                                '24年工伤数': accidents_2024,
                                '基金总支出': fund_total
                            }

        # ========== 优先级3：标准致害源维度（补充维度）==========
        if '标准致害源' in df_industry.columns:
            print(f"  优先级3：分析标准致害源维度（补充未覆盖的企业）")

            for hazard_type in df_industry['标准致害源'].unique():
                df_hazard = df_industry[df_industry['标准致害源'] == hazard_type]
                total_companies = df_hazard['工作单位'].nunique()

                if total_companies >= 100:
                    company_counts = df_hazard.groupby('工作单位').size()
                    companies_below_threshold = company_counts[company_counts < threshold].index.tolist()
                    excluded_count = len(company_counts[company_counts >= threshold])

                    # 只处理未被前两个维度覆盖的企业
                    new_companies = [c for c in companies_below_threshold if c not in dimension3_company_job_map]

                    # 检查新增企业数是否≥60家，不足则不开班
                    if len(new_companies) < 60:
                        continue

                    if new_companies:
                        print(f"    标准致害源-{hazard_type}: {total_companies}家企业，新增{len(new_companies)}家，满足开班条件 ✓")

                        for company in new_companies:
                            df_company = df_hazard[df_hazard['工作单位'] == company]
                            accident_count = len(df_company)
                            fund_total = df_company['基金总支出'].sum() if '基金总支出' in df_company.columns else 0

                            # 计算24年工伤数
                            df_company_2024 = df_company[df_company['年份'] == 2024]
                            accidents_2024 = len(df_company_2024)

                            if company not in dimension3_company_job_map:
                                dimension3_company_job_map[company] = {}

                            dimension3_company_job_map[company][hazard_type] = {
                                '外训类型': f'{industry}{hazard_type}大型外训',
                                '维度': '标准致害源',
                                '工作单位': company,
                                '所属行业': industry,
                                '类型值': hazard_type,
                                '事故数': accident_count,
                                '24年工伤数': accidents_2024,
                                '基金总支出': fund_total
                            }

    # ========== 整合结果：每个企业只保留事故数最多的外训类型 ==========
    print(f"\n整合结果：每个企业只保留事故数最多的外训类型...")

    for company, job_types in dimension3_company_job_map.items():
        # 按事故数排序，取最多的一个
        sorted_types = sorted(job_types.items(), key=lambda x: x[1]['事故数'], reverse=True)
        best_type = sorted_types[0][1]
        dimension3_results.append(best_type)

        # 如果有多个类型，打印整合信息
        if len(sorted_types) > 1:
            other_types = [f"{t[0]}({t[1]['事故数']}起)" for t in sorted_types[1:]]
            print(f"  {company}: 保留{best_type['类型值']}({best_type['事故数']}起), 合并{', '.join(other_types)}")

    df_dimension3 = pd.DataFrame(dimension3_results)
    if not df_dimension3.empty:
        df_dimension3 = df_dimension3.sort_values(['外训类型', '事故数'], ascending=[True, False])
        print(f"\n维度3筛选完成（优化后）:")
        print(f"  企业数: {df_dimension3['工作单位'].nunique()} 家（事故数<{threshold}起）")
        print(f"  外训类型数: {df_dimension3['外训类型'].nunique()} 个")
        print(f"  总记录数: {len(df_dimension3)} 条（每个企业只保留一个外训类型）")

        # 统计各维度的企业分布
        dimension_dist = df_dimension3['维度'].value_counts()
        print(f"\n  各维度企业分布:")
        for dim, count in dimension_dist.items():
            print(f"    {dim}: {count}家企业")
    else:
        print("\n维度3未找到符合条件的行业+类型组合")

    # 生成汇总统计（增加占比全市列）
    summary_stats = []

    # 计算全市总数
    total_companies_city = df_total['工作单位'].nunique()
    total_accidents_city = len(df_total)
    total_fund_city = df_total['基金总支出'].sum() if '基金总支出' in df_total.columns else 0

    # 维度1统计
    if not df_dimension1.empty:
        for training_type in df_dimension1['外训类型'].unique():
            df_type = df_dimension1[df_dimension1['外训类型'] == training_type]
            company_count = df_type['工作单位'].nunique()
            accident_count = df_type['事故数'].sum()
            accidents_2024 = df_type['24年工伤数'].sum()
            fund_sum = df_type['基金总支出'].sum()

            summary_stats.append({
                '维度': '维度1-伤害类型',
                '外训类型': training_type,
                '企业家数': company_count,
                '企业家数占比全市': f"{company_count / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
                '合计工伤数': accident_count,
                '24年工伤数': accidents_2024,
                '合计工伤数占比全市': f"{accident_count / total_accidents_city:.2%}" if total_accidents_city > 0 else "0.00%",
                '基金总支出': fund_sum,
                '基金总支出占比全市': f"{fund_sum / total_fund_city:.2%}" if total_fund_city > 0 else "0.00%"
            })

    # 维度2统计
    if not df_dimension2.empty:
        company_count = df_dimension2['工作单位'].nunique()
        accident_count = df_dimension2['事故数'].sum()
        accidents_2024 = df_dimension2['24年工伤数'].sum()
        fund_sum = df_dimension2['基金总支出'].sum()

        summary_stats.append({
            '维度': '维度2-能善后伤害表现',
            '外训类型': '伤情处置(能善后)大型外训',
            '企业家数': company_count,
            '企业家数占比全市': f"{company_count / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
            '合计工伤数': accident_count,
            '24年工伤数': accidents_2024,
            '合计工伤数占比全市': f"{accident_count / total_accidents_city:.2%}" if total_accidents_city > 0 else "0.00%",
            '基金总支出': fund_sum,
            '基金总支出占比全市': f"{fund_sum / total_fund_city:.2%}" if total_fund_city > 0 else "0.00%"
        })

    # 维度3统计
    if not df_dimension3.empty:
        for training_type in df_dimension3['外训类型'].unique():
            df_type = df_dimension3[df_dimension3['外训类型'] == training_type]
            company_count = df_type['工作单位'].nunique()
            accident_count = df_type['事故数'].sum()
            accidents_2024 = df_type['24年工伤数'].sum()
            fund_sum = df_type['基金总支出'].sum()

            summary_stats.append({
                '维度': '维度3-行业+类型组合',
                '外训类型': training_type,
                '企业家数': company_count,
                '企业家数占比全市': f"{company_count / total_companies_city:.2%}" if total_companies_city > 0 else "0.00%",
                '合计工伤数': accident_count,
                '24年工伤数': accidents_2024,
                '合计工伤数占比全市': f"{accident_count / total_accidents_city:.2%}" if total_accidents_city > 0 else "0.00%",
                '基金总支出': fund_sum,
                '基金总支出占比全市': f"{fund_sum / total_fund_city:.2%}" if total_fund_city > 0 else "0.00%"
            })

    df_summary = pd.DataFrame(summary_stats)

    print("\n" + "=" * 60)
    print("外训企业筛选完成")
    print("=" * 60)
    print(f"  维度1（伤害类型）: {len(df_dimension1)} 条记录")
    print(f"  维度2（能善后伤害表现）: {len(df_dimension2)} 条记录")
    print(f"  维度3（行业+类型组合）: {len(df_dimension3)} 条记录")

    return {
        '外训企业名单_维度1伤害类型': df_dimension1,
        '外训企业名单_维度2能善后': df_dimension2,
        '外训企业名单_维度3行业类型': df_dimension3,
        '外训类型汇总统计': df_summary
    }


# ==========================================
# 第十三部分：主执行逻辑
# ==========================================

def run_deep_dive_analysis(df_total, years, critical_companies=None):
    """同时执行5+3深度分析和关联分析，返回所有结果"""
    print("\n" + "=" * 40)
    print("启动 深度分析与关联分析")
    print("=" * 40)
    print("注意: 分析范围为全量数据，不再仅限于Top 50%企业。")

    # 1. 计算贡献前50%的企业
    top_companies, top50_df = get_top_50_percent_companies(df_total)

    if top_companies:
        print(f"  -> 已识别前50%工伤企业: {len(top_companies)} 家")
    else:
        print("  -> 未找到符合条件的企业。")
        top50_df = pd.DataFrame()

    # 2. 将分析对象设定为全量数据
    df_analysis = df_total.copy()
    print(f"深度分析数据集包含 {len(df_analysis)} 条工伤记录。")

    # 计算全市总数（用于占比计算）
    global_total_accidents = len(df_analysis)
    global_total_fund = df_analysis['基金总支出'].sum() if '基金总支出' in df_analysis.columns else 0
    print(f"全市总事故数: {global_total_accidents}, 全市基金总支出: {global_total_fund:.0f}")

    # 3. 深度分析 6个维度（新增标准作业）
    dimensions = {
        '行业分析': ('行业', True),
        '伤害类型分析': ('伤害类型', False),
        '标准致害源分析': ('标准致害源', False),
        '伤害表现分析': ('伤害表现', False),
        '标准工种分析': ('标准工种', False),
        '标准作业分析': ('标准作业', False) if '标准作业' in df_analysis.columns else None
    }

    # 过滤掉不存在的维度
    dimensions = {k: v for k, v in dimensions.items() if v is not None}

    # 定义需要生成企业明细的维度（只保留指定的5个维度）
    company_detail_dimensions = ['伤害类型分析', '伤害表现分析', '标准工种分析', '标准致害源分析', '标准作业分析']

    deep_analysis_results = {}
    all_company_details = {}  # 存储所有维度的企业明细

    for sheet_name, (col_name, is_industry) in dimensions.items():
        result_df, concentration_df, deep_assoc_df, ind_injury_type_df, ind_injury_type_job_df, ind_hazard_df, ind_hazard_job_df, company_details_df, deep_analysis_company_details_df, industry_injury_type_company_details_df, industry_hazard_company_details_df = analyze_dimension_5plus3(
            df_analysis, col_name, years, is_industry, critical_companies, global_total_accidents, global_total_fund)

        if not result_df.empty:
            # 保存主分析表
            deep_analysis_results[sheet_name] = {
                'main': result_df,
                'concentration': concentration_df if is_industry else pd.DataFrame(),
                'deep_association': deep_assoc_df,  # 深度关联分析（异常项）
                # 新增：行业关联分析表（仅行业分析有）
                'industry_injury_type': ind_injury_type_df if is_industry else pd.DataFrame(),
                'industry_injury_type_job': ind_injury_type_job_df if is_industry else pd.DataFrame(),
                'industry_hazard': ind_hazard_df if is_industry else pd.DataFrame(),
                'industry_hazard_job': ind_hazard_job_df if is_industry else pd.DataFrame()
            }

            # 保存企业明细表（只保留指定的5个维度，排除行业分析）
            if sheet_name in company_detail_dimensions and not is_industry and not company_details_df.empty:
                all_company_details[sheet_name] = company_details_df
                print(f"  保存主分析企业明细表: {sheet_name} - {len(company_details_df)} 条记录")

    # 伤害表现三维度分析
    if '伤害表现' in df_analysis.columns:
        man_cluster_df, man_industry_df, man_enterprise_df, death_analysis_df = analyze_injury_manifestation_3d(
            df_analysis, years, critical_companies)
        deep_analysis_results['伤害表现分析']['manifestation_cluster'] = man_cluster_df
        deep_analysis_results['伤害表现分析']['manifestation_industry'] = man_industry_df
        deep_analysis_results['伤害表现分析']['manifestation_enterprise'] = man_enterprise_df
        deep_analysis_results['伤害表现分析']['death_analysis'] = death_analysis_df

    print("深度分析(6个维度)完成！")

    # 4. 关联分析 (也使用全量数据)
    association_results = run_association_analysis(df_analysis, years)

    # 5. 智查自纠产品匹配分析
    product_matching_results = match_self_inspection_product(df_analysis, critical_companies)

    # 6. 智助转训产品匹配分析
    training_transfer_results = match_training_transfer_product(df_analysis, years, critical_companies)

    # 7. 数智人产品匹配分析
    digital_human_results = match_digital_human_product(df_analysis)

    # 8. 外训产品匹配分析（新增）
    cluster_file_path = r"D:\邓杰\20260123_完整聚类汇总表1111.xlsx"
    external_training_results = match_external_training_product(df_analysis, cluster_file_path)

    return top50_df, deep_analysis_results, association_results, product_matching_results, training_transfer_results, digital_human_results, external_training_results, all_company_details


def process_single_file(data_file_path, output_path, start_year, end_year):
    """处理单个文件"""
    print("\n" + "=" * 80)
    print(f"开始处理文件: {os.path.basename(data_file_path)}")
    print(f"分析年份范围: {start_year}年 - {end_year}年")
    print("=" * 80)

    # 1. 读取数据
    df = load_data(data_file_path)

    if not df.empty and '年份' in df.columns:
        # 生成年份列表
        years = list(range(start_year, end_year + 1))

        # 筛选指定年份范围的数据用于主分析
        df_filtered_years = df[df['年份'].isin(years)].copy()

        # --- 1. 集中度分析（动态年份）---
        df_total = df_filtered_years.copy()
        result_total = calculate_concentration(df_total, f"{start_year}-{end_year}年合计数据集")

        # 按年份从新到旧生成结果
        year_results = []
        for year in reversed(years):
            df_year = df[df['年份'] == year]
            result_year = calculate_concentration(df_year, f"{year}年数据集")
            year_results.append(result_year)

        concentration_df = pd.concat([result_total] + year_results, ignore_index=True)

        # 计算集中度趋势分析
        trend_analysis_df = calculate_concentration_trend_analysis(df_filtered_years, years)

        # --- 2. 先计算前50%企业（用于后续分析）---
        top_companies, top50_df = get_top_50_percent_companies(df_total)

        # --- 3. 新发工伤企业分析 ---
        new_df = run_new_enterprise_analysis(df_filtered_years, start_year, end_year)
        if new_df is None:
            new_df = pd.DataFrame()

        # --- 4. 工伤数量上升型企业分析 ---
        rising_df = run_rising_enterprise_analysis(df_filtered_years, start_year, end_year)
        if rising_df is None:
            rising_df = pd.DataFrame()

        # --- 5. 重点企业综合分析（先执行，获取重中之重企业名单）---
        key_enterprise_results = run_key_enterprise_analysis(df_filtered_years, top50_df, new_df, rising_df)

        # 获取重中之重企业名单（用于后续分析）
        critical_companies = []
        if '重中之重企业名单' in key_enterprise_results and not key_enterprise_results['重中之重企业名单'].empty:
            critical_companies = key_enterprise_results['重中之重企业名单']['企业名称'].tolist()

        # 获取重点治理企业名单（用于产品清单）
        key_treatment_companies = []
        if '重点治理企业名单' in key_enterprise_results and not key_enterprise_results['重点治理企业名单'].empty:
            key_treatment_companies = key_enterprise_results['重点治理企业名单']['企业名称'].tolist()

        # --- 6. 深度挖掘 (5+3矩阵 + 关联分析 + 产品匹配，传入重中之重企业名单) ---
        _, deep_analysis_results, association_results, product_matching_results, training_transfer_results, digital_human_results, external_training_cluster_results, all_company_details = run_deep_dive_analysis(
            df_total, years, critical_companies)

        # --- 生成内训企业名单（在产品清单之前，需要先生成combined_details_df）---
        internal_training_df = pd.DataFrame()
        if all_company_details:
            all_details_combined = []
            for sheet_name, company_details_df in all_company_details.items():
                if not company_details_df.empty:
                    print(f"  处理维度: {sheet_name}, 列名: {list(company_details_df.columns)}")
                    company_details_df_copy = company_details_df.copy()
                    dimension_name = sheet_name.replace('分析', '')
                    company_details_df_copy['分析维度'] = dimension_name
                    all_details_combined.append(company_details_df_copy)

            if all_details_combined:
                combined_details_df = pd.concat(all_details_combined, ignore_index=True)
                print(f"  合并后的列名: {list(combined_details_df.columns)}")
                # 过滤掉类型列为"缺失"的行
                if '类型' in combined_details_df.columns:
                    combined_details_df = combined_details_df[combined_details_df['类型'] != '缺失'].copy()
                    internal_training_df = generate_internal_training_enterprise_list(combined_details_df,
                                                                                      critical_companies, df_total,
                                                                                      years)
                else:
                    print("  警告：合并后的DataFrame中缺少'类型'列，跳过内训企业名单生成")

        # --- 生成外训企业名单（3个维度）---
        external_training_3d_results = generate_external_training_enterprise_list(df_total, years)

        # --- 合并两种外训结果 ---
        # 1. 合并外训类型汇总统计表
        external_training_summary_list = []
        if external_training_cluster_results and '外训类型汇总统计' in external_training_cluster_results:
            external_training_summary_list.append(external_training_cluster_results['外训类型汇总统计'])
        if external_training_3d_results and '外训类型汇总统计' in external_training_3d_results:
            external_training_summary_list.append(external_training_3d_results['外训类型汇总统计'])

        # 合并为一个DataFrame
        if external_training_summary_list:
            external_training_summary_combined = pd.concat(external_training_summary_list, ignore_index=True)
        else:
            external_training_summary_combined = pd.DataFrame()

        # 2. 合并所有外训结果到一个字典中
        external_training_results = {}

        # 添加聚类汇总表的结果（13个维度）
        if external_training_cluster_results:
            for key, value in external_training_cluster_results.items():
                if key != '外训类型汇总统计':  # 外训类型汇总统计单独处理
                    external_training_results[key] = value

        # 添加3个维度的结果
        if external_training_3d_results:
            for key, value in external_training_3d_results.items():
                if key != '外训类型汇总统计':  # 外训类型汇总统计单独处理
                    external_training_results[key] = value

        # 添加合并后的外训类型汇总统计表
        if not external_training_summary_combined.empty:
            external_training_results['外训类型汇总统计'] = external_training_summary_combined

        # --- 7. 生成产品清单汇总（传入内训企业名单和外训产品结果）---
        product_summary_result = generate_product_summary(
            df_total,
            concentration_df,
            critical_companies,
            key_treatment_companies,
            product_matching_results,
            training_transfer_results,
            digital_human_results,
            internal_training_df,
            external_training_results
        )
        product_summary_df = product_summary_result['product_summary']
        product_selection_steps = product_summary_result['selection_steps']

        # --- 6. 统一导出所有结果到一个Excel文件 ---
        print("\n" + "=" * 60)
        print("开始导出综合分析报告...")
        print("=" * 60)

        # 先执行穿刺分析（在导出前完成）
        drill_results = {}
        if DRILL_ANALYSIS_AVAILABLE:
            print("\n正在执行穿刺分析...")
            try:
                drill_results = run_all_drill_analyses(df_total)
                if drill_results:
                    print(f"  穿刺分析完成，共 {len(drill_results)} 个维度")
            except Exception as e:
                print(f"  穿刺分析执行失败: {e}")
                import traceback
                traceback.print_exc()
        else:
            print("\n穿刺分析模块未加载，跳过穿刺分析")

        try:
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # Sheet 1: 产品清单（放在最前面）+ 右侧各产品筛选步骤说明
                if not product_summary_df.empty:
                    product_summary_df.to_excel(writer, sheet_name='产品清单', index=False)

                    # 在右侧添加各产品筛选步骤说明
                    worksheet = writer.sheets['产品清单']
                    start_col = len(product_summary_df.columns) + 2  # 空2列

                    # 依次添加各产品的筛选步骤说明
                    for product_name, steps_df in product_selection_steps.items():
                        if not steps_df.empty:
                            steps_df.to_excel(writer, sheet_name='产品清单', index=False,
                                              startrow=0, startcol=start_col)
                            start_col += len(steps_df.columns) + 1  # 每个产品说明之间空1列

                # Sheet 2: 集中度分析
                concentration_df.to_excel(writer, sheet_name='集中度分析', index=False)

                # 在集中度分析表中添加趋势分析
                if not trend_analysis_df.empty:
                    # 在原有数据下方添加空行和趋势分析
                    start_row = len(concentration_df) + 3  # 留2行空白

                    # 添加趋势分析标题
                    worksheet = writer.sheets['集中度分析']
                    worksheet.cell(row=start_row, column=1, value="50%工伤占比企业家数占比趋势分析")

                    # 写入趋势分析数据
                    trend_analysis_df.to_excel(writer, sheet_name='集中度分析', index=False,
                                               startrow=start_row + 1, startcol=0)

                # 深度分析（6个维度）- 每个维度后面紧跟对应的穿刺分析
                for sheet_name, data in deep_analysis_results.items():
                    main_df = data['main']
                    concentration_df_sub = data['concentration']
                    deep_assoc_df = data['deep_association']

                    # 写入主分析表（从A列开始）
                    main_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0, startcol=0)
                    worksheet = writer.sheets[sheet_name]
                    highlight_top3_in_sheet(worksheet, main_df)
                    # 标记参保人数和事故率为灰色
                    highlight_gray_columns(worksheet, main_df)

                    # 在右侧追加深度关联分析或集中度（空2列）
                    start_col = len(main_df.columns) + 2

                    # 优先显示深度关联分析（企业穿透或维度-行业关联）
                    if not deep_assoc_df.empty:
                        deep_assoc_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                               startcol=start_col)
                        next_col = start_col + len(deep_assoc_df.columns) + 2

                        # 如果是行业分析，添加新的关联分析表
                        if sheet_name == '行业分析':
                            # 行业→伤害类型分析
                            ind_injury_type_df = data.get('industry_injury_type', pd.DataFrame())
                            if not ind_injury_type_df.empty:
                                ind_injury_type_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                            startcol=next_col)
                                next_col += len(ind_injury_type_df.columns) + 2

                            # 行业→伤害类型→标准工种关联
                            ind_injury_type_job_df = data.get('industry_injury_type_job', pd.DataFrame())
                            if not ind_injury_type_job_df.empty:
                                ind_injury_type_job_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                                startcol=next_col)
                                next_col += len(ind_injury_type_job_df.columns) + 2

                            # 行业→标准致害源分析
                            ind_hazard_df = data.get('industry_hazard', pd.DataFrame())
                            if not ind_hazard_df.empty:
                                ind_hazard_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                       startcol=next_col)
                                next_col += len(ind_hazard_df.columns) + 2

                            # 行业→标准致害源→标准工种关联
                            ind_hazard_job_df = data.get('industry_hazard_job', pd.DataFrame())
                            if not ind_hazard_job_df.empty:
                                ind_hazard_job_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                           startcol=next_col)
                                next_col += len(ind_hazard_job_df.columns) + 2

                            # 集中度数据放在最后
                            if not concentration_df_sub.empty:
                                concentration_df_sub.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                              startcol=next_col)
                                next_col += len(concentration_df_sub.columns) + 2

                        # 如果是伤害表现分析，添加三维度分析
                        if sheet_name == '伤害表现分析':
                            # 伤害表现聚类
                            man_cluster_df = data.get('manifestation_cluster', pd.DataFrame())
                            if not man_cluster_df.empty:
                                man_cluster_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                        startcol=next_col)
                                next_col += len(man_cluster_df.columns) + 2

                            # 行业聚类
                            man_industry_df = data.get('manifestation_industry', pd.DataFrame())
                            if not man_industry_df.empty:
                                man_industry_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                         startcol=next_col)
                                next_col += len(man_industry_df.columns) + 2

                            # 企业聚类
                            man_enterprise_df = data.get('manifestation_enterprise', pd.DataFrame())
                            if not man_enterprise_df.empty:
                                man_enterprise_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                           startcol=next_col)
                                next_col += len(man_enterprise_df.columns) + 2

                            # 死亡细分分析（新增）
                            death_analysis_df = data.get('death_analysis', pd.DataFrame())
                            if not death_analysis_df.empty:
                                # 添加标题
                                worksheet.cell(row=1, column=next_col, value="死亡细分分析")
                                death_analysis_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1,
                                                           startcol=next_col)
                                next_col += len(death_analysis_df.columns) + 2

                        # 添加企业明细表（新增）
                        if sheet_name in all_company_details:
                            company_details_df = all_company_details[sheet_name]
                            if not company_details_df.empty:
                                # 添加标题
                                worksheet.cell(row=1, column=next_col, value="主分析超过阈值企业明细")
                                company_details_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1,
                                                            startcol=next_col)
                                next_col += len(company_details_df.columns) + 2

                        # 添加深度关联分析的企业明细
                        deep_key = f"{sheet_name}_深度关联"
                        if deep_key in all_company_details:
                            deep_company_details_df = all_company_details[deep_key]
                            if not deep_company_details_df.empty:
                                worksheet.cell(row=1, column=next_col, value="深度关联超过阈值企业明细")
                                deep_company_details_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1,
                                                                 startcol=next_col)
                                next_col += len(deep_company_details_df.columns) + 2

                        # 添加行业关联分析的企业明细（仅行业分析）
                        if sheet_name == '行业分析':
                            injury_type_key = f"{sheet_name}_伤害类型关联"
                            if injury_type_key in all_company_details:
                                injury_type_company_details_df = all_company_details[injury_type_key]
                                if not injury_type_company_details_df.empty:
                                    worksheet.cell(row=1, column=next_col, value="行业-伤害类型超过阈值企业明细")
                                    injury_type_company_details_df.to_excel(writer, sheet_name=sheet_name, index=False,
                                                                            startrow=1, startcol=next_col)
                                    next_col += len(injury_type_company_details_df.columns) + 2

                            hazard_key = f"{sheet_name}_致害源关联"
                            if hazard_key in all_company_details:
                                hazard_company_details_df = all_company_details[hazard_key]
                                if not hazard_company_details_df.empty:
                                    worksheet.cell(row=1, column=next_col, value="行业-致害源超过阈值企业明细")
                                    hazard_company_details_df.to_excel(writer, sheet_name=sheet_name, index=False,
                                                                       startrow=1, startcol=next_col)
                                    next_col += len(hazard_company_details_df.columns) + 2

                    elif not concentration_df_sub.empty:
                        # 如果没有深度关联分析，显示集中度
                        concentration_df_sub.to_excel(writer, sheet_name=sheet_name, index=False, startrow=0,
                                                      startcol=start_col)
                        next_col = start_col + len(concentration_df_sub.columns) + 2

                        # 添加企业明细表（新增）
                        if sheet_name in all_company_details:
                            company_details_df = all_company_details[sheet_name]
                            if not company_details_df.empty:
                                # 添加标题
                                worksheet.cell(row=1, column=next_col, value="主分析超过阈值企业明细")
                                company_details_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1,
                                                            startcol=next_col)
                                next_col += len(company_details_df.columns) + 2

                        # 添加深度关联分析的企业明细
                        deep_key = f"{sheet_name}_深度关联"
                        if deep_key in all_company_details:
                            deep_company_details_df = all_company_details[deep_key]
                            if not deep_company_details_df.empty:
                                worksheet.cell(row=1, column=next_col, value="深度关联超过阈值企业明细")
                                deep_company_details_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1,
                                                                 startcol=next_col)
                                next_col += len(deep_company_details_df.columns) + 2
                    else:
                        # 如果没有其他分析，只显示企业明细表
                        if sheet_name in all_company_details:
                            company_details_df = all_company_details[sheet_name]
                            if not company_details_df.empty:
                                # 添加标题
                                worksheet.cell(row=1, column=start_col, value="主分析超过阈值企业明细")
                                company_details_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1,
                                                            startcol=start_col)
                                next_col = start_col + len(company_details_df.columns) + 2

                        # 添加深度关联分析的企业明细
                        deep_key = f"{sheet_name}_深度关联"
                        if deep_key in all_company_details:
                            deep_company_details_df = all_company_details[deep_key]
                            if not deep_company_details_df.empty:
                                worksheet.cell(row=1, column=next_col, value="深度关联超过阈值企业明细")
                                deep_company_details_df.to_excel(writer, sheet_name=sheet_name, index=False, startrow=1,
                                                                 startcol=next_col)
                                next_col += len(deep_company_details_df.columns) + 2

                    # 紧跟着输出对应的穿刺分析sheet（drill_results的key与sheet_name相同）
                    if sheet_name in drill_results:
                        level_results = drill_results[sheet_name]
                        drill_sheet_name = f"穿刺_{sheet_name}"
                        export_drill_to_excel_horizontal(writer, drill_sheet_name, level_results)

                # 关联分析
                for sheet_name, df_result in association_results.items():
                    if not df_result.empty:
                        df_result.to_excel(writer, sheet_name=sheet_name, index=False)

                # 重点企业综合分析（新增重中之重企业）
                for sheet_name, df_result in key_enterprise_results.items():
                    if not df_result.empty:
                        df_result.to_excel(writer, sheet_name=sheet_name, index=False)

                # 新发工伤企业名单
                if not new_df.empty:
                    new_df.to_excel(writer, sheet_name='新发工伤企业名单', index=False)

                # 上升型企业名单
                if not rising_df.empty:
                    rising_df.to_excel(writer, sheet_name='上升型企业名单', index=False)

                # 前50%企业名单
                if not top50_df.empty:
                    top50_df.to_excel(writer, sheet_name='前50%企业名单', index=False)

                # 超过阈值企业明细汇总（新增独立sheet，只保留5个指定维度，排除行业和关联分析）
                if all_company_details:
                    all_details_combined = []
                    for sheet_name, company_details_df in all_company_details.items():
                        if not company_details_df.empty:
                            # 添加分析维度列
                            company_details_df_copy = company_details_df.copy()
                            # 提取分析维度名称（去掉"分析"后缀）
                            dimension_name = sheet_name.replace('分析', '')
                            company_details_df_copy['分析维度'] = dimension_name
                            all_details_combined.append(company_details_df_copy)

                    if all_details_combined:
                        combined_details_df = pd.concat(all_details_combined, ignore_index=True)
                        # 重新排列列顺序，将分析维度放在前面
                        cols = ['分析维度'] + [col for col in combined_details_df.columns if col != '分析维度']
                        combined_details_df = combined_details_df[cols]
                        combined_details_df.to_excel(writer, sheet_name='超过阈值企业明细汇总', index=False)
                        print(f"  导出超过阈值企业明细汇总: {len(combined_details_df)} 条记录（只包含5个指定维度）")

                # 内训企业名单（新增）
                if not internal_training_df.empty:
                    internal_training_df.to_excel(writer, sheet_name='内训企业名单', index=False)
                    print(f"  导出内训企业名单: {len(internal_training_df)} 家企业")

                # 重中之重企业关注内容表（新增）
                if critical_companies and all_company_details:
                    critical_focus_df = generate_critical_enterprise_focus_table(critical_companies,
                                                                                 all_company_details)
                    if not critical_focus_df.empty:
                        critical_focus_df.to_excel(writer, sheet_name='重中之重企业关注内容', index=False)
                        print(f"  导出重中之重企业关注内容表: {len(critical_focus_df)} 条记录")

                # 智查自纠产品匹配结果
                if product_matching_results:
                    for sheet_name, df_result in product_matching_results.items():
                        if not df_result.empty:
                            df_result.to_excel(writer, sheet_name=sheet_name, index=False)

                # 智助转训产品匹配结果
                if training_transfer_results:
                    for sheet_name, df_result in training_transfer_results.items():
                        if not df_result.empty:
                            df_result.to_excel(writer, sheet_name=sheet_name, index=False)

                # 数智人产品匹配结果
                if digital_human_results:
                    for sheet_name, df_result in digital_human_results.items():
                        if not df_result.empty:
                            df_result.to_excel(writer, sheet_name=sheet_name, index=False)

                # 外训产品匹配结果（新增）
                if external_training_results:
                    for sheet_name, df_result in external_training_results.items():
                        if not df_result.empty:
                            df_result.to_excel(writer, sheet_name=sheet_name, index=False)
                            print(f"  导出{sheet_name}: {len(df_result)} 条记录")

                # ========== 最后一步：对所有sheet应用阈值高亮和格式化 ==========
                print("\n正在应用阈值高亮（动态2倍均值阈值）...")
                highlight_all_sheets_threshold(writer)
                print("  阈值高亮应用完成")

                print("\n正在应用表格格式化（居中对齐，表头换行）...")
                format_all_sheets_center_align(writer)
                print("  表格格式化应用完成")

            print(f"\n✓ 综合分析报告已成功导出至: {output_path}")
            print(f"  包含以下内容:")
            print(f"  - 产品清单（7个产品的汇总统计，含外训产品）")
            print(f"  - 集中度分析（工伤数+基金支出双维度，前3行业分布）")
            print(f"  - 深度分析（6个维度，含异常识别与企业穿透）")
            print(f"  - 超过阈值企业明细汇总（5个指定维度的高风险企业详情）")
            print(f"  - 内训企业名单（多维度风险企业筛选）")
            print(f"  - 外训类型汇总统计（13种外训类型的统计，含维度和占比全市）")
            print(f"  - 13维度外训企业明细表（各外训类型的企业详细信息）")
            print(f"  - 外训_筛选逻辑说明（外训产品筛选步骤）")
            print(f"  - 重中之重企业关注内容（重中之重企业在各维度的关注点）")
            print(f"  - 关联分析（3个维度）")
            print(f"  - 重点企业综合分析（4行拆分+重中之重企业）")
            print(f"  - 新发工伤企业名单")
            print(f"  - 上升型企业名单")
            print(f"  - 前50%企业名单")
            print(f"  - 穿刺分析（6个维度的多层下钻分析）")
            print(f"  - 智查自纠产品匹配分析（企业名单+统计分析）")
            print(f"  - 智助转训产品匹配分析（企业名单+培训需求）")
            print(f"  - 数智人产品匹配分析（企业名单+统计分析）")

            return True

        except Exception as e:
            print(f"\n✗ 导出综合分析报告失败: {e}")
            import traceback
            traceback.print_exc()
            return False


def batch_process_files(start_year, end_year):
    """批量处理文件夹中的所有工伤数据文件"""
    print("\n" + "=" * 80)
    print("批量处理模式")
    print(f"分析年份范围: {start_year}年 - {end_year}年")
    print("=" * 80)

    # 检查输入文件夹
    if not os.path.exists(BATCH_INPUT_FOLDER):
        print(f"错误：输入文件夹不存在: {BATCH_INPUT_FOLDER}")
        return

    # 创建输出文件夹
    if not os.path.exists(BATCH_OUTPUT_FOLDER):
        os.makedirs(BATCH_OUTPUT_FOLDER)
        print(f"已创建输出文件夹: {BATCH_OUTPUT_FOLDER}")

    # 查找所有符合命名规则的文件
    files = []
    for filename in os.listdir(BATCH_INPUT_FOLDER):
        if filename.endswith('工伤数据.xlsx') or filename.endswith('工伤数据.xls'):
            files.append(filename)

    if not files:
        print(f"错误：在 {BATCH_INPUT_FOLDER} 中未找到符合命名规则的文件（*工伤数据.xlsx）")
        return

    print(f"\n找到 {len(files)} 个文件待处理:")
    for i, f in enumerate(files, 1):
        print(f"  {i}. {f}")

    # 处理每个文件
    success_count = 0
    fail_count = 0

    for filename in files:
        # 提取地市名称
        city_name = filename.replace('工伤数据.xlsx', '').replace('工伤数据.xls', '')

        # 构建输入输出路径
        input_path = os.path.join(BATCH_INPUT_FOLDER, filename)
        output_path = os.path.join(BATCH_OUTPUT_FOLDER, f'工伤综合分析报告-{city_name}.xlsx')

        # 处理文件
        if process_single_file(input_path, output_path, start_year, end_year):
            success_count += 1
        else:
            fail_count += 1

    # 打印汇总
    print("\n" + "=" * 80)
    print("批量处理完成")
    print("=" * 80)
    print(f"成功: {success_count} 个文件")
    print(f"失败: {fail_count} 个文件")
    print(f"输出文件夹: {BATCH_OUTPUT_FOLDER}")


if __name__ == "__main__":
    # 获取年份范围
    # start_year, end_year = get_year_range()
    start_year, end_year = 2022, 2024  # 直接设置年份范围

    if PROCESS_MODE == 'batch':
        # 批量处理模式
        batch_process_files(start_year, end_year)
    else:
        # 单文件处理模式
        process_single_file(SINGLE_FILE_PATH, SINGLE_OUTPUT_PATH, start_year, end_year)