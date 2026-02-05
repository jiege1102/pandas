"""
多层穿刺分析模块
实现从宏观异常到微观原因的逐层下钻分析
每层分析结果横向排列在同一个sheet中
"""

import pandas as pd
import numpy as np
from openpyxl.styles import Font, Alignment


# ==========================================
# 穿刺路径配置
# ==========================================

# 伤害类型的动态路径配置
INJURY_TYPE_PATHS = {
    "机械伤害": ['标准致害源', '标准作业', '标准工种', '三级场所'],
    "滑倒摔倒": ['三级场所', '伤害表现', '标准工种', '标准作业'],
    "物体打击": ['标准致害源', '三级场所', '标准作业', '标准工种'],
    "高处坠落": ['标准致害源', '三级场所', '伤害表现', '标准工种'],
    "厂外车辆伤害": ['标准致害源', '三级场所', '伤害表现', '标准工种'],
    "夹挤压": ['标准致害源', '三级场所', '标准作业', '伤害表现'],
    "割划刺": ['标准致害源', '标准作业', '标准工种', '三级场所'],
    "打撞击": ['标准致害源', '三级场所', '标准作业', '标准工种'],
    "拉伤扭伤": ['标准作业', '三级场所', '标准工种', '伤害表现'],
    "起重伤害": ['标准致害源', '标准作业', '三级场所', '标准工种'],
    "灼烫": ['标准致害源', '标准作业', '三级场所', '伤害表现'],
    "厂内车辆伤害": ['标准致害源', '三级场所', '标准作业', '标准工种'],
    "团体运动": ['三级场所', '标准作业', '伤害表现', '标准工种'],
    "其它伤害类型": ['伤害表现', '三级场所', '标准致害源', '标准作业'],
    "职业病": ['标准致害源', '标准工种', '行业', '标准作业'],
    "突发疾病": ['三级场所', '标准工种', '伤害表现', '行业'],
    "生物致伤": ['标准致害源', '三级场所', '标准作业', '标准工种'],
    "冒顶片帮": ['三级场所', '标准作业', '标准工种', '行业'],
    "触电": ['标准致害源', '标准作业', '三级场所', '标准工种'],
    "人身攻击": ['三级场所', '伤害表现', '标准工种', '行业'],
    "爆炸": ['标准致害源', '三级场所', '标准作业', '行业'],
    "中毒和窒息": ['标准致害源', '三级场所', '标准作业', '标准工种'],
    "坍塌": ['三级场所', '标准作业', '标准工种', '行业'],
    "溺水": ['三级场所', '标准作业', '标准工种', '行业'],
    "火灾": ['标准致害源', '三级场所', '标准作业', '行业'],
    "冻伤": ['三级场所', '标准作业', '标准工种', '行业'],
    "传染性疾患": ['标准致害源', '三级场所', '标准工种', '行业'],
    "自然灾害": ['三级场所', '行业', '标准工种', '标准作业'],
    "放炮": ['标准作业', '三级场所', '标准工种', '行业']
}

DRILL_PATHS = {
    '行业分析': {
        'start_col': '行业',
        'path': ['二级行业', '标准工种','伤害类型', '标准致害源','伤害表现'],
        'use_injury_paths': False  # 标记在遇到伤害类型时使用动态路径
    },
    '伤害类型分析': {
        'start_col': '伤害类型',
        # 不需要默认路径，完全使用INJURY_TYPE_PATHS中的动态路径
        'use_injury_paths': True  # 使用伤害类型动态路径
    },
    '标准致害源分析': {
        'start_col': '标准致害源',
        'path': ['标准作业','标准工种','伤害表现'],
    },
    '伤害表现分析': {
        'start_col': '伤害表现',
        'path': ['标准致害源', '标准工种', '行业'],
    },
    '标准工种分析': {
        'start_col': '标准工种',
        'path': ['二级行业','标准作业', '伤害类型', '标准致害源'],
        'use_injury_paths': True  # 标记在遇到伤害类型时使用动态路径
    },
    '标准作业分析': {
        'start_col': '标准作业',
        'path': ['标准工种', '标准致害源', '伤害类型'],
        'use_injury_paths': True  # 标记在遇到伤害类型时使用动态路径
    },
}

# 停止条件配置
STOP_CONDITIONS = {
    'min_accidents': 5,      # 最小事故数（小于此数直接剔除）
    'max_depth': 4,          # 最大穿刺深度（固定为4层）
    'max_items_per_level': 10  # 每层最多分析项数
}

# 二级行业到T0行业的映射关系
SECONDARY_TO_T0_INDUSTRY = {
    '黑色金属冶炼和压延加工业': '冶金行业',
    '有色金属冶炼和压延加工业': '有色行业',
    '非金属矿物制品业': '建材行业',
    '金属制品业': '机械行业',
    '通用设备制造业': '机械行业',
    '专用设备制造业': '机械行业',
    '汽车制造业': '机械行业',
    '铁路、船舶、航空航天和其他运输设备制造业': '机械行业',
    '电气机械和器材制造业': '机械行业',
    '计算机、通信和其他电子设备制造业': '机械行业',
    '仪器仪表制造业': '机械行业',
    '金属制品、机械和设备修理业': '机械行业',
    '农副食品加工业': '轻工行业',
    '食品制造业': '轻工行业',
    '酒、饮料和精制茶制造业': '轻工行业',
    '皮革、毛皮、羽毛及其制品和制鞋业': '轻工行业',
    '木材加工和木、竹、藤、棕、草制品业': '轻工行业',
    '家具制造业': '轻工行业',
    '造纸和纸制品业': '轻工行业',
    '印刷和记录媒介复制业': '轻工行业',
    '文教、工美、体育和娱乐用品制造业': '轻工行业',
    '橡胶和塑料制品业': '轻工行业',
    '玻璃制品制造': '轻工行业',
    '陶瓷制品制造': '轻工行业',
    '金属制日用品制造': '轻工行业',
    '自行车和残疾人座车制造': '轻工行业',
    '电池制造': '轻工行业',
    '家用电力器具制造': '轻工行业',
    '照明器具制造': '轻工行业',
    '钟表与计时仪器制造': '轻工行业',
    '衡器制造': '轻工行业',
    '日用杂品制造': '轻工行业',
    '手工具制造': '轻工行业',
    '刀剪及类似日用金属工具制造': '轻工行业',
    '建筑、家具用金属配件制造': '轻工行业',
    '搪瓷日用品及其他搪瓷制品制造': '轻工行业',
    '照相机及器材制造': '轻工行业',
    '眼镜制造': '轻工行业',
    '纺织业': '纺织行业',
    '纺织服装、服饰业': '纺织行业',
    '烟草制品业': '烟草行业',
    '烟草制品批发': '烟草行业',
    '批发业': '现代服务业',
    '零售业': '现代服务业',
    '装卸搬运和仓储业': '现代服务业',
    '住宿业': '现代服务业',
    '餐饮业': '现代服务业',
    '信息传输业': '现代服务业',
    '软件和信息技术服务业': '现代服务业',
    '金融': '现代服务业',
    '货币金融服务': '现代服务业',
    '保险业': '现代服务业',
    '其他金融业': '现代服务业',
    '资本市场服务': '现代服务业',
    '房地产业': '现代服务业',
    '租赁业': '现代服务业',
    '商务服务业': '现代服务业',
    '专业技术服务业': '现代服务业',
    '科技推广和应用服务业': '现代服务业',
    '研究和试验发展': '现代服务业',
    '居民服务业': '现代服务业',
    '机动车、电子产品和日用产品修理业': '现代服务业',
    '教育': '现代服务业',
    '卫生': '现代服务业',
    '文化艺术业': '现代服务业',
    '体育': '现代服务业',
    '新闻和出版业': '现代服务业',
    '娱乐业': '现代服务业',
    '广播、电视、电影和录音制作业': '现代服务业',
    '其他服务业': '现代服务业',
    '体育和娱乐业': '现代服务业',
    '国际组织': '公共管理组织',
    '公共管理': '公共管理组织',
    '社会保障和社会组织': '公共管理组织',
    '国家机构': '公共管理组织',
    '中国共产党机关': '公共管理组织'
}


def calculate_company_concentration(df, dimension_col, dimension_value):
    """
    计算企业集中度统计（例如：5起:1家、4起:1家、3起:4家、2起:7家、1起:56家）
    
    参数:
        df: 当前维度值的数据
        dimension_col: 分析维度列名
        dimension_value: 维度值
    
    返回:
        str: 集中度统计字符串
    """
    if df.empty or '工作单位' not in df.columns:
        return ""
    
    # 按企业统计事故数
    company_counts = df.groupby('工作单位').size()
    
    # 按事故数分组统计企业数
    accident_distribution = company_counts.value_counts().sort_index(ascending=False)
    
    # 格式化为字符串
    concentration_parts = []
    for accidents, companies in accident_distribution.items():
        concentration_parts.append(f"{accidents}起:{companies}家")
    
    return "、".join(concentration_parts)


def calculate_top5_causes(df, cause_col):
    """
    计算某个原因列的前5个原因（不显示统计数）
    
    参数:
        df: 数据DataFrame
        cause_col: 原因列名
    
    返回:
        str: 格式化的前5原因字符串（如：原因1、原因2、原因3...）
        注意：会过滤掉第一个字是"无"的原因
    """
    if df.empty or cause_col not in df.columns:
        return ""
    
    # 统计该原因列的值分布
    cause_counts = df[cause_col].value_counts()
    
    if cause_counts.empty:
        return ""
    
    # 格式化为字符串（不显示统计数，过滤"无"开头的原因）
    cause_parts = []
    for cause, count in cause_counts.items():
        if pd.notna(cause) and str(cause).strip():  # 排除空值
            cause_str = str(cause).strip()
            # 过滤掉第一个字是"无"的原因
            if cause_str and cause_str[0] != '无':
                cause_parts.append(cause_str)
                # 只取前5个
                if len(cause_parts) >= 5:
                    break
    
    return "、".join(cause_parts)


def calculate_level_stats(df, dimension_col, global_total_accidents, global_total_fund, original_df=None):
    """
    计算某一层级的统计数据
    
    参数:
        df: 当前层级的数据
        dimension_col: 分析维度列名
        global_total_accidents: 全样本总事故数（事故数占比的分母，固定值）
        global_total_fund: 全样本基金总支出（基金支出占比的分母，固定值）
        original_df: 原始完整数据（用于计算原因分析，可选）
    
    返回:
        统计DataFrame（已剔除事故数<5的项）
    """
    if df.empty or dimension_col not in df.columns:
        return pd.DataFrame()
    
    # 如果没有传入original_df，使用df本身
    if original_df is None:
        original_df = df
    
    # 按维度统计
    stats = df.groupby(dimension_col).agg({
        '工作单位': ['count', 'nunique'],
        '基金总支出': 'sum'
    }).reset_index()
    stats.columns = [dimension_col, '事故数', '企业家数', '基金总支出']
    
    # 剔除事故数小于5起的项
    stats = stats[stats['事故数'] >= STOP_CONDITIONS['min_accidents']].copy()
    
    if stats.empty:
        return pd.DataFrame()
    
    # 如果是二级行业，添加"归类T0行业"列
    if dimension_col == '二级行业':
        stats['归类T0行业'] = stats['二级行业'].map(SECONDARY_TO_T0_INDUSTRY).fillna('其他')
    
    # 计算参保人数（用于事故率）
    insured_sums = {}
    concentrations = {}  # 企业集中度统计
    
    for item in stats[dimension_col]:
        sub_df = df[df[dimension_col] == item]
        
        # 计算参保人数
        if '年份' in sub_df.columns:
            unique_company_years = sub_df.drop_duplicates(subset=['工作单位', '年份'])
        else:
            unique_company_years = sub_df.drop_duplicates(subset=['工作单位'])
        val = unique_company_years['参保人数'].sum() if '参保人数' in unique_company_years.columns else 0
        insured_sums[item] = val
        
        # 计算企业集中度
        concentrations[item] = calculate_company_concentration(sub_df, dimension_col, item)
    
    stats['参保人数'] = stats[dimension_col].map(insured_sums)
    stats['企业集中度'] = stats[dimension_col].map(concentrations)
    
    # 计算占比和事故率
    # 事故数占比分母 = 全样本总事故数（固定值）
    stats['事故数占比'] = stats['事故数'] / global_total_accidents if global_total_accidents > 0 else 0
    # 基金支出占比分母 = 全样本基金总支出（固定值）
    stats['基金支出占比'] = stats['基金总支出'] / global_total_fund if global_total_fund > 0 else 0
    stats['事故率'] = stats.apply(lambda r: r['事故数'] / r['参保人数'] if r['参保人数'] > 0 else 0, axis=1)
    
    # 按事故数降序排序
    stats = stats.sort_values('事故数', ascending=False).reset_index(drop=True)
    
    return stats


def identify_abnormal_in_level(stats_df, dimension_col, original_df=None, original_dimension_col=None):
    """
    在当前层级内识别异常项（逐行判断）
    方法1：3σ法则
    方法2：均值两倍法
    方法3：三个指标各自排名前3
    
    如果识别到异常项且original_df不为空，则计算三个原因分析列
    
    参数:
        stats_df: 当前层级的统计数据
        dimension_col: 维度列名（在stats_df中的列名，可能是'本层维度'）
        original_df: 原始完整数据（用于计算原因分析，可选）
        original_dimension_col: 原始数据中的维度列名（如果dimension_col被重命名了，需要提供原始列名）
    
    返回:
        异常项列表（包含行索引，因为同一维度值可能出现多次）
    """
    if stats_df.empty:
        return []
    
    # 计算各指标的阈值
    thresholds = {}
    for metric in ['事故数占比', '事故率', '基金支出占比']:
        if metric not in stats_df.columns:
            continue
        values = stats_df[metric]
        mean_val = values.mean()
        std_val = values.std()
        
        thresholds[metric] = {
            '3sigma': mean_val + 2 * std_val if std_val > 0 else float('inf'),
            '2x_mean': mean_val * 2.0 if mean_val > 0 else float('inf')
        }
    
    # 计算各指标的前3阈值（第3大的值）
    top3_thresholds = {}
    for metric in ['事故数占比', '事故率', '基金支出占比']:
        if metric not in stats_df.columns:
            continue
        sorted_values = stats_df[metric].sort_values(ascending=False)
        if len(sorted_values) >= 3:
            top3_thresholds[metric] = sorted_values.iloc[2]  # 第3大的值
        else:
            top3_thresholds[metric] = sorted_values.min() if len(sorted_values) > 0 else 0
    
    # 逐行判断异常
    abnormal_indices = set()
    abnormal_3sigma = set()
    abnormal_2x = set()
    abnormal_top3 = set()
    
    for idx, row in stats_df.iterrows():
        is_abnormal = False
        sources = []
        
        for metric in ['事故数占比', '事故率', '基金支出占比']:
            if metric not in stats_df.columns:
                continue
            val = row[metric]
            
            # 3σ法则
            if metric in thresholds and val > thresholds[metric]['3sigma']:
                abnormal_3sigma.add(idx)
                is_abnormal = True
                if '3σ' not in sources:
                    sources.append('3σ')
            
            # 均值两倍法
            if metric in thresholds and val > thresholds[metric]['2x_mean']:
                abnormal_2x.add(idx)
                is_abnormal = True
                if '2倍均值' not in sources:
                    sources.append('2倍均值')
            
            # 前3排名
            if metric in top3_thresholds and val >= top3_thresholds[metric]:
                abnormal_top3.add(idx)
                is_abnormal = True
                if '前3' not in sources:
                    sources.append('前3')
        
        if is_abnormal:
            abnormal_indices.add(idx)
        
        # 标记异常来源
        stats_df.loc[idx, '异常来源'] = '|'.join(sources) if sources else ''
    
    # 综合结果（取并集）
    abnormal_indices = abnormal_3sigma | abnormal_2x | abnormal_top3
    
    # 如果有异常项且提供了原始数据，计算三个原因分析列
    if abnormal_indices and original_df is not None:
        cause_columns = ['设备设施的直接原因', '人与作业的直接原因', '物料与危险源的直接原因']
        
        # 检查原因列是否存在
        available_cause_cols = [col for col in cause_columns if col in original_df.columns]
        
        if available_cause_cols:
            # 确定在原始数据中使用的列名
            lookup_col = original_dimension_col if original_dimension_col else dimension_col
            
            # 检查lookup_col是否存在于original_df中
            if lookup_col not in original_df.columns:
                # 如果不存在，跳过原因分析
                pass
            else:
                # 为每个异常行计算原因分析
                for idx in abnormal_indices:
                    row = stats_df.loc[idx]
                    dimension_value = row[dimension_col]
                    
                    # 从原始数据中筛选该维度值的记录
                    filtered_df = original_df[original_df[lookup_col] == dimension_value]
                    
                    # 计算每个原因列的前5
                    for cause_col in available_cause_cols:
                        top5_causes = calculate_top5_causes(filtered_df, cause_col)
                        stats_df.loc[idx, cause_col] = top5_causes
    
    if not abnormal_indices:
        return []
    
    # 获取异常行的维度值（用于下钻）
    abnormal_items = stats_df.loc[list(abnormal_indices), dimension_col].tolist()
    
    # 按事故数排序
    abnormal_df = stats_df.loc[list(abnormal_indices)].copy()
    abnormal_df = abnormal_df.sort_values('事故数', ascending=False)
    abnormal_items = abnormal_df[dimension_col].tolist()
    
    # 最多取前10项（去重后）
    seen = set()
    unique_abnormal = []
    for item in abnormal_items:
        if item not in seen:
            seen.add(item)
            unique_abnormal.append(item)
        if len(unique_abnormal) >= STOP_CONDITIONS['max_items_per_level']:
            break
    
    print(f"    该层级: 3σ法则识别 {len(abnormal_3sigma)} 行, 均值2倍法识别 {len(abnormal_2x)} 行, "
          f"前3排名识别 {len(abnormal_top3)} 行, 综合去重后 {len(unique_abnormal)} 项")
    
    return unique_abnormal


def format_stats_for_output(stats_df, dimension_col):
    """
    格式化统计数据用于输出
    """
    if stats_df.empty:
        return pd.DataFrame()
    
    # 选择需要的列（添加企业集中度）
    cols = [dimension_col]
    
    # 如果是二级行业，在维度列后添加"归类T0行业"
    if dimension_col == '二级行业' and '归类T0行业' in stats_df.columns:
        cols.append('归类T0行业')
    
    # 添加其他列
    cols.extend(['事故数', '事故数占比', '企业家数', '企业集中度', '参保人数', 
                 '事故率', '基金总支出', '基金支出占比'])
    
    if '异常来源' in stats_df.columns:
        cols.append('异常来源')
        
        # 如果有异常来源列，添加三个原因分析列（如果存在）
        cause_columns = ['设备设施的直接原因', '人与作业的直接原因', '物料与危险源的直接原因']
        for cause_col in cause_columns:
            if cause_col in stats_df.columns:
                cols.append(cause_col)
    
    if '上级维度值' in stats_df.columns:
        cols = ['上级维度值'] + cols
    
    available_cols = [c for c in cols if c in stats_df.columns]
    result = stats_df[available_cols].copy()
    
    # 格式化百分比（保留数值用于标红标黄，格式化放到最后）
    return result


def get_dynamic_drill_path(dimension_name, item_value, current_col=None):
    """
    根据维度值动态选择穿刺路径
    
    参数:
        dimension_name: 分析维度名称
        item_value: 维度值（如具体的伤害类型）
        current_col: 当前所在的列名（用于判断是否在伤害类型层）
    
    返回:
        list: 穿刺路径
    """
    if dimension_name not in DRILL_PATHS:
        return []
    
    config = DRILL_PATHS[dimension_name]
    
    # 如果当前列是伤害类型，且配置了使用伤害类型路径
    if current_col == '伤害类型' and config.get('use_injury_paths', False):
        if item_value in INJURY_TYPE_PATHS:
            return INJURY_TYPE_PATHS[item_value]
    
    # 返回默认路径
    return config['path']


def run_drill_analysis_horizontal(df, dimension_name, global_total_fund):
    """
    执行穿刺分析，返回按层级横向排列的结果
    支持动态路径选择（特别是伤害类型分析）
    
    参数:
        df: 完整数据集
        dimension_name: 分析维度名称
        global_total_fund: 全样本基金总支出（固定值）
    
    返回:
        dict: {层级名称: DataFrame} 用于横向排列
    """
    if dimension_name not in DRILL_PATHS:
        print(f"错误：未定义的分析维度 {dimension_name}")
        return {}
    
    config = DRILL_PATHS[dimension_name]
    start_col = config['start_col']
    default_path = config.get('path', [])  # 使用get方法，避免KeyError
    
    print(f"\n{'='*60}")
    print(f"开始 {dimension_name} 穿刺分析")
    if dimension_name == '伤害类型分析':
        print(f"使用动态路径：每个伤害类型使用其专属路径")
        print(f"已配置 {len(INJURY_TYPE_PATHS)} 种伤害类型的专属路径")
    elif config.get('use_injury_paths', False):
        print(f"默认路径: {start_col} → {' → '.join(default_path)}")
        print(f"遇到伤害类型时将切换到该伤害类型的专属路径")
    else:
        print(f"穿刺路径: {start_col} → {' → '.join(default_path)}")
    print(f"{'='*60}")
    
    # 检查起始列是否存在
    if start_col not in df.columns:
        print(f"错误：数据中缺少 {start_col} 列")
        return {}
    
    # 存储各层级的分析结果
    level_results = {}
    
    # ========== 第0层：起始维度分析 ==========
    total_accidents = len(df)
    print(f"\n第0层: 分析 {start_col}（全样本总事故数: {total_accidents}）")
    
    # 计算第0层统计（事故数占比分母是全样本总事故数）
    stats_0 = calculate_level_stats(df, start_col, total_accidents, global_total_fund, df)
    
    if stats_0.empty:
        print(f"第0层无有效数据（事故数>=5的项），停止穿刺")
        return {}
    
    # 在该层级内识别异常项（传入原始数据用于计算原因分析）
    abnormal_items_0 = identify_abnormal_in_level(stats_0, start_col, df)
    
    if not abnormal_items_0:
        print(f"第0层未识别到异常{start_col}，停止穿刺")
        # 仍然输出第0层结果
        level_results[f'L0_{start_col}'] = stats_0
        return level_results
    
    # 保存第0层结果
    level_results[f'L0_{start_col}'] = stats_0
    print(f"第0层异常项: {abnormal_items_0}")
    
    # ========== 处理动态路径（仅伤害类型分析） ==========
    if dimension_name == '伤害类型分析':
        # 伤害类型分析：每个异常伤害类型使用其专属路径
        return run_dynamic_path_drill_analysis(df, abnormal_items_0, config, total_accidents, global_total_fund, level_results)
    
    # ========== 标准路径穿刺分析 ==========
    if not default_path:
        print(f"错误：{dimension_name} 没有定义穿刺路径")
        return level_results
    
    return run_standard_path_drill_analysis(df, abnormal_items_0, default_path, start_col, total_accidents, global_total_fund, level_results, dimension_name)


def run_dynamic_path_drill_analysis(df, abnormal_items_0, config, total_accidents, global_total_fund, level_results):
    """
    执行动态路径穿刺分析（用于伤害类型分析）
    每个异常伤害类型使用不同的路径，但按层级组织（不拆开）
    所有伤害类型都穿刺4层
    完全使用INJURY_TYPE_PATHS中定义的路径
    """
    start_col = config['start_col']
    
    # 为每个异常伤害类型分别进行穿刺
    all_injury_results = {}  # {depth: [各伤害类型在该层的结果]}
    
    for item in abnormal_items_0:
        # 从INJURY_TYPE_PATHS中获取该伤害类型的穿刺路径
        if item in INJURY_TYPE_PATHS:
            drill_path = INJURY_TYPE_PATHS[item]
            print(f"\n{item} 使用专属路径: {start_col} → {' → '.join(drill_path)}")
        else:
            # 如果没有定义专属路径，跳过该伤害类型
            print(f"\n{item} 未在INJURY_TYPE_PATHS中定义，跳过")
            continue
        
        # 确保路径有4层
        if len(drill_path) != 4:
            print(f"  警告：{item} 的路径不是4层，当前有{len(drill_path)}层，跳过")
            continue
        
        # 筛选该伤害类型的数据
        df_subset = df[df[start_col] == item].copy()
        
        if df_subset.empty:
            print(f"  {item} 没有数据，跳过")
            continue
        
        # 执行该路径的穿刺分析（传入原始数据df用于计算原因分析）
        injury_results = run_single_path_drill(df_subset, drill_path, item, item, item, total_accidents, global_total_fund, 0, df)
        
        # 按层级深度分组存储结果
        for level_name, level_df in injury_results.items():
            # 提取层级深度（如 L1_标准致害源 -> 1）
            depth = int(level_name.split('_')[0][1:])
            
            if depth not in all_injury_results:
                all_injury_results[depth] = []
            
            # 如果DataFrame为空，跳过
            if level_df.empty:
                continue
            
            # 添加伤害类型标识和路径信息
            level_df_copy = level_df.copy()
            level_df_copy.insert(0, '穿刺路径', ' → '.join(drill_path))
            level_df_copy.insert(0, '伤害类型', item)
            
            all_injury_results[depth].append((level_name, level_df_copy))
    
    # 按层级合并结果（确保输出4层）
    for depth in range(1, STOP_CONDITIONS['max_depth'] + 1):
        if depth not in all_injury_results or not all_injury_results[depth]:
            # 如果该层没有数据，创建空DataFrame
            level_results[f'L{depth}_空'] = pd.DataFrame()
            print(f"  第{depth}层: 无数据")
            continue
        
        level_data = all_injury_results[depth]
        
        # 获取该层级的列名（从第一个DataFrame）
        first_level_name, first_df = level_data[0]
        col_name = first_level_name.split('_', 1)[1]  # 提取列名（如 L1_标准致害源 -> 标准致害源）
        
        # 合并所有伤害类型在该层的结果
        combined_dfs = [df for _, df in level_data]
        combined_df = pd.concat(combined_dfs, ignore_index=True)
        
        # 按伤害类型和事故数排序
        if '事故数' in combined_df.columns:
            combined_df = combined_df.sort_values(['伤害类型', '事故数'], ascending=[True, False])
        
        # 确保列顺序正确
        desired_cols = ['伤害类型', '穿刺路径', '上级维度值', '本层维度', '事故数', '企业家数', 
                       '基金总支出', '参保人数', '企业集中度', '事故数占比', '基金支出占比', '事故率']
        if '异常来源' in combined_df.columns:
            desired_cols.append('异常来源')
        if 'L0异常项' in combined_df.columns:
            # L0异常项可以保留但放在最后
            desired_cols.append('L0异常项')
        
        available_cols = [c for c in desired_cols if c in combined_df.columns]
        combined_df = combined_df[available_cols]
        
        level_results[f'L{depth}_{col_name}'] = combined_df
        print(f"  第{depth}层({col_name}): 合并 {len(level_data)} 个伤害类型的结果，共 {len(combined_df)} 条记录")
    
    return level_results


def run_single_path_drill(df_subset, drill_path, injury_type, parent_value, l0_item, total_accidents, global_total_fund, start_depth, original_df=None):
    """
    对单个数据子集执行指定路径的穿刺分析
    
    参数:
        df_subset: 数据子集
        drill_path: 穿刺路径
        injury_type: 伤害类型名称（用于标识）
        parent_value: 父级维度值
        l0_item: L0层异常项
        total_accidents: 全样本总事故数
        global_total_fund: 全样本基金总支出
        start_depth: 起始深度（用于层级编号）
        original_df: 原始完整数据（用于计算原因分析，可选）
    
    返回:
        dict: {层级名称: DataFrame}
    """
    # 如果没有传入original_df，使用df_subset本身
    if original_df is None:
        original_df = df_subset
    
    path_results = {}
    
    # 当前层需要下钻的数据
    current_level_data = [(df_subset, parent_value, l0_item)]
    
    # 逐层下钻（固定4层）
    for depth_offset, next_col in enumerate(drill_path, start=1):
        depth = start_depth + depth_offset
        
        if not current_level_data:
            # 如果没有数据但还没到4层，创建空DataFrame占位
            if depth <= STOP_CONDITIONS['max_depth']:
                path_results[f'L{depth}_{next_col}'] = pd.DataFrame()
            break
        
        # 检查列是否存在
        sample_df = current_level_data[0][0]
        if next_col not in sample_df.columns:
            print(f"    第{depth}层: 数据中缺少 {next_col} 列，停止该路径")
            # 创建空DataFrame占位剩余层级
            for remaining_depth in range(depth, STOP_CONDITIONS['max_depth'] + 1):
                if remaining_depth < len(drill_path):
                    remaining_col = drill_path[remaining_depth - 1]
                    path_results[f'L{remaining_depth}_{remaining_col}'] = pd.DataFrame()
            break
        
        print(f"    第{depth}层: 分析 {next_col}")
        
        # 收集当前层所有统计结果
        all_level_stats = []
        next_level_data = []
        
        for df_sub, pv, l0i in current_level_data:
            dimension_total = len(df_sub)
            
            if dimension_total < STOP_CONDITIONS['min_accidents']:
                continue
            
            # 计算该子集的统计（传入原始数据）
            stats = calculate_level_stats(df_sub, next_col, total_accidents, global_total_fund, original_df)
            
            if stats.empty:
                continue
            
            # 重命名维度列为"本层维度"
            stats = stats.rename(columns={next_col: '本层维度'})
            
            # 添加父级信息
            stats['上级维度值'] = pv
            stats['L0异常项'] = l0i
            
            all_level_stats.append(stats)
            
            # 识别异常项并准备下一层（只在未达到最大深度时）
            if depth < STOP_CONDITIONS['max_depth']:
                # 传入原始数据用于计算原因分析，同时传入原始列名
                abnormal_items = identify_abnormal_in_level(stats, '本层维度', original_df, next_col)
                if abnormal_items:
                    for item in abnormal_items:
                        # 使用原始列名筛选数据
                        df_next = df_sub[df_sub[next_col] == item].copy()
                        if len(df_next) >= STOP_CONDITIONS['min_accidents']:
                            next_level_data.append((
                                df_next,
                                f"{pv}→{item}",
                                l0i
                            ))
        
        # 合并当前层所有统计结果
        if all_level_stats:
            combined_stats = pd.concat(all_level_stats, ignore_index=True)
            
            # 重新排列列顺序
            cols = ['L0异常项', '上级维度值', '本层维度']
            
            # 如果是二级行业，在本层维度后添加"归类T0行业"
            if next_col == '二级行业' and '归类T0行业' in combined_stats.columns:
                cols.append('归类T0行业')
            
            # 添加其他列
            cols.extend(['事故数', '企业家数', '基金总支出', 
                        '参保人数', '企业集中度', '事故数占比', '基金支出占比', '事故率'])
            if '异常来源' in combined_stats.columns:
                cols.append('异常来源')
                
                # 如果有异常来源列，添加三个原因分析列（如果存在）
                cause_columns = ['设备设施的直接原因', '人与作业的直接原因', '物料与危险源的直接原因']
                for cause_col in cause_columns:
                    if cause_col in combined_stats.columns:
                        cols.append(cause_col)
            
            available_cols = [c for c in cols if c in combined_stats.columns]
            combined_stats = combined_stats[available_cols]
            
            path_results[f'L{depth}_{next_col}'] = combined_stats
        else:
            # 如果该层没有数据，创建空DataFrame
            path_results[f'L{depth}_{next_col}'] = pd.DataFrame()
        
        # 更新下一层数据
        current_level_data = next_level_data
        
        # 检查是否达到最大深度
        if depth >= STOP_CONDITIONS['max_depth']:
            break
    
    return path_results


def run_standard_path_drill_analysis(df, abnormal_items_0, drill_path, start_col, total_accidents, global_total_fund, level_results, dimension_name):
    """
    执行标准路径穿刺分析（用于非伤害类型分析）
    支持在遇到伤害类型时切换到动态路径
    """
    # 当前层需要下钻的数据: [(df_subset, parent_value, l0_item), ...]
    current_level_data = []
    for item in abnormal_items_0:
        df_subset = df[df[start_col] == item].copy()
        current_level_data.append((df_subset, item, item))
    
    # 逐层下钻
    for depth, next_col in enumerate(drill_path, start=1):
        if not current_level_data:
            print(f"第{depth}层: 无数据需要下钻，停止")
            break
        
        # 检查列是否存在
        sample_df = current_level_data[0][0]
        if next_col not in sample_df.columns:
            print(f"第{depth}层: 数据中缺少 {next_col} 列，停止")
            break
        
        print(f"\n第{depth}层: 分析 {next_col}")
        
        # 收集当前层所有统计结果
        all_level_stats = []
        next_level_data = []
        
        for df_subset, parent_value, l0_item in current_level_data:
            dimension_total = len(df_subset)
            
            if dimension_total < STOP_CONDITIONS['min_accidents']:
                print(f"    {parent_value}: 事故数不足{STOP_CONDITIONS['min_accidents']}起，跳过")
                continue
            
            print(f"    分析 {parent_value} 下的 {next_col}（当前事故数: {dimension_total}，占比分母: 全样本总事故数 {total_accidents}）")
            
            # 计算该子集的统计，事故数占比分母使用全样本总事故数（传入原始数据df）
            stats = calculate_level_stats(df_subset, next_col, total_accidents, global_total_fund, df)
            
            if stats.empty:
                print(f"      无有效数据（事故数>=5的项）")
                continue
            
            # 添加父级信息和L0信息
            stats['上级维度值'] = parent_value
            stats['L0异常项'] = l0_item
            stats['_df_key'] = parent_value  # 用于标识数据来源
            
            all_level_stats.append(stats)
        
        # 合并当前层所有统计结果，统一进行异常识别
        if all_level_stats:
            combined_stats = pd.concat(all_level_stats, ignore_index=True)
            
            # 统一识别异常项（传入原始数据df）
            abnormal_items = identify_abnormal_in_level(combined_stats, next_col, df)
            
            # 准备下一层的数据（只对异常项下钻）
            if abnormal_items:
                print(f"  第{depth}层异常项: {abnormal_items}")
                
                # 检查是否需要使用伤害类型动态路径
                config = DRILL_PATHS.get(dimension_name, {})
                use_injury_paths = config.get('use_injury_paths', False)
                
                # 遍历合并后的统计表，找到异常项对应的记录
                for idx, row in combined_stats.iterrows():
                    item = row[next_col]
                    if item in abnormal_items:
                        parent_value = row['上级维度值']
                        l0_item = row['L0异常项']
                        
                        # 从current_level_data中找到对应的df_subset
                        for df_sub, pv, l0i in current_level_data:
                            if pv == parent_value:
                                df_next = df_sub[df_sub[next_col] == item].copy()
                                if len(df_next) >= STOP_CONDITIONS['min_accidents']:
                                    # 如果当前列是伤害类型且配置了使用动态路径
                                    if next_col == '伤害类型' and use_injury_paths:
                                        # 获取该伤害类型的动态路径
                                        injury_path = get_dynamic_drill_path(dimension_name, item, '伤害类型')
                                        if injury_path:
                                            print(f"      {item} 切换到动态路径: {' → '.join(injury_path)}")
                                            # 递归执行该伤害类型的动态路径穿刺（传入原始数据df）
                                            injury_results = run_injury_type_drill(
                                                df_next, injury_path, item, 
                                                f"{parent_value}→{item}", l0_item,
                                                total_accidents, global_total_fund, depth, df
                                            )
                                            # 合并结果到level_results（按层级深度合并）
                                            for injury_level_name, injury_level_df in injury_results.items():
                                                # 提取层级深度
                                                injury_depth = int(injury_level_name.split('_')[0][1:])
                                                injury_col = injury_level_name.split('_', 1)[1]
                                                
                                                # 构造合并后的层级名称
                                                merged_level_name = f'L{injury_depth}_{injury_col}'
                                                
                                                # 如果该层级已存在，合并数据
                                                if merged_level_name in level_results:
                                                    if isinstance(level_results[merged_level_name], pd.DataFrame):
                                                        level_results[merged_level_name] = pd.concat(
                                                            [level_results[merged_level_name], injury_level_df],
                                                            ignore_index=True
                                                        )
                                                else:
                                                    level_results[merged_level_name] = injury_level_df
                                    else:
                                        # 正常下钻
                                        next_level_data.append((
                                            df_next,
                                            f"{parent_value}→{item}",
                                            l0_item
                                        ))
                                break
            
            # 删除临时列
            combined_stats = combined_stats.drop(columns=['_df_key'], errors='ignore')
            
            # 重新排列列顺序
            cols = ['L0异常项', '上级维度值', next_col]
            
            # 如果是二级行业，在维度列后添加"归类T0行业"
            if next_col == '二级行业' and '归类T0行业' in combined_stats.columns:
                cols.append('归类T0行业')
            
            # 添加其他列
            cols.extend(['事故数', '事故数占比', '企业家数', '企业集中度', '参保人数', 
                        '事故率', '基金总支出', '基金支出占比'])
            if '异常来源' in combined_stats.columns:
                cols.append('异常来源')
                
                # 如果有异常来源列，添加三个原因分析列（如果存在）
                cause_columns = ['设备设施的直接原因', '人与作业的直接原因', '物料与危险源的直接原因']
                for cause_col in cause_columns:
                    if cause_col in combined_stats.columns:
                        cols.append(cause_col)
            
            available_cols = [c for c in cols if c in combined_stats.columns]
            combined_stats = combined_stats[available_cols]
            level_results[f'L{depth}_{next_col}'] = combined_stats
            
            print(f"第{depth}层: 共 {len(combined_stats)} 条记录")
        else:
            print(f"第{depth}层: 无有效数据")
        
        # 更新下一层数据
        current_level_data = next_level_data
        
        # 检查是否达到最大深度
        if depth >= STOP_CONDITIONS['max_depth']:
            print(f"达到最大穿刺深度 {STOP_CONDITIONS['max_depth']}，停止")
            break
    
    return level_results


def run_injury_type_drill(df_subset, injury_path, injury_type, parent_value, l0_item, total_accidents, global_total_fund, start_depth, original_df=None):
    """
    对单个伤害类型执行其专属路径的穿刺分析
    
    参数:
        df_subset: 该伤害类型的数据
        injury_path: 该伤害类型的穿刺路径
        injury_type: 伤害类型名称
        parent_value: 父级维度值
        l0_item: L0层异常项
        total_accidents: 全样本总事故数
        global_total_fund: 全样本基金总支出
        start_depth: 起始深度（用于层级编号）
        original_df: 原始完整数据（用于计算原因分析，可选）
    
    返回:
        dict: {层级名称: DataFrame}
    """
    # 如果没有传入original_df，使用df_subset本身
    if original_df is None:
        original_df = df_subset
    
    injury_results = {}
    current_level_data = [(df_subset, parent_value, l0_item)]
    
    # 逐层下钻
    for depth_offset, next_col in enumerate(injury_path, start=1):
        depth = start_depth + depth_offset
        
        if not current_level_data:
            break
        
        # 检查列是否存在
        sample_df = current_level_data[0][0]
        if next_col not in sample_df.columns:
            print(f"        第{depth}层: 数据中缺少 {next_col} 列，停止该伤害类型路径")
            break
        
        print(f"        第{depth}层: 分析 {next_col}")
        
        # 收集当前层所有统计结果
        all_level_stats = []
        next_level_data = []
        
        for df_sub, pv, l0i in current_level_data:
            dimension_total = len(df_sub)
            
            if dimension_total < STOP_CONDITIONS['min_accidents']:
                continue
            
            # 计算该子集的统计（传入原始数据）
            stats = calculate_level_stats(df_sub, next_col, total_accidents, global_total_fund, original_df)
            
            if stats.empty:
                continue
            
            # 添加父级信息
            stats['上级维度值'] = pv
            stats['L0异常项'] = l0i
            stats['伤害类型'] = injury_type  # 标记所属伤害类型
            
            all_level_stats.append(stats)
            
            # 识别异常项并准备下一层（传入原始数据和原始列名）
            abnormal_items = identify_abnormal_in_level(stats, next_col, original_df, next_col)
            if abnormal_items:
                for item in abnormal_items:
                    df_next = df_sub[df_sub[next_col] == item].copy()
                    if len(df_next) >= STOP_CONDITIONS['min_accidents']:
                        next_level_data.append((
                            df_next,
                            f"{pv}→{item}",
                            l0i
                        ))
        
        # 合并当前层所有统计结果
        if all_level_stats:
            combined_stats = pd.concat(all_level_stats, ignore_index=True)
            
            # 重新排列列顺序
            cols = ['伤害类型', 'L0异常项', '上级维度值', next_col]
            
            # 如果是二级行业，在维度列后添加"归类T0行业"
            if next_col == '二级行业' and '归类T0行业' in combined_stats.columns:
                cols.append('归类T0行业')
            
            # 添加其他列
            cols.extend(['事故数', '企业家数', '基金总支出', 
                        '参保人数', '企业集中度', '事故数占比', '基金支出占比', '事故率'])
            if '异常来源' in combined_stats.columns:
                cols.append('异常来源')
                
                # 如果有异常来源列，添加三个原因分析列（如果存在）
                cause_columns = ['设备设施的直接原因', '人与作业的直接原因', '物料与危险源的直接原因']
                for cause_col in cause_columns:
                    if cause_col in combined_stats.columns:
                        cols.append(cause_col)
            
            available_cols = [c for c in cols if c in combined_stats.columns]
            combined_stats = combined_stats[available_cols]
            injury_results[f'L{depth}_{next_col}'] = combined_stats
        
        # 更新下一层数据
        current_level_data = next_level_data
        
        # 检查是否达到最大深度
        if depth >= STOP_CONDITIONS['max_depth']:
            break
    
    return injury_results


def run_all_drill_analyses(df):
    """
    执行所有维度的穿刺分析
    
    参数:
        df: 完整数据集
    
    返回:
        dict: {维度名称: {层级名称: DataFrame}}
    """
    # 计算全样本基金总支出（固定值）
    global_total_fund = df['基金总支出'].sum() if '基金总支出' in df.columns else 0
    print(f"全样本基金总支出: {global_total_fund:.0f}")
    
    all_results = {}
    
    for dimension_name in DRILL_PATHS.keys():
        print(f"\n{'#'*60}")
        print(f"# {dimension_name}")
        print(f"{'#'*60}")
        
        level_results = run_drill_analysis_horizontal(df, dimension_name, global_total_fund)
        if level_results:
            all_results[dimension_name] = level_results
    
    return all_results


def highlight_top_in_drill_sheet(worksheet, df, start_col):
    """
    在穿刺分析sheet中标红标黄
    事故数占比、事故率、基金支出占比 前3标红，4-6标黄
    """
    # 需要标记的列名
    target_cols = ['事故数占比', '事故率', '基金支出占比']
    
    # 找到这些列在Excel中的索引
    col_indices = {}
    for col_name in target_cols:
        if col_name in df.columns:
            col_idx = df.columns.get_loc(col_name) + start_col + 1  # +1因为Excel是1-based
            col_indices[col_name] = col_idx
    
    red_font = Font(color="FF0000", bold=True)
    yellow_font = Font(color="FFA500", bold=True)
    
    # 对每一列分别处理
    for col_name, col_idx in col_indices.items():
        # 获取该列所有数值（从第3行开始，第1行是层级标题，第2行是表头）
        values = []
        for row in range(3, worksheet.max_row + 1):
            cell_val = worksheet.cell(row=row, column=col_idx).value
            if cell_val is None:
                continue
            try:
                # 去掉百分号转浮点
                float_val = float(str(cell_val).strip('%'))
                values.append((row, float_val))
            except:
                pass
        
        if not values:
            continue
        
        # 排序找出前6大的值
        values.sort(key=lambda x: x[1], reverse=True)
        
        # 取前3名标红
        for i, (r, _) in enumerate(values[:3]):
            worksheet.cell(row=r, column=col_idx).font = red_font
        
        # 取4-6名标黄
        for i, (r, _) in enumerate(values[3:6]):
            worksheet.cell(row=r, column=col_idx).font = yellow_font


def export_drill_to_excel_horizontal(writer, dimension_name, level_results):
    """
    将穿刺分析结果横向导出到Excel的一个sheet中
    每个层级的结果横向排列，前3标红，4-6标黄
    
    参数:
        writer: ExcelWriter对象
        dimension_name: 维度名称（作为sheet名）
        level_results: {层级名称: DataFrame}
    """
    if not level_results:
        return
    
    # 截断sheet名称（Excel限制31字符）
    sheet_name = f"穿刺_{dimension_name[:25]}"
    
    # 计算每个层级的起始列位置
    current_col = 0
    level_col_ranges = []  # 记录每个层级的列范围，用于标红标黄
    
    for level_name, level_df in level_results.items():
        if level_df.empty:
            continue
        
        # 格式化百分比列
        formatted_df = level_df.copy()
        for col in ['事故数占比', '事故率', '基金支出占比']:
            if col in formatted_df.columns:
                formatted_df[col] = formatted_df[col].apply(lambda x: f"{x:.2%}" if pd.notna(x) else "")
        
        # 写入层级标题到第一行
        # 先创建sheet（如果不存在）
        if sheet_name not in writer.sheets:
            formatted_df.to_excel(writer, sheet_name=sheet_name, index=False, 
                                 startrow=1, startcol=current_col)
        else:
            formatted_df.to_excel(writer, sheet_name=sheet_name, index=False, 
                                 startrow=1, startcol=current_col)
        
        worksheet = writer.sheets[sheet_name]
        worksheet.cell(row=1, column=current_col + 1, value=level_name)
        
        # 记录列范围
        level_col_ranges.append((current_col, formatted_df))
        
        # 更新下一个层级的起始列（当前列数 + 空1列）
        current_col += len(formatted_df.columns) + 1
    
    # 对每个层级进行标红标黄
    worksheet = writer.sheets[sheet_name]
    for start_col, df in level_col_ranges:
        highlight_top_in_drill_sheet(worksheet, df, start_col)
    
    # 应用居中对齐和表头换行格式
    format_drill_sheet_center_align(worksheet)
    
    print(f"  已导出 {sheet_name}，共 {len(level_results)} 个层级")


def format_drill_sheet_center_align(worksheet):
    """
    对穿刺分析sheet应用居中对齐和表头换行格式
    
    参数:
    - worksheet: openpyxl worksheet对象
    """
    # 居中对齐样式
    center_alignment = Alignment(horizontal='center', vertical='center', wrap_text=False)
    # 表头居中且换行样式
    header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    # 设置表头格式（第1行和第2行）- 居中且换行
    for row_idx in [1, 2]:  # 第1行是层级标题，第2行是列标题
        for col_idx in range(1, worksheet.max_column + 1):
            header_cell = worksheet.cell(row=row_idx, column=col_idx)
            if header_cell.value:  # 只处理有内容的单元格
                header_cell.alignment = header_alignment
    
    # 设置数据行格式（从第3行开始）- 居中对齐
    for row_idx in range(3, worksheet.max_row + 1):
        for col_idx in range(1, worksheet.max_column + 1):
            data_cell = worksheet.cell(row=row_idx, column=col_idx)
            if data_cell.value is not None:  # 只处理有内容的单元格
                data_cell.alignment = center_alignment


def format_drill_results_for_excel(results_df, dimension_name):
    """
    兼容旧接口
    """
    return results_df
