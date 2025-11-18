import pandas as pd
import numpy as np
import re
import os

# ==============================================================================
#  CONFIG - (最终修正版 - 结合了 v2.0 的结构 和 v3 的精确列名)
# ==============================================================================

# --- 1. 文件配置 ---
INPUT_FILE = '员工调查问卷_按文本_匹配完成.xlsx'
OUTPUT_DTA_FILE = '最终员工问卷分析数据.dta'
OUTPUT_VARS_DOC = '最终数据变量说明.txt'

# --- 2. 数据质量配置 ---
DURATION_COLUMN = '所用时间'

# --- 3. 职位配置 ---
POSITION_COLUMN = '1. 您目前的职位（可多选）:（选择后如需修改，重新点击选项即可取消，然后再重新选择）'
SEWING_WORKER_TEXT = '车位缝纫工'
NON_SEWING_WORKER_TEXT = '非车位缝纫工'

# --- 4. 分类变量配置 ---
JOIN_METHOD_COLUMN = '3. 您是通过什么方式进入公司的?'
FIXED_ASSETS_COLUMN = '6. 目前您拥有固定资产（房产，车辆，等等）的总价值大约是多少?'

# 🆕 修正：使用了 "概览.txt" 中的精确列名
CURRENT_GROUP_YEAR_COLUMN = '2. 您是哪一年开始在当前缝制组工作的？'

# --- 5. 数值变量配置 ---
# 🆕 修正：使用了 "概览.txt" 中的精确列名 (净化了空格和标点)
YEARS_IN_INDUSTRY_COLUMN = '6. 在进入本公司之前（不包含在本公司工作的时间），您在服装制造行业工作了多少年?（请填写数字。例如，如您之前有约5年的制衣厂工作经历，填写：“5”。如果在之前没有制衣厂的工作经历，填写 “0”。）'
WAGE_COLUMN = '7. 在过去三个月，您的平均月工资是多少?包括基本工资（如有基本工资）及计件工资，（不包括奖金，例如各类团队或个人的绩优奖、加班工资、全勤奖等。）（单位:元/月）（请填写数字。例如，如您过去三个月的平均工资是3000元/月，填写：3000。）'
# 🆕 修正：使用了 "概览.txt" 中的精确列名 (净化了空格和标点)
BONUS_COLUMN = '(1)8. 在过去三个月，您总共拿到了多少奖金?包括在个人或团队劳动竞赛中拿到的奖金、全勤奖、工龄奖等（单位:元）。若没有奖金，填写“0”；若不知道，填写X。【___】'

# --- 6. 心理量表配置 ---
SCALE_MAP_AGREEMENT = {
    '非常不同意': 1, '比较不同意': 2, '不确定': 3, '比较同意': 4, '非常同意': 5
}
SCALE_MAP_PERFORMANCE = {
    '非常差': 1, '较差': 2, '一般': 3, '较好': 4, '非常好': 5
}
SCALE_MAP_FREQUENCY = {
    '几乎从不': 1, '很少': 2, '有时': 3, '很多': 4, '几乎总是': 5
}

# 工作满意度
# 🆕 修正：修正了第一个问题中的错别字 ("上一题"。 -> "上一题"。)
SATISFACTION_COLS = [
    '以下描述反映了您对当前工作的满意程度，请仔细阅读，并判断您对以下描述的同意程度。（点击选项后，问卷自动显示下一条陈述。如需返回，请点击“上一题”。完成这一题后会显示“完成作答”。）—1. 总的来说，我对过去三个月分配给我的任务感到满意',
    '2. 我的上级不体谅下属的感受',
    '3. 我没有得到上级的公平对待',
    '4. 如果我觉得上级对我的任务分配不公平，我会坦然地跟上级反映',
    '5. 我想调到其他缝制组/生产线',
    '6. 我觉得我的努力没有得到应有的回报',
    '7. 我的工作任务太重了',
    '8. 我的晋升机会太小了',
    '9. 由于同事的能力有限，我的工作负担加重了',
    '10. 我有时感到自己的工作毫无意义',
    '11. 我经常受到上级的批评',
    '12. 在过去三个月里，我多次考虑辞职离开公司',
    '13. 总的来说，我对我过去三个月的工资收入满意',
    '14. 我愿意长期（如3年以上）在这家公司工作',
    '15. 我对公司提供的后勤保障（食堂、宿舍等）整体满意'
]
NEGATIVE_SATISFACTION_COLS = [
    '2. 我的上级不体谅下属的感受',
    '3. 我没有得到上级的公平对待',
    '5. 我想调到其他缝制组/生产线',
    '6. 我觉得我的努力没有得到应有的回报',
    '7. 我的工作任务太重了',
    '8. 我的晋升机会太小了',
    '9. 由于同事的能力有限，我的工作负担加重了',
    '10. 我有时感到自己的工作毫无意义',
    '11. 我经常受到上级的批评',
    '12. 在过去三个月里，我多次考虑辞职离开公司'
]

# 班组长评价
# 🆕 修正：使用了净化后的列名（单个空格）
EVALUATION_COLS = [
    '17. 请对您班组长过去3个月在以下几方面的表现进行评价。—17.1 组织生产',
    '17.2 对突发情况和冲突的处理',
    '17.3 处事公正，不偏私',
    '17.4 广泛听取工人意见和建议',
    '17.5 关心工人的工作和生活',
    '17.6 能清楚告知对我工作的要求',
    '17.7 持续给予工作指导',
    '17.8 面对挑战时，能鼓舞团队士气',
    '17.9 值得信赖'
]
NEGATIVE_EVALUATION_COLS = []

# 工作动机
MOTIVATION_COLS = [
    '5. 以下陈述中，请勾选最符合您想法的选项：—5.1. 我工作是因为我的朋友/家人认为我应该工作',
    '5.2. 如果我不工作，我会感到内疚',
    '5.3. 我珍惜一份工作给我带来的好处',
    '5.4. 对我来说，保持规律工作非常重要',
    '5.5. 我认为努力工作并在工作中表现良好是重要的',
    '5.6. 我喜欢我的工作日常',
    '5.7. 我从工作中获得乐趣和满足感'
]
NEGATIVE_MOTIVATION_COLS = []

# 性格描述
# 🆕 修正：使用了净化后的列名（单个空格）
PERSONALITY_COLS = [
    '2.下面是一些关于性格的描述，请您根据感受到下列描述的频繁程度来选择最接近的选项。—2.1 您会想到其他人没有想到的新想法吗？',
    '2.2 您对学习新事物有兴趣吗？',
    '2.3 您会享受生活中的美好事物，比如大自然、艺术、音乐吗？',
    '2.4 相比于辛勤工作，您更喜欢休息放松吗？',
    '2.5 您工作的速度很快且质量很高吗?',
    '2.6 您感觉您很健谈吗?',
    '2.7 您会把自己的想法藏在心里吗？如果您有个新想法，您会选择默不作声吗？',
    '2.8 您很开朗外向并且喜欢社交吗？比如，您是否会很容易地和别人交朋友？',
    '2.9 您会轻易原谅他人吗？',
    '2.10 您会轻易感到焦虑或紧张吗?'
]
NEGATIVE_PERSONALITY_COLS = [
    '2.4 相比于辛勤工作，您更喜欢休息放松吗？',
    '2.7 您会把自己的想法藏在心里吗？如果您有个新想法，您会选择默不作声吗？',
    '2.10 您会轻易感到焦虑或紧张吗?'
]


# ==============================================================================
#  核心清洗函数 (使用您 v2.0 的优秀版本)
# ==============================================================================

def load_data(filepath):
    """加载Excel文件并净化列名"""
    print(f"正在加载数据: {filepath}...")
    if not os.path.exists(filepath):
        print(f"❌ 错误: 文件未找到! {filepath}")
        return None

    try:
        df = pd.read_excel(filepath)
        print(f"✓ 数据加载成功，共 {len(df)} 条记录")

        # 净化列名（去除多余空格）
        print("正在净化列名...")
        df.columns = [re.sub(r'\s+', ' ', col).strip() for col in df.columns]

        return df
    except Exception as e:
        print(f"❌ 数据加载失败: {e}")
        return None


def clean_positions(df, position_col, sewing_text, non_sewing_text):
    """创建职位虚拟变量"""
    print("\n=== 清洗职位信息 ===")

    if position_col not in df.columns:
        print(f"⚠️ 警告: 职位列未找到，跳过")
        return df

    df[position_col] = df[position_col].astype(str)

    # 虚拟变量
    df['sewing_worker'] = df[position_col].apply(lambda x: 1 if sewing_text in x else 0)
    df['nonsewing_worker'] = df[position_col].apply(lambda x: 1 if non_sewing_text in x else 0)

    # 提取"其他"文本
    def extract_other(text):
        if '其他' in text or '〖' in text:
            match = re.search(r'〖([^〗]+)〗', text)
            if match:
                return match.group(1).strip()
            match_colon = re.search(r'：(.*)', text)
            if match_colon:
                return match_colon.group(1).strip()
        return ''

    df['others_position_text'] = df[position_col].apply(extract_other).astype(str)

    print(f"✓ 车位缝纫工: {df['sewing_worker'].sum()} 人")
    print(f"✓ 非车位缝纫工: {df['nonsewing_worker'].sum()} 人")
    print(f"✓ 其他职位备注: {(df['others_position_text'] != '').sum()} 条")

    return df


def clean_numerical_vars(df, wage_col, bonus_col, industry_years_col):
    """清洗数值变量（工资、奖金、年限）"""
    print("\n=== 清洗数值变量 ===")

    # 奖金清洗
    if bonus_col in df.columns:
        df['bonus_clean'] = np.nan
        df['bonus_x'] = pd.Series(dtype='object').fillna('').astype(str)

        invalid_markers = ['x', '╳', '✘', '不知道', '不清楚', '无', '没有']

        for idx, row in df.iterrows():
            bonus_raw = str(row[bonus_col]).strip().lower()

            if pd.isna(row[bonus_col]) or bonus_raw == 'nan' or bonus_raw == '':
                continue

            # 检查无效标记
            if any(marker in bonus_raw for marker in invalid_markers):
                df.loc[idx, 'bonus_clean'] = np.nan
                if bonus_raw not in ['0', 'nan', '']:
                    df.loc[idx, 'bonus_x'] = bonus_raw
                continue

            # 提取数字并求和
            numbers = re.findall(r'(\d+\.?\d*)', bonus_raw)
            numbers = [float(n) for n in numbers]

            if numbers:
                total_bonus = sum(numbers)
                df.loc[idx, 'bonus_clean'] = total_bonus

                # 如果有文字说明，保存到bonus_x
                if re.search(r'[^\d\.\s]', bonus_raw):
                    df.loc[idx, 'bonus_x'] = row[bonus_col]  # 保存原始值

        print(f"✓ 奖金: 有效值 {df['bonus_clean'].notna().sum()} 个, 缺失/无效 {df['bonus_clean'].isna().sum()} 个")
    else:
        print(f"⚠️ 警告: 奖金列未找到")

    # 工资清洗
    if wage_col in df.columns:
        df['wage_clean'] = pd.to_numeric(df[wage_col], errors='coerce')
        print(f"✓ 工资: 有效值 {df['wage_clean'].notna().sum()} 个")
    else:
        print(f"⚠️ 警告: 工资列未找到")

    # 工作年限清洗
    if industry_years_col in df.columns:
        df['years_in_industry_clean'] = pd.to_numeric(df[industry_years_col], errors='coerce')
        print(f"✓ 工作年限: 有效值 {df['years_in_industry_clean'].notna().sum()} 个")
    else:
        print(f"⚠️ 警告: 工作年限列未找到")

    return df


def create_categorical_vars(df, join_method_col, fixed_assets_col, current_group_year_col):
    """创建分类变量"""
    print("\n=== 创建分类变量 ===")

    # 学历
    edu_col = '学历_标准化'
    if edu_col in df.columns:
        education_map = {
            '小学': 1, '初中': 2, '高中/中专': 3, '高中': 3,
            '中专': 3, '大专': 4, '本科': 5, '研究生': 6
        }
        df['education_cat'] = df[edu_col].map(education_map)
        print(f"✓ 学历分类: {df['education_cat'].notna().sum()} 个有效值")
    else:
        print(f"⚠️ 警告: 学历列未找到")

    # 入职方式
    if join_method_col in df.columns:
        join_map = {
            '朋友或家人的推荐': 1,
            '公司招聘活动或广告': 2,
            '职业中介机构': 3,
            '劳务派遣公司': 4
        }
        df['join_method_cat'] = df[join_method_col].map(join_map)
        df.loc[df[join_method_col].str.contains('其他', na=False), 'join_method_cat'] = 5
        print(f"✓ 入职方式: {df['join_method_cat'].notna().sum()} 个有效值")
    else:
        print(f"⚠️ 警告: 入职方式列未找到")

    # 固定资产
    if fixed_assets_col in df.columns:
        assets_map = {
            '0-5万元': 1, '5万-10万元': 2, '10万-20万元': 3,
            '20万-50万元': 4, '50万-100万元': 5, '100万-200万元': 6
        }
        df['fixed_assets_cat'] = df[fixed_assets_col].map(assets_map)
        print(f"✓ 固定资产: {df['fixed_assets_cat'].notna().sum()} 个有效值")
    else:
        print(f"⚠️ 警告: 固定资产列未找到")

    # 入职年份
    if '入职年份' in df.columns:
        df['join_year_cat'] = pd.to_numeric(df['入职年份'], errors='coerce')
        print(f"✓ 入职年份: {df['join_year_cat'].notna().sum()} 个有效值")
    else:
        print(f"⚠️ 警告: 入职年份列未找到")

    # 当前缝制组工作年份
    if current_group_year_col in df.columns:
        df['current_group_year_cat'] = pd.to_numeric(df[current_group_year_col], errors='coerce')
        print(f"✓ 当前缝制组年份: {df['current_group_year_cat'].notna().sum()} 个有效值")
    else:
        print(f"⚠️ 警告: 当前缝制组年份列 '{current_group_year_col}' 未找到")

    return df


def score_scales(df, all_cols, negative_cols, new_col_name, scale_map):
    """心理量表计分（反向题处理 + 均值计算）"""
    print(f"\n=== 计算量表: {new_col_name} ===")

    valid_cols = [col for col in all_cols if col in df.columns]
    missing_cols = set(all_cols) - set(valid_cols)

    if not valid_cols:
        print(f"❌ 所有列均未找到，跳过")
        return df

    if missing_cols:
        print(f"⚠️ 缺失 {len(missing_cols)} 个列")

    # 转换为数值
    for col in valid_cols:
        df[col + '_num'] = df[col].map(scale_map)

    # 反向计分
    for col in negative_cols:
        if col in valid_cols:
            df[col + '_num'] = df[col + '_num'].apply(lambda x: 6 - x if pd.notna(x) else np.nan)
            print(f"  ↻ 反向计分: {col[:30]}...")

    # 计算均值
    numeric_cols = [col + '_num' for col in valid_cols]
    df[new_col_name] = df[numeric_cols].mean(axis=1, skipna=True)

    # 清理临时列
    df = df.drop(columns=numeric_cols, errors='ignore')

    print(f"✓ 均值范围: {df[new_col_name].min():.2f} - {df[new_col_name].max():.2f}")
    print(f"✓ 有效样本: {df[new_col_name].notna().sum()} 个")

    return df


def mark_short_duration(df, duration_col, threshold=900):
    """标记快速完成的问卷"""
    print(f"\n=== 标记快速完成问卷（<{threshold}秒）===")

    if duration_col in df.columns:
        df['completion_seconds'] = df[duration_col].astype(str).str.extract(r'(\d+)').astype(float)
        df['short_duration'] = df['completion_seconds'].apply(
            lambda x: 1 if pd.notna(x) and x < threshold else 0
        )
        short_count = df['short_duration'].sum()
        print(f"✓ 快速完成: {short_count} 份 ({short_count / len(df) * 100:.1f}%)")
    else:
        print(f"⚠️ 警告: 用时列未找到")

    return df


def finalize_and_save(df):
    """重命名变量并导出"""
    print("\n=== 准备导出 ===")

    column_mapping = {
        '工号': 'employee_id',
        '匹配方式': 'match_method',
        '性别_标准化': 'gender',
        '年龄': 'age',
        'sewing_worker': 'sewing_worker',
        'nonsewing_worker': 'nonsewing_worker',
        'others_position_text': 'others_position',
        'years_in_industry_clean': 'experience_years',
        'wage_clean': 'monthly_wage',
        'bonus_clean': 'bonus',
        'bonus_x': 'bonus_notes',
        'satisfaction_mean': 'job_satisfaction',
        'evaluation_mean': 'supervisor_evaluation',
        'motivation_mean': 'work_motivation',
        'personality_mean': 'personality_score',
        'completion_seconds': 'completion_time',
        'short_duration': 'short_survey',
        'education_cat': 'education_level',
        'fixed_assets_cat': 'assets_value',
        'join_year_cat': 'join_year',
        'current_group_year_cat': 'current_group_year',  # 🆕
        'join_method_cat': 'join_method',
        '组别_花名册': 'work_group',
        '职务_花名册': 'position'
    }

    df_final = df.rename(columns=column_mapping)
    final_vars = [col for col in column_mapping.values() if col in df_final.columns]

    # employee_id放最前面
    if 'employee_id' in final_vars:
        final_vars.insert(0, final_vars.pop(final_vars.index('employee_id')))

    # 🔧 修复SettingWithCopyWarning
    df_stata = df_final[final_vars].copy()  # ← 关键修复

    # 导出Stata
    print(f"正在保存: {OUTPUT_DTA_FILE}...")
    try:
        value_labels = {
            'education_level': {1: '小学', 2: '初中', 3: '高中/中专', 4: '大专', 5: '本科', 6: '研究生'},
            'join_method': {1: '朋友/家人推荐', 2: '公司招聘/广告', 3: '职业中介', 4: '劳务派遣', 5: '其他'},
            'assets_value': {1: '0-5万', 2: '5-10万', 3: '10-20万', 4: '20-50万', 5: '50-100万', 6: '100-200万'}
        }

        # 确保文本列为字符串
        str_cols = ['bonus_notes', 'others_position', 'match_method', 'work_group', 'position']
        for col in str_cols:
            if col in df_stata.columns:
                # 使用 .loc 避免 SettingWithCopyWarning
                df_stata.loc[:, col] = df_stata[col].astype(str)

        df_stata.to_stata(OUTPUT_DTA_FILE, write_index=False, version=118, value_labels=value_labels)
        print(f"✅ Stata文件保存成功!")
    except Exception as e:
        print(f"❌ 保存失败: {e}")

    # 生成变量说明
    print(f"正在生成: {OUTPUT_VARS_DOC}...")
    var_descriptions = {
        'employee_id': '员工工号',
        'match_method': '匹配方式',
        'gender': '性别',
        'age': '年龄',
        'sewing_worker': '是否车位缝纫工 (1=是, 0=否)',
        'nonsewing_worker': '是否非车位缝纫工 (1=是, 0=否)',
        'others_position': '其他职位文本',
        'experience_years': '制衣行业工作年数',
        'monthly_wage': '月工资（元）',
        'bonus': '奖金金额（元）',
        'bonus_notes': '奖金原始备注',
        'job_satisfaction': '工作满意度均分 (1-5)',
        'supervisor_evaluation': '班组长评价均分 (1-5)',
        'work_motivation': '工作动机均分 (1-5)',
        'personality_score': '性格描述均分 (1-5)',
        'completion_time': '问卷完成时间（秒）',
        'short_survey': '快速完成标记 (1=是, 0=否)',
        'education_level': '教育程度 (1=小学 ... 6=研究生)',
        'assets_value': '固定资产价值 (1=0-5万 ... 6=100-200万)',
        'join_year': '入职年份',
        'current_group_year': '当前缝制组开始年份',  # 🆕
        'join_method': '入职方式 (1=推荐 ... 5=其他)',
        'work_group': '工作班组',
        'position': '职位'
    }

    try:
        with open(OUTPUT_VARS_DOC, 'w', encoding='utf-8') as f:
            f.write("=" * 70 + "\n")
            f.write("          最终员工问卷分析数据 - 变量说明\n")
            f.write("=" * 70 + "\n\n")
            f.write(f"数据来源: {INPUT_FILE}\n")
            f.write(f"Stata文件: {OUTPUT_DTA_FILE}\n")
            f.write(f"总样本数: {len(df_stata)}\n")
            f.write(f"变量数量: {len(df_stata.columns)}\n\n")

            f.write("-" * 70 + "\n")
            f.write("变量列表:\n")
            f.write("-" * 70 + "\n\n")

            for col in df_stata.columns:
                desc = var_descriptions.get(col, "!!! 未找到说明")
                # 添加基本统计
                if pd.api.types.is_numeric_dtype(df_stata[col]):
                    valid_count = df_stata[col].notna().sum()
                    f.write(f"{col:25s} - {desc}\n")
                    f.write(f"{'':25s}   有效值: {valid_count}/{len(df_stata)}\n\n")
                else:
                    f.write(f"{col:25s} - {desc}\n\n")

        print(f"✅ 变量说明已生成!")
    except Exception as e:
        print(f"❌ 变量说明生成失败: {e}")

    # 输出统计摘要
    print("\n" + "=" * 70)
    print("导出完成统计:")
    print("=" * 70)
    print(f"总样本数: {len(df_stata)}")
    print(f"变量数量: {len(df_stata.columns)}")
    print(f"文件大小: {os.path.getsize(OUTPUT_DTA_FILE) / 1024:.1f} KB")
    print("=" * 70 + "\n")


def main():
    """主函数：完整清洗流程"""
    print("\n" + "🔧" * 35)
    print("       员工问卷数据清洗程序 v2.0")
    print("🔧" * 35 + "\n")

    # 1. 加载数据
    df = load_data(INPUT_FILE)
    if df is None:
        return

    # 2. 清洗各类变量
    df = clean_positions(df, POSITION_COLUMN, SEWING_WORKER_TEXT, NON_SEWING_WORKER_TEXT)
    df = clean_numerical_vars(df, WAGE_COLUMN, BONUS_COLUMN, YEARS_IN_INDUSTRY_COLUMN)
    df = create_categorical_vars(df, JOIN_METHOD_COLUMN, FIXED_ASSETS_COLUMN, CURRENT_GROUP_YEAR_COLUMN)

    # 3. 心理量表计分
    df = score_scales(df, SATISFACTION_COLS, NEGATIVE_SATISFACTION_COLS,
                      'satisfaction_mean', SCALE_MAP_AGREEMENT)
    df = score_scales(df, EVALUATION_COLS, NEGATIVE_EVALUATION_COLS,
                      'evaluation_mean', SCALE_MAP_PERFORMANCE)
    df = score_scales(df, MOTIVATION_COLS, NEGATIVE_MOTIVATION_COLS,
                      'motivation_mean', SCALE_MAP_AGREEMENT)
    df = score_scales(df, PERSONALITY_COLS, NEGATIVE_PERSONALITY_COLS,
                      'personality_mean', SCALE_MAP_FREQUENCY)

    # 4. 标记异常数据
    df = mark_short_duration(df, DURATION_COLUMN)

    # 5. 导出结果
    finalize_and_save(df)

    print("\n✅✅✅ 所有清洗任务已完成! ✅✅✅\n")


if __name__ == "__main__":
    main()