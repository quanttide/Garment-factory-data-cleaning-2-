import pandas as pd
import os


def filter_survey_data_from_merged():
    """
    直接从合并后的文件中读取数据并删除车缝班组长记录
    """

    # 检查合并后的文件是否存在
    required_files = [
        '员工调查问卷_按序号_合并.xlsx',
        '员工调查问卷_按文本_合并.xlsx'
    ]

    for file in required_files:
        if not os.path.exists(file):
            print(f"错误：找不到文件 {file}")
            return None, None

    try:
        # 直接读取合并后的数据
        print("正在读取合并后的数据...")
        survey_sequence = pd.read_excel('员工调查问卷_按序号_合并.xlsx')
        survey_text = pd.read_excel('员工调查问卷_按文本_合并.xlsx')

        print(f"读取的数据形状:")
        print(f"按序号数据: {survey_sequence.shape}")
        print(f"按文本数据: {survey_text.shape}")

        return survey_sequence, survey_text

    except Exception as e:
        print(f"处理过程中出现错误: {e}")
        return None, None


def delete_sewing_team_leaders_corrected(sequence_data, text_data):
    """
    删除车缝班组长记录
    """
    print("\n开始删除车缝班组长记录...")

    # 记录删除前的数据量
    seq_before = len(sequence_data)
    text_before = len(text_data)

    # 对于按序号数据：查找车缝班组长虚拟变量字段
    sewing_leader_cols = [col for col in sequence_data.columns if '车缝班组长' in col]

    if sewing_leader_cols:
        print(f"在按序号数据中找到车缝班组长字段: {sewing_leader_cols}")

        # 使用第一个找到的字段
        sewing_leader_col = sewing_leader_cols[0]
        print(f"使用字段: {sewing_leader_col}")

        # 显示该字段的值分布
        print(f"车缝班组长字段值分布:")
        print(sequence_data[sewing_leader_col].value_counts())

        # 删除在该字段上值为1的记录（表示选择了车缝班组长）
        sequence_filtered = sequence_data[sequence_data[sewing_leader_col] != 1].copy()

        seq_after = len(sequence_filtered)
        print(f"按序号数据: 删除前 {seq_before} 条, 删除后 {seq_after} 条, 删除了 {seq_before - seq_after} 条")
    else:
        print("在按序号数据中未找到车缝班组长字段")
        sequence_filtered = sequence_data.copy()
        seq_after = seq_before

    # 对于按文本数据：查找职位字段并删除包含"车缝班组长"的记录
    position_cols = [col for col in text_data.columns if '职位' in col and '晋升' not in col]

    if position_cols:
        position_col = position_cols[0]
        print(f"\n在按文本数据中使用职位字段: {position_col}")

        # 显示职位分布
        print(f"职位分布:")
        print(text_data[position_col].value_counts())

        # 删除包含"车缝班组长"的记录
        text_filtered = text_data[~text_data[position_col].str.contains('车缝班组长', na=False)].copy()

        text_after = len(text_filtered)
        print(f"按文本数据: 删除前 {text_before} 条, 删除后 {text_after} 条, 删除了 {text_before - text_after} 条")

        # 显示删除后的职位分布
        print(f"\n删除后按文本数据职位分布:")
        print(text_filtered[position_col].value_counts())
    else:
        print("在按文本数据中未找到合适的职位字段")
        text_filtered = text_data.copy()
        text_after = text_before

    return sequence_filtered, text_filtered


def save_cleaned_data(sequence_data, text_data):
    """
    保存清洗后的数据
    """
    sequence_data.to_excel('员工调查问卷_按序号_清洗后.xlsx', index=False)
    text_data.to_excel('员工调查问卷_按文本_清洗后.xlsx', index=False)

    print("\n清洗后的数据已保存为:")
    print("- 员工调查问卷_按序号_清洗后.xlsx")
    print("- 员工调查问卷_按文本_清洗后.xlsx")


if __name__ == "__main__":
    print("开始处理问卷数据...")

    # 直接从合并后的文件读取数据
    survey_sequence, survey_text = filter_survey_data_from_merged()

    if survey_sequence is not None and survey_text is not None:
        # 删除车缝班组长记录
        survey_sequence_cleaned, survey_text_cleaned = delete_sewing_team_leaders_corrected(survey_sequence,
                                                                                            survey_text)

        # 保存清洗后的数据
        save_cleaned_data(survey_sequence_cleaned, survey_text_cleaned)

        print("\n数据处理完成！")

        # 显示最终数据信息
        print(f"\n最终数据形状:")
        print(f"按序号数据: {survey_sequence_cleaned.shape}")
        print(f"按文本数据: {survey_text_cleaned.shape}")
    else:
        print("数据处理失败！")