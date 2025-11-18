import pandas as pd
import os


def merge_survey_data():
    """
    合并问卷数据的两个部分
    - 分别合并按序号和按文本的数据
    - 两个部分的变量完全一样，进行纵向合并
    """

    # 检查文件是否存在
    required_files = [
        '员工调查问卷_按序号_1.xlsx',
        '员工调查问卷_按序号_2.xlsx',
        '员工调查问卷_按文本_1.xlsx',
        '员工调查问卷_按文本_2.xlsx'
    ]

    for file in required_files:
        if not os.path.exists(file):
            print(f"错误：找不到文件 {file}")
            return None

    try:
        # 读取按序号的数据
        print("正在读取按序号的数据...")
        survey_sequence_1 = pd.read_excel('员工调查问卷_按序号_1.xlsx')
        survey_sequence_2 = pd.read_excel('员工调查问卷_按序号_2.xlsx')

        # 读取按文本的数据
        print("正在读取按文本的数据...")
        survey_text_1 = pd.read_excel('员工调查问卷_按文本_1.xlsx')
        survey_text_2 = pd.read_excel('员工调查问卷_按文本_2.xlsx')

        # 检查两个部分的变量是否一致
        print("\n检查数据结构...")
        print(f"按序号部分1的变量数: {len(survey_sequence_1.columns)}")
        print(f"按序号部分2的变量数: {len(survey_sequence_2.columns)}")
        print(f"按文本部分1的变量数: {len(survey_text_1.columns)}")
        print(f"按文本部分2的变量数: {len(survey_text_2.columns)}")

        # 检查列名是否一致
        sequence_cols_match = all(survey_sequence_1.columns == survey_sequence_2.columns)
        text_cols_match = all(survey_text_1.columns == survey_text_2.columns)

        print(f"按序号的两个部分列名是否一致: {sequence_cols_match}")
        print(f"按文本的两个部分列名是否一致: {text_cols_match}")

        if not sequence_cols_match or not text_cols_match:
            print("警告：两个部分的列名不完全一致，但将继续合并...")

        # 纵向合并数据
        print("\n正在合并数据...")
        survey_sequence_combined = pd.concat([survey_sequence_1, survey_sequence_2],
                                             ignore_index=True,
                                             sort=False)
        survey_text_combined = pd.concat([survey_text_1, survey_text_2],
                                         ignore_index=True,
                                         sort=False)

        # 显示合并后的数据信息
        print(f"\n合并后的数据形状:")
        print(f"按序号数据: {survey_sequence_combined.shape}")
        print(f"按文本数据: {survey_text_combined.shape}")

        # 显示前几行数据
        print(f"\n按序号数据的前5行:")
        print(survey_sequence_combined.head())
        print(f"\n按文本数据的前5行:")
        print(survey_text_combined.head())

        # 保存合并后的数据（可选）
        survey_sequence_combined.to_excel('员工调查问卷_按序号_合并.xlsx', index=False)
        survey_text_combined.to_excel('员工调查问卷_按文本_合并.xlsx', index=False)
        print("\n合并后的数据已保存为:")
        print("- 员工调查问卷_按序号_合并.xlsx")
        print("- 员工调查问卷_按文本_合并.xlsx")

        return {
            'survey_sequence': survey_sequence_combined,
            'survey_text': survey_text_combined
        }

    except Exception as e:
        print(f"处理过程中出现错误: {e}")
        return None


def check_data_quality(merged_data):
    """
    检查合并后数据的质量
    """
    if merged_data is None:
        return

    print("\n" + "=" * 50)
    print("数据质量检查")
    print("=" * 50)

    for data_type, data in merged_data.items():
        print(f"\n{data_type} 数据质量:")
        print(f"总行数: {len(data)}")
        print(f"总列数: {len(data.columns)}")
        print(f"缺失值统计:")
        missing_values = data.isnull().sum()
        print(missing_values[missing_values > 0])

        # 检查重复行
        duplicates = data.duplicated().sum()
        print(f"重复行数: {duplicates}")


if __name__ == "__main__":
    print("开始合并问卷数据...")
    merged_data = merge_survey_data()

    if merged_data:
        check_data_quality(merged_data)
        print("\n数据合并完成！")
    else:
        print("数据合并失败！")