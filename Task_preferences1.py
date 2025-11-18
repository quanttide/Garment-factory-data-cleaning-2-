import pandas as pd
import os

# 读取Excel文件
file_name = '员工调查问卷_按文本_匹配完成.xlsx'
df = pd.read_excel(file_name)

print(f"数据形状: {df.shape}")

# 关键列名映射
KEY_COLUMNS = {
    'group': '组别_花名册',  # 组别
    'position': '职务_花名册',  # 职位
    'name': '姓名_花名册',  # 姓名
    'employee_id': '工号_花名册',  # 工号
    'submit_time': '提交答卷时间',  # 提交时间
    'vehicle_choice': '1. 在平时的工作中，您最喜欢使用以下哪几种车型？（可多选，请选择1-3种车型）（选择后如需修改，重新点击选项即可取消，然后再重新选择）',
    # 车型选择
    'vehicle_reason': '2. 您选择以上几种车型的主要原因是？（可多选）（选择后如需修改，重新点击选项即可取消，然后再重新选择）',
    # 车型理由
    'difficulty_choice': '3. 在平时的工作中，您最喜欢做以下哪几种难度等级的工序？（可多选，请选择1-2种难度等级）（工序难度：A &gt; B &gt; C &gt; D &gt; E）（选择后如需修改，重新点击选项即可取消，然后再重新选择）',
    # 难度选择
    'difficulty_reason': '4. 你选择这种难度等级的主要原因是？（可多选）（选择后如需修改，重新点击选项即可取消，然后再重新选择）',
    # 难度理由
    'part_choice': '5. 您最喜欢做涉及以下哪类部位的工序？（可多选，请选择1-3项）（选择后如需修改，重新点击选项即可取消，然后再重新选择）',
    # 部位选择
    'part_reason': '6. 您选择这类部位的主要原因是？（可多选）（选择后如需修改，重新点击选项即可取消，然后再重新选择）'  # 部位理由
}

# 步骤1: 筛选目标组别
target_groups = ['一组', '四组', '五组', '六组', '七组']  # 对应陈亚梅、范丽、张大丽、陈定芬(六组)、陈定芬(七组)
df_filtered = df[df[KEY_COLUMNS['group']].isin(target_groups)].copy()

print(f"筛选组别后数据量: {len(df_filtered)}")

# 步骤2: 筛选职位 - 根据任务要求，只保留缝制工、缝制学徒、烫工
# 根据职位类型分析，我们保留以下职位：
valid_positions = [
    '车位',  # 缝制工
    '打边车',  # 缝制工
    '冚车',  # 缝制工
    '打枣',  # 缝制工
    '打扣',  # 缝制工
    '学徒车位',  # 缝制学徒
    '学徒冚车',  # 缝制学徒
    '中烫'  # 烫工
]
df_filtered = df_filtered[df_filtered[KEY_COLUMNS['position']].isin(valid_positions)]

print(f"筛选职位后数据量: {len(df_filtered)}")

# 步骤3: 处理重复记录（按姓名-工号-组别，保留时间上最后一次记录）
df_filtered[KEY_COLUMNS['submit_time']] = pd.to_datetime(df_filtered[KEY_COLUMNS['submit_time']])
df_filtered = df_filtered.sort_values(KEY_COLUMNS['submit_time'])
df_filtered = df_filtered.drop_duplicates(
    subset=[KEY_COLUMNS['name'], KEY_COLUMNS['employee_id'], KEY_COLUMNS['group']],
    keep='last'
)

print(f"去重后数据量: {len(df_filtered)}")

# 显示各组人数
print("\n各组人数统计:")
group_counts = df_filtered[KEY_COLUMNS['group']].value_counts()
print(group_counts)


# 辅助函数：处理多选数据
def process_multiple_choices(data, choice_col, reason_col, category_name):
    results = []
    for idx, row in data.iterrows():
        choices = str(row[choice_col]).strip()
        reason = str(row[reason_col]).strip()

        # 如果选择为空，跳过
        if choices in ['', 'nan', 'None']:
            continue

        # 分割多选答案（假设用分号分隔）
        choice_list = [c.strip() for c in choices.split(';') if c.strip()]

        for choice in choice_list:
            results.append({
                category_name: choice,
                '工人': row[KEY_COLUMNS['name']],
                '偏好理由': reason if reason not in ['', 'nan', 'None'] else '未填写理由'
            })

    return pd.DataFrame(results)


# 组别与班组长的映射
group_leader_mapping = {
    '一组': '陈亚梅组',
    '四组': '范丽组',
    '五组': '张大丽组',
    '六组': '陈定芬组6组',
    '七组': '陈定芬组7组'
}

# 为每个组生成统计表格
for group_num, group_name in group_leader_mapping.items():
    group_data = df_filtered[df_filtered[KEY_COLUMNS['group']] == group_num]

    if len(group_data) == 0:
        print(f"\n{group_name} ({group_num}) 没有数据，跳过")
        continue

    print(f"\n正在处理 {group_name} ({group_num})，共 {len(group_data)} 条记录")

    # 1. 车型偏好统计
    vehicle_df = process_multiple_choices(
        group_data,
        KEY_COLUMNS['vehicle_choice'],
        KEY_COLUMNS['vehicle_reason'],
        '车型'
    )

    # 2. 难度偏好统计
    difficulty_df = process_multiple_choices(
        group_data,
        KEY_COLUMNS['difficulty_choice'],
        KEY_COLUMNS['difficulty_reason'],
        '工序等级'
    )

    # 3. 部位偏好统计
    part_df = process_multiple_choices(
        group_data,
        KEY_COLUMNS['part_choice'],
        KEY_COLUMNS['part_reason'],
        '部位'
    )

    # 保存为Excel文件
    output_file = f'偏好统计_{group_name}.xlsx'
    with pd.ExcelWriter(output_file) as writer:
        vehicle_df.to_excel(writer, sheet_name='车型偏好', index=False)
        difficulty_df.to_excel(writer, sheet_name='难度偏好', index=False)
        part_df.to_excel(writer, sheet_name='部位偏好', index=False)

    print(f"已生成: {output_file}")
    print(f"  - 车型偏好: {len(vehicle_df)} 条记录")
    print(f"  - 难度偏好: {len(difficulty_df)} 条记录")
    print(f"  - 部位偏好: {len(part_df)} 条记录")

print("\n处理完成！")

# 检查生成的文件
print("\n生成的文件列表:")
for group_name in group_leader_mapping.values():
    file_name = f'偏好统计_{group_name}.xlsx'
    if os.path.exists(file_name):
        print(f"✓ {file_name}")
    else:
        print(f"✗ {file_name} 未生成")