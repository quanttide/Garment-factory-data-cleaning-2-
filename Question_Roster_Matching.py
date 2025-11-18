import pandas as pd
import numpy as np
import re
from datetime import datetime
import warnings
import os
from difflib import SequenceMatcher

warnings.filterwarnings('ignore')


class EmployeeDataMatcher:
    def __init__(self):
        self.matched_count = 0
        self.unmatched_roster = None
        self.unmatched_survey = None

    def load_data(self, survey_file):
        """加载问卷数据和花名册数据"""
        try:
            # 首先检查文件是否存在
            if not os.path.exists(survey_file):
                print(f"错误: 问卷文件 '{survey_file}' 不存在")
                return False
            if not os.path.exists('Roster_Sep2025.xlsx'):
                print(f"错误: 花名册文件 'Roster_Sep2025.xlsx' 不存在")
                return False

            # 加载花名册数据 - 尝试读取在职缝纫工工作表
            print("正在加载花名册数据...")
            try:
                # 首先尝试读取"在职缝纫工"工作表
                self.roster = pd.read_excel('Roster_Sep2025.xlsx', sheet_name='在职缝纫工')
                print("成功加载'在职缝纫工'工作表")
            except:
                # 如果找不到指定工作表，读取第一个工作表并筛选在职缝纫工
                print("未找到'在职缝纫工'工作表，尝试读取第一个工作表并筛选在职员工")
                self.roster = pd.read_excel('Roster_Sep2025.xlsx')
                # 根据列名判断如何筛选在职缝纫工
                self._filter_active_employees()

            print(f"花名册数据加载成功，共 {len(self.roster)} 条记录")

            # 加载问卷数据
            print(f"正在加载问卷数据: {survey_file}...")
            self.survey = pd.read_excel(survey_file)
            print(f"问卷数据加载成功，共 {len(self.survey)} 条记录")

            # 数据预处理
            self._preprocess_data()

        except Exception as e:
            print(f"数据加载失败: {e}")
            return False
        return True

    def _filter_active_employees(self):
        """筛选在职缝纫工"""
        print("正在筛选在职缝纫工...")

        # 根据不同的列名判断如何筛选
        original_count = len(self.roster)

        # 方法1: 如果有"状态"或"在职状态"列
        status_columns = [col for col in self.roster.columns if '状态' in col or '在职' in col]
        if status_columns:
            status_col = status_columns[0]
            # 假设"在职"或"在岗"表示在职
            active_keywords = ['在职', '在岗', '活跃', '正常']
            mask = self.roster[status_col].astype(str).apply(
                lambda x: any(keyword in x for keyword in active_keywords)
            )
            self.roster = self.roster[mask]
            print(f"通过状态列筛选: {original_count} -> {len(self.roster)}")

        # 方法2: 如果有"离职日期"列，且为空表示在职
        elif '离职日期' in self.roster.columns:
            self.roster = self.roster[self.roster['离职日期'].isna()]
            print(f"通过离职日期列筛选: {original_count} -> {len(self.roster)}")

        # 方法3: 根据职务/岗位筛选缝纫工
        elif '职务/岗位' in self.roster.columns:
            sewing_keywords = ['缝纫', '车位', '车工', '打边', '平车', '锁边']
            mask = self.roster['职务/岗位'].astype(str).apply(
                lambda x: any(keyword in x for keyword in sewing_keywords)
            )
            self.roster = self.roster[mask]
            print(f"通过职务筛选缝纫工: {original_count} -> {len(self.roster)}")

        # 方法4: 根据类别筛选
        elif '类别' in self.roster.columns:
            sewing_keywords = ['车位', '缝纫', '车工']
            mask = self.roster['类别'].astype(str).apply(
                lambda x: any(keyword in x for keyword in sewing_keywords)
            )
            self.roster = self.roster[mask]
            print(f"通过类别筛选缝纫工: {original_count} -> {len(self.roster)}")

        else:
            print("无法自动筛选在职缝纫工，使用全部数据")

        print(f"最终在职缝纫工数量: {len(self.roster)}")

    def _preprocess_data(self):
        """数据预处理"""
        print("正在进行数据预处理...")

        # 清理电话号码格式
        def clean_phone(phone):
            if pd.isna(phone):
                return None
            phone_str = str(phone).strip()
            # 移除非数字字符
            phone_str = re.sub(r'\D', '', phone_str)
            # 处理以86开头的号码
            if phone_str.startswith('86'):
                phone_str = phone_str[2:]
            return phone_str if len(phone_str) == 11 else None

        # 预处理花名册电话号码
        if '联系电话' in self.roster.columns:
            self.roster['联系电话_清洗'] = self.roster['联系电话'].apply(clean_phone)
            print(f"使用花名册中的 '联系电话' 列作为联系电话")

        # 预处理问卷电话号码 - 查找包含"手机"或"电话"的列
        phone_columns = [col for col in self.survey.columns if '手机' in col or '电话' in col]
        if phone_columns:
            phone_col = phone_columns[0]  # 使用第一个找到的手机/电话列
            self.survey['联系电话_清洗'] = self.survey[phone_col].apply(clean_phone)
            print(f"使用问卷中的 '{phone_col}' 列作为联系电话")
        else:
            print("警告: 未在问卷中找到联系电话列")
            self.survey['联系电话_清洗'] = None

        # 处理特殊电话号码
        self._handle_special_phones()

        # 标准化花名册文本字段
        roster_text_columns = ['职务/岗位', '组别', '性别', '学历']
        for col in roster_text_columns:
            if col in self.roster.columns:
                # 职务/岗位 -> 职务/岗位_标准化
                # 组别 -> 组别_标准化
                self.roster[col + '_标准化'] = self.roster[col].apply(self._standardize_text)

        # --- 标准化问卷中的相关字段 ---

        # 查找性别相关列
        gender_columns = [col for col in self.survey.columns if '性别' in col]
        if gender_columns:
            gender_col = gender_columns[0]
            self.survey['性别_标准化'] = self.survey[gender_col].apply(self._standardize_text)
            print(f"使用问卷中的 '{gender_col}' 列作为性别")

        # 查找学历相关列
        edu_columns = [col for col in self.survey.columns if '教育' in col or '学历' in col]
        if edu_columns:
            edu_col = edu_columns[0]
            self.survey['学历_标准化'] = self.survey[edu_col].apply(self._standardize_text)
            print(f"使用问卷中的 '{edu_col}' 列作为学历")

        # 计算问卷中的年龄（从出生年份）
        birth_columns = [col for col in self.survey.columns if '出生' in col and '年份' in col]
        if birth_columns:
            birth_col = birth_columns[0]
            self.survey['年龄'] = 2024 - self.survey[birth_col]
            print(f"使用问卷中的 '{birth_col}' 列计算年龄")

        # 计算花名册中的年龄
        if '年龄' in self.roster.columns:
            self.roster['年龄_花名册'] = self.roster['年龄']
            print(f"使用花名册中的 '年龄' 列作为年龄")

        # 查找入职年份相关列
        join_year_columns = [col for col in self.survey.columns if '进入公司' in col and '年份' in col]
        if join_year_columns:
            self.survey['入职年份'] = self.survey[join_year_columns[0]]
            print(f"使用问卷中的 '{join_year_columns[0]}' 列作为入职年份")

        # *** 查找职位/岗位相关列 ***
        position_columns = [col for col in self.survey.columns if '职位' in col or '岗位' in col]
        if position_columns:
            position_col = position_columns[0]
            self.survey['职位_标准化'] = self.survey[position_col].apply(self._standardize_text)
            print(f"使用问卷中的 '{position_col}' 列作为职位")

        # *** 查找班组/组别相关列 ***
        group_columns = [col for col in self.survey.columns if '班组' in col or '组别' in col]
        if group_columns:
            group_col = group_columns[0]
            self.survey['班组_标准化'] = self.survey[group_col].apply(self._standardize_text)
            print(f"使用问卷中的 '{group_col}' 列作为班组")

        # 查找支付宝账号相关列
        alipay_columns = [col for col in self.survey.columns if '支付宝' in col or '微信' in col]
        if alipay_columns:
            self.survey['支付宝账号'] = self.survey[alipay_columns[0]]
            print(f"使用问卷中的 '{alipay_columns[0]}' 列作为支付宝账号")

        # 查找班组长姓名相关列
        leader_columns = [col for col in self.survey.columns if '班组长' in col and '姓名' in col]
        if leader_columns:
            self.survey['班组长姓名'] = self.survey[leader_columns[0]]
            print(f"使用问卷中的 '{leader_columns[0]}' 列作为班组长姓名")

        print("数据预处理完成")

    def _handle_special_phones(self):
        """处理特殊电话号码"""
        special_phones = ['17318919701', '13637814356']

        for phone in special_phones:
            # 在问卷数据中查找这些特殊号码
            if '联系电话_清洗' in self.survey.columns:
                special_mask = self.survey['联系电话_清洗'] == phone
                if special_mask.any():
                    print(f"发现特殊电话号码: {phone}")
                    # 从微信/支付宝账号栏提取备用电话
                    for idx in self.survey[special_mask].index:
                        alt_phone = self._extract_alt_phone(self.survey.loc[idx])
                        if alt_phone:
                            self.survey.loc[idx, '联系电话_清洗'] = alt_phone
                            print(f"已将电话号码 {phone} 替换为 {alt_phone}")

    def _extract_alt_phone(self, survey_row):
        """从微信/支付宝账号栏提取备用电话"""
        # 查找微信/支付宝账号字段
        alipay_fields = [col for col in self.survey.columns if '支付宝' in col or '微信' in col]
        for field in alipay_fields:
            if field in survey_row and pd.notna(survey_row[field]):
                account_info = str(survey_row[field])
                # 尝试提取电话号码
                phone_match = re.search(r'1[3-9]\d{9}', account_info)
                if phone_match:
                    return phone_match.group()
        return None

    def _standardize_text(self, text):
        """
        *** 核心修改：更智能的标准化 ***
        """
        if pd.isna(text):
            return ''
        text_str = str(text).strip()

        # --- 尝试从特定格式中提取关键信息 ---

        # 1. 提取班组: "曾繁利（八组）" -> "八组"
        #    "马秀华（线外组）" -> "线外组"
        group_match = re.search(r'（([^）]+)）', text_str)
        if group_match:
            group_name = group_match.group(1).strip()
            # 进一步清理，例如 "六组/七组" -> "六组/七组"
            return re.sub(r'\s+', '', group_name.upper())

        # 2. 提取职位: "其他，请说明：〖中查〗" -> "中查"
        position_match = re.search(r'〖([^〗]+)〗', text_str)
        if position_match:
            position_name = position_match.group(1).strip()
            return re.sub(r'\s+', '', position_name.upper())  # 返回 "中查", "品控"

        # --- 如果没有特定格式，执行标准清理 ---
        text_str_upper = re.sub(r'\s+', '', text_str.upper())

        # 3. 标准化性别
        if '男' in text_str_upper:
            return '男'
        elif '女' in text_str_upper:
            return '女'

        # 4. 标准化学历
        if '小学' in text_str_upper:
            return '小学'
        elif '初中' in text_str_upper:
            return '初中'
        elif '高中' in text_str_upper or '中专' in text_str_upper:
            return '高中/中专'
        elif '大专' in text_str_upper:
            return '大专'
        elif '本科' in text_str_upper:
            return '本科'
        elif '研究生' in text_str_upper:
            return '研究生'

        # 5. 简化职位 (用于 "缝纫", "车工" 等简单文本)
        if '平车' in text_str_upper:
            return '平车'
        if '车工' in text_str_upper:
            return '车工'
        if '缝纫' in text_str_upper:
            return '缝纫'
        if '组长' in text_str_upper:
            return '组长'
        if '班长' in text_str_upper:
            return '班长'

        # 6. 回退: 返回清理后的大写原文本
        #    例如 "八组" 会返回 "八组"
        #    "中查" 会返回 "中查"
        return text_str_upper

    def _text_similarity(self, a, b):
        """计算文本相似度"""
        return SequenceMatcher(None, str(a), str(b)).ratio()

    def match_data(self):
        """执行数据匹配"""
        print("开始数据匹配...")

        # 创建匹配结果的副本
        self.survey_matched = self.survey.copy()

        # 初始化所有需要的花名册信息列
        roster_columns = ['工号', '姓名', '入职日期', '组别', '职务/岗位', '薪别', '类别', '性别', '学历',
                          '年龄_花名册']
        for col in roster_columns:
            if col == '年龄_花名册':
                self.survey_matched[col] = None
            else:
                self.survey_matched[col + '_花名册'] = None

        # 初始化匹配状态列
        self.survey_matched['匹配状态'] = '未匹配'
        self.survey_matched['匹配方式'] = ''

        # 步骤1: 通过电话号码匹配
        print("步骤1: 通过电话号码匹配...")
        phone_matches = self._match_by_phone()
        print(f"通过电话号码匹配成功: {phone_matches} 条")

        # 步骤2: 通过基本信息匹配（多种组合）
        print("步骤2: 通过基本信息匹配...")
        basic_matches = self._match_by_basic_info()
        print(f"通过基本信息匹配成功: {basic_matches} 条")

        # 步骤3: 通过支付宝账号匹配
        print("步骤3: 通过支付宝账号匹配...")
        alipay_matches = self._match_by_alipay()
        print(f"通过支付宝账号匹配成功: {alipay_matches} 条")

        # 步骤4: 通过班组长信息匹配
        print("步骤4: 通过班组长信息匹配...")
        leader_matches = self._match_by_leader()
        print(f"通过班组长信息匹配成功: {leader_matches} 条")

        # 步骤5: 通过姓名模糊匹配
        print("步骤5: 通过姓名模糊匹配...")
        name_matches = self._match_by_name()
        print(f"通过姓名模糊匹配成功: {name_matches} 条")

        # 步骤6: 通过部分电话号码匹配
        print("步骤6: 通过部分电话号码匹配...")
        partial_phone_matches = self._match_by_partial_phone()
        print(f"通过部分电话号码匹配成功: {partial_phone_matches} 条")

        # 步骤7: 通过最后手段匹配（放宽所有条件）
        print("步骤7: 通过最后手段匹配...")
        last_resort_matches = self._match_by_last_resort()
        print(f"通过最后手段匹配成功: {last_resort_matches} 条")

        # 更新总匹配数
        self.matched_count = (phone_matches + basic_matches + alipay_matches + leader_matches +
                              name_matches + partial_phone_matches + last_resort_matches)

        # 生成未匹配数据
        self._generate_unmatched_data()

        print(f"匹配完成！成功匹配: {self.matched_count}/{len(self.survey)} 条记录")

        # 显示未匹配记录的详细信息
        self._show_unmatched_details()

    def _match_by_phone(self):
        """通过电话号码匹配"""
        if '联系电话_清洗' not in self.survey_matched.columns or '联系电话_清洗' not in self.roster.columns:
            print("缺少联系电话字段，跳过电话匹配")
            return 0

        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]
        match_count = 0

        for idx, survey_row in unmatched_data.iterrows():
            phone = survey_row['联系电话_清洗']
            if phone and not pd.isna(phone):
                # 在花名册中查找匹配的电话
                matches = self.roster[self.roster['联系电话_清洗'] == phone]
                if len(matches) == 1:
                    self._add_roster_info(idx, matches.iloc[0], '电话号码匹配')
                    match_count += 1
                    # print(f"通过电话号码匹配: {phone}")

        return match_count

    def _match_by_partial_phone(self):
        """通过部分电话号码匹配（后8位或后4位）"""
        if '联系电话_清洗' not in self.survey_matched.columns or '联系电话_清洗' not in self.roster.columns:
            return 0

        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]
        match_count = 0

        for idx, survey_row in unmatched_data.iterrows():
            phone = survey_row['联系电话_清洗']
            if phone and not pd.isna(phone) and len(phone) == 11:
                # 尝试后8位匹配
                last_8 = phone[3:]
                matches = self.roster[self.roster['联系电话_清洗'].str.endswith(last_8, na=False)]
                if len(matches) == 1:
                    self._add_roster_info(idx, matches.iloc[0], '部分电话号码匹配-后8位')
                    match_count += 1
                    print(f"通过后8位电话号码匹配: {phone} -> {matches.iloc[0]['联系电话_清洗']}")
                    continue

                # 尝试后4位匹配
                last_4 = phone[7:]
                matches = self.roster[self.roster['联系电话_清洗'].str.endswith(last_4, na=False)]
                if len(matches) == 1:
                    self._add_roster_info(idx, matches.iloc[0], '部分电话号码匹配-后4位')
                    match_count += 1
                    print(f"通过后4位电话号码匹配: {phone} -> {matches.iloc[0]['联系电话_清洗']}")

        return match_count

    def _match_by_basic_info(self):
        """通过基本信息匹配"""
        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]
        match_count = 0

        # 定义要尝试的字段组合
        # 按最精确到最宽松的顺序排列
        field_combinations = {
            '组合A (职+班+性+龄)': ['职位_标准化', '班组_标准化', '性别_标准化', '年龄'],
            '组合B (职+班+性+年)': ['职位_标准化', '班组_标准化', '性别_标准化', '入职年份'],
            '组合C (职+班+龄)': ['职位_标准化', '班组_标准化', '年龄'],
            '组合D (职+班+性)': ['职位_标准化', '班组_标准化', '性别_标准化'],
            '组合E (职+性+龄)': ['职位_标准化', '性别_标准化', '年龄'],
            '组合F (班+性+龄)': ['班组_标准化', '性别_标准化', '年龄'],
            '组合G (职+龄+年)': ['职位_标准化', '年龄', '入职年份'],
            '组合H (班+龄+年)': ['班组_标准化', '年龄', '入职年份'],
            '组合I (性+龄+年+学)': ['性别_标准化', '年龄', '入职年份', '学历_标准化'],
            '组合J (性+龄+年)': ['性别_标准化', '年龄', '入职年份'],
            '组合K (性+龄+学)': ['性别_标准化', '年龄', '学历_标准化'],
            '组合L (性+年+学)': ['性别_标准化', '入职年份', '学历_标准化'],
            '组合M (龄+年)': ['年龄', '入职年份'],
            '组合N (性+龄)': ['性别_标准化', '年龄'],
            '组合O (性+年)': ['性别_标准化', '入职年份'],
        }

        for idx, survey_row in unmatched_data.iterrows():
            match_found = False
            for match_method, fields in field_combinations.items():
                if self._try_basic_match(idx, survey_row, fields, f"基本信息匹配-{match_method}"):
                    match_found = True
                    break  # 找到一个匹配后，就处理下一行问卷

            if match_found:
                match_count += 1

        return match_count

    def _try_basic_match(self, idx, survey_row, fields, match_method):
        """
        尝试使用指定字段组合进行匹配
        """
        conditions = []
        field_values_for_print = []  # 用于打印日志

        for field in fields:
            try:
                if field == '年龄':
                    if '年龄' in survey_row and '年龄_花名册' in self.roster.columns:
                        age = survey_row['年龄']
                        if pd.notna(age) and age > 0:
                            # 年龄范围缩小为 ±2
                            conditions.append(self.roster['年龄_花名册'].between(age - 2, age + 2))
                            field_values_for_print.append(f'年龄≈{age}')

                elif field == '入职年份':
                    if '入职年份' in survey_row and '入职日期' in self.roster.columns:
                        join_year = survey_row['入职年份']
                        if pd.notna(join_year) and join_year > 0:
                            if '入职日期_temp' not in self.roster.columns:
                                self.roster['入职日期_temp'] = pd.to_datetime(self.roster['入职日期'], errors='coerce')

                            valid_dates = self.roster['入职日期_temp'].notna()
                            if valid_dates.any():
                                roster_join_years = self.roster.loc[valid_dates, '入职日期_temp'].dt.year
                                # 年份范围缩小为 ±1
                                year_condition = roster_join_years.between(join_year - 1, join_year + 1)

                                final_year_condition = pd.Series(False, index=self.roster.index)
                                final_year_condition.loc[valid_dates] = year_condition
                                conditions.append(final_year_condition)
                                field_values_for_print.append(f'入职年份≈{join_year}')

                elif field == '职位_标准化':
                    if '职位_标准化' in survey_row and '职务/岗位_标准化' in self.roster.columns:
                        value = survey_row['职位_标准化']
                        if pd.notna(value) and value:
                            # 使用 .str.contains() 进行模糊匹配
                            conditions.append(self.roster['职务/岗位_标准化'].str.contains(value, na=False))
                            field_values_for_print.append(f'职位≈{value}')

                elif field == '班组_标准化':
                    if '班组_标准化' in survey_row and '组别_标准化' in self.roster.columns:
                        value = survey_row['班组_标准化']
                        if pd.notna(value) and value:
                            # *** 核心修改: 使用 contains 匹配 ***
                            # "八组" (来自问卷) 应该能匹配 "八组" (来自花名册)
                            conditions.append(self.roster['组别_标准化'].str.contains(value, na=False))
                            field_values_for_print.append(f'班组≈{value}')

                elif field.endswith('_标准化'):  # (性别_标准化, 学历_标准化)
                    if field in survey_row and field in self.roster.columns:
                        value = survey_row[field]
                        if pd.notna(value) and value:
                            conditions.append(self.roster[field] == value)
                            field_values_for_print.append(f'{field.split("_")[0]}={value}')

            except Exception as e:
                print(f"警告: 匹配 {match_method} 时字段 {field} 出错: {e}")
                pass  # 忽略单个字段的错误

        # --- 应用条件 ---
        # 必须至少有2个条件，才能进行匹配
        if len(conditions) < 2:
            return False

        # 应用所有条件
        try:
            combined_condition = conditions[0]
            for condition in conditions[1:]:
                combined_condition &= condition

            matches = self.roster[combined_condition]
        except Exception as e:
            print(f"警告: 应用组合条件 {match_method} 时出错: {e}")
            return False

        # --- 处理多个匹配 ---
        if len(matches) > 1:
            # 如果匹配到多个，尝试使用电话号码后四位进行二次筛选
            if '联系电话_清洗' in survey_row and pd.notna(survey_row['联系电话_清洗']) and len(
                    survey_row['联系电话_清洗']) == 11:
                last_4_survey = survey_row['联系电话_清洗'][7:]

                if '联系电话_清洗' in matches.columns:
                    secondary_matches = matches[matches['联系电话_清洗'].str.endswith(last_4_survey, na=False)]
                    if len(secondary_matches) == 1:
                        self._add_roster_info(idx, secondary_matches.iloc[0], f"{match_method} + 电话后4位")
                        print(f"通过 {match_method} + 电话后4位: {field_values_for_print}")
                        return True

        if len(matches) == 1:
            self._add_roster_info(idx, matches.iloc[0], match_method)
            print(f"通过{match_method}: {field_values_for_print}")
            return True

        return False

    def _match_by_alipay(self):
        """通过支付宝账号匹配"""
        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]
        match_count = 0

        for idx, survey_row in unmatched_data.iterrows():
            # 查找支付宝账号字段
            if '支付宝账号' in survey_row and pd.notna(survey_row['支付宝账号']):
                alipay_account = str(survey_row['支付宝账号'])

                # 首先检查支付宝账号是否是手机号
                phone_match = re.search(r'1[3-9]\d{9}', alipay_account)
                if phone_match:
                    phone = phone_match.group()
                    matches = self.roster[self.roster['联系电话_清洗'] == phone]
                    if len(matches) == 1:
                        self._add_roster_info(idx, matches.iloc[0], '支付宝账号-手机号匹配')
                        match_count += 1
                        print(f"通过支付宝账号中的手机号匹配: {phone}")
                        continue

                # 尝试从支付宝账号提取姓名信息
                possible_names = self._extract_names_from_alipay(alipay_account)

                for name in possible_names:
                    # 在花名册中查找匹配的姓名
                    if '姓名' in self.roster.columns:
                        # 精确匹配
                        name_matches = self.roster[self.roster['姓名'] == name]
                        if len(name_matches) == 1:
                            self._add_roster_info(idx, name_matches.iloc[0], '支付宝账号匹配-精确')
                            match_count += 1
                            print(f"通过支付宝账号精确匹配: {name}")
                            break  # 匹配成功，跳出姓名循环

                        # 模糊匹配
                        if len(name_matches) == 0:
                            # 查找相似姓名
                            self.roster['姓名相似度'] = self.roster['姓名'].apply(
                                lambda x: self._text_similarity(x, name) if pd.notna(x) else 0
                            )
                            high_similarity = self.roster[self.roster['姓名相似度'] > 0.7]
                            if len(high_similarity) == 1:
                                self._add_roster_info(idx, high_similarity.iloc[0], '支付宝账号匹配-模糊')
                                match_count += 1
                                print(f"通过支付宝账号模糊匹配: {name} -> {high_similarity.iloc[0]['姓名']}")
                                break  # 匹配成功，跳出姓名循环

                    if self.survey_matched.loc[idx, '匹配状态'] == '已匹配':
                        break  # 已匹配，跳出姓名循环

        return match_count

    def _extract_names_from_alipay(self, alipay_account):
        """从支付宝账号提取可能的姓名"""
        names = []

        # 尝试提取中文姓名
        chinese_chars = re.findall(r'[\u4e00-\u9fff]+', alipay_account)
        for name in chinese_chars:
            if 2 <= len(name) <= 4:  # 假设姓名长度为2-4个汉字
                names.append(name)

        # 如果没有找到完整姓名，尝试提取单个字
        if not names:
            chinese_chars = re.findall(r'[\u4e00-\u9fff]', alipay_account)
            if chinese_chars:
                names.append(chinese_chars[-1])  # 返回最后一个中文字符

        return names

    def _match_by_leader(self):
        """通过班组长信息匹配"""
        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]
        match_count = 0

        if '班组长姓名' not in self.survey.columns or '组别' not in self.roster.columns or '职务/岗位_标准化' not in self.roster.columns:
            print("跳过班组长匹配: 缺少 班组长姓名(问卷) / 组别(花名册) / 职务/岗位_标准化(花名册) 字段")
            return 0

        for idx, survey_row in unmatched_data.iterrows():
            leader_name = survey_row['班组长姓名']
            if pd.notna(leader_name) and leader_name:
                # 在花名册中查找该班组长的组别
                leader_matches = self.roster[
                    (self.roster['姓名'] == leader_name) &
                    (self.roster['职务/岗位_标准化'].str.contains('组长|班长', na=False))
                    ]

                if len(leader_matches) == 1:
                    leader_group = leader_matches.iloc[0]['组别']
                    if pd.isna(leader_group):
                        continue

                    # 在该组别中查找可能的员工
                    group_members = self.roster[self.roster['组别'] == leader_group]

                    # 结合其他信息进行匹配
                    if '性别_标准化' in survey_row and '性别_标准化' in group_members.columns:
                        gender_match = group_members[group_members['性别_标准化'] == survey_row['性别_标准化']]
                        if len(gender_match) == 1:
                            self._add_roster_info(idx, gender_match.iloc[0], '班组长信息匹配')
                            match_count += 1
                            print(f"通过班组长信息匹配: {leader_name}组 -> {gender_match.iloc[0]['姓名']}")

        return match_count

    def _match_by_name(self):
        """通过姓名模糊匹配"""
        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]
        match_count = 0

        # 尝试从支付宝账号或其他字段提取姓名
        for idx, survey_row in unmatched_data.iterrows():
            # 从支付宝账号提取姓名
            if '支付宝账号' in survey_row and pd.notna(survey_row['支付宝账号']):
                alipay_account = str(survey_row['支付宝账号'])
                possible_names = self._extract_names_from_alipay(alipay_account)

                for name in possible_names:
                    if len(name) >= 2:  # 至少2个字符才进行模糊匹配
                        # 计算姓名相似度
                        self.roster['姓名相似度'] = self.roster['姓名'].apply(
                            lambda x: self._text_similarity(x, name) if pd.notna(x) else 0
                        )

                        # 找到相似度最高的
                        max_similarity = self.roster['姓名相似度'].max()
                        if max_similarity > 0.6:  # 降低相似度阈值
                            # 确保只有一个最佳匹配
                            best_matches = self.roster[self.roster['姓名相似度'] == max_similarity]
                            if len(best_matches) == 1:
                                best_match = best_matches.iloc[0]
                                # 验证其他条件
                                if '性别_标准化' in survey_row and '性别_标准化' in best_match:
                                    if survey_row['性别_标准化'] == best_match['性别_标准化']:
                                        self._add_roster_info(idx, best_match, '姓名模糊匹配')
                                        match_count += 1
                                        print(
                                            f"通过姓名模糊匹配: {name} -> {best_match['姓名']} (相似度: {max_similarity:.2f})")
                                        break  # 匹配成功，跳出姓名循环

                    if self.survey_matched.loc[idx, '匹配状态'] == '已匹配':
                        break  # 已匹配，跳出姓名循环

        return match_count

    def _match_by_last_resort(self):
        """
        *** 核心修改：最后手段匹配 - 使用所有信息 ***
        """
        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]
        match_count = 0

        for idx, survey_row in unmatched_data.iterrows():
            conditions = []
            field_values_for_print = []  # 用于打印日志

            # --- 尝试使用所有可用的个人信息 ---

            # 1. 班组匹配 (现在更准了)
            if '班组_标准化' in survey_row and '组别_标准化' in self.roster.columns:
                value = survey_row['班组_标准化']
                if pd.notna(value) and value:
                    conditions.append(self.roster['组别_标准化'].str.contains(value, na=False))
                    field_values_for_print.append(f'班组≈{value}')

            # 2. 职位匹配 (现在更准了)
            if '职位_标准化' in survey_row and '职务/岗位_标准化' in self.roster.columns:
                value = survey_row['职位_标准化']
                if pd.notna(value) and value:
                    conditions.append(self.roster['职务/岗位_标准化'].str.contains(value, na=False))
                    field_values_for_print.append(f'职位≈{value}')

            # 3. 性别匹配
            if '性别_标准化' in survey_row and '性别_标准化' in self.roster.columns:
                gender_value = survey_row['性别_标准化']
                if pd.notna(gender_value) and gender_value:
                    conditions.append(self.roster['性别_标准化'] == gender_value)
                    field_values_for_print.append(f'性别={gender_value}')

            # 4. 非常宽松的年龄匹配
            if '年龄' in survey_row and '年龄_花名册' in self.roster.columns:
                age = survey_row['年龄']
                if pd.notna(age) and age > 0:
                    conditions.append(self.roster['年龄_花名册'].between(age - 10, age + 10))
                    field_values_for_print.append(f'年龄≈{age}(宽)')

            # 5. 非常宽松的入职年份匹配
            if '入职年份' in survey_row and '入职日期' in self.roster.columns:
                join_year = survey_row['入职年份']
                if pd.notna(join_year) and join_year > 0:
                    try:
                        if '入职日期_temp' not in self.roster.columns:
                            self.roster['入职日期_temp'] = pd.to_datetime(self.roster['入职日期'], errors='coerce')

                        valid_dates = self.roster['入职日期_temp'].notna()
                        if valid_dates.any():
                            roster_join_years = self.roster.loc[valid_dates, '入职日期_temp'].dt.year
                            year_condition = roster_join_years.between(join_year - 5, join_year + 5)
                            final_year_condition = pd.Series(False, index=self.roster.index)
                            final_year_condition.loc[valid_dates] = year_condition
                            conditions.append(final_year_condition)
                            field_values_for_print.append(f'入职年份≈{join_year}(宽)')
                    except:
                        pass

            # 必须至少有2个条件 (例如 班组+性别)
            if len(conditions) >= 2:
                try:
                    combined_condition = conditions[0]
                    for condition in conditions[1:]:
                        combined_condition &= condition

                    matches = self.roster[combined_condition]

                    if len(matches) == 1:
                        self._add_roster_info(idx, matches.iloc[0], '最后手段匹配')
                        match_count += 1
                        print(f"通过最后手段匹配: {field_values_for_print}")
                except:
                    pass  # 忽略错误

        return match_count

    def _show_unmatched_details(self):
        """显示未匹配记录的详细信息"""
        unmatched_mask = self.survey_matched['匹配状态'] == '未匹配'
        unmatched_data = self.survey_matched[unmatched_mask]

        if len(unmatched_data) > 0:
            print(f"\n=== 未匹配记录详细信息 ===")
            print(f"未匹配记录数量: {len(unmatched_data)}")

            # 显示前几条未匹配记录的关键信息
            for idx, row in unmatched_data.head(10).iterrows():
                print(f"记录 {idx}:")
                if '联系电话_清洗' in row and pd.notna(row['联系电话_清洗']):
                    print(f"  电话: {row['联系电话_清洗']}")
                if '职位_标准化' in row:
                    print(f"  职位(S): {row['职位_标准化']}")
                if '班组_标准化' in row:
                    print(f"  班组(S): {row['班组_标准化']}")
                if '性别_标准化' in row:
                    print(f"  性别(S): {row['性别_标准化']}")
                if '年龄' in row:
                    print(f"  年龄(S): {row['年龄']}")
                if '入职年份' in row:
                    print(f"  入职年份(S): {row['入职年份']}")
                if '学历_标准化' in row:
                    print(f"  学历(S): {row['学历_标准化']}")
                if '支付宝账号' in row and pd.notna(row['支付宝账号']):
                    print(f"  支付宝: {row['支付宝账号']}")
                print()

    def _add_roster_info(self, survey_idx, roster_row, match_method):
        """添加花名册信息到问卷数据"""
        # 添加所有需要的花名册信息
        if '工号' in roster_row:
            self.survey_matched.loc[survey_idx, '工号'] = roster_row['工号']

        if '姓名' in roster_row:
            self.survey_matched.loc[survey_idx, '姓名_花名册'] = roster_row['姓名']

        if '入职日期' in roster_row:
            self.survey_matched.loc[survey_idx, '入职日期_花名册'] = roster_row['入职日期']

        if '组别' in roster_row:
            self.survey_matched.loc[survey_idx, '组别_花名册'] = roster_row['组别']

        if '职务/岗位' in roster_row:
            self.survey_matched.loc[survey_idx, '职务_花名册'] = roster_row['职务/岗位']

        if '薪别' in roster_row:
            self.survey_matched.loc[survey_idx, '薪别_花名册'] = roster_row['薪别']

        if '类别' in roster_row:
            self.survey_matched.loc[survey_idx, '类别_花名册'] = roster_row['类别']

        if '性别' in roster_row:
            self.survey_matched.loc[survey_idx, '性别_花名册'] = roster_row['性别']

        if '学历' in roster_row:
            self.survey_matched.loc[survey_idx, '学历_花名册'] = roster_row['学历']

        if '年龄_花名册' in roster_row:
            self.survey_matched.loc[survey_idx, '年龄_花名册'] = roster_row['年龄_花名册']

        # 更新匹配状态
        self.survey_matched.loc[survey_idx, '匹配状态'] = '已匹配'
        self.survey_matched.loc[survey_idx, '匹配方式'] = match_method

    def _generate_unmatched_data(self):
        """生成未匹配的数据"""
        # 未匹配的问卷数据
        unmatched_survey_mask = self.survey_matched['匹配状态'] == '未匹配'
        self.unmatched_survey = self.survey_matched[unmatched_survey_mask].copy()

        # 未匹配的花名册数据
        # 确保工号列存在
        if '工号' in self.survey_matched.columns:
            matched_employee_ids = self.survey_matched[self.survey_matched['匹配状态'] == '已匹配'][
                '工号'].dropna().unique()
            if '工号' in self.roster.columns:
                self.unmatched_roster = self.roster[~self.roster['工号'].isin(matched_employee_ids)].copy()
            else:
                self.unmatched_roster = self.roster.copy()
        else:
            # 如果没有匹配到任何记录，工号列可能不存在
            self.unmatched_roster = self.roster.copy()

        # 清理花名册中临时添加的列
        temp_cols_to_drop = ['入职日期_temp', '姓名相似度']
        for col in temp_cols_to_drop:
            if col in self.roster.columns:
                self.roster.drop(columns=[col], inplace=True)
            if col in self.unmatched_roster.columns:
                self.unmatched_roster.drop(columns=[col], inplace=True)

    def save_results(self, output_file):
        """保存匹配结果"""
        print("正在保存匹配结果...")

        # 清理匹配数据中临时添加的列
        temp_cols_to_drop = ['入职日期_temp', '姓名相似度']
        for col in temp_cols_to_drop:
            if col in self.survey_matched.columns:
                self.survey_matched.drop(columns=[col], inplace=True)
            if self.unmatched_survey is not None and col in self.unmatched_survey.columns:
                self.unmatched_survey.drop(columns=[col], inplace=True)

        # 保存匹配后的问卷数据
        self.survey_matched.to_excel(output_file, index=False)
        print(f"匹配后的问卷数据已保存: {output_file}")

        # 保存未匹配的数据
        base_name = output_file.replace('.xlsx', '')

        if self.unmatched_survey is not None and len(self.unmatched_survey) > 0:
            unmatched_survey_file = f'{base_name}_未匹配问卷数据.xlsx'
            self.unmatched_survey.to_excel(unmatched_survey_file, index=False)
            print(f"未匹配的问卷数据已保存: {unmatched_survey_file}")
            print(f"未匹配问卷数据数量: {len(self.unmatched_survey)}")

        if self.unmatched_roster is not None and len(self.unmatched_roster) > 0:
            unmatched_roster_file = f'{base_name}_未匹配花名册数据.xlsx'
            self.unmatched_roster.to_excel(unmatched_roster_file, index=False)
            print(f"未匹配的花名册数据已保存: {unmatched_roster_file}")
            print(f"未匹配花名册数据数量: {len(self.unmatched_roster)}")

        # 生成匹配统计报告
        self._generate_report()

    def _generate_report(self):
        """生成匹配统计报告"""
        print("\n=== 匹配统计报告 ===")
        print(f"总问卷记录数: {len(self.survey)}")
        print(f"成功匹配数: {self.matched_count}")
        print(f"未匹配数: {len(self.survey) - self.matched_count}")
        if len(self.survey) > 0:
            print(f"匹配成功率: {self.matched_count / len(self.survey) * 100:.2f}%")

        if '匹配方式' in self.survey_matched.columns:
            match_methods = self.survey_matched[self.survey_matched['匹配状态'] == '已匹配']['匹配方式'].value_counts()
            print("\n匹配方式统计:")
            for method, count in match_methods.items():
                print(f"  {method}: {count} 条")


def main():
    """主函数"""
    print("员工数据匹配程序启动...")

    # 显示当前目录文件，帮助调试
    print("当前目录文件:")
    for file in os.listdir('.'):
        if file.endswith('.xlsx') and not file.startswith('~$'):
            print(f"  - {file}")

    # 定义要处理的问卷文件 - 使用实际存在的文件名
    survey_files = [
        '员工调查问卷_按序号_清洗后.xlsx',
        '员工调查问卷_按文本_清洗后.xlsx'
    ]

    output_files = [
        '员工调查问卷_按序号_匹配完成.xlsx',
        '员工调查问卷_按文本_匹配完成.xlsx'
    ]

    for survey_file, output_file in zip(survey_files, output_files):
        print(f"\n{'=' * 50}")
        print(f"处理文件: {survey_file}")
        print(f"{'=' * 50}")

        # 创建匹配器实例
        matcher = EmployeeDataMatcher()

        # 加载数据
        if not matcher.load_data(survey_file):
            print(f"数据加载失败，跳过文件: {survey_file}")
            continue

        # 执行匹配
        matcher.match_data()

        # 保存结果
        matcher.save_results(output_file)

    print("\n所有文件处理完成！")


if __name__ == "__main__":
    main()