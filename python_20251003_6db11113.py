import streamlit as st
import pandas as pd
from collections import defaultdict
import random
import io

class ScheduleOptimizer:
    def __init__(self, employee_data):
        self.employees = employee_data
        self.days = list(range(5, 25))  # 10月5日到10月24日
        self.schedule_result = {}
        self.selection_count = {}
        
    def initialize(self):
        """初始化计数器"""
        for emp in self.employees:
            key = f"{emp['姓名']}({emp['组别']})"
            self.selection_count[key] = 0
            
        self.schedule_result = {day: [] for day in self.days}
        self.last_work_day = {}  # 记录每人最后工作日期
        
    def get_available_employees(self, day):
        """获取指定日期上A班的员工"""
        available = []
        day_index = day - 1  # 转换为排班列表索引
        
        for emp in self.employees:
            if day_index < len(emp['排班']) and emp['排班'][day_index] == 'A':
                available.append(emp)
                
        return available
    
    def can_select_employee(self, emp, day, current_selection):
        """检查员工是否可以被选中"""
        emp_key = f"{emp['姓名']}({emp['组别']})"
        
        # 检查是否已达到3次上限
        if self.selection_count[emp_key] >= 3:
            return False
            
        # 检查是否连续工作
        if emp_key in self.last_work_day and self.last_work_day[emp_key] == day - 1:
            return False
            
        # 检查组别限制（每组最多2人）
        group_count = sum(1 for e in current_selection if e['组别'] == emp['组别'])
        if group_count >= 2:
            return False
            
        return True
    
    def optimize_schedule(self, progress_bar=None, status_text=None):
        """执行排班优化"""
        self.initialize()
        max_attempts = 1000
        
        for attempt in range(max_attempts):
            if progress_bar:
                progress_bar.progress((attempt + 1) / max_attempts)
            if status_text:
                status_text.text(f"尝试第 {attempt + 1} 次优化...")
                
            success = True
            
            for day in self.days:
                available_emps = self.get_available_employees(day)
                current_selection = []
                
                # 按被选次数排序（优先选择次数少的）
                available_emps.sort(key=lambda x: self.selection_count[f"{x['姓名']}({x['组别']})"])
                
                for emp in available_emps:
                    if self.can_select_employee(emp, day, current_selection):
                        current_selection.append(emp)
                        # 每天选择3-6人
                        if len(current_selection) >= 6:
                            break
                
                # 如果人数不足3人，尝试补充
                if len(current_selection) < 3:
                    for emp in available_emps:
                        if (emp not in current_selection and 
                            self.selection_count[f"{emp['姓名']}({emp['组别']})"] < 3):
                            current_selection.append(emp)
                            if len(current_selection) >= 3:
                                break
                
                if len(current_selection) < 3:
                    success = False
                    break
                    
                # 更新选择结果
                self.schedule_result[day] = current_selection
                for emp in current_selection:
                    emp_key = f"{emp['姓名']}({emp['组别']})"
                    self.selection_count[emp_key] += 1
                    self.last_work_day[emp_key] = day
            
            if success and self.check_all_constraints():
                return True
            else:
                self.initialize()
                
        return False
    
    def check_all_constraints(self):
        """检查所有约束条件是否满足"""
        for count in self.selection_count.values():
            if count != 3:
                return False
                
        for day, selection in self.schedule_result.items():
            if len(selection) < 3 or len(selection) > 6:
                return False
                
        for day, selection in self.schedule_result.items():
            group_count = {}
            for emp in selection:
                group_count[emp['组别']] = group_count.get(emp['组别'], 0) + 1
                if group_count[emp['组别']] > 2:
                    return False
                    
        return True

def create_template_file():
    """创建Excel模板文件"""
    # 创建示例数据
    template_data = {
        'A': ['2025年10月 班表', '', '', '日期', '1900-01-01 00:00:00', '1900-01-02 00:00:00', '', '第1组'],
        'B': ['', '', '', '星期', '=D2', '=E2', '', '潘舜杰'],
        'C': ['', '', '', '组', '=D2', '=E2', '', '1082'],
        'D': ['', '', '', '1900-01-01', 'A', 'A', '', 'A'],
        'E': ['', '', '', '1900-01-02', 'A', 'A', '', 'A'],
        'F': ['', '', '', '1900-01-03', '休', 'A', '', '休'],
        'G': ['', '', '', '1900-01-04', '休', '休', '', '休'],
        'H': ['', '', '', '1900-01-05', 'B', 'B', '', 'B'],
    }
    
    # 创建DataFrame
    df_template = pd.DataFrame(template_data)
    
    # 创建Excel文件
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df_template.to_excel(writer, sheet_name='班表', index=False, header=False)
        
        # 获取workbook和worksheet对象
        workbook = writer.book
        worksheet = writer.sheets['班表']
        
        # 添加格式
        header_format = workbook.add_format({
            'bold': True,
            'text_wrap': True,
            'valign': 'top',
            'fg_color': '#D7E4BC',
            'border': 1
        })
        
        # 设置列宽
        worksheet.set_column('A:A', 15)
        worksheet.set_column('B:B', 10)
        worksheet.set_column('C:C', 10)
        worksheet.set_column('D:AB', 8)
        
        # 应用格式
        worksheet.conditional_format('A1:AB50', {
            'type': 'text',
            'criteria': 'containing',
            'value': '第',
            'format': header_format
        })
    
    return output.getvalue()

def parse_excel_file(uploaded_file):
    """解析上传的Excel文件"""
    try:
        df = pd.read_excel(uploaded_file, header=None)
        employee_data = []
        
        # 解析表格结构（根据你提供的表格格式）
        current_group = ""
        for index, row in df.iterrows():
            # 检查是否是组别行
            if "第" in str(row.iloc[0]) and "组" in str(row.iloc[0]):
                current_group = str(row.iloc[0]).strip()
            # 检查是否是员工行（第1列为空，第2列为姓名，第3列为工号）
            elif (pd.isna(row.iloc[0]) or row.iloc[0] == '') and pd.notna(row.iloc[1]) and pd.notna(row.iloc[2]):
                name = str(row.iloc[1]).strip()
                emp_id = str(row.iloc[2]).strip()
                
                # 提取排班数据（从第4列开始，对应D列到AB列）
                schedule = []
                for i in range(3, min(len(row), 28)):  # D到AB列
                    if pd.notna(row.iloc[i]):
                        schedule.append(str(row.iloc[i]).strip())
                    else:
                        schedule.append("")
                
                employee_data.append({
                    "组别": current_group,
                    "姓名": name,
                    "工号": emp_id,
                    "排班": schedule
                })
        
        return employee_data
    except Exception as e:
        st.error(f"解析Excel文件时出错: {e}")
        return None

def main():
    st.set_page_config(
        page_title="智能排班优化系统",
        page_icon="📅",
        layout="wide"
    )
    
    st.title("📅 智能排班优化系统")
    st.markdown("---")
    
    # 侧边栏
    st.sidebar.header("系统设置")
    
    # 数据输入方式选择
    input_method = st.sidebar.radio(
        "选择数据输入方式:",
        ["使用示例数据", "上传Excel文件"]
    )
    
    # 下载模板按钮
    st.sidebar.markdown("---")
    st.sidebar.subheader("📋 文档模板")
    
    template_data = create_template_file()
    st.sidebar.download_button(
        label="📥 下载Excel模板",
        data=template_data,
        file_name="班表导入模板.xlsx",
        mime="application/vnd.ms-excel",
        help="下载标准格式的Excel模板文件"
    )
    
    st.sidebar.markdown("""
    **模板说明：**
    - 包含标准的班表格式
    - 支持组别、姓名、工号信息
    - 从D列开始填写每日班次
    - 班次填写：A班 / B班 / 休
    """)
    
    employee_data = []
    
    if input_method == "使用示例数据":
        st.sidebar.info("使用内置示例数据进行排班优化")
        # 完整的示例数据
        employee_data = [
            # 第1组
            {"组别": "第1组", "姓名": "潘舜杰", "工号": "1082", "排班": ["A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
            {"组别": "第1组", "姓名": "郭世柔", "工号": "122004", "排班": ["A", "A", "A", "休", "B", "A", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
            {"组别": "第1组", "姓名": "周海天", "工号": "123121", "排班": ["A", "A", "A", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
            {"组别": "第1组", "姓名": "钟丽琴", "工号": "1706", "排班": ["A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
            
            # 第2组
            {"组别": "第2组", "姓名": "林扬", "工号": "122726", "排班": ["B", "B", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休"]},
            {"组别": "第2组", "姓名": "林学伟", "工号": "121189", "排班": ["休", "B", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休"]},
            {"组别": "第2组", "姓名": "杨玉富", "工号": "123040", "排班": ["休", "B", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休"]},
            
            # 第3组
            {"组别": "第3组", "姓名": "蓝亚程", "工号": "2772", "排班": ["B", "B", "B", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B"]},
            {"组别": "第3组", "姓名": "黄耀晖", "工号": "121630", "排班": ["B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B"]},
            
            # 第4组
            {"组别": "第4组", "姓名": "董海浪", "工号": "121196", "排班": ["A", "A", "A", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
            {"组别": "第4组", "姓名": "杨文立", "工号": "120739", "排班": ["A", "A", "A", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
            
            # 第5组
            {"组别": "第5组", "姓名": "何泽坚", "工号": "121998", "排班": ["休", "B", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休"]},
            {"组别": "第5组", "姓名": "叶树鸿", "工号": "120779", "排班": ["B", "B", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休"]},
            
            # 第6组
            {"组别": "第6组", "姓名": "陈余富", "工号": "120405", "排班": ["B", "A", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B"]},
            {"组别": "第6组", "姓名": "吴可", "工号": "123041", "排班": ["B", "A", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B"]},
            
            # 第7组
            {"组别": "第7组", "姓名": "朱华庆", "工号": "121435", "排班": ["A", "A", "A", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
            {"组别": "第7组", "姓名": "李先行", "工号": "120453", "排班": ["A", "A", "休", "休", "B", "A", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A", "A", "休", "休", "B", "B", "A"]},
        ]
        
    else:
        st.sidebar.info("请上传符合格式的Excel班表文件")
        uploaded_file = st.sidebar.file_uploader(
            "上传Excel文件",
            type=['xlsx'],
            help="请上传包含班表数据的Excel文件"
        )
        
        if uploaded_file:
            with st.spinner("正在解析Excel文件..."):
                employee_data = parse_excel_file(uploaded_file)
                
            if employee_data:
                st.sidebar.success(f"成功加载 {len(employee_data)} 名员工数据")
                
                # 显示解析的样本数据
                with st.expander("查看解析的样本数据", expanded=False):
                    sample_df = pd.DataFrame([
                        {
                            '组别': emp['组别'],
                            '姓名': emp['姓名'],
                            '工号': emp['工号'],
                            '排班前5天': ' | '.join(emp['排班'][:5])
                        }
                        for emp in employee_data[:5]  # 只显示前5条
                    ])
                    st.dataframe(sample_df, use_container_width=True)
            else:
                st.sidebar.error("解析文件失败，请检查文件格式")
                return
    
    if not employee_data:
        st.warning("请先加载员工数据")
        return
    
    # 显示员工数据概览
    st.subheader("📊 员工数据概览")
    col1, col2, col3 = st.columns(3)
    
    total_employees = len(employee_data)
    groups = list(set(emp['组别'] for emp in employee_data))
    
    with col1:
        st.metric("总员工数", total_employees)
    with col2:
        st.metric("组别数量", len(groups))
    with col3:
        st.metric("排班天数", "20天 (10月5日-24日)")
    
    # 显示员工表格
    if st.checkbox("显示详细员工数据"):
        df_display = pd.DataFrame([
            {
                '组别': emp['组别'],
                '姓名': emp['姓名'],
                '工号': emp['工号'],
                '10月5日': emp['排班'][4] if len(emp['排班']) > 4 else '',
                '10月6日': emp['排班'][5] if len(emp['排班']) > 5 else '',
                '10月7日': emp['排班'][6] if len(emp['排班']) > 6 else '',
            }
            for emp in employee_data
        ])
        st.dataframe(df_display, use_container_width=True)
    
    st.markdown("---")
    
    # 约束条件显示
    st.subheader("🎯 排班约束条件")
    constraints_col1, constraints_col2, constraints_col3, constraints_col4 = st.columns(4)
    
    with constraints_col1:
        st.info("**每日人数**: 3-6人")
    with constraints_col2:
        st.info("**每组限制**: 每天最多2人")
    with constraints_col3:
        st.info("**每人次数**: 恰好3次")
    with constraints_col4:
        st.info("**连续工作**: 禁止连续选择")
    
    # 开始优化按钮
    st.markdown("---")
    st.subheader("🚀 开始排班优化")
    
    if st.button("开始智能排班优化", type="primary", use_container_width=True):
        with st.spinner("正在执行排班优化，请稍候..."):
            progress_bar = st.progress(0)
            status_text = st.empty()
            
            optimizer = ScheduleOptimizer(employee_data)
            success = optimizer.optimize_schedule(progress_bar, status_text)
            
            progress_bar.empty()
            status_text.empty()
            
            if success:
                st.success("🎉 排班优化成功！")
                
                # 显示排班结果
                st.subheader("📅 每日A班人员选择表")
                
                # 创建排班结果表格
                schedule_data = []
                for day in optimizer.days:
                    selection = optimizer.schedule_result[day]
                    schedule_data.append({
                        '日期': f'10月{day}日',
                        '选中人员': '、'.join([f"{emp['姓名']}({emp['组别']})" for emp in selection]),
                        '人数': len(selection)
                    })
                
                schedule_df = pd.DataFrame(schedule_data)
                st.dataframe(schedule_df, use_container_width=True)
                
                # 显示统计结果
                st.subheader("📈 统计结果")
                
                # 按组别显示统计
                groups_stats = {}
                for emp_key, count in optimizer.selection_count.items():
                    group = emp_key.split('(')[1].split(')')[0]
                    if group not in groups_stats:
                        groups_stats[group] = []
                    groups_stats[group].append((emp_key.split('(')[0], count))
                
                # 创建统计表格
                stats_data = []
                for group in sorted(groups_stats.keys()):
                    for name, count in groups_stats[group]:
                        stats_data.append({
                            '组别': group,
                            '姓名': name,
                            '被选次数': count
                        })
                
                stats_df = pd.DataFrame(stats_data)
                st.dataframe(stats_df, use_container_width=True)
                
                # 验证结果
                st.subheader("✅ 约束条件验证")
                col1, col2, col3, col4 = st.columns(4)
                
                total_selections = sum(optimizer.selection_count.values())
                with col1:
                    st.success(f"总选择次数: {total_selections}")
                with col2:
                    st.success(f"员工数量: {len(optimizer.selection_count)}")
                with col3:
                    avg_selections = total_selections / len(optimizer.selection_count)
                    st.success(f"平均次数: {avg_selections:.1f}")
                with col4:
                    st.success("所有约束: ✅ 满足")
                
                # 导出功能
                st.markdown("---")
                st.subheader("📤 导出结果")
                
                # 导出Excel文件
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    schedule_df.to_excel(writer, sheet_name='每日排班', index=False)
                    stats_df.to_excel(writer, sheet_name='人员统计', index=False)
                
                st.download_button(
                    label="📥 下载排班结果 (Excel)",
                    data=output.getvalue(),
                    file_name=f"排班优化结果_{pd.Timestamp.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.ms-excel",
                    use_container_width=True
                )
                
            else:
                st.error("❌ 排班优化失败，无法找到满足所有约束条件的解。请尝试调整约束条件或检查输入数据。")
    
    # 使用说明
    with st.expander("📖 使用说明"):
        st.markdown("""
        ### 系统功能说明
        
        1. **数据输入**: 
           - 支持直接使用示例数据
           - 支持上传Excel班表文件
           - 提供标准Excel模板下载
        
        2. **排班约束**:
           - 每天选择3-6名A班人员
           - 每个小组每天最多选择2人
           - 每人在10月5日-24日期间被选择恰好3次
           - 禁止连续两天选择同一人
        
        3. **输出结果**:
           - 每日A班人员选择表
           - 人员被选次数统计
           - Excel格式导出
        
        ### Excel文件格式要求
        - 包含组别、姓名、工号信息
        - 从D列开始为每日班次（A班/B班/休）
        - 支持标准的班表Excel格式
        - 可使用侧边栏的模板下载功能获取标准格式
        
        ### 模板使用步骤：
        1. 点击"下载Excel模板"
        2. 按照模板格式填写班表数据
        3. 保存后上传到系统
        4. 开始排班优化
        """)

if __name__ == "__main__":
    main()