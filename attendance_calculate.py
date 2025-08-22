import pandas as pd  # 导入pandas用于数据处理
from datetime import datetime  # 导入datetime用于时间处理
import json  # 导入json用于保存结果为json格式
import math  # 导入math用于数学运算
import re  # 在文件顶部导入re模块

FILE_PATH = '2025年7月打卡记录.xlsx'  # Excel文件路径
SHEET_NAME = '打卡时间记录'      # 工作表名称

TIME_FORMATS = ('%H:%M:%S', '%H:%M')  # 支持的时间字符串格式
WORK_START = datetime.strptime('08:00', '%H:%M').time()  # 上班开始时间
MORNING_BREAK_START = datetime.strptime('11:30', '%H:%M').time()  # 上午下班时间
LUNCH_END = datetime.strptime('12:50', '%H:%M').time()  # 午休结束时间
WORK_END = datetime.strptime('17:20', '%H:%M').time()  # 下班时间
OVERTIME_START = datetime.strptime('17:40', '%H:%M').time()  # 加班开始时间

def time_to_minutes(t):
    """将datetime.time对象转换为分钟数"""
    return t.hour * 60 + t.minute

def minutes_to_hours(mins):
    """将分钟数转换为小时（保留两位小数，向下取整）"""
    val = mins / 60
    return math.floor(val * 100) / 100  # 向下取整保留两位小数

def hours_to_hour_min_str(hours_float):
    """将小时浮点数转换为‘X小时Y分钟’的字符串"""
    total_minutes = int(math.floor(hours_float * 60))
    h = total_minutes // 60
    m = total_minutes % 60
    return f"{h}小时{m}分钟"

def parse_times(times_cell):
    """
    解析单元格中的打卡时间字符串，返回datetime.time对象列表
    支持多种格式和异常情况
    """
    times = []
    if pd.isna(times_cell):  # 如果是空值，返回空列表
        return []
    if isinstance(times_cell, str):
        if times_cell.strip() == '--' or times_cell.strip() == '':
            return []
        # 用中文顿号、英文逗号、空格、换行等分隔
        for t in re.split(r'[、,，\s]+', times_cell.strip()):
            if t in ('', '--'):
                continue
            # 删除(补卡)等括号内容，只保留时间
            t = re.sub(r'\(.*?\)', '', t)
            t = t.strip()
            if not t:
                continue
            for fmt in TIME_FORMATS:
                try:
                    times.append(datetime.strptime(t, fmt).time())
                    break
                except:
                    continue
    elif isinstance(times_cell, (datetime, pd.Timestamp)):
        times.append(times_cell.time())
    elif isinstance(times_cell, (float, int)):
        # 处理Excel日期数字
        base_date = datetime(1899, 12, 30)
        dt = base_date + pd.to_timedelta(times_cell, unit='D')
        times.append(dt.time())
    else:
        try:
            times.append(times_cell)
        except:
            pass
    return sorted(times)

def calculate_attendance(times):
    """
    根据打卡时间列表计算出勤时间和加班时间（小时）
    """
    if not times:
        return 0, 0  # 没有打卡，出勤和加班都为0

    first_time = min(times)  # 最早打卡时间
    last_time = max(times)   # 最晚打卡时间

    # 上午出勤时间段
    morning_start = max(first_time, WORK_START)
    morning_end = MORNING_BREAK_START

    # 下午出勤时间段
    afternoon_start = LUNCH_END
    afternoon_end = min(last_time, WORK_END)

    # 计算上午出勤分钟数
    morning_minutes = max(0, time_to_minutes(morning_end) - time_to_minutes(morning_start))
    # 计算下午出勤分钟数
    afternoon_minutes = max(0, time_to_minutes(afternoon_end) - time_to_minutes(afternoon_start))

    attendance_minutes = morning_minutes + afternoon_minutes  # 总出勤分钟数

    # 计算加班分钟数
    overtime_minutes = 0
    if last_time > OVERTIME_START:
        overtime_minutes = time_to_minutes(last_time) - time_to_minutes(OVERTIME_START)

    return minutes_to_hours(attendance_minutes), minutes_to_hours(overtime_minutes)

def main():
    # 读取Excel文件，header=4表示第5行作为表头，第6行开始为数据
    df = pd.read_excel(FILE_PATH, sheet_name=SHEET_NAME, header=3)
    # 去除列名中的换行和空格
    df.columns = [str(col).replace('\n', '').strip() for col in df.columns]

    employee_col = df.columns[0]  # 员工姓名所在列
    day_cols = df.columns[5:36]   # F~AJ列，对应1~31号

    result = {}  # 用于存储json结果
    excel_rows = []  # 用于存储三行格式的Excel数据

    for idx, row in df.iterrows():
        employee = row[employee_col]  # 当前员工姓名
        if pd.isna(employee):
            continue  # 跳过空行

        # 三行数据字典
        row_raw = {'员工': employee}        # 原始打卡数据
        row_attendance = {'员工': ''}      # 出勤时间
        row_overtime = {'员工': ''}        # 加班时间

        for day_col in day_cols:
            times_cell = row[day_col]  # 当前单元格
            # 判断是否为空或无效
            if (not isinstance(times_cell, str) and pd.isna(times_cell)) or (isinstance(times_cell, str) and times_cell.strip() in ('', '--')):
                attendance_hours = 0
                overtime_hours = 0
                original_data = '' if pd.isna(times_cell) else times_cell
            else:
                times = parse_times(times_cell)  # 解析打卡时间
                attendance_hours, overtime_hours = calculate_attendance(times)
                original_data = times_cell if isinstance(times_cell, str) else str(times_cell)

            # 填充三行对应列
            row_raw[str(day_col)] = original_data
            row_attendance[str(day_col)] = f"{attendance_hours}"
            row_overtime[str(day_col)] = f"{overtime_hours}"

        # 将三行添加到结果列表
        excel_rows.extend([row_raw, row_attendance, row_overtime])

    # 生成DataFrame并写入Excel
    excel_df = pd.DataFrame(excel_rows)
    cols = ['员工'] + [str(col) for col in day_cols]  # 保证列顺序
    excel_df = excel_df[cols]
    excel_df.to_excel('7月份打卡出勤加班统计_三行格式.xlsx', index=False)

    print('Excel文件已生成：7月份打卡出勤加班统计_三行格式.xlsx')

if __name__ == '__main__':
    main()