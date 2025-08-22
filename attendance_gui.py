import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
from datetime import datetime
import json
import math
import re
import os
import threading
from pathlib import Path

# 尝试导入tkinterdnd2，如果没有安装则提供备选方案
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except ImportError:
    HAS_DND = False
    print("提示：未安装tkinterdnd2，将使用文件选择对话框")

class AttendanceCalculatorGUI:
    def __init__(self):
        # 创建主窗口
        if HAS_DND:
            self.root = TkinterDnD.Tk()
        else:
            self.root = tk.Tk()
        
        self.root.title("考勤计算工具")
        self.root.geometry("600x500")
        self.root.resizable(True, True)
        
        # 设置窗口图标（可选）
        try:
            self.root.iconbitmap(default="attendance.ico")
        except:
            pass
        
        self.setup_ui()
        
        # 时间常量
        self.TIME_FORMATS = ('%H:%M:%S', '%H:%M')
        self.WORK_START = datetime.strptime('08:00', '%H:%M').time()
        self.MORNING_BREAK_START = datetime.strptime('11:30', '%H:%M').time()
        self.LUNCH_END = datetime.strptime('12:50', '%H:%M').time()
        self.WORK_END = datetime.strptime('17:20', '%H:%M').time()
        self.OVERTIME_START = datetime.strptime('17:40', '%H:%M').time()
        
    def setup_ui(self):
        """设置用户界面"""
        # 主框架
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        
        # 标题
        title_label = ttk.Label(main_frame, text="考勤计算工具", font=('Arial', 16, 'bold'))
        title_label.grid(row=0, column=0, pady=(0, 20))
        
        # 文件拖拽区域
        self.drop_frame = tk.Frame(main_frame, bg='lightblue', relief='ridge', bd=2)
        self.drop_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 20), ipady=50)
        main_frame.rowconfigure(1, weight=1)
        
        # 拖拽提示文本
        if HAS_DND:
            drop_text = "拖拽Excel文件到此处\n或点击下方按钮选择文件"
        else:
            drop_text = "点击下方按钮选择Excel文件"
            
        self.drop_label = tk.Label(self.drop_frame, text=drop_text, 
                                  bg='lightblue', font=('Arial', 12))
        self.drop_label.pack(expand=True)
        
        # 如果支持拖拽，设置拖拽事件
        if HAS_DND:
            self.drop_frame.drop_target_register(DND_FILES)
            self.drop_frame.dnd_bind('<<Drop>>', self.on_drop)
        
        # 文件选择按钮
        self.select_button = ttk.Button(main_frame, text="选择Excel文件", 
                                       command=self.select_file)
        self.select_button.grid(row=2, column=0, pady=(0, 10))
        
        # 当前文件显示
        self.file_label = ttk.Label(main_frame, text="未选择文件", foreground='gray')
        self.file_label.grid(row=3, column=0, pady=(0, 20))
        
        # 工作表名称输入
        sheet_frame = ttk.Frame(main_frame)
        sheet_frame.grid(row=4, column=0, sticky=(tk.W, tk.E), pady=(0, 20))
        sheet_frame.columnconfigure(1, weight=1)
        
        ttk.Label(sheet_frame, text="工作表名称:").grid(row=0, column=0, padx=(0, 10))
        self.sheet_var = tk.StringVar(value="打卡时间记录")
        self.sheet_entry = ttk.Entry(sheet_frame, textvariable=self.sheet_var)
        self.sheet_entry.grid(row=0, column=1, sticky=(tk.W, tk.E))
        
        # 处理按钮
        self.process_button = ttk.Button(main_frame, text="开始处理", 
                                        command=self.start_processing, state='disabled')
        self.process_button.grid(row=5, column=0, pady=(0, 20))
        
        # 进度条
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.grid(row=6, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # 状态文本
        self.status_text = tk.Text(main_frame, height=8, state='disabled')
        self.status_text.grid(row=7, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        main_frame.rowconfigure(7, weight=2)
        
        # 滚动条
        scrollbar = ttk.Scrollbar(main_frame, orient="vertical", command=self.status_text.yview)
        scrollbar.grid(row=7, column=1, sticky=(tk.N, tk.S))
        self.status_text.configure(yscrollcommand=scrollbar.set)
        
        # 当前选择的文件路径
        self.current_file = None
        
    def on_drop(self, event):
        """处理文件拖拽事件"""
        files = self.root.tk.splitlist(event.data)
        if files:
            file_path = files[0]
            if file_path.lower().endswith(('.xlsx', '.xls')):
                self.set_file(file_path)
            else:
                messagebox.showerror("错误", "请选择Excel文件（.xlsx或.xls格式）")
    
    def select_file(self):
        """选择文件对话框"""
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel文件", "*.xlsx *.xls"), ("所有文件", "*.*")]
        )
        if file_path:
            self.set_file(file_path)
    
    def set_file(self, file_path):
        """设置选择的文件"""
        self.current_file = file_path
        filename = os.path.basename(file_path)
        self.file_label.config(text=f"已选择: {filename}", foreground='black')
        self.process_button.config(state='normal')
        
        # 更新拖拽区域显示
        self.drop_label.config(text=f"已选择文件:\n{filename}")
    
    def log_message(self, message):
        """在状态文本框中添加消息"""
        self.status_text.config(state='normal')
        self.status_text.insert(tk.END, message + "\n")
        self.status_text.see(tk.END)
        self.status_text.config(state='disabled')
        self.root.update_idletasks()
    
    def start_processing(self):
        """开始处理文件（在新线程中）"""
        if not self.current_file:
            messagebox.showerror("错误", "请先选择文件")
            return
        
        # 清空状态文本
        self.status_text.config(state='normal')
        self.status_text.delete(1.0, tk.END)
        self.status_text.config(state='disabled')
        
        # 禁用按钮，启动进度条
        self.process_button.config(state='disabled')
        self.progress.start()
        
        # 在新线程中处理文件
        thread = threading.Thread(target=self.process_file)
        thread.daemon = True
        thread.start()
    
    def process_file(self):
        """处理Excel文件"""
        try:
            self.log_message("开始处理文件...")
            
            # 获取文件路径和工作表名称
            file_path = self.current_file
            sheet_name = self.sheet_var.get().strip() or "打卡时间记录"
            
            self.log_message(f"读取文件: {os.path.basename(file_path)}")
            self.log_message(f"工作表: {sheet_name}")
            
            # 调用处理逻辑
            output_file = self.calculate_attendance(file_path, sheet_name)
            
            self.log_message(f"处理完成！")
            self.log_message(f"输出文件: {output_file}")
            
            # 显示完成对话框
            self.root.after(0, lambda: messagebox.showinfo(
                "处理完成", 
                f"文件处理完成！\n输出文件: {output_file}\n\n是否打开输出文件所在文件夹？"
            ))
            
        except Exception as e:
            error_msg = f"处理文件时出错: {str(e)}"
            self.log_message(error_msg)
            self.root.after(0, lambda: messagebox.showerror("错误", error_msg))
        
        finally:
            # 恢复UI状态
            self.root.after(0, self.finish_processing)
    
    def finish_processing(self):
        """完成处理后的UI恢复"""
        self.progress.stop()
        self.process_button.config(state='normal')
    
    # 以下是从原始代码移植的计算逻辑
    def time_to_minutes(self, t):
        """将datetime.time对象转换为分钟数"""
        return t.hour * 60 + t.minute

    def minutes_to_hours(self, mins):
        """将分钟数转换为小时（保留两位小数，向下取整）"""
        val = mins / 60
        return math.floor(val * 100) / 100

    def hours_to_hour_min_str(self, hours_float):
        """将小时浮点数转换为'X小时Y分钟'的字符串"""
        total_minutes = int(math.floor(hours_float * 60))
        h = total_minutes // 60
        m = total_minutes % 60
        return f"{h}小时{m}分钟"

    def parse_times(self, times_cell):
        """解析单元格中的打卡时间字符串，返回datetime.time对象列表"""
        times = []
        if pd.isna(times_cell):
            return []
        if isinstance(times_cell, str):
            if times_cell.strip() == '--' or times_cell.strip() == '':
                return []
            for t in re.split(r'[、,，\s]+', times_cell.strip()):
                if t in ('', '--'):
                    continue
                t = re.sub(r'\(.*?\)', '', t)
                t = t.strip()
                if not t:
                    continue
                for fmt in self.TIME_FORMATS:
                    try:
                        times.append(datetime.strptime(t, fmt).time())
                        break
                    except:
                        continue
        elif isinstance(times_cell, (datetime, pd.Timestamp)):
            times.append(times_cell.time())
        elif isinstance(times_cell, (float, int)):
            base_date = datetime(1899, 12, 30)
            dt = base_date + pd.to_timedelta(times_cell, unit='D')
            times.append(dt.time())
        else:
            try:
                times.append(times_cell)
            except:
                pass
        return sorted(times)

    def calculate_attendance_hours(self, times):
        """根据打卡时间列表计算出勤时间和加班时间（小时）"""
        if not times:
            return 0, 0

        first_time = min(times)
        last_time = max(times)

        morning_start = max(first_time, self.WORK_START)
        morning_end = self.MORNING_BREAK_START

        afternoon_start = self.LUNCH_END
        afternoon_end = min(last_time, self.WORK_END)

        morning_minutes = max(0, self.time_to_minutes(morning_end) - self.time_to_minutes(morning_start))
        afternoon_minutes = max(0, self.time_to_minutes(afternoon_end) - self.time_to_minutes(afternoon_start))

        attendance_minutes = morning_minutes + afternoon_minutes

        overtime_minutes = 0
        if last_time > self.OVERTIME_START:
            overtime_minutes = self.time_to_minutes(last_time) - self.time_to_minutes(self.OVERTIME_START)

        return self.minutes_to_hours(attendance_minutes), self.minutes_to_hours(overtime_minutes)

    def calculate_attendance(self, file_path, sheet_name):
        """主要的考勤计算逻辑"""
        self.log_message("正在读取Excel文件...")
        
        # 读取Excel文件
        df = pd.read_excel(file_path, sheet_name=sheet_name, header=3)
        df.columns = [str(col).replace('\n', '').strip() for col in df.columns]

        employee_col = df.columns[0]
        day_cols = df.columns[5:36]  # F~AJ列，对应1~31号

        self.log_message(f"找到 {len(df)} 行数据")
        self.log_message("开始计算考勤数据...")

        excel_rows = []

        for idx, row in df.iterrows():
            employee = row[employee_col]
            if pd.isna(employee):
                continue

            self.log_message(f"处理员工: {employee}")

            row_raw = {'员工': employee}
            row_attendance = {'员工': ''}
            row_overtime = {'员工': ''}

            for day_col in day_cols:
                times_cell = row[day_col]
                if (not isinstance(times_cell, str) and pd.isna(times_cell)) or (isinstance(times_cell, str) and times_cell.strip() in ('', '--')):
                    attendance_hours = 0
                    overtime_hours = 0
                    original_data = '' if pd.isna(times_cell) else times_cell
                else:
                    times = self.parse_times(times_cell)
                    attendance_hours, overtime_hours = self.calculate_attendance_hours(times)
                    original_data = times_cell if isinstance(times_cell, str) else str(times_cell)

                row_raw[str(day_col)] = original_data
                row_attendance[str(day_col)] = f"{attendance_hours}"
                row_overtime[str(day_col)] = f"{overtime_hours}"

            excel_rows.extend([row_raw, row_attendance, row_overtime])

        self.log_message("生成输出文件...")
        
        # 生成输出文件名
        input_path = Path(file_path)
        output_filename = f"{input_path.stem}_考勤统计_三行格式.xlsx"
        output_path = input_path.parent / output_filename
        
        # 生成DataFrame并写入Excel
        excel_df = pd.DataFrame(excel_rows)
        cols = ['员工'] + [str(col) for col in day_cols]
        excel_df = excel_df[cols]
        excel_df.to_excel(output_path, index=False)
        
        return str(output_path)

    def run(self):
        """运行GUI应用"""
        self.root.mainloop()

def main():
    """主函数"""
    app = AttendanceCalculatorGUI()
    app.run()

if __name__ == '__main__':
    main()