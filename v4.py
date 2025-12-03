import csv
import math
import random
import heapq
from copy import deepcopy
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import os
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
import threading
import chardet  # 用于自动检测文件编码

# 样式配置
STYLES = {
    "header_green": PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid"),
    "row1": PatternFill(start_color="D8BFD8", end_color="D8BFD8", fill_type="solid"),
    "row2": PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid"),
    "mean": PatternFill(start_color="FFFFE0", end_color="FFFFE0", fill_type="solid")
}

def detect_encoding(filename):
    """检测文件编码"""
    with open(filename, 'rb') as f:
        result = chardet.detect(f.read(10000))
    return result['encoding'] or 'utf-8'

def detect_delimiter(filename):
    """检测文件分隔符（逗号或制表符）"""
    encoding = detect_encoding(filename)
    with open(filename, 'r', encoding=encoding) as f:
        first_line = f.readline()
        if '\t' in first_line:
            return '\t'
        else:
            return ','

def load_data(filename):
    """读取CSV数据，自动检测分隔符和编码"""
    try:
        encoding = detect_encoding(filename)
        delimiter = detect_delimiter(filename)
        data = []
        with open(filename, 'r', encoding=encoding) as f:
            reader = csv.reader(f, delimiter=delimiter)
            headers = next(reader)  # 跳过标题行
            for row_num, row in enumerate(reader, 2):  # 行号从2开始（标题是1）
                if len(row) >= 5:
                    try:
                        animal_no = row[0].strip()
                        bw = float(row[1].strip())
                        a = float(row[2].strip())
                        b = float(row[3].strip())
                        tumor_size = float(row[4].strip())
                        data.append({
                            'animal_no': animal_no,
                            'bw': bw,
                            'a': a,
                            'b': b,
                            'tumor_size': tumor_size
                        })
                    except ValueError as e:
                        log_message(f"警告: 跳过无法解析的行 {row_num}: {row} - 错误: {e}")
        log_message(f"成功读取 {len(data)} 条数据")
        return data
    except Exception as e:
        log_message(f"读取数据文件出错: {str(e)}")
        raise

def calculate_group_statistics(groups):
    """计算每组肿瘤大小的均值、标准差、均值极差和标准差极差"""
    means = []
    stds = []
    
    for group in groups:
        tumor_sizes = [animal['tumor_size'] for animal in group]
        if len(tumor_sizes) > 0:
            mean = sum(tumor_sizes) / len(tumor_sizes)
            means.append(mean)
            variance = sum((x - mean) **2 for x in tumor_sizes) / (len(tumor_sizes)-1)
            std = math.sqrt(variance)
            stds.append(std)
    
    if len(means) < 2:
        return means, stds, float('inf'), float('inf')
    
    mean_range = max(means) - min(means)
    std_range = max(stds) - min(stds) if len(stds) > 0 else 0
    
    return means, stds, mean_range, std_range

def simulated_annealing_grouping(data, group_config, initial_temp=1000, cooling_rate=0.95, 
                                iterations=1000):
    """模拟退火优化分组算法，仅基于肿瘤大小进行优化"""
    current_groups = initialize_groups(data, group_config)
    current_cost = calculate_energy(current_groups)
    best_groups = deepcopy(current_groups)
    best_cost = current_cost
    temp = initial_temp
    
    for i in range(iterations):
        # 生成邻域解，减少深拷贝提高性能
        g1, g2 = random.sample(range(len(current_groups)), 2)
        if len(current_groups[g1]) == 0 or len(current_groups[g2]) == 0:
            continue
            
        idx1 = random.randint(0, len(current_groups[g1])-1)
        idx2 = random.randint(0, len(current_groups[g2])-1)
        
        # 交换元素生成邻域解
        current_groups[g1][idx1], current_groups[g2][idx2] = current_groups[g2][idx2], current_groups[g1][idx1]
        neighbor_cost = calculate_energy(current_groups)
        
        cost_diff = neighbor_cost - current_cost
        accept_prob = math.exp(-cost_diff / temp) if cost_diff > 0 else 1.0
        
        if accept_prob <= random.random():
            # 不接受解，交换回来
            current_groups[g1][idx1], current_groups[g2][idx2] = current_groups[g2][idx2], current_groups[g1][idx1]
        else:
            current_cost = neighbor_cost
            if current_cost < best_cost:
                best_groups = deepcopy(current_groups)
                best_cost = current_cost
                
        temp *= cooling_rate
        
    # 计算最终统计信息
    means, stds, mean_range, std_range = calculate_group_statistics(best_groups)
    
    return best_groups, best_cost, means, stds, mean_range, std_range

def initialize_groups(data, group_config):
    """初始化分组结构，基于肿瘤大小进行初始化"""
    groups = [[] for _ in group_config]
    heap = [(0.0, i) for i, size in enumerate(group_config) if size > 0]
    heapq.heapify(heap)
    
    # 按肿瘤大小排序
    sorted_data = sorted(data, key=lambda x: x['tumor_size'], reverse=True)
    for animal in sorted_data[:sum(group_config)]:
        current_sum, idx = heapq.heappop(heap)
        if len(groups[idx]) < group_config[idx]:
            groups[idx].append(animal)
            new_sum = current_sum + animal['tumor_size']  # 使用肿瘤大小
            if len(groups[idx]) < group_config[idx]:
                heapq.heappush(heap, (new_sum, idx))
    return groups

def calculate_energy(groups):
    """计算能量函数（仅基于肿瘤大小）"""
    # 计算每组的平均肿瘤大小
    averages = [sum(x['tumor_size'] for x in g)/len(g) for g in groups if len(g) > 0]
    # 目标是最小化各组平均肿瘤大小的极差
    return max(averages) - min(averages) if len(averages) >= 2 else float('inf')

def create_excel_report(groups, filename="分组结果.xlsx"):
    """生成包含均值的专业实验报告"""
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "Experiment Report"

        # 设置专业表头
        headers = ["Cage.", "No.", "BW(g)", "a (mm)", "b (mm)", "TV(mm3)", "Mean TV(mm3)"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            ws.column_dimensions[get_column_letter(col)].width = 12

        current_row = 2
        # 按实验组编号排序
        sorted_groups = sorted(enumerate(groups, 1), key=lambda x: x[0])
        for group_idx, group in sorted_groups:
            group_header_row = current_row
            
            # 写入组数据
            for animal in group:
                ws.cell(current_row, 1, f"Group {group_idx}")  # Cage列
                ws.cell(current_row, 2, animal['animal_no'])   # No.
                ws.cell(current_row, 3, animal['bw'])          # BW(g)
                ws.cell(current_row, 4, animal['a'])           # a (mm)
                ws.cell(current_row, 5, animal['b'])           # b (mm)
                ws.cell(current_row, 6, animal['tumor_size'])   # TV(mm3)
                current_row += 1

            # 合并Cage列
            ws.merge_cells(
                start_row=group_header_row,
                end_row=current_row-1,
                start_column=1,
                end_column=1
            )

            # 添加肿瘤大小均值行
            avg_tumor = sum(a['tumor_size'] for a in group) / len(group)
            ws.merge_cells(
                start_row=current_row,
                end_row=current_row,
                start_column=1,
                end_column=6
            )
            ws.cell(current_row, 1, f"Mean Tumor Size for Group {group_idx}")
            ws.cell(current_row, 7, avg_tumor).number_format = '0.00'
            current_row += 2  # 组间间隔
        
        # 检查文件是否存在
        if os.path.exists(filename):
            if not messagebox.askyesno("文件已存在", f"{filename} 已存在，是否覆盖？"):
                return False
                
        wb.save(filename)
        log_message(f"文件已生成：{filename}")
        return True
    except Exception as e:
        log_message(f"生成Excel报告出错: {str(e)}")
        raise

def export_diff_to_excel(diff_data, filename="left_groups.xlsx"):
    """将差集数据导出到Excel"""
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "差集报告"
        
        headers = ["Animal No", "BW(g)", "a(mm)", "b(mm)", "Tumor Size"]
        ws.append(headers)
        for col in range(1, 6):
            ws.cell(row=1, column=col).fill = STYLES["header_green"]
        
        for idx, animal in enumerate(diff_data, start=2):
            fill = STYLES["row1"] if idx % 2 == 0 else STYLES["row2"]
            ws.append([
                animal['animal_no'],
                animal['bw'],
                animal['a'],
                animal['b'],
                animal['tumor_size']
            ])
            for col in range(1, 6):
                ws.cell(row=idx, column=col).fill = fill
        
        for col in ['A', 'B', 'C', 'D', 'E']:
            ws.column_dimensions[col].width = 15
        
        # 检查文件是否存在
        if os.path.exists(filename):
            if not messagebox.askyesno("文件已存在", f"{filename} 已存在，是否覆盖？"):
                return False
                
        wb.save(filename)
        log_message(f"差集报告已生成：{filename}")
        return True
    except Exception as e:
        log_message(f"生成差集报告出错: {str(e)}")
        raise

class RedirectText:
    """用于将控制台输出重定向到Tkinter文本框"""
    def __init__(self, text_widget):
        self.text_widget = text_widget
        self.buffer = ""

    def write(self, string):
        self.buffer += string
        # 在主线程中更新UI
        self.text_widget.after(0, self.flush)
        
    def flush(self):
        self.text_widget.insert(tk.END, self.buffer)
        self.text_widget.see(tk.END)
        self.buffer = ""

    def isatty(self):
        return False

class AnimalGroupingApp:
    def __init__(self, root):
        self.root = root
        self.root.title("艾力斯-动物实验分组优化工具")
        self.root.geometry("800x600")
        self.root.minsize(800, 600)
        
        # 变量
        self.data_file = tk.StringVar()
        self.config_file = tk.StringVar()
        self.iterations = tk.IntVar(value=10000)
        self.runs = tk.IntVar(value=50)
        self.initial_temp = tk.IntVar(value=1000)
        self.cooling_rate = tk.DoubleVar(value=0.95)
        self.report_file = tk.StringVar(value="SA_Grouping_Report.xlsx")
        self.diff_file = tk.StringVar(value="left_groups.xlsx")
        
        # 进度条
        self.progress = ttk.Progressbar(root, orient=tk.HORIZONTAL, length=400, mode='determinate')
        
        # 状态标签
        self.status_label = tk.Label(root, text="准备就绪", relief=tk.SUNKEN, anchor=tk.W)
        
        # 创建日志文本框
        self.log_text = scrolledtext.ScrolledText(root, wrap=tk.WORD, width=80, height=10)
        self.log_text.config(state=tk.DISABLED)
        
        # 重定向stdout到日志文本框
        global log_message
        log_message = self.log_message
        
        # 添加新变量存储所有运行结果
        self.all_results = []  # 存储每次运行的结果 (groups, mean_range, std_range, means, stds)
        self.selected_result_index = -1  # 用户选择的运行结果索引
        
        self.create_widgets()
        
    def create_widgets(self):
        # 主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 创建笔记本（标签页）
        notebook = ttk.Notebook(main_frame)
        notebook.pack(fill=tk.BOTH, expand=True, pady=5)
        
        # 基本设置标签页
        basic_frame = ttk.Frame(notebook, padding="10")
        notebook.add(basic_frame, text="基本设置")
        
        # 高级设置标签页
        advanced_frame = ttk.Frame(notebook, padding="10")
        notebook.add(advanced_frame, text="高级参数")
        
        # 日志标签页
        log_frame = ttk.Frame(notebook, padding="10")
        notebook.add(log_frame, text="运行日志")
        self.log_text.pack(in_=log_frame, fill=tk.BOTH, expand=True)
        
        # === 基本设置标签页 ===
        # 数据文件选择
        ttk.Label(basic_frame, text="数据文件:").grid(row=0, column=0, sticky=tk.W, pady=5)
        ttk.Entry(basic_frame, textvariable=self.data_file, width=50).grid(row=0, column=1, padx=5)
        ttk.Button(basic_frame, text="浏览", command=self.browse_data_file).grid(row=0, column=2)
        
        # 配置文件选择
        ttk.Label(basic_frame, text="分组配置:").grid(row=1, column=0, sticky=tk.W, pady=5)
        ttk.Entry(basic_frame, textvariable=self.config_file, width=50).grid(row=1, column=1, padx=5)
        ttk.Button(basic_frame, text="浏览", command=self.browse_config_file).grid(row=1, column=2)
        
        # 优化运行次数
        ttk.Label(basic_frame, text="优化运行次数:").grid(row=2, column=0, sticky=tk.W, pady=5)
        ttk.Entry(basic_frame, textvariable=self.runs, width=20, 
                 validate="key", validatecommand=(self.root.register(self.validate_positive_int), "%P")).grid(
                 row=2, column=1, sticky=tk.W, padx=5)
        
        # 报告文件名
        ttk.Label(basic_frame, text="报告文件名:").grid(row=3, column=0, sticky=tk.W, pady=5)
        ttk.Entry(basic_frame, textvariable=self.report_file, width=20).grid(row=3, column=1, sticky=tk.W, padx=5)
        
        # 差集文件名
        ttk.Label(basic_frame, text="差集文件名:").grid(row=4, column=0, sticky=tk.W, pady=5)
        ttk.Entry(basic_frame, textvariable=self.diff_file, width=20).grid(row=4, column=1, sticky=tk.W, padx=5)
        
        # === 高级设置标签页 ===
        # 迭代次数
        ttk.Label(advanced_frame, text="模拟退火迭代次数:").grid(row=0, column=0, sticky=tk.W, pady=5)
        ttk.Entry(advanced_frame, textvariable=self.iterations, width=20,
                 validate="key", validatecommand=(self.root.register(self.validate_positive_int), "%P")).grid(
                 row=0, column=1, sticky=tk.W, padx=5)
        
        # 初始温度
        ttk.Label(advanced_frame, text="初始温度:").grid(row=1, column=0, sticky=tk.W, pady=5)
        ttk.Entry(advanced_frame, textvariable=self.initial_temp, width=20,
                 validate="key", validatecommand=(self.root.register(self.validate_positive_int), "%P")).grid(
                 row=1, column=1, sticky=tk.W, padx=5)
        
        # 冷却率
        ttk.Label(advanced_frame, text="冷却率 (0.8-0.99):").grid(row=2, column=0, sticky=tk.W, pady=5)
        ttk.Entry(advanced_frame, textvariable=self.cooling_rate, width=20,
                 validate="key", validatecommand=(self.root.register(self.validate_cooling_rate), "%P")).grid(
                 row=2, column=1, sticky=tk.W, padx=5)
        
        # 运行按钮 (放在主框架中)
        button_frame = ttk.Frame(main_frame)
        button_frame.pack(fill=tk.X, pady=10)
        ttk.Button(button_frame, text="开始分组优化", command=self.start_grouping).pack(side=tk.LEFT, padx=5)
        self.select_button = ttk.Button(button_frame, text="选择并保存结果", command=self.select_result, state=tk.DISABLED)
        self.select_button.pack(side=tk.LEFT, padx=5)
        
        # 进度条和状态
        progress_frame = ttk.Frame(main_frame)
        progress_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(progress_frame, text="进度:").pack(side=tk.LEFT, padx=5)
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        
        self.status_label.pack(fill=tk.X, pady=5)
        
        # 配置网格权重
        for frame in [basic_frame, advanced_frame]:
            frame.columnconfigure(1, weight=1)
    
    def validate_positive_int(self, value):
        """验证正整数输入"""
        if not value:  # 允许空值，之后会检查
            return True
        try:
            num = int(value)
            return num > 0
        except ValueError:
            return False
    
    def validate_cooling_rate(self, value):
        """验证冷却率（0.8-0.99之间）"""
        if not value:
            return True
        try:
            num = float(value)
            return 0.8 <= num <= 0.99
        except ValueError:
            return False
    
    def browse_data_file(self):
        filename = filedialog.askopenfilename(
            title="选择数据文件",
            filetypes=[("CSV文件", "*.csv"), ("文本文件", "*.txt"), ("所有文件", "*.*")]
        )
        if filename:
            self.data_file.set(filename)
            
    def browse_config_file(self):
        filename = filedialog.askopenfilename(
            title="选择分组配置文件",
            filetypes=[("CSV文件", "*.csv"), ("文本文件", "*.txt"), ("所有文件", "*.*")]
        )
        if filename:
            self.config_file.set(filename)
    
    def log_message(self, message):
        """在日志文本框中显示消息"""
        self.log_text.after(0, self._update_log, message)
    
    def _update_log(self, message):
        """实际更新日志的方法，在主线程中执行"""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
    
    def update_status(self, text):
        """更新状态标签"""
        self.status_label.config(text=text)
    
    def update_progress(self, value):
        """更新进度条"""
        self.progress['value'] = value
            
    def start_grouping(self):
        # 验证输入
        if not self.data_file.get():
            messagebox.showerror("错误", "请选择数据文件")
            return
            
        if not self.config_file.get():
            messagebox.showerror("错误", "请选择分组配置文件")
            return
            
        if not os.path.exists(self.data_file.get()):
            messagebox.showerror("错误", "数据文件不存在")
            return
            
        if not os.path.exists(self.config_file.get()):
            messagebox.showerror("错误", "分组配置文件不存在")
            return
            
        # 验证数值输入
        try:
            if self.iterations.get() <= 0:
                messagebox.showerror("错误", "迭代次数必须为正数")
                return
                
            if self.runs.get() <= 0:
                messagebox.showerror("错误", "运行次数必须为正数")
                return
                
            if self.initial_temp.get() <= 0:
                messagebox.showerror("错误", "初始温度必须为正数")
                return
                
            if not (0.8 <= self.cooling_rate.get() <= 0.99):
                messagebox.showerror("错误", "冷却率必须在0.8-0.99之间")
                return
        except tk.TclError:
            messagebox.showerror("错误", "请输入有效的数值")
            return
            
        # 禁用按钮，防止重复点击
        self.root.config(cursor="watch")
        for widget in self.root.winfo_children():
            if isinstance(widget, ttk.Button):
                widget.config(state="disabled")
                
        # 在新线程中运行分组算法
        threading.Thread(target=self.run_grouping, daemon=True).start()
        
    def run_grouping(self):
        try:
            # 更新状态
            self.root.after(0, self.update_status, "正在读取分组配置...")
            
            # 读取分组配置
            group_config = []
            try:
                with open(self.config_file.get(), "r") as f:
                    for line_num, line in enumerate(f, 1):
                        line = line.strip()
                        if not line:
                            continue
                        try:
                            group_config.append(int(line))
                        except ValueError:
                            raise ValueError(f"配置文件第 {line_num} 行不是有效整数: {line}")
                self.root.after(0, self.log_message, f"分组配置: {group_config}")
            except Exception as e:
                self.root.after(0, messagebox.showerror, "错误", f"读取配置文件失败: {str(e)}")
                self._restore_ui()
                return
            
            # 读取数据
            self.root.after(0, self.update_status, "正在读取数据文件...")
            try:
                data = load_data(self.data_file.get())
            except Exception as e:
                self.root.after(0, messagebox.showerror, "错误", f"读取数据文件失败: {str(e)}")
                self._restore_ui()
                return
            
            # 校验数据量
            required_num = sum(group_config)
            available_num = len(data)
            if required_num > available_num:
                self.root.after(0, messagebox.showerror, "错误", 
                               f"分组需求 {required_num} 只动物，但数据仅包含 {available_num} 只\n"
                               "可能原因：\n"
                               "1. 配置文件中配置的总数超过实际数据量\n"
                               "2. 数据文件记录不完整")
                self._restore_ui()
                return
            
            # 配置进度条
            self.root.after(0, self.progress.config, {"maximum": self.runs.get()})
            
            # 运行优化算法
            self.all_results = []  # 清空之前的结果
            best_groups = []
            best_mean_range = float('inf')
            best_std_range = float('inf')
            self.root.after(0, self.update_status, "正在进行分组优化...")
            
            for i in range(self.runs.get()):
                groups, cost, means, stds, mean_range, std_range = simulated_annealing_grouping(
                    data, group_config, 
                    initial_temp=self.initial_temp.get(),
                    cooling_rate=self.cooling_rate.get(),
                    iterations=self.iterations.get()
                )
                
                # 存储结果
                self.all_results.append({
                    'groups': groups,
                    'mean_range': mean_range,
                    'std_range': std_range,
                    'means': means,
                    'stds': stds
                })
                
                # 更新最佳结果
                if mean_range < best_mean_range or (mean_range == best_mean_range and std_range < best_std_range):
                    best_groups = groups
                    best_mean_range = mean_range
                    best_std_range = std_range
                
                # 显示本次运行统计信息
                self.root.after(0, self.log_message, 
                               f"运行 {i+1}/{self.runs.get()}: 均值极差={mean_range:.4f}, SD极差={std_range:.4f}")
                
                # 更新进度（线程安全方式）
                self.root.after(0, self.update_progress, i + 1)
                self.root.after(0, self.update_status, 
                               f"运行 {i+1}/{self.runs.get()}: 当前最佳均值极差={best_mean_range:.4f}, SD极差={best_std_range:.4f}")
            
            # 启用结果选择按钮
            self.root.after(0, self.select_button.config, {"state": tk.NORMAL})
            
            # 完成
            self.root.after(0, self.update_status, "分组完成！请选择并保存结果")
            self.root.after(0, messagebox.showinfo, "完成", 
                           f"分组优化已完成！共运行 {self.runs.get()} 次\n"
                           f"最佳均值极差: {best_mean_range:.4f}\n"
                           f"最佳SD极差: {best_std_range:.4f}\n"
                           "请点击'选择并保存结果'按钮选择要保存的分组")
                
        except Exception as e:
            self.root.after(0, messagebox.showerror, "错误", f"分组过程中发生错误: {str(e)}")
            self.root.after(0, self.update_status, "发生错误")
        finally:
            # 恢复界面
            self._restore_ui()
    
    def _restore_ui(self):
        """恢复UI状态"""
        self.root.after(0, lambda: self.root.config(cursor=""))
        self.root.after(0, lambda: self.progress.config(value=0))
        
        def enable_buttons():
            for widget in self.root.winfo_children():
                if isinstance(widget, ttk.Button):
                    widget.config(state="normal")
        
        self.root.after(0, enable_buttons)
        
    def select_result(self):
        """创建新窗口让用户选择要保存的结果"""
        if not self.all_results:
            messagebox.showerror("错误", "没有可用的分组结果")
            return
            
        # 创建选择窗口
        select_window = tk.Toplevel(self.root)
        select_window.title("选择分组结果")
        select_window.geometry("800x600")
        
        # 排序状态变量（使用字符串表示状态：None表示不排序，'asc'表示升序，'desc'表示降序）
        self.sort_sd_state = tk.StringVar(value="none")
        
        # 创建表格显示结果
        tree = ttk.Treeview(select_window, columns=("Run", "MeanRange", "SDRange", "GroupMeans", "GroupSDs"), show="headings")
        tree.heading("Run", text="运行序号")
        tree.heading("MeanRange", text="均值极差")
        tree.heading("SDRange", text="SD极差")
        tree.heading("GroupMeans", text="各组均值")
        tree.heading("GroupSDs", text="各组SD")
        
        tree.column("Run", width=80)
        tree.column("MeanRange", width=100)
        tree.column("SDRange", width=100)
        tree.column("GroupMeans", width=250)
        tree.column("GroupSDs", width=250)
        
        # 插入数据的函数（支持排序）
        def insert_data(sort_by_sd=None):
            # 清空现有数据
            for item in tree.get_children():
                tree.delete(item)
            # 准备数据，添加索引用于排序后恢复运行序号
            data_with_index = [(i, result) for i, result in enumerate(self.all_results)]
            # 排序处理
            if sort_by_sd == 'asc':
                # 按SD极差升序
                data_with_index.sort(key=lambda x: x[1]['std_range'])
            elif sort_by_sd == 'desc':
                # 按SD极差降序
                data_with_index.sort(key=lambda x: x[1]['std_range'], reverse=True)
            
            # 插入数据
            for idx, (orig_index, result) in enumerate(data_with_index):
                means_str = ", ".join(f"{m:.2f}" for m in result['means'])
                stds_str = ", ".join(f"{s:.2f}" for s in result['stds'])
                # 显示原始运行序号（orig_index+1），排序后序号不变
                tree.insert("", "end", values=(
                    orig_index + 1, 
                    f"{result['mean_range']:.4f}", 
                    f"{result['std_range']:.4f}",
                    means_str,
                    stds_str
                ), tags=(str(orig_index),))  # 用标签存储原始索引
        
        # 初始插入数据（不排序）
        insert_data()
        
        # 排序按钮点击事件
        def toggle_sd_sort():
            current_state = self.sort_sd_state.get()
            if current_state == "none":
                # 首次点击：按SD升序
                self.sort_sd_state.set("asc")
                insert_data(sort_by_sd="asc")
                sort_btn.config(text="按SD极差降序")
            elif current_state == "asc":
                # 已升序，切换为降序
                self.sort_sd_state.set("desc")
                insert_data(sort_by_sd="desc")
                sort_btn.config(text="不按SD极差排序")
            else:
                # 已降序，切换为不排序
                self.sort_sd_state.set("none")
                insert_data(sort_by_sd=None)
                sort_btn.config(text="按SD极差排序")
        
        # 排序按钮
        sort_frame = ttk.Frame(select_window)
        sort_frame.pack(fill=tk.X, padx=10, pady=5)
        sort_btn = ttk.Button(sort_frame, text="按SD极差排序", command=toggle_sd_sort)
        sort_btn.pack(side=tk.LEFT)
        
        tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # 添加选择按钮
        def on_select():
            selected_item = tree.focus()
            if not selected_item:
                messagebox.showerror("错误", "请选择一个结果")
                return
                
            item = tree.item(selected_item)
            values = item['values']
            run_index = int(values[0]) - 1  # 从0开始的索引
            
            if 0 <= run_index < len(self.all_results):
                self.selected_result_index = run_index
                self.save_selected_result()
                select_window.destroy()
        
        btn_frame = ttk.Frame(select_window)
        btn_frame.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Button(btn_frame, text="选择并保存", command=on_select).pack(side=tk.RIGHT)
        ttk.Button(btn_frame, text="取消", command=select_window.destroy).pack(side=tk.RIGHT, padx=5)
    
    def save_selected_result(self):
        """保存用户选择的结果"""
        if self.selected_result_index < 0 or self.selected_result_index >= len(self.all_results):
            messagebox.showerror("错误", "无效的选择")
            return
            
        result = self.all_results[self.selected_result_index]
        
        # 生成报告
        self.root.after(0, self.update_status, "正在生成报告...")
        report_success = False
        diff_success = False
        
        try:
            report_success = create_excel_report(result['groups'], self.report_file.get())
        except Exception as e:
            self.root.after(0, messagebox.showerror, "错误", f"生成报告失败: {str(e)}")
        
        # 计算差集
        try:
            data = load_data(self.data_file.get())
            grouped_animals = [animal for group in result['groups'] for animal in group]
            grouped_ids = {a['animal_no'] for a in grouped_animals}
            diff = [a for a in data if a['animal_no'] not in grouped_ids]
            
            if diff:
                try:
                    diff_success = export_diff_to_excel(diff, self.diff_file.get())
                    if diff_success:
                        self.root.after(0, messagebox.showinfo, "提示", 
                                       f"已生成未分组数据文件：{self.diff_file.get()}")
                except Exception as e:
                    self.root.after(0, messagebox.showerror, "错误", f"生成差集文件失败: {str(e)}")
        except Exception as e:
            self.root.after(0, messagebox.showerror, "错误", f"读取数据文件失败: {str(e)}")
        
        # 完成
        self.root.after(0, self.update_status, "结果已保存！")
        if report_success:
            self.root.after(0, messagebox.showinfo, "完成", 
                           f"分组结果已保存至：{self.report_file.get()}\n"
                           f"均值极差: {result['mean_range']:.4f}\n"
                           f"SD极差: {result['std_range']:.4f}")
        else:
            self.root.after(0, messagebox.showinfo, "完成", "结果保存失败")

if __name__ == "__main__":
    root = tk.Tk()
    app = AnimalGroupingApp(root)
    root.mainloop()
