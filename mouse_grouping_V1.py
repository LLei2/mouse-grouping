import csv
import math
import random
import heapq
from copy import deepcopy
from openpyxl import Workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter

# 样式配置
STYLES = {
    "header_green": PatternFill(start_color="90EE90", end_color="90EE90", fill_type="solid"),
    "row1": PatternFill(start_color="D8BFD8", end_color="D8BFD8", fill_type="solid"),
    "row2": PatternFill(start_color="ADD8E6", end_color="ADD8E6", fill_type="solid"),
    "mean": PatternFill(start_color="FFFFE0", end_color="FFFFE0", fill_type="solid")
}

def load_data(filename):
    """读取CSV数据"""
    data = []
    with open(filename, 'r', encoding='utf-8') as f:
        reader = csv.reader(f, delimiter=',')
        headers = next(reader)  # 跳过标题行
        for row in reader:
            if len(row) >= 5:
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
    print(f"成功读取 {len(data)} 条数据")
    return data

def simulated_annealing_grouping(data, group_config, initial_temp=1000, cooling_rate=0.95, iterations=1000):
    """模拟退火优化分组算法"""
    current_groups = initialize_groups(data, group_config)
    current_cost = calculate_energy(current_groups)
    best_groups = deepcopy(current_groups)
    best_cost = current_cost
    temp = initial_temp
    
    for i in range(iterations):
        neighbor_groups = get_neighbor(current_groups, group_config)
        neighbor_cost = calculate_energy(neighbor_groups)
        
        cost_diff = neighbor_cost - current_cost
        accept_prob = math.exp(-cost_diff / temp) if cost_diff > 0 else 1.0
        
        if accept_prob > random.random():
            current_groups = neighbor_groups
            current_cost = neighbor_cost
            if current_cost < best_cost:
                best_groups = deepcopy(current_groups)
                best_cost = current_cost
        temp *= cooling_rate
        
    return best_groups, best_cost

def initialize_groups(data, group_config):
    """初始化分组结构"""
    groups = [[] for _ in group_config]
    heap = [(0.0, i) for i, size in enumerate(group_config) if size > 0]
    heapq.heapify(heap)
    
    sorted_data = sorted(data, key=lambda x: x['tumor_size'], reverse=True)
    for animal in sorted_data[:sum(group_config)]:
        current_sum, idx = heapq.heappop(heap)
        if len(groups[idx]) < group_config[idx]:
            groups[idx].append(animal)
            new_sum = current_sum + animal['tumor_size']
            if len(groups[idx]) < group_config[idx]:
                heapq.heappush(heap, (new_sum, idx))
    return groups

def get_neighbor(groups, group_config):
    """生成邻域解：交换两个组的随机元素"""
    new_groups = deepcopy(groups)
    valid_groups = [i for i, g in enumerate(new_groups) if len(g) > 0]
    if len(valid_groups) < 2:
        return new_groups
    
    g1, g2 = random.sample(valid_groups, 2)
    max_swap = min(len(new_groups[g1]), len(new_groups[g2]))
    if max_swap == 0:
        return new_groups
    
    swap_count = random.randint(1, min(2, max_swap))
    for _ in range(swap_count):
        idx1 = random.randint(0, len(new_groups[g1])-1)
        idx2 = random.randint(0, len(new_groups[g2])-1)
        new_groups[g1][idx1], new_groups[g2][idx2] = new_groups[g2][idx2], new_groups[g1][idx1]
    return new_groups

def calculate_energy(groups):
    """计算能量函数（目标是最小化均值极差）"""
    averages = [sum(x['tumor_size'] for x in g)/len(g) for g in groups if len(g) > 0]
    return max(averages) - min(averages) if len(averages) >= 2 else float('inf')

def create_excel_report(groups, filename="分组结果.xlsx"):
    """生成包含均值的专业实验报告"""
    wb = Workbook()
    ws = wb.active
    ws.title = "Experiment Report"

    # 设置专业表头
    headers = ["Cage.", "No.", "BW(g)", "a (mm)", "b (mm)", "TV(mm3)", "Mean(mm3)"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        ws.column_dimensions[get_column_letter(col)].width = 12

    current_row = 2
    num=0
    # 按实验组编号排序
    sorted_groups = sorted(enumerate(groups, 1), key=lambda x: x[0])
    for group_idx, group in sorted_groups:
        group_header_row = current_row
        num=num+1
        # 写入组数据
        for animal in group:
            ws.cell(current_row, 1, f"Group {num}")  # Cage列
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

        # 添加专业均值行
        avg = sum(a['tumor_size'] for a in group) / len(group)
        ws.merge_cells(
            start_row=current_row,
            end_row=current_row,
            start_column=1,
            end_column=6
        )
        ws.cell(current_row,7, avg).number_format = '0.00'
        current_row += 1  # 组间间隔
    
    wb.save(filename)
    print(f"文件已生成：{filename}")

def export_diff_to_excel(diff_data, filename="left_groups.xlsx"):
    """将差集数据导出到Excel"""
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
    
    wb.save(filename)
    print(f"差集报告已生成：{filename}")

if __name__ == "__main__":
    with open("group_config.csv", "r") as f:
        group_config = [int(line.strip()) for line in f if line.strip()]
    print("分组配置:", group_config)
    
    data = load_data("rawdata.csv")
    # ====== 新增校验逻辑 ======
    required_num = sum(group_config)
    available_num = len(data)
    if required_num > available_num:
        print(f"\033[1;31m错误：分组需求 {required_num} 只动物，但数据仅包含 {available_num} 只\033[0m")
        print("可能原因：")
        print("1. group_config.csv 中配置的总数超过实际数据量")
        print("2. rawdata.csv 文件数据记录不完整")
        exit(1)
    # ====== 校验结束 ======
    best_groups = []
    best_cost = float('inf')
    for i in range(50):
        groups, cost = simulated_annealing_grouping(data, group_config, iterations=10000)
        if cost < best_cost:
            best_groups = groups
            best_cost = cost
        print(f"Run {i+1}: Best Cost={best_cost:.4f}")
    
    create_excel_report(best_groups, "SA_Grouping_Report.xlsx")
    
    # 计算差集
    grouped_animals = [animal for group in best_groups for animal in group]
    grouped_ids = {a['animal_no'] for a in grouped_animals}
    diff = [a for a in data if a['animal_no'] not in grouped_ids]
    export_diff_to_excel(diff)