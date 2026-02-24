from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# 课程数据
courses = [
    {"name": "雲端化無線存取網路實務", "teacher": "劉恩成", "day": "週二", "start": 13, "end": 16},
    {"name": "工程數學", "teacher": "郭慶祥", "day": "週二", "start": 9, "end": 12},
    {"name": "體育", "teacher": "林柏化", "day": "週三", "start": 13, "end": 15},
    {"name": "影像處理概論", "teacher": "王柏仁", "day": "週五", "start": 13, "end": 16},
]

# 日期映射
days = ["週一", "週二", "週三", "週四", "週五"]
day_to_index = {day: idx + 2 for idx, day in enumerate(days)}  # 列号从2开始

# 时间范围 (09:00 - 17:00，8个小时段)
time_slots = [(h, h+1) for h in range(9, 17)]

# 检查冲突函数
def check_conflicts():
    conflicts = []
    for day in days:
        day_courses = [c for c in courses if c["day"] == day]
        for i, c1 in enumerate(day_courses):
            for c2 in day_courses[i+1:]:
                # 检查时间重叠
                if not (c1["end"] <= c2["start"] or c2["end"] <= c1["start"]):
                    conflicts.append((day, c1, c2))
                    print(f"衝突檢查：{day} - '{c1['name']}' (老師:{c1['teacher']}, {c1['start']:02d}:00~{c1['end']:02d}:00) 與 '{c2['name']}' (老師:{c2['teacher']}, {c2['start']:02d}:00~{c2['end']:02d}:00) 時間重疊")
    return conflicts

# 创建工作簿
wb = Workbook()
ws = wb.active
ws.title = "課表"

# 设置列宽
ws.column_dimensions['A'].width = 12
for col in range(2, 7):
    ws.column_dimensions[get_column_letter(col)].width = 20

# 设置表头
ws['A1'] = "時間"
for idx, day in enumerate(days):
    ws.cell(row=1, column=idx+2).value = day

# 填充时间
for row_idx, (start_hour, end_hour) in enumerate(time_slots, start=2):
    ws.cell(row=row_idx, column=1).value = f"{start_hour:02d}:00~{end_hour:02d}:00"

# 定义样式
center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# 记录已处理的课程，避免重复填充
processed_courses = set()

# 处理课程和合并单元格
for day_idx, day in enumerate(days):
    col = day_idx + 2
    day_courses = [c for c in courses if c["day"] == day]
    
    for course in day_courses:
        course_id = (course['name'], course['teacher'], course['day'], course['start'], course['end'])
        
        if course_id in processed_courses:
            continue
        
        # 计算行号：09:00为第2行，所以 start_row = (start_hour - 9) + 2
        start_row = (course["start"] - 9) + 2
        end_row = (course["end"] - 9) + 1
        
        # 合并单元格（如果课程跨越多个小时）
        if start_row < end_row:
            ws.merge_cells(
                start_row=start_row,
                start_column=col,
                end_row=end_row,
                end_column=col
            )
        
        # 设置内容（课名和老师，中间换行）
        cell = ws.cell(row=start_row, column=col)
        cell.value = f"{course['name']}\n{course['teacher']}教授"
        
        processed_courses.add(course_id)

# 应用样式到所有单元格
for row in ws.iter_rows(min_row=1, max_row=len(time_slots)+1, min_col=1, max_col=6):
    for cell in row:
        cell.alignment = center_align
        cell.border = border

# 检查冲突并标记为红色
conflicts = check_conflicts()
for day, c1, c2 in conflicts:
    col = day_to_index[day]
    # 冲突的小时范围
    conflict_start = max(c1["start"], c2["start"])
    conflict_end = min(c1["end"], c2["end"])
    
    for hour in range(conflict_start, conflict_end):
        row = (hour - 9) + 2
        cell = ws.cell(row=row, column=col)
        cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

# 设置行高
for row in range(2, len(time_slots) + 2):
    ws.row_dimensions[row].height = 40

# 保存文件
wb.save("timetable.xlsx")
print("課表已生成：timetable.xlsx")
