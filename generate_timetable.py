import openpyxl
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# 課程資料
courses = [
    {
        "name": "雲端化無線存取網路實務",
        "teacher": "劉恩成教授",
        "day": "週二",
        "start": "13:00",
        "end": "16:00"
    },
    {
        "name": "工程數學",
        "teacher": "郭慶祥教授",
        "day": "週二",
        "start": "09:00",
        "end": "12:00"
    },
    {
        "name": "電子學",
        "teacher": "吳長洲教授",
        "day": "週三",
        "start": "09:00",
        "end": "12:00"
    },
    {
        "name": "資料結構",
        "teacher": "邱機平教授",
        "day": "週四",
        "start": "13:00",
        "end": "16:00"
    }
]

# 時間區間
TIME_SLOTS = [
    "09:00~10:00",
    "10:00~11:00",
    "11:00~12:00",
    "12:00~13:00",
    "13:00~14:00",
    "14:00~15:00",
    "15:00~16:00",
    "16:00~17:00"
]
DAYS = ["週一", "週二", "週三", "週四", "週五"]

# 建立課表矩陣
schedule = {day: [None for _ in TIME_SLOTS] for day in DAYS}
conflicts = {day: [False for _ in TIME_SLOTS] for day in DAYS}

# 時間轉 slot index

def time_to_slot_idx(time):
    for idx, slot in enumerate(TIME_SLOTS):
        if slot.startswith(time):
            return idx
    return None

def get_slot_range(start, end):
    start_idx = time_to_slot_idx(start)
    end_idx = time_to_slot_idx(end)
    # end_idx: slot that starts with end, so need to include up to previous slot
    for idx, slot in enumerate(TIME_SLOTS):
        slot_start = slot.split("~")[0]
        if slot_start == end:
            end_idx = idx
    if end_idx is None:
        # find slot whose end matches end time
        for idx, slot in enumerate(TIME_SLOTS):
            slot_end = slot.split("~")[1]
            if slot_end == end:
                end_idx = idx
    return start_idx, end_idx

# 填入課程
for course in courses:
    day = course["day"]
    start = course["start"]
    end = course["end"]
    start_idx, end_idx = get_slot_range(start, end)
    for i in range(start_idx, end_idx):
        if schedule[day][i] is not None:
            conflicts[day][i] = True
            print(f"衝突：{day} {TIME_SLOTS[i]} 與 {schedule[day][i]['name']}、{course['name']} 重疊")
        schedule[day][i] = course

# 建立 Excel
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "課表"

# 欄位
ws.cell(row=1, column=1, value="時間")
for col, day in enumerate(DAYS, start=2):
    ws.cell(row=1, column=col, value=day)

# 時間欄
for row, slot in enumerate(TIME_SLOTS, start=2):
    ws.cell(row=row, column=1, value=slot)

# 格式
align = Alignment(horizontal="center", vertical="center", wrap_text=True)
border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin")
)
red_fill = PatternFill("solid", fgColor="FF0000")

# 填入課程與合併儲存格
for col, day in enumerate(DAYS, start=2):
    row = 2
    while row <= len(TIME_SLOTS) + 1:
        course = schedule[day][row - 2]
        if course is not None:
            # 計算合併範圍
            start_row = row
            end_row = row
            while end_row <= len(TIME_SLOTS) + 1 and schedule[day][end_row - 2] == course:
                end_row += 1
            # 合併儲存格
            ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row - 1, end_column=col)
            cell = ws.cell(row=start_row, column=col)
            cell.value = f"{course['name']}\n{course['teacher']}"
            cell.alignment = align
            cell.border = border
            # 衝突底色
            conflict = any(conflicts[day][i] for i in range(start_row - 2, end_row - 2))
            if conflict:
                cell.fill = red_fill
            row = end_row
        else:
            cell = ws.cell(row=row, column=col)
            cell.value = ""
            cell.alignment = align
            cell.border = border
            row += 1

# 欄寬
ws.column_dimensions[get_column_letter(1)].width = 13
for col in range(2, 7):
    ws.column_dimensions[get_column_letter(col)].width = 22

# 儲存
wb.save("timetable.xlsx")
print("課表已生成：timetable.xlsx")
