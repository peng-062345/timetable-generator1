#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill, Font
from openpyxl.utils import get_column_letter

# 課程資料
COURSES = [
    {
        "name": "雲端化無線存取網路實務",
        "teacher": "劉恩成",
        "times": [("Tuesday", "13:00", "15:50")]
    },
    {
        "name": "工程數學",
        "teacher": "郭慶祥",
        "times": [("Wednesday", "09:00", "11:50"), ("Friday", "08:00", "08:50")]
    },
    {
        "name": "電子實習",
        "teacher": "邱聰輝",
        "times": [("Tuesday", "08:00", "11:50")]
    },
    {
        "name": "常見小動物辨識入門",
        "teacher": "曾兆祥",
        "times": [("Monday", "13:00", "14:50")]
    },
    {
        "name": "體育(四)防身術",
        "teacher": "邱聰輝",
        "times": [("Monday", "15:00", "16:50")]
    },
    {
        "name": "雲端化無線存取網路實務",
        "teacher": "賴文政",
        "times": [("Wednesday", "08:00", "08:50"), ("Friday", "09:00", "10:50")]
    },
    {
        "name": "積體電路設計",
        "teacher": "賴文政",
        "times": [("Wednesday", "11:00", "11:50"), ("Wednesday", "13:00", "14:50")]
    },
    {
        "name": "專題製作(一)",
        "teacher": "陳明宏",
        "times": [("Wednesday", "15:00", "16:50")]
    },
    {
        "name": "英語聽講(中級)(二)",
        "teacher": "劉學真",
        "times": [("Thursday", "08:00", "09:50")]
    },
    {
        "name": "自動控制與實習",
        "teacher": "謝飛虎",
        "times": [("Thursday", "13:00", "16:50")]
    }
]

# 時段設定（從 08:00 到 17:00）
TIME_SLOTS = [
    "08:00~09:00",
    "09:00~10:00",
    "10:00~11:00",
    "11:00~12:00",
    "12:00~13:00",
    "13:00~14:00",
    "14:00~15:00",
    "15:00~16:00",
    "16:00~17:00"
]

DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
DAY_NAMES_CN = ["週一", "週二", "週三", "週四", "週五"]


def time_to_minutes(time_str):
    """將時間字串轉換為分鐘值（從 00:00 開始）"""
    hours, minutes = map(int, time_str.split(":"))
    return hours * 60 + minutes


def get_time_slot_indices(start_time, end_time):
    """
    取得時間範圍涵蓋的時間段索引列表
    例如：13:00~15:50 -> [5, 6, 7]（對應13:00~14:00, 14:00~15:00, 15:00~16:00）
    """
    start_minutes = time_to_minutes(start_time)
    end_minutes = time_to_minutes(end_time)
    
    # 08:00 是基準時間（索引 0）
    base_minutes = 8 * 60  # 480 分鐘
    
    slots = []
    current_minutes = start_minutes
    
    while current_minutes < end_minutes:
        slot_index = (current_minutes - base_minutes) // 60
        if 0 <= slot_index < len(TIME_SLOTS):
            slots.append(slot_index)
        current_minutes += 60
    
    return slots


def check_conflicts():
    """檢查時間衝突，返回衝突資訊"""
    conflicts = []
    conflict_slots = set()  # 記錄所有衝突的 (day, slot_index)
    
    # 為每個時間槽建立課程映射
    schedule = {}  # (day, slot_index) -> list of courses
    
    for course in COURSES:
        for day, start_time, end_time in course["times"]:
            slot_indices = get_time_slot_indices(start_time, end_time)
            
            for slot_idx in slot_indices:
                key = (day, slot_idx)
                if key not in schedule:
                    schedule[key] = []
                schedule[key].append(course)
    
    # 檢查衝突（每個時間槽最多只能有一堂課）
    for (day, slot_idx), courses in schedule.items():
        if len(courses) > 1:
            # 發現衝突
            conflict_slots.add((day, slot_idx))
            
            # 記錄衝突信息
            day_name = [d for d in DAYS if d == day][0]
            day_idx = DAYS.index(day_name)
            time_slot = TIME_SLOTS[slot_idx]
            
            for i, course1 in enumerate(courses):
                for course2 in courses[i+1:]:
                    conflict_info = {
                        "course1": course1["name"],
                        "teacher1": course1["teacher"],
                        "course2": course2["name"],
                        "teacher2": course2["teacher"],
                        "day": DAY_NAMES_CN[day_idx],
                        "time_slot": time_slot
                    }
                    conflicts.append(conflict_info)
    
    return conflicts, conflict_slots, schedule


def create_timetable():
    """建立課表 Excel 檔案"""
    
    # 檢查衝突
    conflicts, conflict_slots, schedule = check_conflicts()
    
    if conflicts:
        print("⚠️  偵測到課程衝突：")
        for conflict in conflicts:
            print(f"  • {conflict['day']} {conflict['time_slot']}: '{conflict['course1']}' ({conflict['teacher1']}) 與 '{conflict['course2']}' ({conflict['teacher2']}) 重疊")
    else:
        print("✅ 無課程衝突")
    
    # 建立工作簿
    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"
    
    # 設定列寬
    ws.column_dimensions['A'].width = 14
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 22
    
    # 設定邊框和對齐樣式
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin")
    )
    
    center_alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )
    
    # 設定紅底顏色
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    
    # 建立表頭
    ws['A1'] = "時間"
    ws['A1'].border = thin_border
    ws['A1'].alignment = center_alignment
    ws.row_dimensions[1].height = 25
    
    for i, day in enumerate(DAY_NAMES_CN):
        cell = ws.cell(row=1, column=i+2, value=day)
        cell.border = thin_border
        cell.alignment = center_alignment
    
    # 追蹤哪些單元格已經是合併範圍的一部分
    merged_cells_registry = set()
    
    # 填充時間欄和課程
    for time_idx, time_slot in enumerate(TIME_SLOTS):
        row = time_idx + 2
        ws.row_dimensions[row].height = 45
        
        # 時間欄
        time_cell = ws.cell(row=row, column=1, value=time_slot)
        time_cell.border = thin_border
        time_cell.alignment = center_alignment
        
        # 各天的課程欄
        for day_idx, day in enumerate(DAYS):
            col = day_idx + 2
            
            # 跳過已經被合併的單元格
            if (row, col) in merged_cells_registry:
                continue
            
            key = (day, time_idx)
            
            if key in schedule:
                # 這個時間槽有課程
                course = schedule[key][0]  # 取第一個課程（應該只有一個）
                
                # 找出該課程在該天的所有時間槽
                course_day_slots = None
                for course_day, start_time, end_time in course["times"]:
                    if course_day == day:
                        course_day_slots = get_time_slot_indices(start_time, end_time)
                        break
                
                if course_day_slots and time_idx == course_day_slots[0]:
                    # 這是該課程在該天的首個時間槽
                    
                    # 檢查是否衝突
                    is_conflict = (day, time_idx) in conflict_slots
                    
                    # 設定課程內容（課名換行老師名）
                    course_text = f"{course['name']}\n{course['teacher']}教授"
                    cell = ws.cell(row=row, column=col)
                    cell.value = course_text
                    cell.border = thin_border
                    cell.alignment = center_alignment
                    
                    if is_conflict:
                        cell.fill = red_fill
                    
                    # 如需合併多個時間槽
                    num_slots = len(course_day_slots)
                    if num_slots > 1:
                        start_row = row
                        end_row = row + num_slots - 1
                        ws.merge_cells(f'{get_column_letter(col)}{start_row}:{get_column_letter(col)}{end_row}')
                        
                        # 為合併後的所有單元格應用邊框
                        for merge_row in range(start_row, end_row + 1):
                            merge_cell = ws.cell(row=merge_row, column=col)
                            merge_cell.border = thin_border
                            if is_conflict:
                                merge_cell.fill = red_fill
                            merged_cells_registry.add((merge_row, col))
                    else:
                        merged_cells_registry.add((row, col))
            else:
                # 此時間槽無課程，設定空白單元格
                cell = ws.cell(row=row, column=col)
                cell.border = thin_border
                cell.alignment = center_alignment
                merged_cells_registry.add((row, col))

    # 儲存檔案
    output_file = "timetable.xlsx"
    wb.save(output_file)
    print(f"\n✅ 課表已成功生成：{output_file}")


if __name__ == "__main__":
    create_timetable()

