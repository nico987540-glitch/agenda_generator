#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
演講流程表生成器
輸出格式：agenda.xlsx
"""

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side

# 演講數據
agenda_data = [
    ("0900~0930", "報到", "無"),
    ("0930~0940", "開場致詞", "王教授"),
    ("0940~1005", "邁向6G 的AI-RAN及O-RAN 趨勢介紹", "劉教授"),
    ("1005~1030", "下世代B5G6G專網應用與未來趨勢", "陳教授"),
    ("1030~1050", "Break", "無"),
    ("1050~1120", "從O-RAN到AI-RAN 智慧通訊的節能應用", "教學團隊"),
    ("1120~1200", "O-RAN環境和各模組化功能介紹", "教學團隊"),
    ("1200~1330", "Lunch", "無"),
    ("1330~1400", "O-RAN 的市場應用案例", "教學團隊"),
    ("1400~1430", "O-RAN OSC環境建置教學", "教學團隊"),
    ("1430~1450", "Break", "無"),
    ("1450~1550", "O-RAN OSC第三方應用程式 xApps建置教學", "教學團隊"),
    ("1550~1630", "現場討論時間", "教學團隊"),
]

# 創建工作簿
wb = Workbook()
ws = wb.active
ws.title = "演講流程"

# 定義邊框風格
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# 定義對齊風格（置中、垂直置中、自動換行）
center_alignment = Alignment(
    horizontal='center',
    vertical='center',
    wrap_text=True
)

# 定義欄寬
ws.column_dimensions['A'].width = 12  # 時間
ws.column_dimensions['B'].width = 35  # 內容
ws.column_dimensions['C'].width = 12  # 講者

# 追蹤當前列
current_row = 1

# 寫入表頭
header_data = ["時間", "內容", "講者"]
for col_idx, header_text in enumerate(header_data, start=1):
    cell = ws.cell(row=current_row, column=col_idx, value=header_text)
    cell.alignment = Alignment(
        horizontal='center',
        vertical='center',
        wrap_text=True
    )
    cell.border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    # 設置表頭背景顏色（淡灰色）
    from openpyxl.styles import PatternFill
    cell.fill = PatternFill(start_color='D3D3D3', end_color='D3D3D3', fill_type='solid')

ws.row_dimensions[current_row].height = 25
current_row += 1

# 寫入數據並應用格式
for time_slot, content, speaker in agenda_data:
    # 時間列
    cell_time = ws.cell(row=current_row, column=1, value=time_slot)
    cell_time.alignment = center_alignment
    cell_time.border = thin_border
    ws.row_dimensions[current_row].height = 30
    
    # 檢查是否需要合併儲存格
    if speaker == "無":
        # 合併內容與講者儲存格
        cell_content = ws.cell(row=current_row, column=2, value=content)
        cell_content.alignment = center_alignment
        cell_content.border = thin_border
        
        # 合併儲存格：B列和C列
        ws.merge_cells(f'B{current_row}:C{current_row}')
    else:
        # 內容列
        cell_content = ws.cell(row=current_row, column=2, value=content)
        cell_content.alignment = center_alignment
        cell_content.border = thin_border
        
        # 講者列
        cell_speaker = ws.cell(row=current_row, column=3, value=speaker)
        cell_speaker.alignment = center_alignment
        cell_speaker.border = thin_border
    
    current_row += 1

# 保存文件
output_path = "agenda.xlsx"
wb.save(output_path)
print(f"✓ 演講流程表已生成：{output_path}")
