import openpyxl
from openpyxl.styles import Alignment, Border, Side

# 創建工作簿和工作表
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "課表"

# 數據
data = [
    ("09:00~09:30", "報到", "無"),
    ("09:30~09:50", "開場致詞", "周院長"),
    ("09:50~10:20", "從 4G 到 5G：行動通訊網路演進與關鍵技術", "吳教授"),
    ("10:20~10:50", "邊緣運算在智慧交通系統中的應用實踐", "蔡教授"),
    ("10:50~11:10", "Break", "無"),
    ("11:10~11:40", "軟體定義網路與網路功能虛擬化技術探討", "實驗團隊"),
    ("11:40~12:10", "5G 核心網路服務化架構設計與部署", "實驗團隊"),
    ("12:10~13:30", "Lunch", "無"),
    ("13:30~14:00", "智慧農業場域中的物聯網與無線感測應用", "實驗團隊"),
    ("14:00~14:30", "異質網路環境下的頻譜共享與干擾管理", "許教授"),
    ("14:30~14:50", "Break", "無"),
    ("14:50~15:30", "O-RAN 非即時控制器 rApp 開發與部署實戰", "實驗團隊"),
    ("15:30~16:00", "綜合座談與交流", "實驗團隊"),
    ("16:00~16:20", "Break", "無"),
    ("16:20~17:00", "Multi-Access Edge Computing for Low-Latency Industrial Applications", "王博士"),
    ("17:00~17:40", "Graph Neural Networks for Wireless Network Optimization", "王博士"),
    ("17:40~18:10", "Dinner", "無"),
    ("18:10~18:50", "Semantic Communication in Next-Generation Wireless Networks", "林教授"),
    ("18:50~19:30", "Reconfigurable Intelligent Surfaces for 6G Coverage Enhancement", "林教授"),
    ("19:30~20:00", "Panel Discussion and Closing Remarks", "實驗團隊")
]

# 標題
ws['A1'] = "時間"
ws['B1'] = "內容"
ws['C1'] = "講者"

# 設置邊框樣式
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))

# 寫入數據
row = 2
for time, content, speaker in data:
    ws[f'A{row}'] = time
    if speaker == "無":
        # 合併B和C列
        ws.merge_cells(f'B{row}:C{row}')
        ws[f'B{row}'] = content
        ws[f'B{row}'].alignment = Alignment(horizontal='center')
    else:
        ws[f'B{row}'] = content
        ws[f'C{row}'] = speaker
    row += 1

# 設置所有單元格的邊框
for row in ws.iter_rows():
    for cell in row:
        cell.border = thin_border

# 保存文件
wb.save('zxzx.xlsx')