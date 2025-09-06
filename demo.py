"""
Demo script - tạo file Excel mẫu để test
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
import os

def create_demo_excel():
    """Tạo file Excel demo để test converter"""
    
    print("🎯 CREATING DEMO EXCEL FILE")
    print("=" * 40)
    
    # Tạo workbook mới
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Demo Sheet"
    
    # Header
    headers = ["Tên", "Tuổi", "Địa chỉ", "Điểm số", "Ghi chú"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")
    
    # Dữ liệu mẫu
    data = [
        ["Nguyễn Văn A", 25, "Hà Nội", 85, "Tốt"],
        ["Trần Thị B", 30, "TP.HCM", 92, "Xuất sắc"],
        ["Lê Văn C", 28, "Đà Nẵng", 78, "Khá"],
        ["Phạm Thị D", 32, "Hải Phòng", 95, "Xuất sắc"],
        ["Hoàng Văn E", 27, "Cần Thơ", 88, "Tốt"]
    ]
    
    for row, row_data in enumerate(data, 2):
        for col, value in enumerate(row_data, 1):
            cell = ws.cell(row=row, column=col, value=value)
            # Tô màu xen kẽ
            if row % 2 == 0:
                cell.fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    
    # Thêm worksheet thứ 2
    ws2 = wb.create_sheet("Statistics")
    ws2.cell(row=1, column=1, value="Thống kê")
    ws2.cell(row=2, column=1, value="Tổng số người:")
    ws2.cell(row=2, column=2, value=len(data))
    ws2.cell(row=3, column=1, value="Điểm trung bình:")
    ws2.cell(row=3, column=2, value=sum(row[3] for row in data) / len(data))
    
    # Lưu file
    demo_file = "demo_excel_file.xlsx"
    wb.save(demo_file)
    
    print(f"✅ Đã tạo file demo: {demo_file}")
    print(f"📊 File size: {os.path.getsize(demo_file) / 1024:.1f} KB")
    print(f"📄 Worksheets: {len(wb.sheetnames)}")
    print(f"📋 Dữ liệu: {len(data)} rows")
    
    return demo_file

if __name__ == "__main__":
    demo_file = create_demo_excel()
    print()
    print("🚀 Test converter với file demo:")
    print(f'   python convert_excel.py "{demo_file}"')
