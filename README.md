# Excel to HTML Converter with AI/ML Features

Converter chuyên nghiệp để convert file Excel sang HTML với đầy đủ formatting và tính năng AI/ML.

## ✨ Tính năng

- **Bảo toàn 100% formatting Excel**: Fonts, colors, borders, alignment, merged cells
- **CSS styling chuyên nghiệp**: Responsive design, animations, hover effects
- **Multiple worksheets**: Navigation tabs giữa các sheets
- **AI/ML analysis**: Phân tích dữ liệu tự động, statistics
- **Image extraction**: Trích xuất và embed hình ảnh từ Excel
- **Interactive features**: Search, tooltips, cell selection
- **Mobile responsive**: Tương thích với mọi thiết bị

## 🚀 Cách sử dụng

### 1. Cài đặt dependencies:

```bash
pip install -r requirements.txt
```

### 2. Tạo file Excel demo (tùy chọn):

```bash
python demo.py
```

### 3. Convert Excel sang HTML:

```bash
# Cách cơ bản - truyền đường dẫn file Excel
python convert_excel.py "đường_dẫn_file_excel.xlsx"

# Ví dụ cụ thể:
python convert_excel.py "demo_excel_file.xlsx"
python convert_excel.py "C:/Documents/data.xlsx"
python convert_excel.py "e:/MyFiles/report.xlsx"
```

### 4. Kiểm tra cấu trúc Excel (debug):

```bash
# Phân tích chi tiết file Excel
python inspect_shapes.py "file.xlsx"

# Test XML extraction  
python test_xml.py "file.xlsx"
```

### 📋 Lưu ý sử dụng:

- **Đường dẫn có khoảng trắng**: Đặt trong dấu ngoặc kép
- **File output**: `result.html` sẽ được tạo trong thư mục hiện tại
- **Không cần sửa code**: Chỉ truyền file path qua command line

## 📁 Cấu trúc Project

```
document-analyze/
├── convert_excel.py                    # Script chính
├── advanced_excel_converter_fixed.py  # Engine converter
├── excel_to_html_converter.py         # Base converter class
├── requirements.txt                   # Dependencies
├── README.md                          # Documentation
├── result.html                        # File output mẫu
└── venv/                              # Virtual environment
```

## 🔧 Technical Details

- **Python 3.11+**
- **OpenPyXL**: Excel file processing
- **Jinja2**: HTML templating
- **Pillow**: Image processing
- **NumPy**: Data analysis
- **BeautifulSoup4**: HTML parsing

## 📊 Output Features

HTML output bao gồm:
- Document overview với statistics
- Worksheet navigation tabs
- Search functionality
- Interactive data tables
- Embedded images và charts
- Professional styling với CSS animations

## 🎯 Kết quả

File HTML được tạo sẽ có:
- Đầy đủ nội dung Excel (text, số, formulas)
- Formatting nguyên bản (màu sắc, font, borders)
- Responsive design cho mobile
- Interactive features (search, hover, click)
- Professional appearance

## 📝 License

Developed by AI Assistant - September 2025
