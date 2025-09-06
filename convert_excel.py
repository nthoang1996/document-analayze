"""
Script chính để convert Excel sang HTML
Cách sử dụng: 
    python convert_excel.py <đường_dẫn_file_excel>
    python convert_excel.py "C:/path/to/your/file.xlsx"
"""

from advanced_excel_converter_fixed import AdvancedExcelToHTMLConverter
import os
import sys

def convert_excel_to_html(excel_file_path=None):
    """
    Convert file Excel chính sang HTML với đầy đủ tính năng
    
    Args:
        excel_file_path (str): Đường dẫn đến file Excel. Nếu None thì lấy từ command line args
    """
    
    print("🚀 EXCEL TO HTML CONVERTER")
    print("=" * 40)
    
    # Lấy đường dẫn file Excel
    if excel_file_path is None:
        if len(sys.argv) < 2:
            print("❌ Vui lòng cung cấp đường dẫn file Excel!")
            print("📋 Cách sử dụng:")
            print('   python convert_excel.py "đường_dẫn_file_excel.xlsx"')
            print("📝 Ví dụ:")
            print('   python convert_excel.py "C:/Documents/data.xlsx"')
            print('   python convert_excel.py "sample_file.xlsx"')
            return False
        
        excel_file = sys.argv[1]
    else:
        excel_file = excel_file_path
    
    # File HTML output  
    output_file = "result.html"
    
    if not os.path.exists(excel_file):
        print(f"❌ Không tìm thấy file Excel: {excel_file}")
        return
    
    try:
        print(f"📁 Input: {os.path.basename(excel_file)}")
        print(f"📄 Output: {output_file}")
        print()
        
        # Tạo converter
        print("🔄 Đang khởi tạo converter...")
        converter = AdvancedExcelToHTMLConverter(excel_file)
        
        # Convert
        print("⚙️ Đang convert Excel sang HTML...")
        html_content = converter.convert_to_html(output_file)
        
        if html_content:
            # Thông tin kết quả
            file_size = os.path.getsize(excel_file) / 1024
            html_size = len(html_content) / 1024
            
            print("✅ CONVERT THÀNH CÔNG!")
            print(f"📊 File Excel: {file_size:.1f} KB")
            print(f"🌐 File HTML: {html_size:.1f} KB")
            print(f"📋 Worksheets: {len(converter.workbook.sheetnames)}")
            
            # Đường dẫn đầy đủ
            full_path = os.path.abspath(output_file)
            browser_url = f"file:///{full_path.replace(chr(92), '/')}"
            
            print()
            print("🌟 TÍNH NĂNG ĐÃ BAO GỒM:")
            print("   ✅ Đầy đủ Excel formatting (fonts, colors, borders)")
            print("   ✅ CSS styling chuyên nghiệp với animations")
            print("   ✅ Multiple worksheets với navigation tabs")
            print("   ✅ Image extraction và embedding")
            print("   ✅ AI/ML data analysis và statistics")
            print("   ✅ Interactive search và hover effects")
            print("   ✅ Responsive design cho mobile")
            
            print()
            print("🔗 MỞ TRONG BROWSER:")
            print(f"   {browser_url}")
            print()
            print("🎉 HOÀN THÀNH! File HTML đã sẵn sàng sử dụng!")
            return True
            
        else:
            print("❌ Convert thất bại!")
            return False
            
    except Exception as e:
        print(f"❌ Lỗi: {e}")
        return False

if __name__ == "__main__":
    convert_excel_to_html()
