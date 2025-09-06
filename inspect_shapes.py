"""
Deep inspection of Excel file to find any shapes/objects
Cách sử dụng: python inspect_shapes.py <đường_dẫn_file_excel>
"""

import openpyxl
import sys

def deep_inspect_excel(excel_file_path=None):
    """Deep inspection of Excel file structure"""
    
    print("🔍 DEEP EXCEL INSPECTION")
    print("=" * 40)
    
    # Lấy đường dẫn file Excel
    if excel_file_path is None:
        if len(sys.argv) < 2:
            print("❌ Vui lòng cung cấp đường dẫn file Excel!")
            print("📋 Cách sử dụng:")
            print('   python inspect_shapes.py "đường_dẫn_file_excel.xlsx"')
            return False
        excel_file = sys.argv[1]
    else:
        excel_file = excel_file_path
    
    try:
        wb = openpyxl.load_workbook(excel_file)
        
        for i, ws in enumerate(wb.worksheets):
            print(f"\\n📄 Worksheet {i+1}: {ws.title}")
            print("-" * 30)
            
            # Check all possible attributes for objects
            attrs_to_check = [
                '_images', '_drawings', '_charts', 'drawings', 'images', 'charts',
                '_rels', 'relationships', 'drawing', 'legacy_drawing'
            ]
            
            for attr in attrs_to_check:
                if hasattr(ws, attr):
                    value = getattr(ws, attr)
                    if value:
                        print(f"   ✅ Found {attr}: {type(value)} - {len(value) if hasattr(value, '__len__') else 'exists'}")
                        
                        # Try to inspect contents
                        if hasattr(value, '__iter__') and not isinstance(value, str):
                            try:
                                for j, item in enumerate(value):
                                    print(f"      [{j}]: {type(item)} - {str(item)[:100]}")
                            except:
                                pass
                    else:
                        print(f"   ⚪ {attr}: empty")
                else:
                    print(f"   ❌ No {attr}")
            
            # Check workbook-level relationships
            print(f"\\n🔗 Workbook relationships:")
            if hasattr(wb, '_rels') and wb._rels:
                for rel in wb._rels:
                    print(f"   📎 {rel.Type}: {rel.Target}")
            
            # Check worksheet relationships
            print(f"\\n🔗 Worksheet relationships:")
            if hasattr(ws, '_rels') and ws._rels:
                for rel in ws._rels:
                    print(f"   📎 {rel.Type}: {rel.Target}")
            else:
                print("   ❌ No worksheet relationships")
                
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()

def create_test_excel_with_shapes():
    """Create a test Excel file with shapes for testing"""
    
    print("\\n🏗️ CREATING TEST EXCEL WITH SHAPES")
    print("=" * 40)
    
    try:
        from openpyxl import Workbook
        from openpyxl.drawing.image import Image
        from openpyxl.chart import BarChart, Reference
        from openpyxl.drawing.text import Paragraph, ParagraphProperties, CharacterProperties, Font
        
        wb = Workbook()
        ws = wb.active
        ws.title = "Test Shapes"
        
        # Add some data
        ws['A1'] = "Test Data"
        ws['A2'] = 10
        ws['A3'] = 20
        ws['A4'] = 30
        
        # Try to add a chart
        try:
            chart = BarChart()
            chart.title = "Test Chart"
            data = Reference(ws, min_col=1, min_row=2, max_row=4)
            chart.add_data(data)
            ws.add_chart(chart, "C2")
            print("   ✅ Added chart")
        except Exception as e:
            print(f"   ❌ Could not add chart: {e}")
        
        # Save test file
        wb.save("test_with_shapes.xlsx")
        print("   ✅ Created test_with_shapes.xlsx")
        
        # Test our extraction on the new file
        print("\\n🧪 Testing extraction on new file...")
        from advanced_excel_converter_fixed import AdvancedExcelToHTMLConverter
        
        converter = AdvancedExcelToHTMLConverter("test_with_shapes.xlsx")
        if converter.workbook:
            ws_test = converter.workbook.active
            images = converter.extract_images(ws_test)
            print(f"   📊 Extracted {len(images)} objects from test file")
        
    except Exception as e:
        print(f"❌ Error creating test file: {e}")

if __name__ == "__main__":
    excel_path = sys.argv[1] if len(sys.argv) > 1 else None
    deep_inspect_excel(excel_path)
    create_test_excel_with_shapes()
