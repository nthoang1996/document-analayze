"""
Test XML extraction with better error handling
Cách sử dụng: python test_xml.py <đường_dẫn_file_excel>
"""

from advanced_excel_converter_fixed import AdvancedExcelToHTMLConverter
import zipfile
import xml.etree.ElementTree as ET
import sys

def test_xml_extraction(excel_file_path=None):
    """Test XML extraction with detailed debugging"""
    
    print("🧪 TESTING XML EXTRACTION")
    print("=" * 40)
    
    # Lấy đường dẫn file Excel
    if excel_file_path is None:
        if len(sys.argv) < 2:
            print("❌ Vui lòng cung cấp đường dẫn file Excel!")
            print("📋 Cách sử dụng:")
            print('   python test_xml.py "đường_dẫn_file_excel.xlsx"')
            return False
        excel_file = sys.argv[1]
    else:
        excel_file = excel_file_path
    
    try:
        
        # Test direct ZIP access
        print("📁 Opening Excel file as ZIP...")
        with zipfile.ZipFile(excel_file, 'r') as zip_file:
            file_list = zip_file.namelist()
            print(f"   ✅ Found {len(file_list)} files in ZIP")
            
            # Look for drawing files
            drawing_files = [f for f in file_list if 'drawing' in f.lower()]
            print(f"   📊 Drawing files: {drawing_files}")
            
            # Check specific drawing file
            if 'xl/drawings/drawing1.xml' in file_list:
                print("\\n🔍 Analyzing xl/drawings/drawing1.xml...")
                
                drawing_xml = zip_file.read('xl/drawings/drawing1.xml')
                root = ET.fromstring(drawing_xml)
                
                print(f"   📄 Root tag: {root.tag}")
                print(f"   📊 Root attributes: {root.attrib}")
                
                # Print structure
                namespaces = {
                    'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
                    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'
                }
                
                # Count elements
                all_elements = list(root.iter())
                print(f"   📈 Total XML elements: {len(all_elements)}")
                
                # Look for specific shapes
                shapes = root.findall('.//xdr:sp', namespaces)
                charts = root.findall('.//xdr:graphicFrame', namespaces)
                pics = root.findall('.//xdr:pic', namespaces)
                
                print(f"   🔷 Shapes found: {len(shapes)}")
                print(f"   📊 Charts found: {len(charts)}")
                print(f"   🖼️ Pictures found: {len(pics)}")
                
                # Show first few elements
                for i, elem in enumerate(all_elements[:10]):
                    tag_name = elem.tag.split('}')[-1] if '}' in elem.tag else elem.tag
                    print(f"     [{i}] {tag_name}: {elem.text[:50] if elem.text else 'No text'}")
                
                # Try to extract text from shapes
                if shapes:
                    print("\\n📝 Shape text content:")
                    for i, shape in enumerate(shapes):
                        text_elements = shape.findall('.//a:t', namespaces)
                        if text_elements:
                            for j, t in enumerate(text_elements):
                                if t.text:
                                    print(f"     Shape {i+1}.{j+1}: '{t.text}'")
                        else:
                            print(f"     Shape {i+1}: No text content")
                
                return True
            else:
                print("❌ No xl/drawings/drawing1.xml found")
                return False
                
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()
        return False

def test_converter_with_fixes(excel_file_path=None):
    """Test converter after understanding XML structure"""
    
    print("\\n🧪 TESTING CONVERTER WITH XML FIXES")
    print("=" * 40)
    
    # Lấy đường dẫn file Excel
    if excel_file_path is None:
        if len(sys.argv) < 2:
            print("❌ Vui lòng cung cấp đường dẫn file Excel!")
            return False
        excel_file = sys.argv[1]
    else:
        excel_file = excel_file_path
    
    try:
        converter = AdvancedExcelToHTMLConverter(excel_file)
        
        print(f"📁 Converter excel_file: {getattr(converter, 'excel_file', 'NOT SET')}")
        
        if converter.workbook:
            # Test on worksheet with drawing
            ws = converter.workbook['1.処理概要']  # This one has drawing1.xml
            
            print(f"📄 Testing worksheet: {ws.title}")
            print(f"📊 Worksheet relationships: {len(ws._rels) if hasattr(ws, '_rels') else 0}")
            
            # Test XML extraction directly
            xml_objects = converter.extract_xml_objects(ws)
            print(f"📈 XML objects found: {len(xml_objects)}")
            
            for obj in xml_objects:
                print(f"   {obj['type']}: {obj['data']}")
                
    except Exception as e:
        print(f"❌ Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    excel_path = sys.argv[1] if len(sys.argv) > 1 else None
    if test_xml_extraction(excel_path):
        test_converter_with_fixes(excel_path)
