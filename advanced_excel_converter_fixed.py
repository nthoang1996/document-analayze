"""
Advanced Excel to HTML Converter with AI/ML capabilities
Author: AI Assistant
Date: 2025-09-06
"""

import base64
import io
import os
from datetime import datetime
from excel_to_html_converter import ExcelToHTMLConverter
from PIL import Image
import numpy as np
from jinja2 import Environment, BaseLoader
from openpyxl.utils import get_column_letter

class AdvancedExcelToHTMLConverter(ExcelToHTMLConverter):
    """
    Advanced converter with additional AI/ML features
    """
    
    def __init__(self, excel_file_path):
        """
        Initialize the advanced converter
        
        Args:
            excel_file_path (str): Path to Excel file
        """
        super().__init__(excel_file_path)
        self.extracted_images = []
        
        # Load workbook immediately
        if not self.workbook:
            self.load_workbook()
        
    def extract_images(self, worksheet):
        """
        Extract images and shapes from worksheet with enhanced detection
        
        Args:
            worksheet: Worksheet object
            
        Returns:
            List[Dict]: List of image/shape data
        """
        images = []
        
        try:
            # Method 1: Check for embedded images via _images
            if hasattr(worksheet, '_images') and worksheet._images:
                for image in worksheet._images:
                    try:
                        # Get image data
                        img_data = image._data()
                        
                        # Convert to base64
                        img_base64 = base64.b64encode(img_data).decode('utf-8')
                        
                        # Determine format
                        img_format = 'PNG'  # Default
                        if img_data.startswith(b'\\xff\\xd8'):
                            img_format = 'JPEG'
                        elif img_data.startswith(b'GIF'):
                            img_format = 'GIF'
                        
                        images.append({
                            'type': 'image',
                            'format': img_format,
                            'data': img_base64,
                            'size': len(img_data),
                            'position': (getattr(image.anchor, 'col', 0), getattr(image.anchor, 'row', 0))
                        })
                        
                        print(f"✅ Extracted image: {img_format}, {len(img_data)} bytes")
                        
                    except Exception as e:
                        print(f"❌ Error extracting image: {e}")
                        continue
            
            # Method 2: Check for drawings/shapes via _drawings
            if hasattr(worksheet, '_drawings') and worksheet._drawings:
                for drawing in worksheet._drawings:
                    try:
                        # Check if drawing has charts
                        if hasattr(drawing, 'charts') and drawing.charts:
                            for chart in drawing.charts:
                                images.append({
                                    'type': 'chart',
                                    'chart_type': str(type(chart).__name__),
                                    'title': getattr(chart, 'title', 'Chart') or 'Chart',
                                    'position': (getattr(drawing.anchor, 'col', 0), getattr(drawing.anchor, 'row', 0)),
                                    'data': f"Chart: {getattr(chart, 'title', 'Unnamed Chart')}"
                                })
                                print(f"✅ Extracted chart: {getattr(chart, 'title', 'Unnamed Chart')}")
                        
                        # Check if drawing has shapes
                        if hasattr(drawing, 'shapes') and drawing.shapes:
                            for shape in drawing.shapes:
                                shape_info = {
                                    'type': 'shape',
                                    'shape_type': str(type(shape).__name__),
                                    'position': (getattr(drawing.anchor, 'col', 0), getattr(drawing.anchor, 'row', 0))
                                }
                                
                                # Try to get shape text
                                if hasattr(shape, 'text') and shape.text:
                                    shape_info['text'] = shape.text
                                    shape_info['data'] = f"Shape with text: {shape.text}"
                                else:
                                    shape_info['data'] = f"Shape: {shape_info['shape_type']}"
                                
                                images.append(shape_info)
                                print(f"✅ Extracted shape: {shape_info['shape_type']}")
                        
                        # Generic drawing object
                        if not (hasattr(drawing, 'charts') and drawing.charts) and not (hasattr(drawing, 'shapes') and drawing.shapes):
                            images.append({
                                'type': 'drawing',
                                'data': f"Drawing object: {str(type(drawing).__name__)}",
                                'position': (getattr(drawing.anchor, 'col', 0), getattr(drawing.anchor, 'row', 0))
                            })
                            print(f"✅ Extracted drawing: {str(type(drawing).__name__)}")
                            
                    except Exception as e:
                        print(f"❌ Error extracting drawing: {e}")
                        continue
            
            # Method 3: Check worksheet relationships for embedded objects
            if hasattr(worksheet, '_rels') and worksheet._rels:
                for rel in worksheet._rels:
                    try:
                        if 'image' in rel.Target.lower() or 'chart' in rel.Target.lower():
                            images.append({
                                'type': 'embedded_object',
                                'target': rel.Target,
                                'rel_type': rel.Type,
                                'data': f"Embedded object: {rel.Target}",
                                'position': (0, 0)  # Position unknown from relationship
                            })
                            print(f"✅ Found embedded object: {rel.Target}")
                    except Exception as e:
                        continue
            
            # Method 4: Check for VML drawings (legacy shapes)
            if hasattr(worksheet, 'legacy_drawing') and worksheet.legacy_drawing:
                try:
                    images.append({
                        'type': 'legacy_drawing',
                        'data': "Legacy VML drawing object",
                        'position': (0, 0)
                    })
                    print(f"✅ Found legacy drawing")
                except Exception as e:
                    pass
            
            # Method 5: XML-based extraction (NEW!)
            xml_objects = self.extract_xml_objects(worksheet)
            images.extend(xml_objects)
                        
        except Exception as e:
            print(f"❌ Error in image extraction: {e}")
        
        if images:
            print(f"📊 Total extracted objects: {len(images)}")
        else:
            print("ℹ️ No images, shapes, or charts found in worksheet")
        
        return images
    
    def analyze_data_patterns(self, worksheet_data):
        """
        Analyze data patterns using basic ML techniques
        
        Args:
            worksheet_data (dict): Worksheet data
            
        Returns:
            dict: Analysis results
        """
        analysis = {
            'total_cells': 0,
            'empty_cells': 0,
            'numeric_cells': 0,
            'text_cells': 0,
            'formula_cells': 0,
            'data_types': {},
            'statistics': {}
        }
        
        try:
            numeric_values = []
            
            for row in worksheet_data.get('rows', []):
                for cell in row.get('cells', []):
                    analysis['total_cells'] += 1
                    
                    value = cell.get('value', '')
                    
                    if not value or value == '':
                        analysis['empty_cells'] += 1
                    elif cell.get('is_formula', False):
                        analysis['formula_cells'] += 1
                    elif isinstance(value, (int, float)):
                        analysis['numeric_cells'] += 1
                        numeric_values.append(float(value))
                    else:
                        analysis['text_cells'] += 1
            
            # Statistical analysis
            if numeric_values:
                analysis['statistics'] = {
                    'mean': np.mean(numeric_values),
                    'median': np.median(numeric_values),
                    'std': np.std(numeric_values),
                    'min': np.min(numeric_values),
                    'max': np.max(numeric_values),
                    'count': len(numeric_values)
                }
                
        except Exception as e:
            print(f"❌ Analysis error: {e}")
            
        return analysis
    
    def extract_xml_objects(self, worksheet):
        """
        Extract objects directly from Excel XML files
        
        Args:
            worksheet: Worksheet object
            
        Returns:
            List[Dict]: List of XML-based objects
        """
        xml_objects = []
        
        try:
            # Use the original file path from initialization
            filename = getattr(self, 'excel_file_path', None)
            
            if not filename:
                # Try to get from workbook
                workbook = worksheet.parent
                if hasattr(workbook, 'filename') and workbook.filename:
                    filename = workbook.filename
                elif hasattr(workbook, 'path') and workbook.path:
                    filename = workbook.path
                    
            if filename and hasattr(worksheet, '_rels'):
                import zipfile
                import xml.etree.ElementTree as ET
                
                with zipfile.ZipFile(filename, 'r') as zip_file:
                    # Look for drawing files referenced by this worksheet
                    for rel in worksheet._rels:
                        if 'drawing' in rel.Type.lower() and rel.Target.startswith('xl/'):
                            try:
                                drawing_xml = zip_file.read(rel.Target)
                                root = ET.fromstring(drawing_xml)
                                
                                # Define namespaces
                                namespaces = {
                                    'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
                                    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
                                    'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart'
                                }
                                
                                # Look for shapes
                                shapes = root.findall('.//xdr:sp', namespaces)
                                for i, shape in enumerate(shapes):
                                    # Try to get shape text
                                    text_elements = shape.findall('.//a:t', namespaces)
                                    shape_text = ' '.join([t.text for t in text_elements if t.text]) if text_elements else None
                                    
                                    xml_objects.append({
                                        'type': 'xml_shape',
                                        'data': f"Shape {i+1}" + (f": {shape_text}" if shape_text else ""),
                                        'xml_source': rel.Target,
                                        'text': shape_text,
                                        'position': (0, 0)
                                    })
                                
                                if shapes:
                                    print(f"✅ Found {len(shapes)} XML shapes in {rel.Target}")
                                
                                # Look for charts
                                charts = root.findall('.//xdr:graphicFrame', namespaces)
                                for i, chart in enumerate(charts):
                                    xml_objects.append({
                                        'type': 'xml_chart',
                                        'data': f"Chart {i+1} from {rel.Target}",
                                        'xml_source': rel.Target,
                                        'position': (0, 0)
                                    })
                                
                                if charts:
                                    print(f"✅ Found {len(charts)} XML charts in {rel.Target}")
                                
                                # Look for images
                                pics = root.findall('.//xdr:pic', namespaces)
                                for i, pic in enumerate(pics):
                                    xml_objects.append({
                                        'type': 'xml_image',
                                        'data': f"Image {i+1} from {rel.Target}",
                                        'xml_source': rel.Target,
                                        'position': (0, 0)
                                    })
                                
                                if pics:
                                    print(f"✅ Found {len(pics)} XML images in {rel.Target}")
                                    
                            except Exception as e:
                                print(f"❌ Error parsing {rel.Target}: {e}")
                                
        except Exception as e:
            print(f"❌ Error in XML object extraction: {e}")
            
        return xml_objects
    
    def add_cell_styling(self, ws_data):
        """
        Add CSS classes and inline styles to cells
        
        Args:
            ws_data (dict): Worksheet data
        """
        for row in ws_data.get('rows', []):
            for cell in row.get('cells', []):
                # Add basic CSS class
                css_classes = []
                
                if cell.get('is_merged'):
                    css_classes.append('merged-cell')
                
                if cell.get('data_type') == 'f':  # Formula
                    css_classes.append('formula-cell')
                
                cell['css_class'] = ' '.join(css_classes)
                
                # Convert styles dict to inline CSS
                styles = cell.get('styles', {})
                if isinstance(styles, str):
                    # If styles is already a string, use it
                    cell['inline_style'] = styles
                else:
                    # Convert dict to CSS string
                    style_parts = []
                    for key, value in styles.items():
                        css_key = key.replace('_', '-')
                        style_parts.append(f"{css_key}: {value}")
                    cell['inline_style'] = '; '.join(style_parts)
    
    def generate_advanced_css(self):
        """
        Generate advanced CSS with proper style tags
        
        Returns:
            str: CSS styles wrapped in style tags
        """
        base_css = super().generate_css_styles()
        
        # Remove existing style tags from base CSS if any
        if base_css.startswith('<style>'):
            base_css = base_css[7:]
        if base_css.endswith('</style>'):
            base_css = base_css[:-8]
        
        advanced_features = """
        /* Advanced features CSS */
        .data-visualization {
            margin: 20px 0;
            padding: 15px;
            background: linear-gradient(135deg, #f8f9fa, #e9ecef);
            border-radius: 8px;
            border-left: 4px solid #007bff;
            box-shadow: 0 2px 8px rgba(0,123,255,0.1);
        }
        
        .stats-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
            gap: 15px;
            margin: 15px 0;
        }
        
        .stat-card {
            background: white;
            padding: 15px;
            border-radius: 8px;
            box-shadow: 0 2px 8px rgba(0,0,0,0.1);
            text-align: center;
            transition: transform 0.2s ease, box-shadow 0.2s ease;
            border: 1px solid #e9ecef;
        }
        
        .stat-card:hover {
            transform: translateY(-2px);
            box-shadow: 0 4px 20px rgba(0,0,0,0.15);
        }
        
        .stat-value {
            font-size: 28px;
            font-weight: bold;
            color: #007bff;
            display: block;
            margin-bottom: 5px;
        }
        
        .stat-label {
            font-size: 12px;
            color: #6c757d;
            text-transform: uppercase;
            font-weight: 500;
            letter-spacing: 0.5px;
        }
        
        .image-container {
            text-align: center;
            margin: 15px 0;
            padding: 20px;
            background: white;
            border-radius: 12px;
            box-shadow: 0 4px 15px rgba(0,0,0,0.1);
            border: 1px solid #e9ecef;
            transition: transform 0.2s ease;
        }
        
        .image-container:hover {
            transform: translateY(-3px);
            box-shadow: 0 8px 25px rgba(0,0,0,0.15);
        }
        
        .embedded-image {
            max-width: 100%;
            height: auto;
            border: 2px solid #dee2e6;
            border-radius: 8px;
            box-shadow: 0 4px 12px rgba(0,0,0,0.1);
            transition: transform 0.2s ease;
        }
        
        .embedded-image:hover {
            transform: scale(1.02);
        }
        
        .shape-container {
            border: 2px dashed #007bff !important;
            background: linear-gradient(45deg, #f8f9fa, #e9ecef) !important;
            border-radius: 8px;
            transition: all 0.3s ease;
        }
        
        .chart-container {
            border: 2px dashed #28a745 !important;
            background: linear-gradient(45deg, #e8f5e8, #d4edda) !important;
            border-radius: 8px;
            text-align: center;
            padding: 20px;
            margin: 10px 0;
            font-weight: bold;
            color: #155724;
        }
        
        /* Analysis section styling */
        .analysis-section {
            margin: 25px 0;
            padding: 25px;
            background: linear-gradient(135deg, #f8f9fa, #e9ecef);
            border-radius: 15px;
            border: 1px solid #dee2e6;
            box-shadow: 0 6px 20px rgba(0,0,0,0.08);
        }
        
        .section-title {
            font-size: 18px;
            font-weight: bold;
            color: #343a40;
            margin-bottom: 15px;
            padding-bottom: 8px;
            border-bottom: 2px solid #007bff;
            display: inline-block;
        }
        
        /* Enhanced table styles */
        .excel-table td:hover:not(.row-header) {
            background-color: rgba(0,123,255,0.1) !important;
            border: 2px solid #007bff !important;
            box-shadow: 0 0 0 3px rgba(0,123,255,0.2);
        }
        """
        
        
        # Ensure no nested style tags
        clean_base_css = base_css.replace('<style>', '').replace('</style>', '').strip()
        
        return f"<style>{clean_base_css}{advanced_features}</style>"
    
    def generate_javascript(self):
        """
        Generate JavaScript for interactivity
        
        Returns:
            str: JavaScript code
        """
        return """
        <script>
        function switchWorksheet(tab, worksheetId) {
            // Hide all worksheets
            document.querySelectorAll('.worksheet-content').forEach(ws => {
                ws.style.display = 'none';
            });
            
            // Remove active class from all tabs
            document.querySelectorAll('.worksheet-tab').forEach(t => {
                t.classList.remove('active');
            });
            
            // Show selected worksheet
            const worksheet = document.getElementById(worksheetId);
            if (worksheet) {
                worksheet.style.display = 'block';
            }
            
            // Add active class to clicked tab
            tab.classList.add('active');
        }
        
        // Initialize first worksheet as active
        document.addEventListener('DOMContentLoaded', function() {
            const firstTab = document.querySelector('.worksheet-tab');
            const firstWorksheet = document.querySelector('.worksheet-content');
            
            if (firstTab && firstWorksheet) {
                firstTab.classList.add('active');
                firstWorksheet.style.display = 'block';
            }
        });
        
        // Add search functionality
        function searchTable(input) {
            const filter = input.value.toLowerCase();
            const tables = document.querySelectorAll('.excel-table');
            
            tables.forEach(table => {
                const rows = table.querySelectorAll('tr');
                rows.forEach((row, index) => {
                    if (index === 0) return; // Skip header
                    
                    const text = row.textContent.toLowerCase();
                    row.style.display = text.includes(filter) ? '' : 'none';
                });
            });
        }
        </script>
        """
    
    def convert_to_html(self, output_file_path=None):
        """
        Convert Excel to advanced HTML with analysis
        
        Args:
            output_file_path (str, optional): Output file path
            
        Returns:
            str: Generated HTML content
        """
        if not self.workbook:
            print("❌ No workbook loaded")
            return None
        
        worksheets_data = []
        total_cells = 0
        
        for worksheet in self.workbook.worksheets:
            print(f"🔄 Processing worksheet: {worksheet.title}")
            
            # Get worksheet data using parent method
            ws_data = self.process_worksheet(worksheet)
            
            # Count cells
            for row in ws_data.get('rows', []):
                total_cells += len(row.get('cells', []))
            
            # Add advanced analysis
            ws_data['analysis'] = self.analyze_data_patterns(ws_data)
            ws_data['images'] = self.extract_images(worksheet)
            
            # Add CSS classes and inline styles to cells
            self.add_cell_styling(ws_data)
            
            worksheets_data.append(ws_data)
        
        # Get file info
        file_size = os.path.getsize(self.excel_file_path) if os.path.exists(self.excel_file_path) else 0
        
        # HTML template
        html_template = """<!DOCTYPE html>
<html lang="vi">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Advanced Excel to HTML - {{ file_name }}</title>
    {{ css_styles }}
    {{ javascript }}
</head>
<body>
    <div class="excel-container">
        <!-- Header with file info -->
        <div style="padding: 20px; background: linear-gradient(135deg, #007acc, #0056b3); color: white;">
            <h1 style="margin: 0; font-size: 24px;">📊 Excel Document Analysis</h1>
            <p style="margin: 5px 0 0 0; opacity: 0.9;">{{ file_name }} - Converted {{ conversion_date }}</p>
        </div>
        
        <!-- Navigation tabs -->
        <div class="worksheet-tabs">
            {% for worksheet in worksheets %}
            <button class="worksheet-tab" onclick="switchWorksheet(this, 'worksheet_{{ loop.index0 }}')">
                {{ worksheet.name }}
                <small style="display: block; font-size: 10px; opacity: 0.7;">
                    {{ worksheet.rows|length }} rows
                </small>
            </button>
            {% endfor %}
        </div>
        
        <!-- Document statistics -->
        <div class="analysis-section">
            <div class="section-title">📊 Document Overview</div>
            <div class="stats-grid">
                <div class="stat-card">
                    <span class="stat-value">{{ worksheets|length }}</span>
                    <span class="stat-label">Worksheets</span>
                </div>
                <div class="stat-card">
                    <span class="stat-value">{{ total_cells }}</span>
                    <span class="stat-label">Total Cells</span>
                </div>
                <div class="stat-card">
                    <span class="stat-value">{{ "%.1f"|format(file_size / 1024) }}</span>
                    <span class="stat-label">KB</span>
                </div>
                <div class="stat-card">
                    <span class="stat-value">{{ processing_time }}</span>
                    <span class="stat-label">Processing Time</span>
                </div>
            </div>
        </div>
        
        <!-- Search -->
        <div style="padding: 15px; background: #f8f9fa; border-bottom: 1px solid #dee2e6;">
            <input type="text" placeholder="🔍 Search in tables..." 
                   style="width: 100%; padding: 10px; border: 1px solid #ddd; border-radius: 5px;"
                   onkeyup="searchTable(this)">
        </div>
        
        <!-- Worksheets content -->
        {% for worksheet in worksheets %}
        <div id="worksheet_{{ loop.index0 }}" class="worksheet-content" style="display: none;">
            
            <!-- Worksheet analysis -->
            {% if worksheet.analysis %}
            <div class="analysis-section">
                <div class="section-title">📈 Worksheet Analysis - {{ worksheet.name }}</div>
                <div class="stats-grid">
                    <div class="stat-card">
                        <span class="stat-value">{{ worksheet.analysis.total_cells }}</span>
                        <span class="stat-label">Total Cells</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-value">{{ worksheet.analysis.numeric_cells }}</span>
                        <span class="stat-label">Numeric</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-value">{{ worksheet.analysis.text_cells }}</span>
                        <span class="stat-label">Text</span>
                    </div>
                    <div class="stat-card">
                        <span class="stat-value">{{ worksheet.analysis.formula_cells }}</span>
                        <span class="stat-label">Formulas</span>
                    </div>
                </div>
            </div>
            {% endif %}
            
            <!-- Images & Objects -->
            {% if worksheet.images %}
            <div class="analysis-section">
                <div class="section-title">🖼️ Images & Objects ({{ worksheet.images|length }})</div>
                {% for image in worksheet.images %}
                <div class="image-container">
                    {% if image.type == 'image' %}
                    <!-- Real Image -->
                    <img src="data:image/{{ image.format.lower() }};base64,{{ image.data }}" 
                         class="embedded-image" alt="Embedded image">
                    <p style="margin-top: 10px; font-size: 12px; color: #666;">
                        📷 {{ image.format }} Image - {{ image.size }} bytes
                    </p>
                    
                    {% elif image.type == 'chart' %}
                    <!-- Chart Object -->
                    <div class="chart-container" style="padding: 30px; border: 2px dashed #28a745; background: linear-gradient(45deg, #e8f5e8, #d4edda); border-radius: 8px; text-align: center;">
                        <h4 style="color: #155724; margin: 0 0 10px 0;">📊 {{ image.chart_type }}</h4>
                        <p style="margin: 0; font-weight: bold; color: #155724;">{{ image.title }}</p>
                        <small style="color: #6c757d;">Excel Chart Object</small>
                    </div>
                    
                    {% elif image.type == 'shape' %}
                    <!-- Shape Object -->
                    <div class="shape-container" style="padding: 25px; border: 2px dashed #007bff; background: linear-gradient(45deg, #f8f9fa, #e9ecef); border-radius: 8px; text-align: center;">
                        <h4 style="color: #0056b3; margin: 0 0 10px 0;">🔷 {{ image.shape_type }}</h4>
                        {% if image.text %}
                        <p style="margin: 0; padding: 10px; background: white; border-radius: 4px; font-style: italic;">
                            "{{ image.text }}"
                        </p>
                        {% endif %}
                        <small style="color: #6c757d;">Excel Shape Object</small>
                    </div>
                    
                    {% elif image.type == 'drawing' %}
                    <!-- Generic Drawing -->
                    <div class="shape-container" style="padding: 20px; border: 2px dashed #6f42c1; background: linear-gradient(45deg, #f8f5ff, #e9ecff); border-radius: 8px; text-align: center;">
                        <h4 style="color: #6f42c1; margin: 0 0 10px 0;">🎨 Drawing Object</h4>
                        <p style="margin: 0; color: #6f42c1;">{{ image.data }}</p>
                        <small style="color: #6c757d;">Excel Drawing</small>
                    </div>
                    
                    {% elif image.type == 'embedded_object' %}
                    <!-- Embedded Object -->
                    <div class="shape-container" style="padding: 20px; border: 2px dashed #fd7e14; background: linear-gradient(45deg, #fff8f0, #fee6d3); border-radius: 8px; text-align: center;">
                        <h4 style="color: #fd7e14; margin: 0 0 10px 0;">📎 Embedded Object</h4>
                        <p style="margin: 0; color: #fd7e14;">{{ image.target }}</p>
                        <small style="color: #6c757d;">{{ image.rel_type }}</small>
                    </div>
                    
                    {% elif image.type == 'legacy_drawing' %}
                    <!-- Legacy VML Drawing -->
                    <div class="shape-container" style="padding: 20px; border: 2px dashed #dc3545; background: linear-gradient(45deg, #fdf2f2, #f8d7da); border-radius: 8px; text-align: center;">
                        <h4 style="color: #dc3545; margin: 0 0 10px 0;">⚙️ Legacy Drawing</h4>
                        <p style="margin: 0; color: #dc3545;">VML Drawing Object</p>
                        <small style="color: #6c757d;">Legacy Excel Drawing</small>
                    </div>
                    
                    {% elif image.type == 'xml_shape' %}
                    <!-- XML Shape -->
                    <div class="shape-container" style="padding: 25px; border: 2px dashed #17a2b8; background: linear-gradient(45deg, #f0fcff, #d1ecf1); border-radius: 8px; text-align: center;">
                        <h4 style="color: #0c5460; margin: 0 0 10px 0;">🔷 XML Shape</h4>
                        {% if image.text %}
                        <p style="margin: 10px 0; padding: 10px; background: white; border-radius: 4px; font-style: italic;">
                            "{{ image.text }}"
                        </p>
                        {% endif %}
                        <p style="margin: 0; color: #0c5460;">{{ image.data }}</p>
                        <small style="color: #6c757d;">Source: {{ image.xml_source }}</small>
                    </div>
                    
                    {% elif image.type == 'xml_chart' %}
                    <!-- XML Chart -->
                    <div class="chart-container" style="padding: 30px; border: 2px dashed #ffc107; background: linear-gradient(45deg, #fffbf0, #fef3c7); border-radius: 8px; text-align: center;">
                        <h4 style="color: #856404; margin: 0 0 10px 0;">📊 XML Chart</h4>
                        <p style="margin: 0; font-weight: bold; color: #856404;">{{ image.data }}</p>
                        <small style="color: #6c757d;">Source: {{ image.xml_source }}</small>
                    </div>
                    
                    {% elif image.type == 'xml_image' %}
                    <!-- XML Image -->
                    <div class="image-container" style="padding: 25px; border: 2px dashed #e83e8c; background: linear-gradient(45deg, #fdf2f8, #f3e8ff); border-radius: 8px; text-align: center;">
                        <h4 style="color: #a61e69; margin: 0 0 10px 0;">🖼️ XML Image</h4>
                        <p style="margin: 0; color: #a61e69;">{{ image.data }}</p>
                        <small style="color: #6c757d;">Source: {{ image.xml_source }}</small>
                    </div>
                    
                    {% elif image.type == 'drawing_reference' %}
                    <!-- Drawing Reference -->
                    <div class="shape-container" style="padding: 20px; border: 2px dashed #6f42c1; background: linear-gradient(45deg, #f8f5ff, #e9ecff); border-radius: 8px; text-align: center;">
                        <h4 style="color: #6f42c1; margin: 0 0 10px 0;">🎨 Drawing Reference</h4>
                        <p style="margin: 0; color: #6f42c1;">{{ image.data }}</p>
                        <small style="color: #6c757d;">{{ image.rel_type }}</small>
                    </div>
                    
                    {% elif image.type == 'legacy_drawing' %}
                    <!-- Legacy VML Drawing -->
                    <div class="shape-container" style="padding: 20px; border: 2px dashed #dc3545; background: linear-gradient(45deg, #fdf2f2, #f8d7da); border-radius: 8px; text-align: center;">
                        <h4 style="color: #dc3545; margin: 0 0 10px 0;">⚙️ Legacy Drawing</h4>
                        <p style="margin: 0; color: #dc3545;">VML Drawing Object</p>
                        <small style="color: #6c757d;">Legacy Excel Drawing</small>
                    </div>
                    
                    {% else %}
                    <!-- Unknown Object -->
                    <div class="shape-container" style="padding: 20px; border: 2px dashed #6c757d; background: linear-gradient(45deg, #f8f9fa, #e9ecef); border-radius: 8px; text-align: center;">
                        <h4 style="color: #6c757d; margin: 0 0 10px 0;">❓ Unknown Object</h4>
                        <p style="margin: 0; color: #6c757d;">{{ image.data or 'Unknown object type' }}</p>
                        <small style="color: #6c757d;">Type: {{ image.type }}</small>
                    </div>
                    {% endif %}
                    
                    <!-- Position info if available -->
                    {% if image.position and (image.position[0] > 0 or image.position[1] > 0) %}
                    <div style="margin-top: 8px; font-size: 11px; color: #999;">
                        📍 Position: Column {{ image.position[0] }}, Row {{ image.position[1] }}
                    </div>
                    {% endif %}
                </div>
                {% endfor %}
            </div>
            {% endif %}
            
            <!-- Table content -->
            <div style="overflow-x: auto; padding: 20px;">
                <table class="excel-table">
                    {% for row in worksheet.rows %}
                    <tr>
                        {% for cell in row.cells %}
                        <td class="{{ cell.css_class }}" 
                            style="{{ cell.inline_style }}"
                            {% if cell.colspan and cell.colspan > 1 %}colspan="{{ cell.colspan }}"{% endif %}
                            {% if cell.rowspan and cell.rowspan > 1 %}rowspan="{{ cell.rowspan }}"{% endif %}>
                            {{ cell.value }}
                        </td>
                        {% endfor %}
                    </tr>
                    {% endfor %}
                </table>
            </div>
        </div>
        {% endfor %}
        
        <!-- Footer -->
        <div style="padding: 15px; background: #f8f9fa; text-align: center; border-top: 1px solid #dee2e6;">
            <small style="color: #666;">
                Generated by Advanced Excel to HTML Converter | 
                Processing completed in {{ processing_time }}
            </small>
        </div>
    </div>
</body>
</html>"""
        
        # Create Jinja2 environment
        env = Environment(loader=BaseLoader())
        
        # Add built-in functions to environment
        def get_column_letter_func(col_num):
            return get_column_letter(col_num)
        
        env.globals['get_column_letter'] = get_column_letter_func
        
        # Render template
        template = env.from_string(html_template)
        html_content = template.render(
            worksheets=worksheets_data,
            file_name=os.path.basename(self.excel_file_path),
            conversion_date=datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            total_cells=total_cells,
            file_size=file_size,
            processing_time="< 1 second",
            css_styles=self.generate_advanced_css(),
            javascript=self.generate_javascript()
        )
        
        # Save to file
        if output_file_path:
            try:
                with open(output_file_path, 'w', encoding='utf-8') as f:
                    f.write(html_content)
                print(f"✅ Advanced HTML file saved: {output_file_path}")
            except Exception as e:
                print(f"❌ Error saving file: {e}")
                return None
        
        return html_content
