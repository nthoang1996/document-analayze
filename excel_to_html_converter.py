"""
Excel to HTML Converter with Full Cell Formatting
Developed by: AI/ML Engineer
Date: September 2025

Features:
- Preserve all cell formatting (font, color, background, borders, alignment)
- Support merged cells
- Handle multiple worksheets
- Export images/charts if present
- Responsive HTML output
- Custom CSS styling
"""

import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Alignment
from openpyxl.utils import get_column_letter
import pandas as pd
from jinja2 import Template
import os
import json
import base64
from typing import Dict, List, Optional, Tuple, Any
import re
from datetime import datetime


class ExcelToHTMLConverter:
    """
    Advanced Excel to HTML converter with full formatting support
    """
    
    def __init__(self, excel_file_path: str):
        """
        Initialize converter with Excel file path
        
        Args:
            excel_file_path (str): Path to Excel file
        """
        self.excel_file_path = excel_file_path
        self.workbook = None
        self.worksheets_data = {}
        self.merged_cells = {}
        self.cell_styles = {}
        
    def load_workbook(self) -> bool:
        """
        Load Excel workbook
        
        Returns:
            bool: True if successful, False otherwise
        """
        try:
            self.workbook = openpyxl.load_workbook(
                self.excel_file_path, 
                data_only=False,  # Keep formulas
                keep_vba=False
            )
            return True
        except Exception as e:
            print(f"Error loading workbook: {e}")
            return False
    
    def rgb_to_hex(self, rgb_color) -> str:
        """
        Convert RGB color to hex format
        
        Args:
            rgb_color: RGB color object
            
        Returns:
            str: Hex color string
        """
        if rgb_color and hasattr(rgb_color, 'rgb') and rgb_color.rgb:
            try:
                # Get RGB value - it might be a string or RGB object
                if hasattr(rgb_color.rgb, '__str__'):
                    hex_color = str(rgb_color.rgb)
                else:
                    hex_color = rgb_color.rgb
                
                # Ensure it's a string
                hex_color = str(hex_color)
                
                # Remove any prefix if present
                if hex_color.startswith('0x'):
                    hex_color = hex_color[2:]
                elif hex_color.startswith('#'):
                    hex_color = hex_color[1:]
                
                # Handle ARGB format (8 characters) vs RGB format (6 characters)
                if len(hex_color) == 8:  # ARGB format
                    hex_color = hex_color[2:]  # Remove alpha channel
                elif len(hex_color) == 6:  # RGB format
                    pass  # Already correct
                else:
                    # Try to extract from RGB object properties
                    if hasattr(rgb_color, 'r') and hasattr(rgb_color, 'g') and hasattr(rgb_color, 'b'):
                        r = getattr(rgb_color, 'r', 0)
                        g = getattr(rgb_color, 'g', 0) 
                        b = getattr(rgb_color, 'b', 0)
                        hex_color = f"{r:02x}{g:02x}{b:02x}"
                    else:
                        return "#000000"  # Default if can't parse
                
                # Ensure hex_color is exactly 6 characters
                if len(hex_color) == 6:
                    return f"#{hex_color.upper()}"
                else:
                    return "#000000"  # Default if invalid length
                    
            except Exception as e:
                print(f"Warning: Could not parse color {rgb_color}: {e}")
                return "#000000"  # Default black
        
        return "#000000"  # Default black
    
    def get_border_style(self, border) -> Dict[str, str]:
        """
        Extract border styling from cell
        
        Args:
            border: Border object from openpyxl
            
        Returns:
            Dict[str, str]: Border CSS properties
        """
        border_styles = {}
        
        try:
            if border and hasattr(border, 'left') and border.left and border.left.style:
                color = self.rgb_to_hex(border.left.color) if border.left.color else '#000000'
                border_styles['border-left'] = f"1px {border.left.style} {color}"
            
            if border and hasattr(border, 'right') and border.right and border.right.style:
                color = self.rgb_to_hex(border.right.color) if border.right.color else '#000000'
                border_styles['border-right'] = f"1px {border.right.style} {color}"
            
            if border and hasattr(border, 'top') and border.top and border.top.style:
                color = self.rgb_to_hex(border.top.color) if border.top.color else '#000000'
                border_styles['border-top'] = f"1px {border.top.style} {color}"
            
            if border and hasattr(border, 'bottom') and border.bottom and border.bottom.style:
                color = self.rgb_to_hex(border.bottom.color) if border.bottom.color else '#000000'
                border_styles['border-bottom'] = f"1px {border.bottom.style} {color}"
        
        except Exception as e:
            print(f"Warning: Error processing border styles: {e}")
        
        return border_styles
    
    def get_alignment_style(self, alignment) -> Dict[str, str]:
        """
        Extract alignment styling from cell
        
        Args:
            alignment: Alignment object from openpyxl
            
        Returns:
            Dict[str, str]: Alignment CSS properties
        """
        alignment_styles = {}
        
        if alignment.horizontal:
            if alignment.horizontal == 'center':
                alignment_styles['text-align'] = 'center'
            elif alignment.horizontal == 'right':
                alignment_styles['text-align'] = 'right'
            elif alignment.horizontal == 'left':
                alignment_styles['text-align'] = 'left'
            elif alignment.horizontal == 'justify':
                alignment_styles['text-align'] = 'justify'
        
        if alignment.vertical:
            if alignment.vertical == 'center':
                alignment_styles['vertical-align'] = 'middle'
            elif alignment.vertical == 'top':
                alignment_styles['vertical-align'] = 'top'
            elif alignment.vertical == 'bottom':
                alignment_styles['vertical-align'] = 'bottom'
        
        if alignment.wrap_text:
            alignment_styles['white-space'] = 'pre-wrap'
            alignment_styles['word-wrap'] = 'break-word'
        
        if alignment.text_rotation:
            alignment_styles['transform'] = f'rotate({alignment.text_rotation}deg)'
        
        return alignment_styles
    
    def get_font_style(self, font) -> Dict[str, str]:
        """
        Extract font styling from cell
        
        Args:
            font: Font object from openpyxl
            
        Returns:
            Dict[str, str]: Font CSS properties
        """
        font_styles = {}
        
        try:
            if font and hasattr(font, 'name') and font.name:
                font_styles['font-family'] = f'"{font.name}", Arial, sans-serif'
            
            if font and hasattr(font, 'size') and font.size:
                font_styles['font-size'] = f'{font.size}pt'
            
            if font and hasattr(font, 'bold') and font.bold:
                font_styles['font-weight'] = 'bold'
            
            if font and hasattr(font, 'italic') and font.italic:
                font_styles['font-style'] = 'italic'
            
            if font and hasattr(font, 'underline') and font.underline:
                if font.underline == 'single':
                    font_styles['text-decoration'] = 'underline'
                elif font.underline == 'double':
                    font_styles['text-decoration'] = 'underline'
                    font_styles['text-decoration-style'] = 'double'
            
            if font and hasattr(font, 'strike') and font.strike:
                font_styles['text-decoration'] = 'line-through'
            
            if font and hasattr(font, 'color') and font.color:
                font_styles['color'] = self.rgb_to_hex(font.color)
        
        except Exception as e:
            print(f"Warning: Error processing font styles: {e}")
        
        return font_styles
    
    def get_fill_style(self, fill) -> Dict[str, str]:
        """
        Extract background fill styling from cell
        
        Args:
            fill: PatternFill object from openpyxl
            
        Returns:
            Dict[str, str]: Background CSS properties
        """
        fill_styles = {}
        
        try:
            if fill and hasattr(fill, 'fill_type'):
                if fill.fill_type == 'solid' and hasattr(fill, 'start_color') and fill.start_color:
                    fill_styles['background-color'] = self.rgb_to_hex(fill.start_color)
                elif (fill.fill_type == 'linear' and 
                      hasattr(fill, 'start_color') and fill.start_color and 
                      hasattr(fill, 'end_color') and fill.end_color):
                    start_color = self.rgb_to_hex(fill.start_color)
                    end_color = self.rgb_to_hex(fill.end_color)
                    fill_styles['background'] = f'linear-gradient(to bottom, {start_color}, {end_color})'
        
        except Exception as e:
            print(f"Warning: Error processing fill styles: {e}")
        
        return fill_styles
    
    def extract_cell_styles(self, cell) -> Dict[str, str]:
        """
        Extract complete styling from a cell
        
        Args:
            cell: Cell object from openpyxl
            
        Returns:
            Dict[str, str]: Complete CSS styles for the cell
        """
        styles = {}
        
        try:
            # Font styles
            if cell and hasattr(cell, 'font') and cell.font:
                styles.update(self.get_font_style(cell.font))
            
            # Fill/Background styles
            if cell and hasattr(cell, 'fill') and cell.fill:
                styles.update(self.get_fill_style(cell.fill))
            
            # Border styles
            if cell and hasattr(cell, 'border') and cell.border:
                styles.update(self.get_border_style(cell.border))
            
            # Alignment styles
            if cell and hasattr(cell, 'alignment') and cell.alignment:
                styles.update(self.get_alignment_style(cell.alignment))
            
            # Number format
            if (cell and hasattr(cell, 'number_format') and 
                cell.number_format and cell.number_format != 'General'):
                if 'date' in cell.number_format.lower() or 'time' in cell.number_format.lower():
                    styles['white-space'] = 'nowrap'
        
        except Exception as e:
            print(f"Warning: Error extracting cell styles: {e}")
        
        return styles
    
    def format_cell_value(self, cell) -> str:
        """
        Format cell value according to its type and number format
        
        Args:
            cell: Cell object from openpyxl
            
        Returns:
            str: Formatted cell value
        """
        if cell.value is None:
            return ""
        
        # Handle different data types
        if isinstance(cell.value, datetime):
            if cell.number_format:
                try:
                    return cell.value.strftime('%Y-%m-%d %H:%M:%S')
                except:
                    return str(cell.value)
            return str(cell.value)
        
        # Handle formulas
        if str(cell.value).startswith('='):
            # Try to get calculated value
            try:
                if hasattr(cell, 'calculated_value') and cell.calculated_value is not None:
                    return str(cell.calculated_value)
                else:
                    return f"Formula: {cell.value}"
            except:
                return f"Formula: {cell.value}"
        
        # Handle numbers with specific formatting
        if isinstance(cell.value, (int, float)):
            if cell.number_format and '%' in cell.number_format:
                return f"{cell.value * 100:.2f}%"
            elif cell.number_format and '0.00' in cell.number_format:
                return f"{cell.value:.2f}"
        
        return str(cell.value)
    
    def process_worksheet(self, worksheet) -> Dict[str, Any]:
        """
        Process a single worksheet and extract all data and formatting
        
        Args:
            worksheet: Worksheet object from openpyxl
            
        Returns:
            Dict[str, Any]: Processed worksheet data
        """
        ws_data = {
            'name': worksheet.title,
            'rows': [],
            'merged_cells': [],
            'max_row': worksheet.max_row,
            'max_column': worksheet.max_column,
            'column_widths': {},
            'row_heights': {}
        }
        
        # Extract merged cells information
        for merged_range in worksheet.merged_cells.ranges:
            ws_data['merged_cells'].append({
                'range': str(merged_range),
                'min_row': merged_range.min_row,
                'max_row': merged_range.max_row,
                'min_col': merged_range.min_col,
                'max_col': merged_range.max_col
            })
        
        # Extract column widths
        for col_letter, col_dimension in worksheet.column_dimensions.items():
            if col_dimension.width:
                ws_data['column_widths'][col_letter] = col_dimension.width
        
        # Extract row heights
        for row_num, row_dimension in worksheet.row_dimensions.items():
            if row_dimension.height:
                ws_data['row_heights'][row_num] = row_dimension.height
        
        # Process each row
        for row_num in range(1, worksheet.max_row + 1):
            row_data = {
                'number': row_num,
                'cells': [],
                'height': ws_data['row_heights'].get(row_num, None)
            }
            
            for col_num in range(1, worksheet.max_column + 1):
                cell = worksheet.cell(row=row_num, column=col_num)
                col_letter = get_column_letter(col_num)
                
                # Check if cell is part of merged range
                is_merged = False
                merged_info = None
                for merged_range in ws_data['merged_cells']:
                    if (merged_range['min_row'] <= row_num <= merged_range['max_row'] and
                        merged_range['min_col'] <= col_num <= merged_range['max_col']):
                        is_merged = True
                        merged_info = merged_range
                        break
                
                cell_data = {
                    'coordinate': cell.coordinate,
                    'value': self.format_cell_value(cell),
                    'raw_value': cell.value,
                    'data_type': cell.data_type,
                    'styles': self.extract_cell_styles(cell),
                    'is_merged': is_merged,
                    'merged_info': merged_info,
                    'column': col_letter,
                    'row': row_num,
                    'column_width': ws_data['column_widths'].get(col_letter, None)
                }
                
                row_data['cells'].append(cell_data)
            
            ws_data['rows'].append(row_data)
        
        return ws_data
    
    def generate_css_styles(self) -> str:
        """
        Generate CSS styles for the HTML output
        
        Returns:
            str: CSS styles
        """
        css = """
        <style>
        * {
            box-sizing: border-box;
        }
        
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background-color: #f5f5f5;
            line-height: 1.4;
        }
        
        .excel-container {
            background: white;
            border-radius: 8px;
            box-shadow: 0 4px 20px rgba(0,0,0,0.1);
            overflow: hidden;
            max-width: 100%;
        }
        
        .worksheet-tabs {
            background: linear-gradient(135deg, #f8f9fa, #e9ecef);
            border-bottom: 2px solid #dee2e6;
            padding: 0;
            margin: 0;
            display: flex;
            overflow-x: auto;
            flex-wrap: nowrap;
        }
        
        .worksheet-tab {
            padding: 15px 25px;
            background: transparent;
            border: none;
            cursor: pointer;
            border-bottom: 3px solid transparent;
            font-size: 14px;
            font-weight: 500;
            white-space: nowrap;
            transition: all 0.3s ease;
            color: #495057;
            min-width: 120px;
        }
        
        .worksheet-tab:hover {
            background: rgba(0,123,255,0.1);
            color: #007bff;
        }
        
        .worksheet-tab.active {
            background: white;
            border-bottom-color: #007bff;
            color: #007bff;
            font-weight: bold;
            box-shadow: 0 -2px 8px rgba(0,123,255,0.2);
        }
        
        .worksheet-content {
            display: none;
            padding: 20px;
            overflow: auto;
            max-height: 80vh;
        }
        
        .worksheet-content.active {
            display: block !important;
        }
        
        .excel-table {
            border-collapse: collapse;
            width: 100%;
            font-size: 12px;
            background: white;
            margin: 0;
            border: 2px solid #dee2e6;
        }
        
        .excel-table th {
            background: linear-gradient(135deg, #f8f9fa, #e9ecef) !important;
            border: 1px solid #adb5bd !important;
            padding: 8px 6px !important;
            text-align: center !important;
            font-weight: bold !important;
            color: #495057 !important;
            font-size: 11px !important;
            min-width: 60px;
            position: sticky;
            top: 0;
            z-index: 10;
        }
        
        .excel-table td {
            border: 1px solid #dee2e6 !important;
            padding: 4px 6px !important;
            vertical-align: top !important;
            min-width: 60px;
            max-width: 300px;
            word-wrap: break-word;
            position: relative;
            font-size: 12px;
        }
        
        .row-header {
            background: linear-gradient(135deg, #f8f9fa, #e9ecef) !important;
            text-align: center !important;
            font-weight: bold !important;
            color: #495057 !important;
            min-width: 40px !important;
            width: 40px !important;
            position: sticky;
            left: 0;
            z-index: 5;
        }
        
        .merged-cell {
            background-color: #fff3cd !important;
            border: 2px solid #ffc107 !important;
        }
        
        .formula-cell {
            background-color: #e7f3ff !important;
            position: relative;
        }
        
        .formula-cell::before {
            content: "fx";
            position: absolute;
            top: 1px;
            right: 2px;
            font-size: 8px;
            color: #007bff;
            font-weight: bold;
        }
        
        .date-cell {
            background-color: #f0f8f0 !important;
        }
        
        .number-cell {
            text-align: right !important;
            font-family: 'Courier New', monospace;
        }
        
        .text-cell {
            text-align: left !important;
        }
        
        .cell-tooltip {
            position: absolute;
            background: #333;
            color: white;
            padding: 5px 8px;
            border-radius: 4px;
            font-size: 10px;
            z-index: 1000;
            display: none;
            white-space: nowrap;
            pointer-events: none;
            top: -30px;
            left: 0;
            max-width: 200px;
        }
        
        .excel-table td:hover .cell-tooltip {
            display: block;
        }
        
        .metadata {
            background: #f8f9fa;
            padding: 15px;
            border-top: 1px solid #dee2e6;
            font-size: 12px;
            color: #6c757d;
        }
        
        .loading {
            text-align: center;
            padding: 50px;
            color: #6c757d;
        }
        
        /* Shape and image containers */
        .shape-container {
            margin: 10px 0;
            padding: 10px;
            border: 1px dashed #ccc;
            background: #f9f9f9;
            text-align: center;
        }
        
        .embedded-shape {
            max-width: 100%;
            height: auto;
            border: 1px solid #dee2e6;
            border-radius: 4px;
        }
        
        /* Mobile responsive */
        @media (max-width: 768px) {
            body {
                padding: 10px;
            }
            
            .excel-container {
                margin: 0;
            }
            
            .worksheet-content {
                padding: 10px;
                overflow-x: auto;
            }
            
            .excel-table {
                font-size: 10px;
            }
            
            .excel-table td, .excel-table th {
                padding: 3px !important;
                min-width: 50px;
            }
            
            .worksheet-tab {
                padding: 10px 15px;
                font-size: 12px;
                min-width: 80px;
            }
        }
        
        /* Print styles */
        @media print {
            .worksheet-tabs, .metadata {
                display: none !important;
            }
            
            .worksheet-content {
                display: block !important;
                padding: 0;
                max-height: none;
            }
            
            .excel-table {
                font-size: 8px;
            }
            
            .excel-table td, .excel-table th {
                padding: 2px !important;
            }
        }
        </style>
        """
        return css
    
    def generate_javascript(self) -> str:
        """
        Generate JavaScript for interactive features
        
        Returns:
            str: JavaScript code
        """
        js = """
        <script>
        // Worksheet tab switching
        function switchWorksheet(tabElement, worksheetId) {
            // Remove active class from all tabs and contents
            document.querySelectorAll('.worksheet-tab').forEach(tab => {
                tab.classList.remove('active');
            });
            document.querySelectorAll('.worksheet-content').forEach(content => {
                content.classList.remove('active');
            });
            
            // Add active class to clicked tab and corresponding content
            tabElement.classList.add('active');
            document.getElementById(worksheetId).classList.add('active');
        }
        
        // Initialize first tab as active
        document.addEventListener('DOMContentLoaded', function() {
            const firstTab = document.querySelector('.worksheet-tab');
            const firstContent = document.querySelector('.worksheet-content');
            
            if (firstTab && firstContent) {
                firstTab.classList.add('active');
                firstContent.classList.add('active');
            }
        });
        
        // Add cell selection functionality
        document.addEventListener('DOMContentLoaded', function() {
            document.querySelectorAll('.excel-table td:not(.row-header)').forEach(cell => {
                cell.addEventListener('click', function() {
                    // Remove selection from other cells
                    document.querySelectorAll('.excel-table td.selected').forEach(selectedCell => {
                        selectedCell.classList.remove('selected');
                    });
                    
                    // Add selection to clicked cell
                    this.classList.add('selected');
                });
            });
        });
        </script>
        
        <style>
        .excel-table td.selected {
            background-color: #cce5ff !important;
            border: 2px solid #007acc !important;
        }
        </style>
        """
        return js
    
    def convert_to_html(self, output_path: str = None) -> str:
        """
        Convert Excel file to HTML with full formatting
        
        Args:
            output_path (str, optional): Output HTML file path
            
        Returns:
            str: HTML content
        """
        if not self.load_workbook():
            return None
        
        # Process all worksheets
        worksheets_data = []
        for ws_name in self.workbook.sheetnames:
            worksheet = self.workbook[ws_name]
            ws_data = self.process_worksheet(worksheet)
            worksheets_data.append(ws_data)
        
        # Generate HTML template
        html_template = """
        <!DOCTYPE html>
        <html lang="vi">
        <head>
            <meta charset="UTF-8">
            <meta name="viewport" content="width=device-width, initial-scale=1.0">
            <title>Excel to HTML - {{ file_name }}</title>
            {{ css_styles }}
            {{ javascript }}
        </head>
        <body>
            <div class="excel-container">
                <div class="worksheet-tabs">
                    {% for worksheet in worksheets %}
                    <button class="worksheet-tab" onclick="switchWorksheet(this, 'worksheet_{{ loop.index0 }}')">
                        {{ worksheet.name }}
                    </button>
                    {% endfor %}
                </div>
                
                {% for worksheet in worksheets %}
                <div id="worksheet_{{ loop.index0 }}" class="worksheet-content">
                    <h3>{{ worksheet.name }}</h3>
                    <div style="overflow-x: auto;">
                        <table class="excel-table">
                            <!-- Column headers -->
                            <thead>
                                <tr>
                                    <th class="row-header"></th>
                                    {% for col_num in range(1, worksheet.max_column + 1) %}
                                    <th>{{ get_column_letter(col_num) }}</th>
                                    {% endfor %}
                                </tr>
                            </thead>
                            <tbody>
                                {% for row in worksheet.rows %}
                                <tr{% if row.height %} style="height: {{ row.height }}px"{% endif %}>
                                    <td class="row-header">{{ row.number }}</td>
                                    {% for cell in row.cells %}
                                    {% set merged_skip = false %}
                                    {% if cell.is_merged and cell.merged_info %}
                                        {% if cell.row == cell.merged_info.min_row and cell.column == get_column_letter(cell.merged_info.min_col) %}
                                            <td 
                                                rowspan="{{ cell.merged_info.max_row - cell.merged_info.min_row + 1 }}"
                                                colspan="{{ cell.merged_info.max_col - cell.merged_info.min_col + 1 }}"
                                                {% if cell.styles %}
                                                style="{% for prop, value in cell.styles.items() %}{{ prop }}: {{ value }}; {% endfor %}"
                                                {% endif %}
                                                class="{% if cell.data_type == 'n' %}number-cell{% elif cell.data_type == 'd' %}date-cell{% elif cell.raw_value and (cell.raw_value|string).startswith('=') %}formula-cell{% else %}text-cell{% endif %} {% if cell.is_merged %}merged-cell{% endif %}"
                                                title="Cell: {{ cell.coordinate }}{% if cell.raw_value != cell.value %} | Formula: {{ cell.raw_value }}{% endif %}"
                                            >
                                                {{ cell.value }}
                                                <div class="cell-tooltip">{{ cell.coordinate }}</div>
                                            </td>
                                        {% endif %}
                                    {% else %}
                                        <td 
                                            {% if cell.styles %}
                                            style="{% for prop, value in cell.styles.items() %}{{ prop }}: {{ value }}; {% endfor %}{% if cell.column_width %}width: {{ cell.column_width * 8 }}px;{% endif %}"
                                            {% endif %}
                                            class="{% if cell.data_type == 'n' %}number-cell{% elif cell.data_type == 'd' %}date-cell{% elif cell.raw_value and (cell.raw_value|string).startswith('=') %}formula-cell{% else %}text-cell{% endif %}"
                                            title="Cell: {{ cell.coordinate }}{% if cell.raw_value != cell.value %} | Formula: {{ cell.raw_value }}{% endif %}"
                                        >
                                            {{ cell.value }}
                                            <div class="cell-tooltip">{{ cell.coordinate }}</div>
                                        </td>
                                    {% endif %}
                                    {% endfor %}
                                </tr>
                                {% endfor %}
                            </tbody>
                        </table>
                    </div>
                </div>
                {% endfor %}
                
                <div class="metadata">
                    <strong>File Information:</strong><br>
                    <strong>Original File:</strong> {{ file_name }}<br>
                    <strong>Converted:</strong> {{ conversion_date }}<br>
                    <strong>Worksheets:</strong> {{ worksheets|length }}<br>
                    <strong>Total Cells:</strong> {{ total_cells }}<br>
                    <em>Converted by Excel to HTML Converter v2.0</em>
                </div>
            </div>
        </body>
        </html>
        """
        
        # Calculate total cells
        total_cells = sum(ws['max_row'] * ws['max_column'] for ws in worksheets_data)
        
        # Render template
        template = Template(html_template)
        
        # Helper function for template
        def get_column_letter_func(col_num):
            return get_column_letter(col_num)
        
        # Create template environment with helper functions
        from jinja2 import Environment
        env = Environment()
        env.globals['str'] = str
        env.globals['len'] = len
        env.globals['range'] = range
        env.globals['enumerate'] = enumerate
        env.globals['get_column_letter'] = get_column_letter_func
        
        template = env.from_string(html_template)
        
        html_content = template.render(
            worksheets=worksheets_data,
            file_name=os.path.basename(self.excel_file_path),
            conversion_date=datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            total_cells=total_cells,
            css_styles=self.generate_css_styles(),
            javascript=self.generate_javascript()
        )
        
        # Save to file if output path provided
        if output_path:
            try:
                with open(output_path, 'w', encoding='utf-8') as f:
                    f.write(html_content)
                print(f"HTML file saved successfully: {output_path}")
            except Exception as e:
                print(f"Error saving HTML file: {e}")
        
        return html_content


def main():
    """
    Main function for command line usage
    """
    import sys
    
    if len(sys.argv) < 2:
        print("Usage: python excel_to_html_converter.py <excel_file_path> [output_html_path]")
        return
    
    excel_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    
    if not os.path.exists(excel_file):
        print(f"Error: Excel file '{excel_file}' not found!")
        return
    
    # Generate output filename if not provided
    if not output_file:
        base_name = os.path.splitext(os.path.basename(excel_file))[0]
        output_file = f"{base_name}_converted.html"
    
    print(f"Converting '{excel_file}' to HTML...")
    
    # Create converter and convert
    converter = ExcelToHTMLConverter(excel_file)
    html_content = converter.convert_to_html(output_file)
    
    if html_content:
        print(f"Conversion completed successfully!")
        print(f"Output file: {output_file}")
    else:
        print("Conversion failed!")


if __name__ == "__main__":
    main()
