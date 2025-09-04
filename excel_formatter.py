import io
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, Fill, PatternFill, Border, Side, Alignment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
from typing import Dict, Any, Tuple, List
import re

class ExcelFormatter:
    """Handles Excel file formatting operations using OpenPyXL"""
    
    def __init__(self, uploaded_file):
        self.original_file = uploaded_file
        self.workbook = None
        self.load_workbook()
    
    def load_workbook(self):
        """Load the Excel workbook from uploaded file"""
        try:
            # Reset file pointer
            self.original_file.seek(0)
            self.workbook = load_workbook(self.original_file, data_only=False)
        except Exception as e:
            raise Exception(f"Failed to load workbook: {str(e)}")
    
    def get_file_info(self) -> Dict[str, Any]:
        """Get information about the Excel file structure"""
        info = {
            'sheet_names': self.workbook.sheetnames,
            'columns': {},
            'dimensions': {}
        }
        
        for sheet_name in self.workbook.sheetnames:
            sheet = self.workbook[sheet_name]
            
            # Get column headers (first row)
            columns = []
            for cell in sheet[1]:
                if cell.value:
                    columns.append(str(cell.value))
                else:
                    columns.append(f"Column_{get_column_letter(cell.column)}")
            
            info['columns'][sheet_name] = columns
            
            # Get data dimensions
            if sheet.max_row > 0 and sheet.max_column > 0:
                info['dimensions'][sheet_name] = f"A1:{get_column_letter(sheet.max_column)}{sheet.max_row}"
            else:
                info['dimensions'][sheet_name] = "A1:A1"
        
        return info
    
    def apply_formatting(self, instructions: Dict[str, Any]) -> Tuple[bool, str]:
        """
        Apply formatting instructions to the Excel file
        
        Args:
            instructions: Structured formatting instructions from LangChain agent
            
        Returns:
            Tuple of (success: bool, message: str)
        """
        try:
            action_type = instructions.get('action_type', 'formatting')
            target_sheet = instructions.get('target_sheet', self.workbook.sheetnames[0])
            target_range = instructions.get('target_range', 'A1')
            format_instructions = instructions.get('instructions', {})
            
            # Get target sheet(s)
            if target_sheet == 'all':
                sheets = [self.workbook[sheet_name] for sheet_name in self.workbook.sheetnames]
            else:
                if target_sheet not in self.workbook.sheetnames:
                    return False, f"Sheet '{target_sheet}' not found"
                sheets = [self.workbook[target_sheet]]
            
            # Apply formatting to each target sheet
            for sheet in sheets:
                success, message = self._apply_to_sheet(sheet, target_range, format_instructions, action_type)
                if not success:
                    return False, message
            
            description = instructions.get('description', 'Formatting applied successfully')
            return True, description
            
        except Exception as e:
            return False, f"Error applying formatting: {str(e)}"
    
    def _apply_to_sheet(self, sheet, target_range: str, instructions: Dict[str, Any], action_type: str) -> Tuple[bool, str]:
        """Apply formatting to a specific sheet"""
        
        try:
            # Parse target range
            cells = self._parse_range(sheet, target_range)
            
            if action_type == 'conditional_formatting':
                return self._apply_conditional_formatting(sheet, target_range, instructions)
            elif action_type == 'formula':
                return self._apply_formula(sheet, instructions)
            else:
                return self._apply_cell_formatting(cells, instructions)
                
        except Exception as e:
            return False, f"Error applying to sheet: {str(e)}"
    
    def _parse_range(self, sheet, range_str: str):
        """Parse range string and return list of cells"""
        cells = []
        
        try:
            # Handle full column reference (e.g., "B:B")
            if ':' in range_str and range_str.count(':') == 1:
                start, end = range_str.split(':')
                if start.isalpha() and end.isalpha() and start == end:
                    # Full column reference
                    col_letter = start
                    for row in range(1, sheet.max_row + 1):
                        cells.append(sheet[f"{col_letter}{row}"])
                    return cells
            
            # Handle standard range (e.g., "A1:C10")
            if ':' in range_str:
                for row in sheet[range_str]:
                    if isinstance(row, tuple):
                        cells.extend(row)
                    else:
                        cells.append(row)
            else:
                # Single cell
                cells.append(sheet[range_str])
                
        except Exception:
            # Fallback to single cell A1
            cells.append(sheet['A1'])
        
        return cells
    
    def _apply_cell_formatting(self, cells, instructions: Dict[str, Any]) -> Tuple[bool, str]:
        """Apply formatting to cells"""
        
        for cell in cells:
            # Font formatting
            if 'font' in instructions:
                font_attrs = {}
                font_info = instructions['font']
                
                if 'bold' in font_info:
                    font_attrs['bold'] = font_info['bold']
                if 'italic' in font_info:
                    font_attrs['italic'] = font_info['italic']
                if 'size' in font_info:
                    font_attrs['size'] = font_info['size']
                if 'color' in font_info:
                    font_attrs['color'] = font_info['color'].replace('#', '')
                if 'name' in font_info:
                    font_attrs['name'] = font_info['name']
                
                if font_attrs:
                    cell.font = Font(**font_attrs)
            
            # Fill formatting
            if 'fill' in instructions:
                fill_info = instructions['fill']
                if 'color' in fill_info:
                    color = fill_info['color'].replace('#', '')
                    pattern = fill_info.get('pattern', 'solid')
                    cell.fill = PatternFill(start_color=color, end_color=color, fill_type=pattern)
            
            # Border formatting
            if 'borders' in instructions:
                border_info = instructions['borders']
                style = border_info.get('style', 'thin')
                color = border_info.get('color', '000000').replace('#', '')
                sides = border_info.get('sides', ['all'])
                
                border_side = Side(style=style, color=color)
                
                if 'all' in sides:
                    cell.border = Border(
                        left=border_side, right=border_side,
                        top=border_side, bottom=border_side
                    )
                else:
                    border_attrs = {}
                    if 'left' in sides:
                        border_attrs['left'] = border_side
                    if 'right' in sides:
                        border_attrs['right'] = border_side
                    if 'top' in sides:
                        border_attrs['top'] = border_side
                    if 'bottom' in sides:
                        border_attrs['bottom'] = border_side
                    
                    cell.border = Border(**border_attrs)
            
            # Alignment
            if 'alignment' in instructions:
                align_info = instructions['alignment']
                alignment_attrs = {}
                
                if 'horizontal' in align_info:
                    alignment_attrs['horizontal'] = align_info['horizontal']
                if 'vertical' in align_info:
                    alignment_attrs['vertical'] = align_info['vertical']
                
                if alignment_attrs:
                    cell.alignment = Alignment(**alignment_attrs)
        
        # Column width adjustment
        if 'column_width' in instructions:
            width_info = instructions['column_width']
            if 'auto_fit' in width_info and width_info['auto_fit']:
                # Auto-fit columns for the cells
                columns = set()
                for cell in cells:
                    columns.add(cell.column)
                
                for col in columns:
                    sheet = cell.parent
                    column_letter = get_column_letter(col)
                    sheet.column_dimensions[column_letter].auto_size = True
            
            elif 'width' in width_info:
                columns = set()
                for cell in cells:
                    columns.add(cell.column)
                
                for col in columns:
                    sheet = cell.parent
                    column_letter = get_column_letter(col)
                    sheet.column_dimensions[column_letter].width = width_info['width']
        
        return True, "Cell formatting applied successfully"
    
    def _apply_conditional_formatting(self, sheet, target_range: str, instructions: Dict[str, Any]) -> Tuple[bool, str]:
        """Apply conditional formatting"""
        
        cond_format = instructions.get('conditional_formatting', {})
        format_type = cond_format.get('type', 'cell_value')
        operator = cond_format.get('operator', 'greater_than')
        values = cond_format.get('values', [])
        format_style = cond_format.get('format', {})
        
        # Create formatting style
        font_color = format_style.get('font_color', '000000').replace('#', '')
        fill_color = format_style.get('fill_color', 'FFFF00').replace('#', '')
        
        fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type='solid')
        font = Font(color=font_color)
        
        try:
            # Convert target range to proper format for conditional formatting
            formatted_range = self._normalize_range_for_conditional_formatting(sheet, target_range)
            
            if format_type == 'cell_value' and values:
                # Map operators
                operator_map = {
                    'greater_than': 'greaterThan',
                    'less_than': 'lessThan',
                    'equal_to': 'equal',
                    'between': 'between',
                    'contains': 'containsText'
                }
                
                openpyxl_operator = operator_map.get(operator, 'greaterThan')
                
                if operator == 'between' and len(values) >= 2:
                    rule = CellIsRule(
                        operator=openpyxl_operator,
                        formula=[values[0], values[1]],
                        fill=fill,
                        font=font
                    )
                else:
                    rule = CellIsRule(
                        operator=openpyxl_operator,
                        formula=[values[0]] if values else ['0'],
                        fill=fill,
                        font=font
                    )
                
                sheet.conditional_formatting.add(formatted_range, rule)
                return True, "Conditional formatting applied successfully"
            
        except Exception as e:
            return False, f"Error applying conditional formatting: {str(e)}"
        
        return False, "Invalid conditional formatting parameters"
    
    def _normalize_range_for_conditional_formatting(self, sheet, range_str: str) -> str:
        """Normalize range string for conditional formatting"""
        try:
            # Handle full column reference (e.g., "B:B")
            if ':' in range_str and range_str.count(':') == 1:
                start, end = range_str.split(':')
                if start.isalpha() and end.isalpha() and start == end:
                    # Full column reference - convert to proper range
                    col_letter = start
                    return f"{col_letter}1:{col_letter}{sheet.max_row}"
            
            # If it's already a proper range, return as is
            if ':' in range_str:
                return range_str
            
            # Single cell - make it a single cell range
            return range_str
            
        except Exception:
            # Fallback to A1
            return "A1"
    
    def _apply_formula(self, sheet, instructions: Dict[str, Any]) -> Tuple[bool, str]:
        """Apply formula to cells"""
        
        formula_info = instructions.get('formula', {})
        formula_text = formula_info.get('formula_text', '')
        target_cell = formula_info.get('target_cell', 'A1')
        
        if not formula_text:
            return False, "No formula specified"
        
        try:
            sheet[target_cell] = formula_text
            return True, f"Formula '{formula_text}' applied to cell {target_cell}"
        except Exception as e:
            return False, f"Error applying formula: {str(e)}"
    
    def get_formatted_file(self) -> bytes:
        """Get the formatted Excel file as bytes"""
        output = io.BytesIO()
        self.workbook.save(output)
        output.seek(0)
        return output.getvalue()
