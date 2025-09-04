import pandas as pd
import streamlit as st
from typing import Any
import io

def validate_excel_file(uploaded_file) -> bool:
    """
    Validate if the uploaded file is a valid Excel file
    
    Args:
        uploaded_file: Streamlit uploaded file object
        
    Returns:
        bool: True if valid Excel file, False otherwise
    """
    try:
        # Check file extension
        if not uploaded_file.name.lower().endswith(('.xlsx', '.xls')):
            return False
        
        # Try to read the file
        uploaded_file.seek(0)
        pd.read_excel(uploaded_file, nrows=1)
        uploaded_file.seek(0)
        
        return True
    except Exception:
        return False

def create_download_link(file_data: bytes, filename: str, mime_type: str = "application/octet-stream") -> str:
    """
    Create a download link for file data
    
    Args:
        file_data: Bytes data of the file
        filename: Name for the downloaded file
        mime_type: MIME type of the file
        
    Returns:
        str: HTML download link
    """
    import base64
    
    b64 = base64.b64encode(file_data).decode()
    href = f'<a href="data:{mime_type};base64,{b64}" download="{filename}">Download {filename}</a>'
    return href

def format_chat_message(role: str, content: str) -> dict:
    """
    Format a chat message for session state storage
    
    Args:
        role: 'user' or 'assistant'
        content: Message content
        
    Returns:
        dict: Formatted message
    """
    return {
        "role": role,
        "content": content
    }

def parse_color_name(color_name: str) -> str:
    """
    Convert color names to hex codes
    
    Args:
        color_name: Name of the color (e.g., 'red', 'blue')
        
    Returns:
        str: Hex color code
    """
    color_map = {
        'red': '#FF0000',
        'blue': '#0000FF',
        'green': '#00FF00',
        'yellow': '#FFFF00',
        'orange': '#FFA500',
        'purple': '#800080',
        'pink': '#FFC0CB',
        'brown': '#A52A2A',
        'gray': '#808080',
        'grey': '#808080',
        'black': '#000000',
        'white': '#FFFFFF',
        'light blue': '#ADD8E6',
        'light green': '#90EE90',
        'light yellow': '#FFFFE0',
        'dark red': '#8B0000',
        'dark blue': '#00008B',
        'dark green': '#006400'
    }
    
    return color_map.get(color_name.lower(), '#000000')

def get_column_letter_from_name(column_name: str, sheet_columns: list) -> str:
    """
    Get column letter from column name
    
    Args:
        column_name: Name of the column
        sheet_columns: List of column names in the sheet
        
    Returns:
        str: Column letter (e.g., 'A', 'B', 'C')
    """
    try:
        # If it's already a column letter
        if len(column_name) <= 3 and column_name.isalpha():
            return column_name.upper()
        
        # Find in column names
        for i, col in enumerate(sheet_columns):
            if col.lower() == column_name.lower():
                return chr(65 + i)  # Convert to column letter (A=65)
        
        # Default to column A
        return 'A'
    except Exception:
        return 'A'

def safe_int_conversion(value: Any, default: int = 0) -> int:
    """
    Safely convert value to integer
    
    Args:
        value: Value to convert
        default: Default value if conversion fails
        
    Returns:
        int: Converted integer or default
    """
    try:
        return int(value)
    except (ValueError, TypeError):
        return default

def safe_float_conversion(value: Any, default: float = 0.0) -> float:
    """
    Safely convert value to float
    
    Args:
        value: Value to convert
        default: Default value if conversion fails
        
    Returns:
        float: Converted float or default
    """
    try:
        return float(value)
    except (ValueError, TypeError):
        return default

def truncate_text(text: str, max_length: int = 100) -> str:
    """
    Truncate text to specified maximum length
    
    Args:
        text: Text to truncate
        max_length: Maximum length
        
    Returns:
        str: Truncated text with ellipsis if needed
    """
    if len(text) <= max_length:
        return text
    return text[:max_length-3] + "..."

def extract_cell_references(formula: str) -> list:
    """
    Extract cell references from formula string
    
    Args:
        formula: Excel formula string
        
    Returns:
        list: List of cell references found in formula
    """
    import re
    
    # Pattern to match cell references like A1, B2, C10, etc.
    pattern = r'[A-Z]+[0-9]+'
    matches = re.findall(pattern, formula.upper())
    
    return list(set(matches))  # Remove duplicates
