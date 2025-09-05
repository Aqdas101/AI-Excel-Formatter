import json
import os
from typing import Dict, Any
from google import genai
from logger_config import get_logger

logger = get_logger(__name__)

class ExcelFormattingAgent:
    """LangChain agent for understanding Excel formatting requests"""
    
    def __init__(self):
        logger.info("Initializing ExcelFormattingAgent")
        try:
            self.gemini_client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))
            logger.info("Gemini client initialized successfully")
        except Exception as e:
            logger.error(f"Failed to initialize Gemini client: {str(e)}")
            raise
        
    def process_request(self, user_input: str, file_info: Dict[str, Any]) -> str:
        """
        Process user's natural language request and convert to Python code for Excel formatting
        
        Args:
            user_input: User's natural language formatting request
            file_info: Information about the Excel file (sheets, columns, etc.)
            
        Returns:
            Python code string to execute for formatting
        """
        
        logger.info(f"Processing request: {user_input[:50]}...")
        
        # Prepare context about the file
        context = self._prepare_file_context(file_info)
        logger.info(f"File context prepared: {len(context)} characters")
        
        # Create prompt for the AI
        prompt = self._create_code_generation_prompt(user_input, context)
        logger.info("Code generation prompt created")
        
        try:
            # Note that the newest Gemini model series is "gemini-2.5-flash" or "gemini-2.5-pro"
            # do not change this unless explicitly requested by the user
            logger.info("Sending request to Gemini AI")
            response = self.gemini_client.models.generate_content(
                model="gemini-2.5-pro",
                contents=[
                    {
                        "role": "user",
                        "parts": [{"text": prompt}]
                    }
                ],
                config={
                    "temperature": 0.4
                }
            )
            
            logger.info("Received response from Gemini AI")
            code = response.text.strip()
            logger.info(f"Generated Python code length: {len(code)} characters")
            
            # Return the generated Python code
            return code
            
        except Exception as e:
            logger.error(f"Failed to process formatting request: {str(e)}")
            raise Exception(f"Failed to process formatting request: {str(e)}")
    
    def _prepare_file_context(self, file_info: Dict[str, Any]) -> str:
        """Prepare context about the file for the AI"""
        logger.debug("Preparing file context for AI")
        context_parts = []
        
        if 'sheet_names' in file_info:
            sheets = file_info['sheet_names']
            context_parts.append(f"Worksheets: {', '.join(sheets)}")
            logger.debug(f"Found {len(sheets)} worksheets")
        
        if 'columns' in file_info:
            for sheet, columns in file_info['columns'].items():
                context_parts.append(f"Columns in '{sheet}': {', '.join(columns)}")
                logger.debug(f"Sheet '{sheet}' has {len(columns)} columns")
        
        if 'dimensions' in file_info:
            for sheet, dims in file_info['dimensions'].items():
                context_parts.append(f"Data range in '{sheet}': {dims}")
                logger.debug(f"Sheet '{sheet}' dimensions: {dims}")
        
        context = "\n".join(context_parts)
        logger.debug(f"File context prepared with {len(context_parts)} elements")
        return context
    
    def _create_code_generation_prompt(self, user_input: str, context: str) -> str:
        """Create the prompt for generating Python code"""
        
        prompt = f"""
You are an expert Python developer specializing in Excel automation with OpenPyXL. 
Generate Python code to fulfill the user's Excel formatting request.

File context:
{context}

User's request: "{user_input}"

Generate Python code that will be executed in a context where:
- 'workbook' variable contains the loaded OpenPyXL workbook
- 'sheet' variable contains the active worksheet
- All necessary imports are available (openpyxl.styles, etc.)

Requirements:
1. Write clean, efficient Python code
2. Handle errors gracefully
3. Use OpenPyXL syntax for formatting
4. Include comments explaining major steps
5. Return a success message as the last line using: return "Description of what was applied"

Available OpenPyXL imports you can use:
- from openpyxl.styles import Font, Fill, PatternFill, Border, Side, Alignment
- from openpyxl.formatting.rule import CellIsRule, FormulaRule
- from openpyxl.utils import get_column_letter

Common patterns:
- For cell formatting: sheet['A1'].font = Font(bold=True, color='FF0000')
- For conditional formatting: sheet.conditional_formatting.add('A1:A10', rule)
- For formulas: sheet['A1'] = '=SUM(B1:B10)'
- For column width: sheet.column_dimensions['A'].width = 20

IMPORTANT for formulas and calculations:
When working with formulas (SUM, AVERAGE, etc.), ALWAYS ensure numeric columns contain proper numeric values:
- Use convert_column_to_numbers(sheet, 'A', start_row=2) to convert entire column A to numbers
- Use convert_to_number(sheet['A1']) to convert individual cells
- ALWAYS convert columns to numbers BEFORE adding formulas
- Example: convert_column_to_numbers(sheet, 'C', start_row=2); sheet['C10'] = '=SUM(C2:C9)'

Color mappings:
red='FF0000', blue='0000FF', yellow='FFFF00', green='00FF00', orange='FFA500'

IMPORTANT: Generate ONLY Python code without any markdown formatting, explanations, or code block markers (```). 
Start directly with Python code and end with a return statement:
"""
        
        return prompt
