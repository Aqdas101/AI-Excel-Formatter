import json
import os
from typing import Dict, Any
from google import genai

class ExcelFormattingAgent:
    """LangChain agent for understanding Excel formatting requests"""
    
    def __init__(self):
        self.gemini_client = genai.Client(api_key=os.getenv("GEMINI_API_KEY"))
        
    def process_request(self, user_input: str, file_info: Dict[str, Any]) -> Dict[str, Any]:
        """
        Process user's natural language request and convert to structured formatting instructions
        
        Args:
            user_input: User's natural language formatting request
            file_info: Information about the Excel file (sheets, columns, etc.)
            
        Returns:
            Structured formatting instructions
        """
        
        # Prepare context about the file
        context = self._prepare_file_context(file_info)
        
        # Create prompt for the AI
        prompt = self._create_formatting_prompt(user_input, context)
        
        try:
            # Note that the newest Gemini model series is "gemini-2.5-flash" or "gemini-2.5-pro"
            # do not change this unless explicitly requested by the user
            response = self.gemini_client.models.generate_content(
                model="gemini-2.5-pro",
                contents=[
                    {
                        "role": "user",
                        "parts": [{"text": f"You are an expert Excel formatting assistant. Your job is to convert natural language requests into structured formatting instructions that can be applied to Excel files using OpenPyXL. Always respond with valid JSON.\n\n{prompt}"}]
                    }
                ],
                config={
                    "response_mime_type": "application/json",
                    "temperature": 0.1
                }
            )
            
            # Parse the response
            instructions = json.loads(response.text)
            return instructions
            
        except Exception as e:
            raise Exception(f"Failed to process formatting request: {str(e)}")
    
    def _prepare_file_context(self, file_info: Dict[str, Any]) -> str:
        """Prepare context about the file for the AI"""
        context_parts = []
        
        if 'sheet_names' in file_info:
            context_parts.append(f"Worksheets: {', '.join(file_info['sheet_names'])}")
        
        if 'columns' in file_info:
            for sheet, columns in file_info['columns'].items():
                context_parts.append(f"Columns in '{sheet}': {', '.join(columns)}")
        
        if 'dimensions' in file_info:
            for sheet, dims in file_info['dimensions'].items():
                context_parts.append(f"Data range in '{sheet}': {dims}")
        
        return "\n".join(context_parts)
    
    def _create_formatting_prompt(self, user_input: str, context: str) -> str:
        """Create the prompt for the AI"""
        
        prompt = f"""
The user wants to apply formatting to an Excel file. Here's the context about the file:

{context}

User's request: "{user_input}"

Please convert this request into structured formatting instructions. Return a JSON object with the following structure:

{{
    "action_type": "formatting|formula|conditional_formatting|text_formatting",
    "target_sheet": "sheet_name (or 'all' for all sheets)",
    "target_range": "cell_range (e.g., 'A1:C10', 'B:B', 'A1', etc.)",
    "instructions": {{
        "font": {{
            "bold": true/false,
            "italic": true/false,
            "size": number,
            "color": "hex_color_code",
            "name": "font_name"
        }},
        "fill": {{
            "color": "hex_color_code",
            "pattern": "solid|gradient"
        }},
        "borders": {{
            "style": "thin|medium|thick",
            "color": "hex_color_code",
            "sides": ["top", "bottom", "left", "right", "all"]
        }},
        "alignment": {{
            "horizontal": "left|center|right",
            "vertical": "top|center|bottom"
        }},
        "conditional_formatting": {{
            "type": "cell_value|formula",
            "operator": "greater_than|less_than|equal_to|between|contains",
            "values": ["value1", "value2"],
            "format": {{
                "font_color": "hex_color",
                "fill_color": "hex_color"
            }}
        }},
        "formula": {{
            "formula_text": "=SUM(A1:A10)",
            "target_cell": "cell_reference"
        }},
        "column_width": {{
            "auto_fit": true/false,
            "width": number
        }}
    }},
    "description": "Human-readable description of what will be applied"
}}

Guidelines:
- If the user mentions colors by name (red, blue, etc.), convert to hex codes
- For conditional formatting, determine the appropriate operator based on the request
- If no specific sheet is mentioned, assume the first/active sheet
- If no specific range is mentioned, try to infer from the context
- Use common Excel color codes: red=#FF0000, blue=#0000FF, yellow=#FFFF00, green=#00FF00
- For "highlight" requests, use fill color
- For column references like "column B", use range format "B:B"
"""
        
        return prompt
