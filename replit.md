# Excel AI Formatter

This project is an Excel AI Formatter built with Streamlit that allows users to upload Excel files and apply formatting using natural language commands. The application leverages Google's Gemini AI model to interpret user requests and automatically format Excel spreadsheets according to natural language instructions. Users can upload .xlsx or .xls files and interact with the system through a chat interface to apply various formatting operations like styling, formulas, conditional formatting, and data manipulation.

# User Preferences

Preferred communication style: Simple, everyday language.

# System Architecture

## Frontend Architecture
The application uses Streamlit as the web framework, providing a simple and interactive user interface. The main application flow is handled in `app.py` with a two-stage interface: an upload interface for file selection and a chat interface for natural language formatting commands. Session state management maintains user context including uploaded files, chat history, and processing status across interactions.

## Backend Architecture
The system follows a modular design with three core components:

1. **ExcelFormatter** (`excel_formatter.py`) - Handles direct Excel file manipulation using OpenPyXL library. This component manages workbook loading, file structure analysis, and applies formatting operations to Excel files.

2. **ExcelFormattingAgent** (`langchain_agent.py`) - Acts as the AI-powered natural language processor that converts user requests into structured formatting instructions. Uses Google's Gemini AI model to interpret natural language and generate Python code for formatting operations.

3. **Utilities** (`utils.py`) - Provides helper functions for file validation, download link generation, and chat message formatting.

## Data Processing Pipeline
The architecture implements a request-response pipeline where user natural language input is processed through the AI agent, converted to structured formatting instructions, and then executed by the Excel formatter. The system maintains file context and supports iterative formatting requests through session state management.

## AI Integration Design
The application uses Google's Gemini AI model to generate Python code for Excel formatting operations. The AI agent receives file context (sheet names, columns, dimensions) along with user requests to generate appropriate formatting commands.

# External Dependencies

## AI Services
- **Google Gemini API** - Primary dependency for natural language processing using Gemini model. Requires GEMINI_API_KEY environment variable for authentication.

## Python Libraries
- **Streamlit** - Web application framework for the user interface
- **pandas** - Data manipulation and Excel file reading
- **openpyxl** - Excel file manipulation and formatting engine
- **io** - File stream handling for uploaded files
- **pathlib** - File path operations
- **tempfile** - Temporary file management

## File Format Support
- Supports .xlsx and .xls Excel file formats through pandas and openpyxl integration
- Handles file validation and error management for unsupported formats

## Environment Configuration
- Requires GEMINI_API_KEY configuration through environment variables or Replit Secrets
- No database dependencies - operates entirely on uploaded file data in memory

# Replit Deployment

## Setup Instructions
1. Fork or import this repository to Replit
2. Set up environment variables in Replit Secrets:
   - Add `GEMINI_API_KEY` with your Google Gemini API key
3. Run the project - Streamlit will start automatically on port 5000
4. Access your app through the Replit webview

## Running the Application
The `.replit` file is configured to automatically start the Streamlit application. Simply click the "Run" button in Replit to launch the Excel AI Formatter.