import streamlit as st
import pandas as pd
import io
import os
from pathlib import Path
import tempfile
from excel_formatter import ExcelFormatter
from langchain_agent import ExcelFormattingAgent
from utils import validate_excel_file, create_download_link
from logger_config import setup_logger, get_logger
import asyncio   # 👈 add this

os.environ["GEMINI_API_KEY"] = "AIzaSyBukjYJOx-YB1JXj3HIYSxPYDSAo1zytk4"

try:
    asyncio.get_running_loop()
except RuntimeError:
    asyncio.set_event_loop(asyncio.new_event_loop())

# Initialize logging
setup_logger()
logger = get_logger(__name__)

# API key should be set via environment variable or Streamlit secrets

# Configure page
st.set_page_config(
    page_title="Excel AI Formatter",
    page_icon="📊",
    layout="wide"
)

# Initialize session state
if 'uploaded_file' not in st.session_state:
    st.session_state.uploaded_file = None
if 'qc_file' not in st.session_state:
    st.session_state.qc_file = None
if 'chat_history' not in st.session_state:
    st.session_state.chat_history = []
if 'excel_formatter' not in st.session_state:
    st.session_state.excel_formatter = None
if 'langchain_agent' not in st.session_state:
    st.session_state.langchain_agent = None
if 'file_processed' not in st.session_state:
    st.session_state.file_processed = False

def show_sidebar():
    """Display sidebar with Quality Control file uploader"""
    with st.sidebar:
        st.header("Upload Quality Control File")
        st.markdown("Upload a Quality Control file for validation and comparison.")
        
        qc_file = st.file_uploader(
            "Upload Quality Control File",
            type=['xlsx', 'xls', 'csv', 'xlsm'],
            help="Upload a Quality Control file (.xlsx, .xls, .csv) to validate your main Excel file",
            key="qc_uploader"
        )
        
        if qc_file is not None:
            if qc_file != st.session_state.qc_file:
                st.session_state.qc_file = qc_file
                logger.info(f"Quality Control file uploaded: {qc_file.name}")
                st.success(f"✅ QC file '{qc_file.name}' uploaded!")
                
                # Show QC file preview
                try:
                    if qc_file.name.endswith('.csv'):
                        qc_df = pd.read_csv(qc_file)
                    else:
                        qc_df = pd.read_excel(qc_file, sheet_name="Formatting Standards")
                        qc_df = qc_df.iloc[:, 1:]
                    
                    st.subheader("📋 QC File Preview")
                    st.dataframe(qc_df, use_container_width=True)
                    
                except Exception as e:
                    logger.error(f"Error reading QC file {qc_file.name}: {str(e)}")
                    st.error(f"❌ Error reading QC file: {str(e)}")
        
        # QC File Actions
        if st.session_state.qc_file is not None:
            st.markdown("---")
            st.subheader("🎯 QC Actions")
            
            if st.button("🔍 Compare with Main File", use_container_width=True):
                if st.session_state.uploaded_file is not None:
                    st.info("Comparison feature coming soon!")
                else:
                    st.warning("Please upload a main Excel file first.")
            
            if st.button("📊 Validate Data Quality", use_container_width=True):
                st.info("Data validation feature coming soon!")
            
            if st.button("🗑️ Remove QC File", use_container_width=True):
                st.session_state.qc_file = None
                st.rerun()
        
        # App Info
        
        
        # if st.session_state.uploaded_file:
        #     st.info(f"📁 Main File: {st.session_state.uploaded_file.name}")
        if st.session_state.qc_file:
            st.info(f"🔧 QC File: {st.session_state.qc_file.name}")

def main():
    logger.info("Starting Excel AI Formatter application")
    
    # Show sidebar
    show_sidebar()
    
    # Main content area
    st.title("📊 Excel AI Formatter")
    st.markdown("Upload an Excel file and use natural language to apply formatting, formulas, and more!")
    
    # Check for Gemini API key
    api_key = None
    try:
        # Try to get from Streamlit secrets first (for deployment)
        api_key = st.secrets.get("GEMINI_API_KEY")
    except:
        # Fall back to environment variable (for local development)
        api_key = os.getenv("GEMINI_API_KEY")
    
    if not api_key:
        logger.error("Gemini API key not found in secrets or environment variables")
        st.error("⚠️ Gemini API key not found. Please set the GEMINI_API_KEY in Streamlit secrets or environment variable.")
        st.info("For deployment, add GEMINI_API_KEY to your deployment platform's environment variables.")
        st.stop()
    
    # Set the API key in environment for the libraries to use
    os.environ["GEMINI_API_KEY"] = api_key
    
    logger.info("Gemini API key found, proceeding with application")
    
    # File upload section
    if not st.session_state.file_processed:
        show_upload_interface()
    else:
        show_chat_interface()

def show_upload_interface():
    st.header("📁 Upload Your Excel File")
    
    uploaded_file = st.file_uploader(
        "Choose an Excel file (.xlsx, .xls)",
        type=['xlsx', 'xls'],
        help="Upload an Excel file to start formatting with AI"
    )
    
    if uploaded_file is not None:
        logger.info(f"File uploaded: {uploaded_file.name}")
        # Validate file
        if validate_excel_file(uploaded_file):
            logger.info(f"File validation successful: {uploaded_file.name}")
            st.success(f"✅ File '{uploaded_file.name}' uploaded successfully!")
            
            # Save uploaded file to session state
            st.session_state.uploaded_file = uploaded_file
            
            # Show file preview
            try:
                # Read Excel file for preview
                df = pd.read_excel(uploaded_file, nrows=10)
                st.subheader("📋 File Preview (First 10 rows)")
                st.dataframe(df, width='stretch')
                
                # Get sheet names
                excel_file = pd.ExcelFile(uploaded_file)
                sheet_names = excel_file.sheet_names
                st.info(f"📄 Worksheets found: {', '.join(sheet_names)}")
                
                # Initialize formatter and agent
                if st.button("🚀 Start Formatting", type="primary"):
                    with st.spinner("Initializing AI formatter..."):
                        logger.info("Initializing Excel formatter and AI agent")
                        try:
                            # Initialize Excel formatter
                            st.session_state.excel_formatter = ExcelFormatter(uploaded_file)
                            logger.info("Excel formatter initialized successfully")
                            
                            # Initialize LangChain agent
                            st.session_state.langchain_agent = ExcelFormattingAgent()
                            logger.info("AI agent initialized successfully")
                            
                            st.session_state.file_processed = True
                            logger.info("Setup completed, switching to chat interface")
                            st.rerun()
                        except Exception as e:
                            logger.error(f"Error during initialization: {str(e)}")
                            st.error(f"Error initializing: {str(e)}")
                        
            except Exception as e:
                logger.error(f"Error reading file {uploaded_file.name}: {str(e)}")
                st.error(f"❌ Error reading file: {str(e)}")
        else:
            logger.warning(f"Invalid file uploaded: {uploaded_file.name}")
            st.error("❌ Invalid Excel file. Please upload a valid .xlsx or .xls file.")

def show_chat_interface():
    st.header("💬 AI Excel Formatting Chat")
    
    # File info
    col1, col2 = st.columns([3, 1])
    with col1:
        st.info(f"📁 Working with: {st.session_state.uploaded_file.name}")
    with col2:
        if st.button("🔄 Upload New File"):
            reset_session()
            st.rerun()
    
    # Chat interface
    st.subheader("Chat with AI Assistant")
    
    # Display chat history
    chat_container = st.container()
    with chat_container:
        for i, message in enumerate(st.session_state.chat_history):
            if message["role"] == "user":
                with st.chat_message("user"):
                    st.write(message["content"])
            else:
                with st.chat_message("assistant"):
                    st.write(message["content"])
                    if "download_data" in message:
                        st.download_button(
                            label="📥 Download Formatted File",
                            data=message["download_data"],
                            file_name=f"formatted_{st.session_state.uploaded_file.name}",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            key=f"download_{i}"
                        )
    
    # Chat input
    user_input = st.chat_input("Describe what formatting you want to apply...")
    
    if user_input:
        logger.info(f"User request received: {user_input}")
        # Add user message to chat history
        st.session_state.chat_history.append({"role": "user", "content": user_input})
        
        # Process with AI
        with st.spinner("AI is processing your request..."):
            try:
                response = process_formatting_request(user_input)
                logger.info("Request processed successfully")
                st.session_state.chat_history.append(response)
                st.rerun()
            except Exception as e:
                logger.error(f"Error processing user request '{user_input}': {str(e)}")
                error_response = {
                    "role": "assistant",
                    "content": f"❌ Error processing request: {str(e)}"
                }
                st.session_state.chat_history.append(error_response)
                st.rerun()
    
    # Show example commands
    with st.expander("💡 Example Commands"):
        st.markdown("""
        Here are some example formatting commands you can try:
        
        - **Conditional Formatting**: "Highlight all cells in column B that are greater than 1000 in red"
        - **Text Formatting**: "Make the header row bold and center-aligned"
        - **Cell Colors**: "Color all cells with 'Absent' in yellow background"
        - **Formulas**: "Add a SUM formula at the bottom of column C"
        - **Borders**: "Add thick borders around the data range"
        - **Font Changes**: "Change font size to 12 for all data"
        - **Column Width**: "Auto-fit column widths"
        """)

def process_formatting_request(user_input):
    """Process user's formatting request using LangChain and apply to Excel"""
    
    logger.info(f"Processing formatting request: {user_input}")
    
    try:
        # Get current file info for context
        file_info = st.session_state.excel_formatter.get_file_info()
        logger.info(f"Retrieved file info: {len(file_info.get('sheet_names', []))} sheets found")
        
        # Use LangChain agent to generate Python code
        python_code = st.session_state.langchain_agent.process_request(
            user_input, file_info
        )
        logger.info("Python code generated successfully by AI agent")
        
        # Apply formatting using generated Python code
        success, message = st.session_state.excel_formatter.apply_formatting(
            python_code
        )
        
        if success:
            logger.info(f"Formatting applied successfully: {message}")
        else:
            logger.error(f"Formatting failed: {message}")
            
    except Exception as e:
        logger.error(f"Error in process_formatting_request: {str(e)}")
        raise
    
    if success:
        # Get the formatted file data
        formatted_data = st.session_state.excel_formatter.get_formatted_file()
        
        response = {
            "role": "assistant",
            "content": f"✅ {message}",
            "download_data": formatted_data
        }
    else:
        response = {
            "role": "assistant",
            "content": f"❌ {message}"
        }
    
    return response

def reset_session():
    """Reset session state for new file upload"""
    logger.info("Resetting session state for new file upload")
    st.session_state.uploaded_file = None
    st.session_state.qc_file = None
    st.session_state.chat_history = []
    st.session_state.excel_formatter = None
    st.session_state.langchain_agent = None
    st.session_state.file_processed = False
    logger.info("Session state reset completed")

if __name__ == "__main__":
    main()
