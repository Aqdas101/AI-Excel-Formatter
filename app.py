import streamlit as st
import pandas as pd
import io
import os
from pathlib import Path
import tempfile
from excel_formatter import ExcelFormatter
from langchain_agent import ExcelFormattingAgent
from utils import validate_excel_file, create_download_link

# Configure page
st.set_page_config(
    page_title="Excel AI Formatter",
    page_icon="📊",
    layout="wide"
)

# Initialize session state
if 'uploaded_file' not in st.session_state:
    st.session_state.uploaded_file = None
if 'chat_history' not in st.session_state:
    st.session_state.chat_history = []
if 'excel_formatter' not in st.session_state:
    st.session_state.excel_formatter = None
if 'langchain_agent' not in st.session_state:
    st.session_state.langchain_agent = None
if 'file_processed' not in st.session_state:
    st.session_state.file_processed = False

def main():
    st.title("📊 Excel AI Formatter")
    st.markdown("Upload an Excel file and use natural language to apply formatting, formulas, and more!")
    
    # Check for Gemini API key
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        st.error("⚠️ Gemini API key not found. Please set the GEMINI_API_KEY environment variable.")
        st.stop()
    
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
        # Validate file
        if validate_excel_file(uploaded_file):
            st.success(f"✅ File '{uploaded_file.name}' uploaded successfully!")
            
            # Save uploaded file to session state
            st.session_state.uploaded_file = uploaded_file
            
            # Show file preview
            try:
                # Read Excel file for preview
                df = pd.read_excel(uploaded_file, nrows=10)
                st.subheader("📋 File Preview (First 10 rows)")
                st.dataframe(df, use_container_width=True)
                
                # Get sheet names
                excel_file = pd.ExcelFile(uploaded_file)
                sheet_names = excel_file.sheet_names
                st.info(f"📄 Worksheets found: {', '.join(sheet_names)}")
                
                # Initialize formatter and agent
                if st.button("🚀 Start Formatting", type="primary"):
                    with st.spinner("Initializing AI formatter..."):
                        # Initialize Excel formatter
                        st.session_state.excel_formatter = ExcelFormatter(uploaded_file)
                        
                        # Initialize LangChain agent
                        st.session_state.langchain_agent = ExcelFormattingAgent()
                        
                        st.session_state.file_processed = True
                        st.rerun()
                        
            except Exception as e:
                st.error(f"❌ Error reading file: {str(e)}")
        else:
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
        # Add user message to chat history
        st.session_state.chat_history.append({"role": "user", "content": user_input})
        
        # Process with AI
        with st.spinner("AI is processing your request..."):
            try:
                response = process_formatting_request(user_input)
                st.session_state.chat_history.append(response)
                st.rerun()
            except Exception as e:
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
    
    # Get current file info for context
    file_info = st.session_state.excel_formatter.get_file_info()
    
    # Use LangChain agent to understand the request
    formatting_instructions = st.session_state.langchain_agent.process_request(
        user_input, file_info
    )
    
    # Apply formatting using Excel formatter
    success, message = st.session_state.excel_formatter.apply_formatting(
        formatting_instructions
    )
    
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
    st.session_state.uploaded_file = None
    st.session_state.chat_history = []
    st.session_state.excel_formatter = None
    st.session_state.langchain_agent = None
    st.session_state.file_processed = False

if __name__ == "__main__":
    main()
