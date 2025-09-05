import logging
import os
from datetime import datetime

def setup_logger():
    """
    Set up logging configuration with separate handlers for success and error logs
    """
    # Create logs directory if it doesn't exist
    os.makedirs('logs', exist_ok=True)
    
    # Create formatters
    formatter = logging.Formatter(
        '%(asctime)s - %(name)s - %(levelname)s - %(message)s',
        datefmt='%Y-%m-%d %H:%M:%S'
    )
    
    # Success handler (INFO and above)
    success_handler = logging.FileHandler('success.log')
    success_handler.setLevel(logging.INFO)
    success_handler.setFormatter(formatter)
    
    # Error handler (WARNING and above)
    error_handler = logging.FileHandler('error.log')
    error_handler.setLevel(logging.WARNING)
    error_handler.setFormatter(formatter)
    
    # Console handler
    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    
    # Root logger configuration
    root_logger = logging.getLogger()
    root_logger.setLevel(logging.INFO)
    
    # Clear existing handlers
    root_logger.handlers.clear()
    
    # Add handlers
    root_logger.addHandler(success_handler)
    root_logger.addHandler(error_handler)
    root_logger.addHandler(console_handler)
    
    return root_logger

def get_logger(name):
    """
    Get a logger with the specified name
    """
    return logging.getLogger(name)