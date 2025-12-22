"""Configuration loader for the expense claim tool"""
import yaml
import os
import sys
from pathlib import Path
from dotenv import load_dotenv

def _get_resource_path(filename):
    """Get the path to a resource file, handling both normal execution and PyInstaller bundles"""
    if getattr(sys, 'frozen', False):
        # Running in a PyInstaller bundle
        base_path = sys._MEIPASS
    else:
        # Running in normal Python environment
        base_path = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    
    return os.path.join(base_path, filename)

def _load_env_file():
    """Load .env file from multiple possible locations"""
    # Try multiple locations for .env file
    env_locations = [
        '.env',  # Current working directory
        os.path.join(os.path.dirname(sys.executable), '.env'),  # Same directory as executable
    ]
    
    # If running as executable, also check the executable's directory
    if getattr(sys, 'frozen', False):
        # Get the directory where the executable is located
        if hasattr(sys, '_MEIPASS'):
            # PyInstaller bundle - check the directory containing the .exe
            exe_dir = os.path.dirname(sys.executable)
            env_locations.insert(0, os.path.join(exe_dir, '.env'))
    
    # Try to load from each location
    for env_path in env_locations:
        if os.path.exists(env_path):
            try:
                load_dotenv(env_path, override=True)
                return True
            except Exception as e:
                print(f"Warning: Could not load .env from {env_path}: {e}")
                continue
    
    # Fallback: try default load_dotenv() behavior
    try:
        load_dotenv(override=True)
        return True
    except:
        pass
    
    return False

# Load environment variables from .env file
_load_env_file()

class Config:
    """Configuration manager"""
    
    def __init__(self, config_path="config.yaml"):
        """Load configuration from YAML file"""
        self.config_path = config_path
        self.load_config()
        self.load_env_vars()
    
    def load_config(self):
        """Load YAML configuration"""
        # Try multiple locations for config.yaml
        config_locations = [
            self.config_path,  # Current directory or specified path
            _get_resource_path(self.config_path),  # PyInstaller bundle or project root
        ]
        
        config_loaded = False
        for config_file in config_locations:
            if os.path.exists(config_file):
                try:
                    with open(config_file, 'r', encoding='utf-8') as f:
                        self.config = yaml.safe_load(f)
                    config_loaded = True
                    self.config_path = config_file
                    break
                except Exception as e:
                    print(f"Warning: Could not load config from {config_file}: {e}")
                    continue
        
        if not config_loaded:
            # Default configuration
            self.config = {
                'input_directory': '.',
                'output_excel': './ECF.xls',
                'output_directory': 'processed',
                'batch_mode': True,
                'overwrite_existing': False,
                'sheet_name': 'Expense Details',
                'date_format': '%Y-%m-%d',
                'currency': 'CNY',
                'use_deepseek': True,  # Default to True - will be enabled if API key is found
                'deepseek_model': 'deepseek-chat',
                'deepseek_model_fallbacks': ['deepseek-chat'],
                'deepseek_api_url': 'https://api.deepseek.com/v1/chat/completions',
                'use_qwen': False,
                'qwen_model': 'qwen-plus',
                'qwen_model_fallbacks': ['qwen-plus', 'qwen-turbo', 'qwen-max'],
                'qwen_api_url': 'https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions',
                'prefer_qwen': False
            }
    
    def load_env_vars(self):
        """Load environment variables (for API keys)"""
        # Load DeepSeek API key
        self.deepseek_api_key = os.getenv('DEEPSEEK_API_KEY', '')
        
        # Load Qwen API key
        self.qwen_api_key = os.getenv('QWEN_API_KEY', '') or os.getenv('DASHSCOPE_API_KEY', '')
        
        # Override config with env vars if needed
        if self.deepseek_api_key:
            # Enable DeepSeek if API key is found
            self.config['use_deepseek'] = True
        elif not self.config.get('use_deepseek', False):
            # If no API key and config says disabled, keep it disabled
            # But if config says enabled, we'll try anyway (might fail later)
            pass
        
        # Enable Qwen if API key is found
        if self.qwen_api_key:
            self.config['use_qwen'] = True
        elif not self.config.get('use_qwen', False):
            pass
    
    def get(self, key, default=None):
        """Get configuration value"""
        return self.config.get(key, default)
    
    def __getitem__(self, key):
        """Allow dictionary-style access"""
        return self.config[key]
    
    def __contains__(self, key):
        """Check if key exists"""
        return key in self.config


