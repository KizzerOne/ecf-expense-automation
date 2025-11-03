"""Configuration loader for the expense claim tool"""
import yaml
import os
from pathlib import Path
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

class Config:
    """Configuration manager"""
    
    def __init__(self, config_path="config.yaml"):
        """Load configuration from YAML file"""
        self.config_path = config_path
        self.load_config()
        self.load_env_vars()
    
    def load_config(self):
        """Load YAML configuration"""
        if os.path.exists(self.config_path):
            with open(self.config_path, 'r', encoding='utf-8') as f:
                self.config = yaml.safe_load(f)
        else:
            # Default configuration
            self.config = {
                'input_directory': '.',
                'output_excel': 'expense_claim.xlsx',
                'output_directory': 'processed',
                'batch_mode': True,
                'overwrite_existing': False,
                'sheet_name': 'Expense Details',
                'date_format': '%Y-%m-%d',
                'currency': 'CNY',
                'use_deepseek': False,
                'deepseek_model': 'deepseek-chat-v3.1',
                'deepseek_api_url': 'https://api.deepseek.com/v1/chat/completions'
            }
    
    def load_env_vars(self):
        """Load environment variables (for API keys)"""
        # Use DeepSeek API only
        self.deepseek_api_key = os.getenv('DEEPSEEK_API_KEY', '')
        
        # Override config with env vars if needed
        if self.deepseek_api_key:
            self.config['use_deepseek'] = True
    
    def get(self, key, default=None):
        """Get configuration value"""
        return self.config.get(key, default)
    
    def __getitem__(self, key):
        """Allow dictionary-style access"""
        return self.config[key]
    
    def __contains__(self, key):
        """Check if key exists"""
        return key in self.config


