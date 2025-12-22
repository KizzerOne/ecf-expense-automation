"""Qwen API integration for intelligent PDF analysis (Alibaba Cloud DashScope)"""
import requests
import json
from typing import Dict, Optional, Any
import time

class QwenAPI:
    """Interface for Qwen API (Alibaba Cloud DashScope)"""
    
    def __init__(self, api_key: str, model: str = "qwen-plus", 
                 api_url: str = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions",
                 monitor=None, model_fallbacks: list = None):
        """
        Initialize Qwen API client
        
        Args:
            api_key: Qwen API key (DashScope API key)
            model: Model name (default: qwen-plus)
            api_url: API endpoint URL
            monitor: Optional APIMonitor instance for tracking API calls
            model_fallbacks: List of fallback model names
        """
        self.model = model
        # List of model names to try as fallbacks if primary fails
        if model_fallbacks:
            self.model_fallbacks = list(model_fallbacks)
            if model not in self.model_fallbacks:
                self.model_fallbacks.insert(0, model)
        else:
            # Default fallback models for Qwen
            self.model_fallbacks = ["qwen-plus", "qwen-turbo", "qwen-max"]
            if model not in self.model_fallbacks:
                self.model_fallbacks.insert(0, model)
        
        self.api_key = api_key
        self.api_url = api_url
        self.headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json"
        }
        self.monitor = monitor  # API monitor for tracking calls
    
    def extract_expense_info(self, pdf_text: str, filename: str = "") -> Dict[str, Any]:
        """
        Extract expense information from PDF text using Qwen API
        
        Args:
            pdf_text: Extracted text from PDF
            filename: PDF filename for context
            
        Returns:
            Dictionary with extracted expense information
        """
        prompt = f"""Analyze the following receipt/invoice text and extract expense information. 
Return a JSON object with the following fields:
- date: Transaction date (YYYY-MM-DD format)
- amount: Total amount (numeric value only)
- vendor: Vendor/merchant name
- description: Brief description of the expense
- category: Expense category (e.g., "Transportation", "Meals", "Communication", "Office Supplies")
- invoice_number: Invoice/receipt number if available
- currency: Currency code (default: CNY)

If any information is not found, use null for that field.

Receipt filename: {filename}

Receipt text:
{pdf_text[:4000]}  # Limit text to avoid token limits

Return ONLY valid JSON, no additional text:"""

        try:
            response = self._make_request(prompt)
            
            # Parse JSON response
            if response and 'choices' in response and len(response['choices']) > 0:
                content = response['choices'][0]['message']['content'].strip()
                
                # Clean up response - remove markdown code blocks if present
                if content.startswith('```json'):
                    content = content[7:]
                if content.startswith('```'):
                    content = content[3:]
                if content.endswith('```'):
                    content = content[:-3]
                content = content.strip()
                
                try:
                    expense_data = json.loads(content)
                    return expense_data
                except json.JSONDecodeError as e:
                    # Try to extract JSON from response
                    import re
                    json_match = re.search(r'\{[^{}]*\}', content, re.DOTALL)
                    if json_match:
                        expense_data = json.loads(json_match.group())
                        return expense_data
                    raise Exception(f"Failed to parse JSON from Qwen response: {e}")
            else:
                raise Exception("Invalid response from Qwen API")
                
        except Exception as e:
            raise Exception(f"Error calling Qwen API: {str(e)}")
    
    def _make_request(self, prompt: str, max_retries: int = 3, max_tokens: int = 1000) -> Dict:
        """
        Make API request with retry logic
        
        Args:
            prompt: Prompt to send to API
            max_retries: Maximum number of retry attempts
            max_tokens: Maximum tokens in response
            
        Returns:
            API response dictionary
        """
        # Start monitoring
        call_id = None
        if self.monitor:
            call_id = self.monitor.start_call("chat/completions")
        
        payload = {
            "model": self.model,
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "temperature": 0.1,  # Low temperature for more consistent results
            "max_tokens": max_tokens
        }
        
        error_occurred = None
        models_to_try = [self.model] + [m for m in self.model_fallbacks if m != self.model]
        
        for model_to_use in models_to_try:
            payload['model'] = model_to_use  # Update payload with current model
            
            for attempt in range(max_retries):
                try:
                    # Use longer timeout for comprehensive training requests or large direct fill requests
                    timeout_value = 180 if len(prompt) > 10000 else 30
                    response = requests.post(
                        self.api_url,
                        headers=self.headers,
                        json=payload,
                        timeout=timeout_value
                    )
                    
                    # Check status code before parsing
                    if response.status_code != 200:
                        status_code = response.status_code
                        error_detail = ""
                        
                        # Try to extract error message from response
                        try:
                            error_response = response.json()
                            if 'error' in error_response:
                                api_error = error_response['error']
                                if isinstance(api_error, dict):
                                    error_message = api_error.get('message', '')
                                    error_type = api_error.get('type', '')
                                    error_detail = f"{error_type}: {error_message}" if error_type else error_message
                                elif isinstance(api_error, str):
                                    error_detail = api_error
                            elif 'message' in error_response:
                                error_detail = error_response['message']
                        except:
                            pass
                        
                        # Fallback to status code based messages
                        if not error_detail:
                            if status_code == 400:
                                error_detail = "Bad Request - Check prompt length and format (may be too long or invalid)"
                            elif status_code == 401:
                                error_detail = "Authentication failed - Check your API key"
                            elif status_code == 403:
                                error_detail = "Access forbidden - Check API key permissions"
                            elif status_code == 429:
                                error_detail = "Rate limit exceeded - Too many requests"
                            elif status_code == 500:
                                error_detail = "Qwen server error - Try again later"
                            elif status_code == 503:
                                error_detail = "Service unavailable - Try again later"
                            else:
                                error_detail = f"HTTP {status_code} error"
                        
                        # For 400 errors with "Model Not Exist", try next model
                        if status_code == 400 and ("Model Not Exist" in error_detail or ("model" in error_detail.lower() and "not exist" in error_detail.lower())):
                            prompt_length = len(prompt)
                            error_detail += f" (Prompt length: {prompt_length} chars, Model: {model_to_use})"
                            # Break inner loop to try next model
                            if model_to_use != models_to_try[-1]:
                                print(f"  Model '{model_to_use}' not available, trying next model...")
                                break
                        
                        # For 400 errors (non-model), log prompt length
                        if status_code == 400:
                            prompt_length = len(prompt)
                            error_detail += f" (Prompt length: {prompt_length} chars)"
                        
                        if attempt < max_retries - 1:
                            wait_time = (attempt + 1) * 2
                            time.sleep(wait_time)
                            continue
                        else:
                            # If this was the last model to try, raise error
                            if model_to_use == models_to_try[-1]:
                                error_occurred = f"{error_detail} (Status: {status_code})"
                                raise Exception(f"Qwen API Error: {error_occurred}")
                            # Otherwise, break to try next model
                            break
                    
                    # Success - parse and return
                    response.raise_for_status()
                    result = response.json()
                    
                    # Update model to the one that worked
                    self.model = model_to_use
                    
                    # Record successful call
                    if self.monitor and call_id:
                        self.monitor.end_call(call_id, success=True)
                    
                    return result
                
                except requests.exceptions.HTTPError as e:
                    # Handle specific HTTP errors
                    status_code = e.response.status_code if hasattr(e, 'response') and e.response else None
                    error_detail = ""
                    
                    # Try to extract error message
                    try:
                        if hasattr(e, 'response') and e.response:
                            error_response = e.response.json()
                            if 'error' in error_response:
                                api_error = error_response['error']
                                if isinstance(api_error, dict):
                                    error_message = api_error.get('message', '')
                                    error_type = api_error.get('type', '')
                                    error_detail = f"{error_type}: {error_message}" if error_type else error_message
                            elif 'message' in error_response:
                                error_detail = error_response['message']
                    except:
                        pass
                    
                    if not error_detail:
                        if status_code == 401:
                            error_detail = "Authentication failed - Check your API key"
                        elif status_code == 403:
                            error_detail = "Access forbidden - Check API key permissions"
                        elif status_code == 429:
                            error_detail = "Rate limit exceeded - Too many requests"
                        elif status_code == 500:
                            error_detail = "Qwen server error - Try again later"
                        elif status_code == 503:
                            error_detail = "Service unavailable - Try again later"
                        else:
                            error_detail = f"HTTP {status_code} error"
                    
                    # Check for model error and try next model
                    if status_code == 400 and ("Model Not Exist" in error_detail or ("model" in error_detail.lower() and "not exist" in error_detail.lower())):
                        if model_to_use != models_to_try[-1]:
                            print(f"  Model '{model_to_use}' not available, trying next model...")
                            break  # Try next model
                    
                    if attempt < max_retries - 1:
                        wait_time = (attempt + 1) * 2
                        time.sleep(wait_time)
                        continue
                    else:
                        if model_to_use == models_to_try[-1]:
                            error_occurred = f"{error_detail} (Status: {status_code})"
                            raise Exception(f"Qwen API Error: {error_occurred}")
                        break  # Try next model
                        
                except requests.exceptions.ConnectionError as e:
                    if attempt < max_retries - 1:
                        wait_time = (attempt + 1) * 2
                        time.sleep(wait_time)
                        continue
                    else:
                        if model_to_use == models_to_try[-1]:
                            error_occurred = "Connection failed - Check your internet connection"
                            raise Exception(f"Qwen API Error: {error_occurred}")
                        break  # Try next model
                        
                except requests.exceptions.Timeout as e:
                    if attempt < max_retries - 1:
                        wait_time = (attempt + 1) * 2
                        time.sleep(wait_time)
                        continue
                    else:
                        if model_to_use == models_to_try[-1]:
                            error_occurred = "Request timeout - API took too long to respond"
                            raise Exception(f"Qwen API Error: {error_occurred}")
                        break  # Try next model
                        
                except requests.exceptions.RequestException as e:
                    if attempt < max_retries - 1:
                        wait_time = (attempt + 1) * 2
                        time.sleep(wait_time)
                        continue
                    else:
                        if model_to_use == models_to_try[-1]:
                            error_occurred = f"Request failed after {max_retries} attempts - {str(e)}"
                            raise Exception(f"Qwen API Error: {error_occurred}")
                        break  # Try next model
                        
                except Exception as e:
                    # Catch any other exceptions
                    error_occurred = str(e)
                    if attempt < max_retries - 1:
                        wait_time = (attempt + 1) * 2
                        time.sleep(wait_time)
                        continue
                    else:
                        if model_to_use == models_to_try[-1]:
                            raise
                        break  # Try next model
        
        # If we get here, all retries failed
        error_occurred = "Failed to make API request after all retries"
        if self.monitor and call_id:
            self.monitor.end_call(call_id, success=False, error=error_occurred)
        raise Exception(f"Qwen API Error: {error_occurred}")

