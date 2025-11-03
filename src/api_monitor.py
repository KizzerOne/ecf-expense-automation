"""Monitor and log DeepSeek API invocations"""
import time
from typing import Dict, List, Optional
from datetime import datetime
from pathlib import Path
import json

class APIMonitor:
    """Monitor DeepSeek API calls - track count and timing"""
    
    def __init__(self, log_file: Optional[str] = None):
        """
        Initialize API monitor
        
        Args:
            log_file: Optional path to log file for persistent logging
        """
        self.log_file = log_file
        self.call_count = 0
        self.total_time = 0.0
        self.calls: List[Dict] = []
        self.start_time = None
        
    def start_call(self, endpoint: str = "chat/completions") -> str:
        """
        Mark the start of an API call
        
        Args:
            endpoint: API endpoint being called
            
        Returns:
            Call ID for tracking
        """
        call_id = f"call_{self.call_count + 1}_{int(time.time() * 1000)}"
        self.start_time = time.time()
        return call_id
    
    def end_call(self, call_id: str, success: bool = True, error: Optional[str] = None):
        """
        Mark the end of an API call and record metrics
        
        Args:
            call_id: Call ID from start_call
            success: Whether the call succeeded
            error: Error message if failed
        """
        if self.start_time is None:
            return
        
        duration = time.time() - self.start_time
        self.total_time += duration
        self.call_count += 1
        
        call_record = {
            'call_id': call_id,
            'timestamp': datetime.now().isoformat(),
            'duration': round(duration, 3),
            'success': success,
            'error': error
        }
        
        self.calls.append(call_record)
        
        # Log to file if configured
        if self.log_file:
            self._log_to_file(call_record)
        
        self.start_time = None
    
    def _log_to_file(self, call_record: Dict):
        """Append call record to log file"""
        try:
            log_path = Path(self.log_file)
            log_path.parent.mkdir(parents=True, exist_ok=True)
            
            with open(log_path, 'a', encoding='utf-8') as f:
                f.write(json.dumps(call_record, ensure_ascii=False) + '\n')
        except Exception as e:
            # Don't fail if logging fails
            pass
    
    def get_summary(self) -> Dict:
        """
        Get summary statistics
        
        Returns:
            Dictionary with call count, total time, average time, etc.
        """
        avg_time = self.total_time / self.call_count if self.call_count > 0 else 0
        successful_calls = sum(1 for call in self.calls if call.get('success', True))
        
        return {
            'total_calls': self.call_count,
            'successful_calls': successful_calls,
            'failed_calls': self.call_count - successful_calls,
            'total_time_seconds': round(self.total_time, 3),
            'average_time_seconds': round(avg_time, 3),
            'min_time_seconds': round(min((c['duration'] for c in self.calls), default=0), 3),
            'max_time_seconds': round(max((c['duration'] for c in self.calls), default=0), 3),
        }
    
    def print_summary(self):
        """Print summary to console"""
        summary = self.get_summary()
        
        print("\n" + "=" * 60)
        print("DeepSeek API Usage Summary")
        print("=" * 60)
        print(f"Total API Calls: {summary['total_calls']}")
        print(f"  Successful: {summary['successful_calls']}")
        print(f"  Failed: {summary['failed_calls']}")
        print(f"\nTiming Statistics:")
        print(f"  Total Time: {summary['total_time_seconds']:.3f} seconds")
        print(f"  Average Time: {summary['average_time_seconds']:.3f} seconds")
        print(f"  Min Time: {summary['min_time_seconds']:.3f} seconds")
        print(f"  Max Time: {summary['max_time_seconds']:.3f} seconds")
        print("=" * 60)
        
        # If log file exists, mention it
        if self.log_file:
            print(f"\nDetailed logs saved to: {self.log_file}")
    
    def save_summary_report(self, report_file: str):
        """
        Save detailed summary report to file
        
        Args:
            report_file: Path to save report
        """
        try:
            report = {
                'summary': self.get_summary(),
                'calls': self.calls
            }
            
            report_path = Path(report_file)
            report_path.parent.mkdir(parents=True, exist_ok=True)
            
            with open(report_path, 'w', encoding='utf-8') as f:
                json.dump(report, f, indent=2, ensure_ascii=False)
            
            print(f"Detailed API usage report saved to: {report_file}")
        except Exception as e:
            print(f"Error saving report: {e}")
    
    def reset(self):
        """Reset all counters and call history"""
        self.call_count = 0
        self.total_time = 0.0
        self.calls = []
        self.start_time = None

