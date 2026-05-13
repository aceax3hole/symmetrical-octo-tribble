"""
Performance History Tracker
Tracks execution times for operations and provides estimates for future runs
"""

import json
import os
from datetime import datetime
from pathlib import Path

class PerformanceHistory:
    """
    Tracks historical execution times to provide accurate total ETAs.
    Stores data in a JSON file next to the script.
    """
    
    def __init__(self, history_file=None):
        """
        Initialize performance history tracker.
        
        Args:
            history_file: Path to JSON file for storing history.
                         If None, uses 'pm_bulk_performance_history.json' in script directory.
        """
        if history_file is None:
            # Store in same directory as script
            if hasattr(__file__, '__file__'):
                script_dir = os.path.dirname(os.path.abspath(__file__))
            else:
                script_dir = os.getcwd()
            history_file = os.path.join(script_dir, 'pm_bulk_performance_history.json')
        
        self.history_file = history_file
        self.history = self._load_history()
        self.current_operation = None
        self.operation_start_time = None
    
    def _load_history(self):
        """Load historical performance data from file."""
        if os.path.exists(self.history_file):
            try:
                with open(self.history_file, 'r') as f:
                    return json.load(f)
            except Exception as e:
                print(f"[WARNING] Could not load performance history: {e}")
                return {}
        return {}
    
    def _save_history(self):
        """Save historical performance data to file."""
        try:
            with open(self.history_file, 'w') as f:
                json.dump(self.history, f, indent=2)
        except Exception as e:
            print(f"[WARNING] Could not save performance history: {e}")
    
    def start_operation(self, operation_name, dataset_size=None):
        """
        Mark the start of an operation.
        
        Args:
            operation_name: Name of the operation (e.g., 'generate_master', 'merge_pm_bulk')
            dataset_size: Optional size metric (e.g., number of rows) for better prediction
        """
        self.current_operation = operation_name
        self.operation_start_time = datetime.now()
        self.current_dataset_size = dataset_size
    
    def end_operation(self, operation_name=None, dataset_size=None):
        """
        Mark the end of an operation and record its duration.
        
        Args:
            operation_name: Name of the operation (if different from start_operation)
            dataset_size: Actual dataset size processed
        """
        if operation_name is None:
            operation_name = self.current_operation
        
        if self.operation_start_time is None:
            print(f"[WARNING] end_operation called without start_operation for {operation_name}")
            return
        
        duration = (datetime.now() - self.operation_start_time).total_seconds()
        
        # Store in history
        if operation_name not in self.history:
            self.history[operation_name] = {
                'executions': [],
                'average_duration': 0,
                'median_duration': 0,
                'last_updated': None
            }
        
        # Add this execution
        execution_record = {
            'timestamp': datetime.now().isoformat(),
            'duration_seconds': duration,
        }
        
        if dataset_size is not None:
            execution_record['dataset_size'] = dataset_size
        elif self.current_dataset_size is not None:
            execution_record['dataset_size'] = self.current_dataset_size
        
        self.history[operation_name]['executions'].append(execution_record)
        
        # Keep only last 20 executions to prevent file bloat
        self.history[operation_name]['executions'] = self.history[operation_name]['executions'][-20:]
        
        # Recalculate statistics
        self._recalculate_stats(operation_name)
        
        # Save to disk
        self._save_history()
        
        # Reset current operation
        self.current_operation = None
        self.operation_start_time = None
        self.current_dataset_size = None
    
    def _recalculate_stats(self, operation_name):
        """Recalculate average and median for an operation."""
        executions = self.history[operation_name]['executions']
        if not executions:
            return
        
        durations = [e['duration_seconds'] for e in executions]
        
        # Average
        self.history[operation_name]['average_duration'] = sum(durations) / len(durations)
        
        # Median
        sorted_durations = sorted(durations)
        n = len(sorted_durations)
        if n % 2 == 0:
            median = (sorted_durations[n//2 - 1] + sorted_durations[n//2]) / 2
        else:
            median = sorted_durations[n//2]
        self.history[operation_name]['median_duration'] = median
        
        # Last updated
        self.history[operation_name]['last_updated'] = datetime.now().isoformat()
    
    def get_estimated_duration(self, operation_name, dataset_size=None):
        """
        Get estimated duration for an operation based on history.
        
        Args:
            operation_name: Name of the operation
            dataset_size: Optional dataset size for size-based prediction
        
        Returns:
            Estimated duration in seconds, or None if no history available
        """
        if operation_name not in self.history:
            return None
        
        executions = self.history[operation_name]['executions']
        if not executions:
            return None
        
        # If dataset_size is provided, try to find similar executions
        if dataset_size is not None:
            # Find executions with dataset sizes
            sized_executions = [e for e in executions if 'dataset_size' in e]
            
            if sized_executions:
                # Calculate time per item for each execution
                rates = []
                for e in sized_executions:
                    if e['dataset_size'] > 0:
                        rate = e['duration_seconds'] / e['dataset_size']
                        rates.append(rate)
                
                if rates:
                    # Use median rate (more robust than average)
                    rates.sort()
                    n = len(rates)
                    if n % 2 == 0:
                        median_rate = (rates[n//2 - 1] + rates[n//2]) / 2
                    else:
                        median_rate = rates[n//2]
                    
                    # Predict based on dataset size
                    return dataset_size * median_rate
        
        # Fall back to median duration (more robust than average for outliers)
        return self.history[operation_name]['median_duration']
    
    def get_formatted_estimate(self, operation_name, dataset_size=None):
        """
        Get formatted estimate string for an operation.
        
        Args:
            operation_name: Name of the operation
            dataset_size: Optional dataset size for size-based prediction
        
        Returns:
            Formatted string like "~5m 30s" or None if no history
        """
        duration = self.get_estimated_duration(operation_name, dataset_size)
        if duration is None:
            return None
        
        return self._format_duration(duration)
    
    def _format_duration(self, seconds):
        """Format duration in seconds to human-readable string."""
        if seconds < 60:
            return f"~{int(seconds)}s"
        elif seconds < 3600:
            minutes = int(seconds // 60)
            secs = int(seconds % 60)
            return f"~{minutes}m {secs}s"
        else:
            hours = int(seconds // 3600)
            minutes = int((seconds % 3600) // 60)
            return f"~{hours}h {minutes}m"
    
    def print_estimate(self, operation_name, dataset_size=None):
        """
        Print estimated duration for an operation.
        
        Args:
            operation_name: Name of the operation
            dataset_size: Optional dataset size for display
        """
        estimate = self.get_formatted_estimate(operation_name, dataset_size)
        
        if estimate:
            if dataset_size:
                print(f"  [ESTIMATE] Based on history: {estimate} for {dataset_size:,} rows")
            else:
                print(f"  [ESTIMATE] Based on history: {estimate}")
        else:
            print(f"  [INFO] No historical data available - this will be the first run")
    
    def get_operation_stats(self, operation_name):
        """
        Get statistics for an operation.
        
        Returns:
            Dict with stats, or None if no history
        """
        if operation_name not in self.history:
            return None
        
        data = self.history[operation_name]
        executions = data['executions']
        
        if not executions:
            return None
        
        durations = [e['duration_seconds'] for e in executions]
        
        return {
            'execution_count': len(executions),
            'average': self._format_duration(data['average_duration']),
            'median': self._format_duration(data['median_duration']),
            'fastest': self._format_duration(min(durations)),
            'slowest': self._format_duration(max(durations)),
            'last_run': executions[-1]['timestamp']
        }
    
    def print_all_stats(self):
        """Print statistics for all tracked operations."""
        if not self.history:
            print("\n[INFO] No performance history available yet")
            return
        
        print("\n" + "=" * 80)
        print("PERFORMANCE HISTORY")
        print("=" * 80)
        
        for operation_name, data in sorted(self.history.items()):
            stats = self.get_operation_stats(operation_name)
            if stats:
                print(f"\n{operation_name.replace('_', ' ').title()}:")
                print(f"  Runs: {stats['execution_count']}")
                print(f"  Median: {stats['median']} | Average: {stats['average']}")
                print(f"  Range: {stats['fastest']} - {stats['slowest']}")


# Global singleton instance
_performance_history = None

def get_performance_history():
    """Get the global PerformanceHistory instance."""
    global _performance_history
    if _performance_history is None:
        _performance_history = PerformanceHistory()
    return _performance_history
