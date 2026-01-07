import time
import csv
import os
from datetime import datetime

# Get the directory where THIS tracker.py file lives
PERF_DIR = os.path.dirname(os.path.abspath(__file__))
METRICS_FILE = os.path.join(PERF_DIR, "metrics.csv")

def track_speed(mode_name="report"):
    """
    A decorator to track how long a function takes.
    Appends the result to metrics.csv.
    """
    def decorator(func):
        def wrapper(*args, **kwargs):
            start_time = time.perf_counter()
            
            result = func(*args, **kwargs) # Runs your generator
            
            end_time = time.perf_counter()
            duration_ms = (end_time - start_time) * 1000
            
            # Write/Append to CSV
            file_exists = os.path.isfile(METRICS_FILE)
            with open(METRICS_FILE, mode='a', newline='') as f:
                writer = csv.writer(f)
                # Add header only if the file is brand new
                if not file_exists:
                    writer.writerow(['timestamp', 'mode', 'duration_ms'])
                
                writer.writerow([
                    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    mode_name,
                    f"{duration_ms:.2f}"
                ])
            
            print(f"⏱️  Performance Logged: {duration_ms:.2f}ms")
            return result
        return wrapper
    return decorator