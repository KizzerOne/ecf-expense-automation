"""GUI Progress Window for monitoring processing progress"""
import tkinter as tk
from tkinter import messagebox
import tkinter.ttk as ttk
import threading
from typing import Optional, Callable


class ProgressWindow:
    """GUI window with progress bar and status text"""
    
    def __init__(self, title: str = "Processing Expenses"):
        """Initialize progress window"""
        self.root = tk.Tk()
        self.root.title(title)
        self.root.geometry("500x150")
        self.root.resizable(False, False)
        
        # Center window on screen
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() // 2) - (500 // 2)
        y = (self.root.winfo_screenheight() // 2) - (150 // 2)
        self.root.geometry(f"500x150+{x}+{y}")
        
        # Make window stay on top
        self.root.attributes('-topmost', True)
        
        # Status label
        self.status_label = tk.Label(
            self.root,
            text="Initializing...",
            font=("Arial", 10),
            anchor="w",
            justify="left"
        )
        self.status_label.pack(fill="x", padx=20, pady=(20, 10))
        
        # Progress bar
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            self.root,
            variable=self.progress_var,
            maximum=100,
            length=460,
            mode='determinate'
        )
        self.progress_bar.pack(padx=20, pady=10)
        
        # Percentage label
        self.percent_label = tk.Label(
            self.root,
            text="0%",
            font=("Arial", 9),
            fg="gray"
        )
        self.percent_label.pack()
        
        # Cancel button (optional, can be hidden)
        self.cancel_button = None
        
        self.is_cancelled = False
        self.is_closed = False
        
    def update_progress(self, value: float, status: str = ""):
        """
        Update progress bar and status
        
        Args:
            value: Progress value (0-100)
            status: Status message to display
        """
        if self.is_closed:
            return
            
        try:
            self.progress_var.set(min(100, max(0, value)))
            if status:
                self.status_label.config(text=status)
            self.percent_label.config(text=f"{int(value)}%")
            # Process GUI events to update display
            self.root.update_idletasks()
            self.root.update()  # Also process pending events
        except:
            pass  # Ignore errors if window is being destroyed
    
    def set_status(self, status: str):
        """Update status text only"""
        if self.is_closed:
            return
        self.status_label.config(text=status)
        self.root.update_idletasks()
    
    def show_completion(self, message: str, details: str = ""):
        """
        Show completion message and close window
        
        Args:
            message: Main completion message
            details: Additional details to show
        """
        if self.is_closed:
            return
            
        self.update_progress(100, message)
        self.root.update()
        
        # Show completion dialog first, then close window
        full_message = message
        if details:
            full_message += f"\n\n{details}"
        
        # Show message box (this will block until user clicks OK)
        messagebox.showinfo("Processing Complete", full_message)
        
        # Close progress window after message box is closed
        self.root.after(100, self.close)
    
    def close(self):
        """Close the progress window"""
        if not self.is_closed:
            self.is_closed = True
            self.root.quit()
            self.root.destroy()
    
    def run(self):
        """Start the GUI event loop (blocking) - not used when running in main thread"""
        try:
            self.root.mainloop()
        except:
            pass
    
    def process_events(self):
        """Process pending GUI events (call this periodically from main thread)"""
        if not self.is_closed:
            try:
                self.root.update_idletasks()
            except:
                pass
    
    def update_idle(self):
        """Process pending GUI events (non-blocking)"""
        self.root.update_idletasks()
    
    def update_file_progress(self, current: int, total: int, filename: str = "", stage: str = ""):
        """
        Update progress based on file processing
        
        Args:
            current: Current file number (1-based)
            total: Total number of files
            filename: Name of current file being processed
            stage: Current stage (e.g., "Processing PDFs", "Writing to Excel")
        """
        if self.is_closed:
            return
        
        if total > 0:
            # Calculate percentage (0-100)
            percentage = (current / total) * 100
            
            # Build status message
            if filename:
                # Truncate long filenames
                display_name = filename if len(filename) <= 40 else filename[:37] + "..."
                status = f"{stage}: Processing file {current} of {total} - {display_name}"
            else:
                status = f"{stage}: Processing file {current} of {total}"
            
            self.update_progress(percentage, status)
        else:
            # Fallback if total is unknown
            if filename:
                display_name = filename if len(filename) <= 40 else filename[:37] + "..."
                status = f"{stage}: Processing {display_name}..."
            else:
                status = f"{stage}: Processing..."
            self.set_status(status)

