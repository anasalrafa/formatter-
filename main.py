import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from attendance_processor import AttendanceProcessor
from pathlib import Path
import os

class AttendanceFormatterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Attendance Formatter")
        self.root.geometry("1200x700")
        self.processor = AttendanceProcessor()
        
        # Configure style
        style = ttk.Style()
        style.theme_use('clam')
        
        self.setup_ui()
    
    def setup_ui(self):
        """Setup the user interface"""
        
        # Main frame
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Title
        title_label = ttk.Label(main_frame, text="Attendance Data Formatter", 
                               font=("Arial", 16, "bold"))
        title_label.grid(row=0, column=0, columnspan=3, pady=10)
        
        # Button frame
        button_frame = ttk.Frame(main_frame)
        button_frame.grid(row=1, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        
        # Load file button
        self.load_btn = ttk.Button(button_frame, text="Load Excel File", 
                                   command=self.load_file)
        self.load_btn.pack(side=tk.LEFT, padx=5)
        
        # Process button
        self.process_btn = ttk.Button(button_frame, text="Process Data", 
                                      command=self.process_data, state=tk.DISABLED)
        self.process_btn.pack(side=tk.LEFT, padx=5)
        
        # Save button
        self.save_btn = ttk.Button(button_frame, text="Save Formatted Excel", 
                                   command=self.save_file, state=tk.DISABLED)
        self.save_btn.pack(side=tk.LEFT, padx=5)
        
        # Status label
        self.status_label = ttk.Label(main_frame, text="Ready", 
                                      foreground="green", font=("Arial", 10))
        self.status_label.grid(row=2, column=0, columnspan=3, sticky=(tk.W, tk.E))
        
        # Info frame
        info_frame = ttk.LabelFrame(main_frame, text="File Information", padding="10")
        info_frame.grid(row=3, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=10)
        
        ttk.Label(info_frame, text="Input File:").pack(side=tk.LEFT)
        self.input_file_label = ttk.Label(info_frame, text="No file loaded", 
                                         foreground="gray")
        self.input_file_label.pack(side=tk.LEFT, padx=10)
        
        ttk.Label(info_frame, text="Employees:").pack(side=tk.LEFT, padx=(20, 0))
        self.employees_label = ttk.Label(info_frame, text="0", foreground="blue")
        self.employees_label.pack(side=tk.LEFT, padx=5)
        
        # Preview frame with treeview
        preview_frame = ttk.LabelFrame(main_frame, text="Data Preview (First 10 rows)", 
                                       padding="10")
        preview_frame.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), 
                          pady=10)
        
        # Scrollbars
        vsb = ttk.Scrollbar(preview_frame, orient=tk.VERTICAL)
        hsb = ttk.Scrollbar(preview_frame, orient=tk.HORIZONTAL)
        
        # Treeview
        self.tree = ttk.Treeview(preview_frame, yscrollcommand=vsb.set, 
                                xscrollcommand=hsb.set, height=15)
        vsb.config(command=self.tree.yview)
        hsb.config(command=self.tree.xview)
        
        # Grid layout for treeview and scrollbars
        self.tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        vsb.grid(row=0, column=1, sticky=(tk.N, tk.S))
        hsb.grid(row=1, column=0, sticky=(tk.W, tk.E))
        
        # Configure weights for resizing
        preview_frame.columnconfigure(0, weight=1)
        preview_frame.rowconfigure(0, weight=1)
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(4, weight=1)
    
    def load_file(self):
        """Load Excel file"""
        file_path = filedialog.askopenfilename(
            title="Select Attendance Excel File",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        
        if not file_path:
            return
        
        success, message = self.processor.load_excel(file_path)
        
        if success:
            self.input_file_label.config(text=os.path.basename(file_path), 
                                        foreground="black")
            self.status_label.config(text=f"✓ {message}", foreground="green")
            self.process_btn.config(state=tk.NORMAL)
            self.save_btn.config(state=tk.DISABLED)
            self.show_raw_preview()
        else:
            messagebox.showerror("Error", message)
            self.status_label.config(text=f"✗ {message}", foreground="red")
    
    def show_raw_preview(self):
        """Show raw data preview"""
        self.tree.delete(*self.tree.get_children())
        
        if self.processor.raw_data is None:
            return
        
        df = self.processor.raw_data.head(10)
        
        # Set columns
        columns = list(df.columns)
        self.tree['columns'] = columns
        self.tree.column('#0', width=0, stretch=tk.NO)
        
        for col in columns:
            self.tree.column(col, anchor=tk.CENTER, width=120)
            self.tree.heading(col, text=col)
        
        # Add rows
        for idx, row in df.iterrows():
            values = [str(row[col]) for col in columns]
            self.tree.insert('', tk.END, values=values)
        
        rows = len(self.processor.raw_data)
        self.employees_label.config(text=f"{rows} records")
    
    def process_data(self):
        """Process attendance data"""
        self.status_label.config(text="Processing...", foreground="blue")
        self.root.update()
        
        success, message = self.processor.process_attendance()
        
        if success:
            self.status_label.config(text=f"✓ {message}", foreground="green")
            self.save_btn.config(state=tk.NORMAL)
            self.show_processed_preview()
        else:
            messagebox.showerror("Error", message)
            self.status_label.config(text=f"✗ {message}", foreground="red")
    
    def show_processed_preview(self):
        """Show processed data preview"""
        self.tree.delete(*self.tree.get_children())
        
        df = self.processor.get_preview_data(10)
        
        if df is None or df.empty:
            messagebox.showwarning("Warning", "No data to display")
            return
        
        # Set columns (show first 10 columns for preview)
        all_columns = list(df.columns)
        display_columns = all_columns[:10]  # Show first 10 columns
        
        self.tree['columns'] = display_columns
        self.tree.column('#0', width=0, stretch=tk.NO)
        
        for col in display_columns:
            self.tree.column(col, anchor=tk.CENTER, width=100)
            self.tree.heading(col, text=col)
        
        # Add rows
        for idx, row in df[display_columns].iterrows():
            values = [str(row[col]) for col in display_columns]
            self.tree.insert('', tk.END, values=values)
        
        emp_count = len(self.processor.processed_data)
        self.employees_label.config(text=f"{emp_count} employees")
    
    def save_file(self):
        """Save formatted Excel file"""
        output_path = filedialog.asksaveasfilename(
            title="Save Formatted Attendance File",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if not output_path:
            return
        
        self.status_label.config(text="Saving...", foreground="blue")
        self.root.update()
        
        success, message = self.processor.save_excel(output_path)
        
        if success:
            self.status_label.config(text=f"✓ {message}", foreground="green")
            messagebox.showinfo("Success", message)
        else:
            messagebox.showerror("Error", message)
            self.status_label.config(text=f"✗ {message}", foreground="red")

def main():
    root = tk.Tk()
    app = AttendanceFormatterApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()