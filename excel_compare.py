import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import os
import json
from typing import List, Dict, Tuple
import threading

class ModernExcelComparator:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel File Comparator - Missing Data Detector")
        self.root.geometry("1400x1000")
        self.root.configure(bg='#f8f9fa')
        
        # Set modern theme
        self.setup_modern_theme()
        
        # Data storage
        self.excel_files = [None, None, None]
        self.dataframes = [None, None, None]
        self.columns = []
        
        # Settings file path
        self.settings_file = "excel_comparator_settings.json"
        
        # File mode (2 or 3 files)
        self.file_mode = tk.IntVar(value=3)  # Default to 3 files
        
        self.setup_ui()
        self.load_settings()
        
    def setup_modern_theme(self):
        """Setup modern styling for the application."""
        style = ttk.Style()
        
        # Configure modern colors
        style.configure('Modern.TFrame', background='#f8f9fa')
        style.configure('Modern.TLabelframe', background='#ffffff', borderwidth=2, relief='solid')
        style.configure('Modern.TLabelframe.Label', background='#ffffff', foreground='#2c3e50', font=('Segoe UI', 10, 'bold'))
        
        # Modern button styles
        style.configure('Primary.TButton', 
                       background='#007bff', 
                       foreground='white',
                       font=('Segoe UI', 9, 'bold'),
                       borderwidth=0,
                       focuscolor='none')
        
        style.configure('Success.TButton',
                       background='#28a745',
                       foreground='white',
                       font=('Segoe UI', 9, 'bold'),
                       borderwidth=0,
                       focuscolor='none')
        
        style.configure('Warning.TButton',
                       background='#ffc107',
                       foreground='#212529',
                       font=('Segoe UI', 9, 'bold'),
                       borderwidth=0,
                       focuscolor='none')
        
        style.configure('Danger.TButton',
                       background='#dc3545',
                       foreground='white',
                       font=('Segoe UI', 9, 'bold'),
                       borderwidth=0,
                       focuscolor='none')
        
        # Modern entry style
        style.configure('Modern.TEntry', 
                       fieldbackground='#ffffff',
                       borderwidth=1,
                       relief='solid',
                       font=('Segoe UI', 9))
        
        # Modern label style
        style.configure('Modern.TLabel',
                       background='#f8f9fa',
                       foreground='#495057',
                       font=('Segoe UI', 9))
        
        style.configure('Title.TLabel',
                       background='#f8f9fa',
                       foreground='#2c3e50',
                       font=('Segoe UI', 18, 'bold'))
        
        style.configure('Subtitle.TLabel',
                       background='#f8f9fa',
                       foreground='#6c757d',
                       font=('Segoe UI', 11))
        
        # Modern progress bar
        style.configure('Modern.Horizontal.TProgressbar',
                       background='#007bff',
                       troughcolor='#e9ecef',
                       borderwidth=0,
                       lightcolor='#007bff',
                       darkcolor='#007bff')
        
    def setup_ui(self):
        # Main container with padding
        main_container = ttk.Frame(self.root, style='Modern.TFrame', padding="20")
        main_container.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configure grid weights
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_container.columnconfigure(0, weight=1)
        
        # Header section with comparison mode
        self.create_header_section(main_container)
        
        # File selection section
        self.create_file_selection_section(main_container)
        
        # File-specific settings section with save button
        self.create_file_settings_section(main_container)
        
        # Action section
        self.create_action_section(main_container)
        
        # Results section (larger and auto-resize)
        self.create_results_section(main_container)
        
    def create_header_section(self, parent):
        """Create modern header section with comparison mode."""
        header_frame = ttk.Frame(parent, style='Modern.TFrame')
        header_frame.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 20))
        header_frame.columnconfigure(0, weight=1)
        header_frame.columnconfigure(1, weight=1)
        
        # Left side: Title and subtitle
        title_frame = ttk.Frame(header_frame, style='Modern.TFrame')
        title_frame.grid(row=0, column=0, sticky=tk.W)
        
        # Main title
        title_label = ttk.Label(title_frame, 
                               text="📊 Excel File Comparator", 
                               style='Title.TLabel')
        title_label.grid(row=0, column=0, pady=(0, 5))
        
        # Subtitle
        subtitle_label = ttk.Label(title_frame, 
                                  text="Missing Data Detector & Reconciliation Tool", 
                                  style='Subtitle.TLabel')
        subtitle_label.grid(row=1, column=0)
        
        # Right side: Comparison mode
        mode_frame = ttk.LabelFrame(header_frame, text="📋 Comparison Mode", 
                                   style='Modern.TLabelframe', padding="10")
        mode_frame.grid(row=0, column=1, sticky=tk.E, padx=(20, 0))
        
        # Mode selection with modern styling
        ttk.Radiobutton(mode_frame, text="🔍 Compare 2 Files", 
                       variable=self.file_mode, value=2, 
                       command=self.on_mode_change,
                       style='Modern.TRadiobutton').pack(side=tk.LEFT, padx=(0, 15))
        
        ttk.Radiobutton(mode_frame, text="🔍 Compare 3 Files", 
                       variable=self.file_mode, value=3, 
                       command=self.on_mode_change,
                       style='Modern.TRadiobutton').pack(side=tk.LEFT)
        
        # Separator
        separator = ttk.Separator(header_frame, orient='horizontal')
        separator.grid(row=1, column=0, columnspan=2, sticky=(tk.W, tk.E), pady=(15, 0))
        
    def create_file_selection_section(self, parent):
        """Create modern file selection section."""
        self.file_frame = ttk.LabelFrame(parent, text="📁 Select Excel Files", 
                                        style='Modern.TLabelframe', padding="15")
        self.file_frame.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 15))
        self.file_frame.columnconfigure(1, weight=1)
        
        # File 1
        self.create_file_row(self.file_frame, 0, "File 1:", "📄")
        
        # File 2
        self.create_file_row(self.file_frame, 1, "File 2:", "📄")
        
        # File 3 (initially visible)
        self.file3_label = ttk.Label(self.file_frame, text="File 3:", style='Modern.TLabel')
        self.file3_label.grid(row=2, column=0, sticky=tk.W, padx=(0, 15), pady=5)
        self.file3_var = tk.StringVar()
        self.file3_entry = ttk.Entry(self.file_frame, textvariable=self.file3_var, 
                                    state='readonly', style='Modern.TEntry')
        self.file3_entry.grid(row=2, column=1, sticky=(tk.W, tk.E), padx=(0, 10), pady=5)
        self.file3_button = ttk.Button(self.file_frame, text="Browse", 
                                      command=lambda: self.browse_file(2),
                                      style='Primary.TButton')
        self.file3_button.grid(row=2, column=2, pady=5)
        
    def create_file_row(self, parent, row, label_text, icon):
        """Create a modern file selection row."""
        ttk.Label(parent, text=f"{icon} {label_text}", style='Modern.TLabel').grid(
            row=row, column=0, sticky=tk.W, padx=(0, 15), pady=5)
        
        if row == 0:
            self.file1_var = tk.StringVar()
            self.file1_entry = ttk.Entry(parent, textvariable=self.file1_var, 
                                        state='readonly', style='Modern.TEntry')
            self.file1_entry.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=(0, 10), pady=5)
            ttk.Button(parent, text="Browse", 
                      command=lambda: self.browse_file(0),
                      style='Primary.TButton').grid(row=row, column=2, pady=5)
        elif row == 1:
            self.file2_var = tk.StringVar()
            self.file2_entry = ttk.Entry(parent, textvariable=self.file2_var, 
                                        state='readonly', style='Modern.TEntry')
            self.file2_entry.grid(row=row, column=1, sticky=(tk.W, tk.E), padx=(0, 10), pady=5)
            ttk.Button(parent, text="Browse", 
                      command=lambda: self.browse_file(1),
                      style='Primary.TButton').grid(row=row, column=2, pady=5)
        
    def create_file_settings_section(self, parent):
        """Create modern file settings section with save button."""
        self.settings_frame = ttk.LabelFrame(parent, text="⚙️ Key Column Settings", 
                                            style='Modern.TLabelframe', padding="15")
        self.settings_frame.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=(0, 15))
        self.settings_frame.columnconfigure(1, weight=1)
        self.settings_frame.columnconfigure(3, weight=1)
        
        # Header row with modern styling
        ttk.Label(self.settings_frame, text="File", 
                 font=('Segoe UI', 10, 'bold'), 
                 foreground='#2c3e50').grid(row=0, column=0, sticky=tk.W, padx=(0, 20), pady=(0, 10))
        ttk.Label(self.settings_frame, text="Key Column", 
                 font=('Segoe UI', 10, 'bold'), 
                 foreground='#2c3e50').grid(row=0, column=1, sticky=tk.W, padx=(0, 20), pady=(0, 10))
        ttk.Label(self.settings_frame, text="Starting Row", 
                 font=('Segoe UI', 10, 'bold'), 
                 foreground='#2c3e50').grid(row=0, column=2, sticky=tk.W, padx=(0, 20), pady=(0, 10))
        ttk.Label(self.settings_frame, text="Description", 
                 font=('Segoe UI', 10, 'bold'), 
                 foreground='#2c3e50').grid(row=0, column=3, sticky=tk.W, pady=(0, 10))
        
        # File 1 settings
        ttk.Label(self.settings_frame, text="📄 File 1:", style='Modern.TLabel').grid(
            row=1, column=0, sticky=tk.W, padx=(0, 20), pady=5)
        self.file1_columns_var = tk.StringVar()
        self.file1_columns_entry = ttk.Entry(self.settings_frame, textvariable=self.file1_columns_var, 
                                            width=15, style='Modern.TEntry')
        self.file1_columns_entry.grid(row=1, column=1, sticky=tk.W, padx=(0, 20), pady=5)
        self.file1_start_row_var = tk.StringVar(value="2")
        self.file1_start_row_entry = ttk.Entry(self.settings_frame, textvariable=self.file1_start_row_var, 
                                              width=10, style='Modern.TEntry')
        self.file1_start_row_entry.grid(row=1, column=2, sticky=tk.W, padx=(0, 20), pady=5)
        ttk.Label(self.settings_frame, text="(e.g., A or 1 for column 1)", 
                 style='Modern.TLabel', foreground='#6c757d').grid(row=1, column=3, sticky=tk.W, pady=5)
        
        # File 2 settings
        ttk.Label(self.settings_frame, text="📄 File 2:", style='Modern.TLabel').grid(
            row=2, column=0, sticky=tk.W, padx=(0, 20), pady=5)
        self.file2_columns_var = tk.StringVar()
        self.file2_columns_entry = ttk.Entry(self.settings_frame, textvariable=self.file2_columns_var, 
                                            width=15, style='Modern.TEntry')
        self.file2_columns_entry.grid(row=2, column=1, sticky=tk.W, padx=(0, 20), pady=5)
        self.file2_start_row_var = tk.StringVar(value="2")
        self.file2_start_row_entry = ttk.Entry(self.settings_frame, textvariable=self.file2_start_row_var, 
                                              width=10, style='Modern.TEntry')
        self.file2_start_row_entry.grid(row=2, column=2, sticky=tk.W, padx=(0, 20), pady=5)
        ttk.Label(self.settings_frame, text="(e.g., C or 3 for column 3)", 
                 style='Modern.TLabel', foreground='#6c757d').grid(row=2, column=3, sticky=tk.W, pady=5)
        
        # File 3 settings (initially visible)
        self.file3_settings_label = ttk.Label(self.settings_frame, text="📄 File 3:", style='Modern.TLabel')
        self.file3_settings_label.grid(row=3, column=0, sticky=tk.W, padx=(0, 20), pady=5)
        self.file3_columns_var = tk.StringVar()
        self.file3_columns_entry = ttk.Entry(self.settings_frame, textvariable=self.file3_columns_var, 
                                            width=15, style='Modern.TEntry')
        self.file3_columns_entry.grid(row=3, column=1, sticky=tk.W, padx=(0, 20), pady=5)
        self.file3_start_row_var = tk.StringVar(value="2")
        self.file3_start_row_entry = ttk.Entry(self.settings_frame, textvariable=self.file3_start_row_var, 
                                              width=10, style='Modern.TEntry')
        self.file3_start_row_entry.grid(row=3, column=2, sticky=tk.W, padx=(0, 20), pady=5)
        self.file3_desc_label = ttk.Label(self.settings_frame, text="(e.g., E or 5 for column 5)", 
                                         style='Modern.TLabel', foreground='#6c757d')
        self.file3_desc_label.grid(row=3, column=3, sticky=tk.W, pady=5)
        
        # Help text with modern styling
        self.help_text = "💡 Example: If serial numbers are in column 1 of file 1, column 3 of file 2, and column 5 of file 3, enter: File 1=A, File 2=C, File 3=E"
        self.help_label = ttk.Label(self.settings_frame, text=self.help_text, 
                                   foreground='#007bff', wraplength=800,
                                   style='Modern.TLabel')
        self.help_label.grid(row=4, column=0, columnspan=4, sticky=tk.W, pady=(15, 0))
        
        # Settings buttons row
        settings_buttons_frame = ttk.Frame(self.settings_frame, style='Modern.TFrame')
        settings_buttons_frame.grid(row=5, column=0, columnspan=4, sticky=tk.W, pady=(15, 0))
        
        # Settings buttons with modern styling
        ttk.Button(settings_buttons_frame, text="💾 Save Settings", 
                  command=self.save_settings,
                  style='Success.TButton').pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(settings_buttons_frame, text="📂 Load Settings", 
                  command=self.load_settings,
                  style='Primary.TButton').pack(side=tk.LEFT, padx=(0, 10))
        
        ttk.Button(settings_buttons_frame, text="🗑️ Clear Settings", 
                  command=self.clear_settings,
                  style='Danger.TButton').pack(side=tk.LEFT, padx=(0, 20))
        
        # Auto-save checkbox with modern styling
        self.auto_save_var = tk.BooleanVar(value=True)
        self.auto_save_checkbox = ttk.Checkbutton(settings_buttons_frame, text="Auto-save settings", 
                                                 variable=self.auto_save_var,
                                                 style='Modern.TCheckbutton')
        self.auto_save_checkbox.pack(side=tk.LEFT, padx=(20, 0))
        
        # Status label with modern styling
        self.status_label = ttk.Label(settings_buttons_frame, text="", 
                                     foreground='#28a745', style='Modern.TLabel')
        self.status_label.pack(side=tk.RIGHT, padx=(10, 0))
        
    def create_action_section(self, parent):
        """Create modern action section."""
        action_frame = ttk.Frame(parent, style='Modern.TFrame')
        action_frame.grid(row=3, column=0, pady=15)
        action_frame.columnconfigure(0, weight=1)
        
        # Compare button with modern styling
        self.compare_button = ttk.Button(action_frame, text="🔍 Find Missing Data", 
                                        command=self.start_comparison,
                                        style='Primary.TButton')
        self.compare_button.grid(row=0, column=0, pady=(0, 10))
        
        # Progress bar with modern styling
        self.progress = ttk.Progressbar(action_frame, mode='indeterminate',
                                       style='Modern.Horizontal.TProgressbar')
        self.progress.grid(row=1, column=0, sticky=(tk.W, tk.E), pady=(0, 5))
        
    def create_results_section(self, parent):
        """Create modern results section with auto-resize."""
        results_frame = ttk.LabelFrame(parent, text="📊 Missing Data Results", 
                                      style='Modern.TLabelframe', padding="15")
        results_frame.grid(row=4, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 0))
        results_frame.columnconfigure(0, weight=1)
        results_frame.rowconfigure(0, weight=1)
        parent.rowconfigure(4, weight=1)
        
        # Results text area with modern styling and auto-resize
        self.results_text = scrolledtext.ScrolledText(
            results_frame, 
            height=20,  # Increased height
            width=100,  # Increased width
            font=('Consolas', 10),  # Slightly larger font
            bg='#ffffff',
            fg='#212529',
            insertbackground='#007bff',
            selectbackground='#007bff',
            selectforeground='white',
            relief='solid',
            borderwidth=1,
            wrap=tk.WORD  # Enable word wrapping for better text display
        )
        self.results_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 0), pady=(0, 10))
        
        # Export button with modern styling
        self.export_button = ttk.Button(results_frame, text="📤 Export Results", 
                                       command=self.export_results, 
                                       state='disabled',
                                       style='Success.TButton')
        self.export_button.grid(row=1, column=0, pady=(0, 0))
        
        # Configure the main window to allow resizing
        self.root.resizable(True, True)
        
        # Bind resize events to update the results area
        self.root.bind('<Configure>', self.on_window_resize)
        
    def on_window_resize(self, event):
        """Handle window resize events to update the results area."""
        # Only handle main window resize events, not child widget events
        if event.widget == self.root:
            # Update the results text area to fill available space
            self.results_text.update_idletasks()
        
    def on_mode_change(self):
        """Handle file mode change (2 or 3 files)."""
        mode = self.file_mode.get()
        
        if mode == 2:
            # Hide File 3 elements
            self.file3_label.grid_remove()
            self.file3_entry.grid_remove()
            self.file3_button.grid_remove()
            self.file3_settings_label.grid_remove()
            self.file3_columns_entry.grid_remove()
            self.file3_start_row_entry.grid_remove()
            self.file3_desc_label.grid_remove()
            
            # Update help text for 2 files
            help_text = "💡 Example: If serial numbers are in column 1 of file 1 and column 3 of file 2, enter: File 1=A, File 2=C"
            self.help_label.config(text=help_text)
            
            # Clear File 3 data
            self.file3_var.set('')
            self.excel_files[2] = None
            
        else:  # mode == 3
            # Show File 3 elements
            self.file3_label.grid()
            self.file3_entry.grid()
            self.file3_button.grid()
            self.file3_settings_label.grid()
            self.file3_columns_entry.grid()
            self.file3_start_row_entry.grid()
            self.file3_desc_label.grid()
            
            # Update help text for 3 files
            help_text = "💡 Example: If serial numbers are in column 1 of file 1, column 3 of file 2, and column 5 of file 3, enter: File 1=A, File 2=C, File 3=E"
            self.help_label.config(text=help_text)
        
        # Auto-save settings if enabled
        if self.auto_save_var.get():
            self.save_settings()
        
    def save_settings(self):
        """Save current settings to file."""
        try:
            settings = {
                'file_mode': self.file_mode.get(),
                'files': {
                    'file1': self.file1_var.get(),
                    'file2': self.file2_var.get(),
                    'file3': self.file3_var.get()
                },
                'columns': {
                    'file1': self.file1_columns_var.get(),
                    'file2': self.file2_columns_var.get(),
                    'file3': self.file3_columns_var.get()
                },
                'start_rows': {
                    'file1': self.file1_start_row_var.get(),
                    'file2': self.file2_start_row_var.get(),
                    'file3': self.file3_start_row_var.get()
                },
                'auto_save': self.auto_save_var.get()
            }
            
            with open(self.settings_file, 'w') as f:
                json.dump(settings, f, indent=2)
            
            self.show_status("✅ Settings saved successfully!", "#28a745")
            
        except Exception as e:
            self.show_status(f"❌ Error saving settings: {str(e)}", "#dc3545")
            
    def load_settings(self):
        """Load settings from file."""
        try:
            if not os.path.exists(self.settings_file):
                self.show_status("⚠️ No saved settings found", "#ffc107")
                return
                
            with open(self.settings_file, 'r') as f:
                settings = json.load(f)
            
            # Load file mode
            if 'file_mode' in settings:
                self.file_mode.set(settings['file_mode'])
                self.on_mode_change()  # Update UI based on mode
            
            # Load file paths
            if 'files' in settings:
                self.file1_var.set(settings['files'].get('file1', ''))
                self.file2_var.set(settings['files'].get('file2', ''))
                self.file3_var.set(settings['files'].get('file3', ''))
                
                # Update excel_files list
                self.excel_files[0] = settings['files'].get('file1') if settings['files'].get('file1') else None
                self.excel_files[1] = settings['files'].get('file2') if settings['files'].get('file2') else None
                self.excel_files[2] = settings['files'].get('file3') if settings['files'].get('file3') else None
            
            # Load column settings
            if 'columns' in settings:
                self.file1_columns_var.set(settings['columns'].get('file1', ''))
                self.file2_columns_var.set(settings['columns'].get('file2', ''))
                self.file3_columns_var.set(settings['columns'].get('file3', ''))
            
            # Load starting row settings
            if 'start_rows' in settings:
                self.file1_start_row_var.set(settings['start_rows'].get('file1', '2'))
                self.file2_start_row_var.set(settings['start_rows'].get('file2', '2'))
                self.file3_start_row_var.set(settings['start_rows'].get('file3', '2'))
            
            # Load auto-save setting
            if 'auto_save' in settings:
                self.auto_save_var.set(settings['auto_save'])
            
            self.show_status("✅ Settings loaded successfully!", "#28a745")
            
        except Exception as e:
            self.show_status(f"❌ Error loading settings: {str(e)}", "#dc3545")
            
    def clear_settings(self):
        """Clear all settings and reset to defaults."""
        try:
            # Clear file paths
            self.file1_var.set('')
            self.file2_var.set('')
            self.file3_var.set('')
            self.excel_files = [None, None, None]
            
            # Clear column settings
            self.file1_columns_var.set('')
            self.file2_columns_var.set('')
            self.file3_columns_var.set('')
            
            # Reset starting rows to defaults
            self.file1_start_row_var.set('2')
            self.file2_start_row_var.set('2')
            self.file3_start_row_var.set('2')
            
            # Reset to 3-file mode
            self.file_mode.set(3)
            self.on_mode_change()
            
            # Delete settings file if it exists
            if os.path.exists(self.settings_file):
                os.remove(self.settings_file)
            
            self.show_status("✅ Settings cleared successfully!", "#28a745")
            
        except Exception as e:
            self.show_status(f"❌ Error clearing settings: {str(e)}", "#dc3545")
            
    def show_status(self, message, color):
        """Show status message with color."""
        self.status_label.config(text=message, foreground=color)
        # Clear status after 3 seconds
        self.root.after(3000, lambda: self.status_label.config(text=""))
        
    def browse_file(self, file_index):
        filename = filedialog.askopenfilename(
            title=f"Select Excel File {file_index + 1}",
            filetypes=[("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        )
        if filename:
            self.excel_files[file_index] = filename
            if file_index == 0:
                self.file1_var.set(os.path.basename(filename))
            elif file_index == 1:
                self.file2_var.set(os.path.basename(filename))
            else:
                self.file3_var.set(os.path.basename(filename))
                
            # Load columns if this is the first file
            if file_index == 0:
                self.load_columns(filename)
                
            # Auto-save settings if enabled
            if self.auto_save_var.get():
                self.save_settings()
                
    def load_columns(self, filename):
        try:
            df = self.read_excel_file(filename)
            self.columns = list(df.columns)
            # Update columns entry with first column as default (key column)
            if not self.file1_columns_var.get():
                self.file1_columns_var.set("A")
        except Exception as e:
            messagebox.showerror("Error", f"Could not load columns from {filename}: {str(e)}")
            
    def read_excel_file(self, filename):
        """Read Excel file with multiple engine support and better error handling."""
        file_extension = os.path.splitext(filename)[1].lower()
        
        # Try different engines based on file extension
        if file_extension == '.xlsx':
            # For .xlsx files, try openpyxl first
            try:
                return pd.read_excel(filename, engine='openpyxl', header=None)
            except Exception as e1:
                try:
                    return pd.read_excel(filename, engine='xlrd', header=None)
                except Exception as e2:
                    raise Exception(f"Could not read .xlsx file. Tried openpyxl and xlrd engines. Errors: {str(e1)}, {str(e2)}")
        
        elif file_extension == '.xls':
            # For .xls files, try different approaches
            try:
                # Try xlrd first
                return pd.read_excel(filename, engine='xlrd', header=None)
            except Exception as e1:
                try:
                    # Try openpyxl as fallback
                    return pd.read_excel(filename, engine='openpyxl', header=None)
                except Exception as e2:
                    # If both fail, provide helpful error message
                    error_msg = f"Could not read .xls file '{filename}'.\n\n"
                    error_msg += "Common issues with .xls files:\n"
                    error_msg += "1. File might be corrupted or password protected\n"
                    error_msg += "2. File might be in newer Excel format (try saving as .xlsx)\n"
                    error_msg += "3. xlrd library has limitations with newer Excel files\n\n"
                    error_msg += "Solutions:\n"
                    error_msg += "1. Convert the file to .xlsx format in Excel\n"
                    error_msg += "2. Save the file as 'Excel 97-2003 Workbook (.xls)' in Excel\n"
                    error_msg += "3. Try opening and resaving the file in Excel\n\n"
                    error_msg += f"Technical errors: {str(e1)}, {str(e2)}"
                    raise Exception(error_msg)
        
        else:
            # For other extensions, try default engine
            try:
                return pd.read_excel(filename, header=None)
            except Exception as e:
                raise Exception(f"Could not read file '{filename}'. Error: {str(e)}")
            
    def start_comparison(self):
        mode = self.file_mode.get()
        num_files = mode
        
        # Validate inputs
        required_files = self.excel_files[:num_files]
        if not all(required_files):
            messagebox.showerror("Error", f"Please select all {num_files} Excel files")
            return
            
        # Validate column specifications for each file
        file_columns = [
            self.file1_columns_var.get().strip(),
            self.file2_columns_var.get().strip()
        ]
        if mode == 3:
            file_columns.append(self.file3_columns_var.get().strip())
        
        if not all(file_columns):
            messagebox.showerror("Error", f"Please specify key columns for all {num_files} files")
            return
            
        # Validate starting rows for each file
        try:
            file_start_rows = [
                int(self.file1_start_row_var.get()),
                int(self.file2_start_row_var.get())
            ]
            if mode == 3:
                file_start_rows.append(int(self.file3_start_row_var.get()))
            
            for i, start_row in enumerate(file_start_rows):
                if start_row < 1:
                    raise ValueError(f"Starting row for file {i+1} must be at least 1")
                    
        except ValueError as e:
            messagebox.showerror("Error", f"Invalid starting row: {str(e)}")
            return
            
        # Auto-save settings if enabled
        if self.auto_save_var.get():
            self.save_settings()
            
        # Start comparison in separate thread
        self.compare_button.config(state='disabled')
        self.progress.start()
        self.results_text.delete(1.0, tk.END)
        self.results_text.insert(tk.END, f"🔍 Finding missing data in {num_files} files...\n")
        
        thread = threading.Thread(target=self.find_missing_data)
        thread.daemon = True
        thread.start()
        
    def find_missing_data(self):
        try:
            mode = self.file_mode.get()
            num_files = mode
            
            # Parse key columns for each file
            file_columns = [
                self.file1_columns_var.get().strip(),
                self.file2_columns_var.get().strip()
            ]
            if mode == 3:
                file_columns.append(self.file3_columns_var.get().strip())
            
            # Parse starting rows for each file
            file_start_rows = [
                int(self.file1_start_row_var.get()),
                int(self.file2_start_row_var.get())
            ]
            if mode == 3:
                file_start_rows.append(int(self.file3_start_row_var.get()))
            
            # Load dataframes
            self.dataframes = []
            for i, filename in enumerate(self.excel_files[:num_files]):
                try:
                    df = self.read_excel_file(filename)
                    self.dataframes.append(df)
                except Exception as e:
                    self.show_error(f"Error loading file {i+1} ({filename}): {str(e)}")
                    return
                    
            # Convert column specifications to indices for each file
            file_key_indices = []
            for i, columns_input in enumerate(file_columns):
                if ',' in columns_input:
                    columns = [col.strip() for col in columns_input.split(',')]
                else:
                    columns = [columns_input]
                    
                key_indices = []
                for col in columns:
                    try:
                        if col.isdigit():
                            # Numeric column (1-based)
                            col_idx = int(col) - 1
                        else:
                            # Letter column (A=0, B=1, etc.)
                            col_idx = self.letter_to_index(col)
                        key_indices.append(col_idx)
                    except:
                        self.show_error(f"Invalid column specification for file {i+1}: {col}")
                        return
                        
                file_key_indices.append(key_indices)
                    
            # Find missing data
            missing_data = self.find_missing_records(file_key_indices, file_start_rows, num_files)
            
            # Display results
            self.display_missing_results(missing_data, file_key_indices, file_start_rows, num_files)
            
        except Exception as e:
            self.show_error(f"Comparison error: {str(e)}")
        finally:
            self.root.after(0, self.comparison_finished)
            
    def letter_to_index(self, letter):
        """Convert Excel column letter to 0-based index"""
        letter = letter.upper()
        result = 0
        for char in letter:
            result = result * 26 + (ord(char) - ord('A') + 1)
        return result - 1
        
    def find_missing_records(self, file_key_indices: List[List[int]], file_start_rows: List[int], num_files: int) -> Dict:
        missing_data = {}
        summary = {}
        
        # Initialize missing data structure based on number of files
        for i in range(num_files):
            missing_data[f'missing_in_file{i + 1}'] = []
            summary[f'file{i + 1}_total'] = 0
        
        # Extract key values from each file
        file_keys = []
        for file_idx, (df, key_indices, start_row) in enumerate(zip(self.dataframes, file_key_indices, file_start_rows)):
            keys = set()
            for row_idx in range(start_row - 1, len(df)):
                key_values = []
                for col_idx in key_indices:
                    if col_idx < len(df.columns):
                        value = df.iloc[row_idx, col_idx]
                        if pd.isna(value):
                            value = ""
                        else:
                            value = str(value).strip()
                        key_values.append(value)
                if key_values and any(key_values):  # Only add if we have non-empty key values
                    key_tuple = tuple(key_values)
                    keys.add(key_tuple)
            file_keys.append(keys)
            summary[f'file{file_idx + 1}_total'] = len(keys)
            
        # Find missing records in each file
        for file_idx in range(num_files):
            current_keys = file_keys[file_idx]
            other_keys = set()
            
            # Combine keys from other files
            for other_idx in range(num_files):
                if other_idx != file_idx:
                    other_keys.update(file_keys[other_idx])
            
            # Find keys that exist in other files but not in current file
            missing_keys = other_keys - current_keys
            missing_data[f'missing_in_file{file_idx + 1}'] = list(missing_keys)
            summary[f'missing_in_file{file_idx + 1}'] = len(missing_keys)
            
        missing_data['summary'] = summary
        return missing_data
        
    def display_missing_results(self, missing_data, file_key_indices, file_start_rows, num_files):
        self.results_text.delete(1.0, tk.END)
        
        summary = missing_data['summary']
        
        # Display summary with modern styling
        self.results_text.insert(tk.END, f"📊 MISSING DATA SUMMARY ({num_files} FILES)\n")
        self.results_text.insert(tk.END, "=" * 60 + "\n\n")
        
        for i in range(num_files):
            file_num = i + 1
            total = summary[f'file{file_num}_total']
            missing = summary[f'missing_in_file{file_num}']
            self.results_text.insert(tk.END, f"📄 File {file_num}: {total} records, {missing} missing\n")
        
        self.results_text.insert(tk.END, "\n")
        
        total_missing = sum(summary[f'missing_in_file{i + 1}'] for i in range(num_files))
        
        if total_missing == 0:
            self.results_text.insert(tk.END, "✅ No missing data found!\n")
            self.results_text.insert(tk.END, f"All {num_files} files contain the same records based on the specified key columns.\n")
        else:
            self.results_text.insert(tk.END, f"❌ Found {total_missing} missing records across all files:\n\n")
            
            # Display missing records for each file
            for file_idx in range(num_files):
                missing_keys = missing_data[f'missing_in_file{file_idx + 1}']
                if missing_keys:
                    file_name = os.path.basename(self.excel_files[file_idx])
                    self.results_text.insert(tk.END, f"=== MISSING IN FILE {file_idx + 1} ({file_name}) ===\n")
                    self.results_text.insert(tk.END, f"Records that exist in other files but are missing in this file:\n")
                    
                    for i, key_tuple in enumerate(missing_keys, 1):
                        key_str = " | ".join(key_tuple)
                        self.results_text.insert(tk.END, f"{i}. {key_str}\n")
                    
                    self.results_text.insert(tk.END, "\n")
        
        # Enable export button
        self.export_button.config(state='normal')
        
    def index_to_letter(self, index):
        """Convert 0-based index to Excel column letter"""
        result = ""
        while index >= 0:
            index, remainder = divmod(index, 26)
            result = chr(65 + remainder) + result
            index -= 1
        return result
        
    def show_error(self, message):
        self.root.after(0, lambda: messagebox.showerror("Error", message))
        
    def comparison_finished(self):
        self.compare_button.config(state='normal')
        self.progress.stop()
        
    def export_results(self):
        filename = filedialog.asksaveasfilename(
            title="Export Results",
            defaultextension=".txt",
            filetypes=[("Text files", "*.txt"), ("All files", "*.*")]
        )
        if filename:
            try:
                with open(filename, 'w', encoding='utf-8') as f:
                    f.write(self.results_text.get(1.0, tk.END))
                messagebox.showinfo("Success", f"Results exported to {filename}")
            except Exception as e:
                messagebox.showerror("Error", f"Could not export results: {str(e)}")

def main():
    root = tk.Tk()
    app = ModernExcelComparator(root)
    root.mainloop()

if __name__ == "__main__":
    main() 