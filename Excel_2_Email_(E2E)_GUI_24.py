import tkinter as tk
import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from datetime import datetime
import os
import time
import webbrowser
import urllib.parse
import json
import warnings

# Suppress harmless openpyxl data validation warnings globally
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# Outlook integration
try:
    import win32com.client as win32
    OUTLOOK_AVAILABLE = True
except ImportError:
    OUTLOOK_AVAILABLE = False

# Set default theme
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")


class ModernSafetyApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Excel to Email ( E2E ) - Dashboard Edition")
        self.geometry("1250x900")
        self.configure(fg_color=("#F0F2F5", "#0d1117"))

        # --- Data State ---
        self.excel_files = []  
        self.active_index = -1 
        self.active_ui_filters = [] # Strong references to prevent UI garbage collection and variable clashing
        self.email_col_vars = {} # Tracks the checkbox variables for Select All/Unselect All
        self.drag_start_index = -1 # Track starting index for drag-and-drop
        
        # --- Cache for Instant Filter Loading ---
        self.cached_df = None
        self.cached_file_path = ""
        self.cached_sheet = ""
        
        self.email_mode = tk.StringVar(value="single") 
        self.default_setup_dir = os.path.join(os.path.expanduser("~"), "Documents")
        self.current_setup_path = tk.StringVar(value=self.default_setup_dir)

        # --- Layout Grid ---
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=0) 
        self.grid_rowconfigure(1, weight=1) 
        self.grid_rowconfigure(2, weight=0) 

        # --- Top Header ---
        self.header_frame = ctk.CTkFrame(self, height=80, corner_radius=0, fg_color=("#FFFFFF", "#161b22"))
        self.header_frame.grid(row=0, column=0, sticky="ew")
        self.header_frame.grid_columnconfigure(1, weight=1)
        
        self.logo_label = ctk.CTkLabel(self.header_frame, text="FORD E2E", font=ctk.CTkFont(size=22, weight="bold", family="Helvetica"), text_color=("#0969DA", "#58a6ff"))
        self.logo_label.grid(row=0, column=0, padx=30, pady=20)

        self.nav_frame = ctk.CTkFrame(self.header_frame, fg_color="transparent")
        self.nav_frame.grid(row=0, column=1, sticky="w", padx=20)

        self.nav_btns = []
        nav_labels = ["1. File Management", "2. Sheet Selection", "3. Status Filters", "4. Email Layout"]
        for i, label in enumerate(nav_labels):
            btn = ctk.CTkButton(self.nav_frame, text=label, corner_radius=20, height=35,
                                fg_color="transparent", text_color=("gray40", "gray70"), hover_color=("#E1E4E8", "#21262d"),
                                font=ctk.CTkFont(size=13, weight="bold"),
                                command=lambda idx=i: self.select_frame_by_index(idx))
            btn.pack(side="left", padx=5)
            self.nav_btns.append(btn)

        self.right_header_frame = ctk.CTkFrame(self.header_frame, fg_color="transparent")
        self.right_header_frame.grid(row=0, column=2, sticky="e", padx=30, pady=10)
        
        self.appearance_menu = ctk.CTkOptionMenu(self.right_header_frame, values=["Dark", "Light"],
                                                 command=self.change_appearance_mode, width=120, height=28,
                                                 fg_color=("#E1E4E8", "#30363d"), button_color=("#D1D5DB", "#484f58"),
                                                 text_color=("black", "white"), font=ctk.CTkFont(size=12))
        self.appearance_menu.pack(side="top", anchor="e", pady=(0, 5))
        self.appearance_menu.set("Dark")

        self.main_progress_lbl = ctk.CTkLabel(self.right_header_frame, text="Progress: 0%", font=ctk.CTkFont(size=11), text_color=("gray40", "gray70"))
        self.main_progress_lbl.pack(side="top", anchor="e")
        self.main_progress_bar = ctk.CTkProgressBar(self.right_header_frame, width=120, height=6, progress_color=("#2DA44E", "#238636"))
        self.main_progress_bar.pack(side="top", pady=(2, 0))
        self.main_progress_bar.set(0)

        # --- Main Content Container ---
        self.content_container = ctk.CTkFrame(self, corner_radius=15, fg_color=("#FFFFFF", "#161b22"), border_width=1, border_color=("#D1D5DB", "#30363d"))
        self.content_container.grid(row=1, column=0, sticky="nsew", padx=30, pady=20)
        self.content_container.grid_columnconfigure(0, weight=1)
        self.content_container.grid_rowconfigure(0, weight=1)

        self.frames = [
            ctk.CTkFrame(self.content_container, corner_radius=15, fg_color="transparent"),
            ctk.CTkFrame(self.content_container, corner_radius=15, fg_color="transparent"),
            ctk.CTkFrame(self.content_container, corner_radius=15, fg_color="transparent"),
            ctk.CTkFrame(self.content_container, corner_radius=15, fg_color="transparent")
        ]
        
        self.setup_file_frame()
        self.setup_sheet_frame()
        self.setup_filter_frame()
        self.setup_email_frame()
        
        # --- Footer ---
        footer_text = 'Developed by: “Safety Team”  |  Version: “E2E_4_2_CascadingFilters”  |  Contact: Praveen Reddy (mpravee5)'
        self.footer_lbl = ctk.CTkLabel(self, text=footer_text, font=ctk.CTkFont(size=11), text_color=("#57606a", "#8b949e"))
        self.footer_lbl.grid(row=2, column=0, pady=(0, 10))

        self.select_frame_by_index(0)

    # --- Appearance Control ---
    def change_appearance_mode(self, new_mode: str):
        ctk.set_appearance_mode(new_mode)

    # --- UI Navigation & Logic ---

    def select_frame_by_index(self, index):
        # Automatically select the first file instead of prompting if files are loaded
        if index > 0 and self.active_index == -1:
            if self.excel_files:
                self.active_index = 0
            else:
                messagebox.showwarning("Selection Required", "Please select an Excel file from the list in Step 1 first.")
                return

        if index == 1 and self.active_index != -1:
            file_name = os.path.basename(self.excel_files[self.active_index]["path"])
            self.conf_file_lbl.configure(text=f"Configuring: {file_name}")
        
        if index == 2 and self.active_index != -1:
            self.refresh_filter_ui()
            
        if index == 3 and self.active_index != -1:
            self.refresh_email_list()

        for i, frame in enumerate(self.frames):
            if i == index: 
                frame.grid(row=0, column=0, sticky="nsew", padx=20, pady=20)
            else: 
                frame.grid_forget()
        
        for i, btn in enumerate(self.nav_btns):
            if i == index:
                btn.configure(fg_color=("#0969DA", "#1f6feb"), text_color="white") 
            else:
                btn.configure(fg_color="transparent", text_color=("gray40", "gray70"))
        
        progress_values = [0.25, 0.50, 0.75, 1.0]
        val = progress_values[index]
        self.main_progress_bar.set(val)
        self.main_progress_lbl.configure(text=f"Progress: {int(val*100)}%")

    # --- Step 1: File Management ---
    
    def setup_file_frame(self):
        f = self.frames[0]
        f.grid_columnconfigure(0, weight=1)
        f.grid_rowconfigure(1, weight=1)
        
        header = ctk.CTkFrame(f, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 20))
        ctk.CTkLabel(header, text="Workspace Setup", font=ctk.CTkFont(size=26, weight="bold")).pack(side="left")
        
        ctk.CTkButton(header, text="Clear All", command=self.clear_all_files, fg_color=("#CF222E", "#da3633"), hover_color=("#A41E26", "#b32d2a"), text_color="white", width=100).pack(side="right", padx=5)
        ctk.CTkButton(header, text="+ Add Excel File", command=self.add_excel, fg_color=("#2DA44E", "#238636"), hover_color=("#2C974B", "#2ea043"), text_color="white", width=140).pack(side="right", padx=5)

        self.file_list_frame = ctk.CTkScrollableFrame(f, corner_radius=10, fg_color=("#F0F2F5", "#0d1117"), border_width=1, border_color=("#D1D5DB", "#30363d"))
        self.file_list_frame.grid(row=1, column=0, sticky="nsew", pady=10)

        setup_box = ctk.CTkFrame(f, corner_radius=10, fg_color=("#F6F8FA", "#21262d"), border_width=1, border_color=("#D1D5DB", "#30363d"))
        setup_box.grid(row=2, column=0, sticky="ew", pady=(20, 0))
        setup_box.grid_columnconfigure(1, weight=1)
        
        ctk.CTkLabel(setup_box, text="Setup Directory:", font=ctk.CTkFont(weight="bold")).grid(row=0, column=0, padx=20, pady=20)
        ctk.CTkEntry(setup_box, textvariable=self.current_setup_path, corner_radius=5, fg_color=("#FFFFFF", "#0d1117"), border_color=("#D1D5DB", "#30363d")).grid(row=0, column=1, sticky="ew", padx=(0, 20), pady=20)
        
        btn_box = ctk.CTkFrame(setup_box, fg_color="transparent")
        btn_box.grid(row=0, column=2, padx=20, pady=20)
        ctk.CTkButton(btn_box, text="Load Setup", command=self.retrieve_setup, fg_color=("#E1E4E8", "#30363d"), hover_color=("#D1D5DB", "#8b949e"), text_color=("black", "white")).pack(side="left", padx=5)
        ctk.CTkButton(btn_box, text="Save Setup", command=self.save_setup, fg_color=("#0969DA", "#1f6feb"), hover_color=("#0550AE", "#388bfd"), text_color="white").pack(side="left", padx=5)

    def add_excel(self):
        paths = filedialog.askopenfilenames(filetypes=[('Excel Files', '*.xlsx')])
        for path in paths:
            file_data = {
                "path": os.path.abspath(path),
                "sheet": None,
                "header_row": 1,
                "filters": [], 
                "columns": {},
                "headers": []
            }
            self.excel_files.append(file_data)
        self.refresh_file_list_ui()

    def refresh_file_list_ui(self):
        for child in self.file_list_frame.winfo_children():
            child.destroy()
        
        if not self.excel_files:
            ctk.CTkLabel(self.file_list_frame, text="No Excel files added yet. Click '+ Add Excel File' to begin.", text_color=("gray50", "gray50")).pack(pady=40)
            return

        for i, file in enumerate(self.excel_files):
            row = ctk.CTkFrame(self.file_list_frame, fg_color=("#FFFFFF", "#161b22"), corner_radius=8, cursor="fleur")
            row.pack(fill="x", pady=5, padx=10)
            
            # Rearrange Frame (Drag Handle & Buttons)
            move_frame = ctk.CTkFrame(row, fg_color="transparent")
            move_frame.pack(side="left", padx=(10, 5))
            
            drag_handle = ctk.CTkLabel(row, text="☰", font=ctk.CTkFont(size=18), text_color=("gray50", "gray50"), cursor="fleur")
            drag_handle.pack(side="left", padx=(10, 5))
            
            btn_up = ctk.CTkButton(move_frame, text="▲", width=24, height=24, 
                                   fg_color=("#E1E4E8", "#30363d"), hover_color=("#D1D5DB", "#8b949e"), 
                                   text_color=("black", "white"), font=ctk.CTkFont(size=10),
                                   command=lambda idx=i: self.move_file_up(idx))
            btn_up.pack(side="top", pady=1)
            if i == 0:
                btn_up.configure(state="disabled", fg_color="transparent")
                
            btn_down = ctk.CTkButton(move_frame, text="▼", width=24, height=24, 
                                     fg_color=("#E1E4E8", "#30363d"), hover_color=("#D1D5DB", "#8b949e"), 
                                     text_color=("black", "white"), font=ctk.CTkFont(size=10),
                                     command=lambda idx=i: self.move_file_down(idx))
            btn_down.pack(side="top", pady=1)
            if i == len(self.excel_files) - 1:
                btn_down.configure(state="disabled", fg_color="transparent")

            # Verify if file path exists
            file_exists = os.path.exists(file["path"])
            
            if not file_exists:
                color = ("#CF222E", "#da3633") # Red for missing
            elif file["sheet"]:
                color = ("#1A7F37", "#3fb950") # Green for fully configured
            else:
                color = ("#BF8700", "#d29922") # Orange for loaded but needs sheet selection

            status_dot = ctk.CTkLabel(row, text="●", text_color=color, font=ctk.CTkFont(size=20))
            status_dot.pack(side="left", padx=10, pady=10)

            name = os.path.basename(file["path"])
            name_lbl = ctk.CTkLabel(row, text=name, width=280, anchor="w", font=ctk.CTkFont(weight="bold"))
            name_lbl.pack(side="left", padx=5)
            
            if not file_exists:
                missing_lbl = ctk.CTkLabel(row, text="⚠️ Missing File", text_color=("#CF222E", "#da3633"), font=ctk.CTkFont(size=11, weight="bold"))
                missing_lbl.pack(side="left", padx=5)
            
            # Action buttons on the right side
            ctk.CTkButton(row, text="Remove", width=70, fg_color="transparent", text_color=("#CF222E", "#da3633"), hover_color=("#FFEBE9", "#30363d"),
                          command=lambda idx=i: self.remove_file(idx)).pack(side="right", padx=10)
            
            ctk.CTkButton(row, text="Relocate", width=80, fg_color=("#E1E4E8", "#30363d"), hover_color=("#D1D5DB", "#8b949e"), text_color=("black", "white"),
                          command=lambda idx=i: self.relocate_file(idx)).pack(side="right", padx=5)
            
            is_active = (i == self.active_index)
            btn_fg = ("#0969DA", "#1f6feb") if is_active else ("#E1E4E8", "#30363d")
            btn_text = "white" if is_active else ("black", "white")
            
            config_btn = ctk.CTkButton(row, text="Select & Configure", width=140, 
                          fg_color=btn_fg, text_color=btn_text,
                          command=lambda idx=i: self.select_file_for_config(idx))
            config_btn.pack(side="right", padx=5)
            
            if not file_exists:
                config_btn.configure(state="disabled")

            # Bind Drag & Drop mouse events
            for widget in [row, drag_handle, name_lbl]:
                widget.bind("<Button-1>", lambda e, idx=i: self.on_drag_start(e, idx))
                widget.bind("<B1-Motion>", lambda e, idx=i: self.on_drag_motion(e, idx))
                widget.bind("<ButtonRelease-1>", lambda e, idx=i: self.on_drag_release(e, idx))

    # --- Drag and Drop Rearranging Logic ---

    def on_drag_start(self, event, index):
        self.drag_start_index = index
        children = self.file_list_frame.winfo_children()
        if index < len(children):
            # Highlight dragged row in Blue
            children[index].configure(border_width=2, border_color=("#0969DA", "#1f6feb"))

    def on_drag_motion(self, event, index):
        if self.drag_start_index == -1:
            return
        children = self.file_list_frame.winfo_children()
        for i, child in enumerate(children):
            if not isinstance(child, ctk.CTkFrame):
                continue
            if i == self.drag_start_index:
                child.configure(border_width=2, border_color=("#0969DA", "#1f6feb"))
                continue
            
            # Determine absolute screen boundaries
            ry = child.winfo_rooty()
            rh = child.winfo_height()
            if ry <= event.y_root <= (ry + rh):
                # Highlight potential drop target in Green
                child.configure(border_width=2, border_color=("#2DA44E", "#238636"))
            else:
                child.configure(border_width=0)

    def on_drag_release(self, event, index):
        if self.drag_start_index == -1:
            return
        children = self.file_list_frame.winfo_children()
        target_index = -1
        for i, child in enumerate(children):
            if not isinstance(child, ctk.CTkFrame):
                continue
            ry = child.winfo_rooty()
            rh = child.winfo_height()
            if ry <= event.y_root <= (ry + rh):
                target_index = i
                break
        
        if target_index != -1 and target_index != self.drag_start_index:
            # Reorder array elements
            item = self.excel_files.pop(self.drag_start_index)
            self.excel_files.insert(target_index, item)
            
            # Adjust active configurations index
            if self.active_index == self.drag_start_index:
                self.active_index = target_index
            elif self.drag_start_index < self.active_index <= target_index:
                self.active_index -= 1
            elif target_index <= self.active_index < self.drag_start_index:
                self.active_index += 1
        
        self.drag_start_index = -1
        self.refresh_file_list_ui()

    def select_file_for_config(self, index):
        self.active_index = index
        file = self.excel_files[index]
        
        try:
            sheets = pd.ExcelFile(file["path"]).sheet_names
            self.sheet_option.configure(values=sheets)
            if file["sheet"]:
                self.sheet_option.set(file["sheet"])
            else:
                self.sheet_option.set(sheets[0])
            
            self.header_row_entry.delete(0, tk.END)
            self.header_row_entry.insert(0, str(file["header_row"]))
            
            self.refresh_file_list_ui()
            self.select_frame_by_index(1)
        except Exception as e:
            messagebox.showerror("Error", f"Could not read Excel file: {e}")

    def remove_file(self, index):
        self.excel_files.pop(index)
        if self.active_index == index: 
            self.active_index = -1
        elif self.active_index > index:
            self.active_index -= 1
        self.refresh_file_list_ui()

    def clear_all_files(self):
        self.excel_files = []
        self.active_index = -1
        self.refresh_file_list_ui()

    # --- Rearrange Buttons (Fallback) & Relocate Logic ---
    
    def move_file_up(self, index):
        if index > 0:
            self.excel_files[index], self.excel_files[index - 1] = self.excel_files[index - 1], self.excel_files[index]
            if self.active_index == index:
                self.active_index = index - 1
            elif self.active_index == index - 1:
                self.active_index = index
            self.refresh_file_list_ui()

    def move_file_down(self, index):
        if index < len(self.excel_files) - 1:
            self.excel_files[index], self.excel_files[index + 1] = self.excel_files[index + 1], self.excel_files[index]
            if self.active_index == index:
                self.active_index = index + 1
            elif self.active_index == index + 1:
                self.active_index = index
            self.refresh_file_list_ui()

    def relocate_file(self, index):
        file = self.excel_files[index]
        old_path = file["path"]
        initial_dir = os.path.dirname(old_path) if os.path.exists(os.path.dirname(old_path)) else None
        
        new_path = filedialog.askopenfilename(
            title=f"Relocate {os.path.basename(old_path)}",
            initialdir=initial_dir,
            filetypes=[('Excel Files', '*.xlsx')]
        )
        if new_path:
            file["path"] = os.path.abspath(new_path)
            # Re-read headers if a sheet was previously selected
            if file["sheet"]:
                try:
                    df = pd.read_excel(file["path"], sheet_name=file["sheet"], header=file["header_row"]-1)
                    file["headers"] = [str(c) for c in df.columns]
                    new_cols = {}
                    for h in file["headers"]:
                        new_cols[h] = file["columns"].get(h, True)
                    file["columns"] = new_cols
                except Exception as e:
                    # If sheet doesn't exist in the relocated file, reset configuration
                    file["sheet"] = None
                    file["headers"] = []
                    file["columns"] = {}
                    messagebox.showwarning("Warning", f"The relocated file does not contain the sheet '{file['sheet']}'. Configuration reset.")
            
            self.refresh_file_list_ui()

    # --- Step 2: Sheet Selection ---
    
    def setup_sheet_frame(self):
        f = self.frames[1]
        f.grid_columnconfigure(0, weight=1)
        
        card = ctk.CTkFrame(f, fg_color=("#F6F8FA", "#21262d"), corner_radius=15, width=600, border_width=1, border_color=("#D1D5DB", "#30363d"))
        card.grid(row=0, column=0, pady=100)
        
        ctk.CTkLabel(card, text="Data Source Configuration", font=ctk.CTkFont(size=24, weight="bold")).pack(pady=(30, 10))
        
        self.conf_file_lbl = ctk.CTkLabel(card, text="No file selected", text_color=("#0969DA", "#58a6ff"), font=ctk.CTkFont(size=14))
        self.conf_file_lbl.pack(pady=(0, 30))

        ctk.CTkLabel(card, text="Select Excel Sheet:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=60)
        self.sheet_option = ctk.CTkOptionMenu(card, values=["..."], width=480, height=40, fg_color=("#E1E4E8", "#30363d"), button_color=("#D1D5DB", "#484f58"), text_color=("black", "white"))
        self.sheet_option.pack(pady=(5, 20), padx=60)
        
        ctk.CTkLabel(card, text="Header Row Number:", font=ctk.CTkFont(weight="bold")).pack(anchor="w", padx=60)
        self.header_row_entry = ctk.CTkEntry(card, width=480, height=40, fg_color=("#FFFFFF", "#0d1117"), border_color=("#D1D5DB", "#30363d"))
        self.header_row_entry.pack(pady=(5, 30), padx=60)

        ctk.CTkButton(card, text="Save & Load Headers", command=self.confirm_sheet, height=45, width=480, fg_color=("#2DA44E", "#238636"), hover_color=("#2C974B", "#2ea043"), text_color="white", font=ctk.CTkFont(weight="bold")).pack(pady=(0, 40), padx=60)

    def confirm_sheet(self):
        idx = self.active_index
        file = self.excel_files[idx]
        file["sheet"] = self.sheet_option.get()
        file["header_row"] = int(self.header_row_entry.get())
        
        try:
            df = pd.read_excel(file["path"], sheet_name=file["sheet"], header=file["header_row"] - 1)
            
            # Cache the dataframe so filters load instantly
            self.cached_df = df.copy()
            self.cached_file_path = file["path"]
            self.cached_sheet = file["sheet"]
            
            file["headers"] = [str(c) for c in df.columns]
            
            if not file["columns"]:
                file["columns"] = {h: True for h in file["headers"]}
            else:
                new_cols = {}
                for h in file["headers"]:
                    new_cols[h] = file["columns"].get(h, True)
                file["columns"] = new_cols
            
            self.refresh_filter_ui()
            self.select_frame_by_index(2)
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load headers: {e}")

    # --- Step 3: Filters ---
    
    def setup_filter_frame(self):
        f = self.frames[2]
        f.grid_columnconfigure(0, weight=1)
        f.grid_rowconfigure(1, weight=1)
        
        header = ctk.CTkFrame(f, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ctk.CTkLabel(header, text="Status Filters", font=ctk.CTkFont(size=24, weight="bold")).pack(side="left")
        ctk.CTkButton(header, text="+ Add Filter", fg_color=("#2DA44E", "#238636"), hover_color=("#2C974B", "#2ea043"), text_color="white", command=self.add_filter_card).pack(side="right")
        
        self.filter_scroll = ctk.CTkScrollableFrame(f, corner_radius=10, fg_color=("#F0F2F5", "#0d1117"), border_width=1, border_color=("#D1D5DB", "#30363d"))
        self.filter_scroll.grid(row=1, column=0, sticky="nsew")

    def refresh_filter_ui(self):
        if self.active_index == -1: return
        file = self.excel_files[self.active_index]
        
        self.active_ui_filters = [] # Clear references to prevent variable clashing
        
        for child in self.filter_scroll.winfo_children(): 
            child.destroy()
            
        if not file["filters"]:
            ctk.CTkLabel(self.filter_scroll, text="No filters applied. Click '+ Add Filter' to create one.", text_color=("gray50", "gray50")).pack(pady=40)
            
        for f_data in file["filters"]:
            self.add_filter_card(f_data)

    def add_filter_card(self, f_data=None):
        file = self.excel_files[self.active_index]
        
        for child in self.filter_scroll.winfo_children():
            if isinstance(child, ctk.CTkLabel): child.destroy()

        if f_data is None:
            f_data = {"column": "", "selected_values": [], "last_loaded_column": ""}
            file["filters"].append(f_data)
        elif "last_loaded_column" not in f_data:
            f_data["last_loaded_column"] = f_data.get("column", "")

        card = ctk.CTkFrame(self.filter_scroll, fg_color=("#FFFFFF", "#21262d"), corner_radius=10, border_width=1, border_color=("#D1D5DB", "#30363d"))
        card.pack(fill="x", pady=10, padx=10)
        
        # Explicitly pass 'master=card' to isolate variables and fix alignment bugs
        ui_obj = {
            "card": card, 
            "data_ref": f_data,
            "col_var": tk.StringVar(master=card, value=f_data.get("column", "")),
            "check_vars": {},
            "val_scroll": None
        }
        self.active_ui_filters.append(ui_obj)

        col_frame = ctk.CTkFrame(card, fg_color="transparent")
        col_frame.pack(fill="x", padx=15, pady=(15, 5))
        ctk.CTkLabel(col_frame, text="Target Column:", font=ctk.CTkFont(weight="bold")).pack(side="left", padx=(0, 10))
        
        h_scroll = ctk.CTkScrollableFrame(col_frame, orientation="horizontal", height=45, fg_color=("#F6F8FA", "#0d1117"), corner_radius=5)
        h_scroll.pack(side="left", fill="x", expand=True)
        
        # Radio buttons auto-load values instantly when clicked
        for h in file["headers"]:
            ctk.CTkRadioButton(
                h_scroll, 
                text=h, 
                variable=ui_obj["col_var"], 
                value=h,
                command=lambda ui=ui_obj: self.load_filter_values(ui)
            ).pack(side="left", padx=10, pady=5)
        
        ui_obj["val_scroll"] = ctk.CTkScrollableFrame(card, height=120, fg_color=("#F6F8FA", "#0d1117"), corner_radius=5)
        ui_obj["val_scroll"].pack(fill="x", padx=15, pady=5)
        
        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.pack(fill="x", padx=15, pady=(5, 15))
        
        ctk.CTkButton(btn_row, text="Refresh Values", width=120, fg_color=("#E1E4E8", "#30363d"), hover_color=("#D1D5DB", "#8b949e"), text_color=("black", "white"), command=lambda ui=ui_obj: self.load_filter_values(ui)).pack(side="left")
        ctk.CTkButton(btn_row, text="Save Filter", width=100, fg_color=("#0969DA", "#1f6feb"), hover_color=("#0550AE", "#388bfd"), text_color="white", command=lambda ui=ui_obj: self.confirm_filter(ui)).pack(side="left", padx=10)
        ctk.CTkButton(btn_row, text="Delete", width=80, fg_color="transparent", text_color=("#CF222E", "#da3633"), hover_color=("#FFEBE9", "#30363d"), command=lambda ui=ui_obj: self.delete_filter(ui)).pack(side="right")

        if f_data.get("column"): 
            self.load_filter_values(ui_obj)

    def load_filter_values(self, ui_obj):
        file = self.excel_files[self.active_index]
        col = ui_obj["col_var"].get()
        if not col: return
        
        ui_obj["data_ref"]["column"] = col
        
        # If the user changed the target column, clear the old selections to prevent data mismatch
        if ui_obj["data_ref"].get("last_loaded_column") != col:
            ui_obj["data_ref"]["selected_values"] = []
            ui_obj["data_ref"]["last_loaded_column"] = col
        
        # Use cached dataframe for instant loading
        if self.cached_df is not None and self.cached_file_path == file["path"] and self.cached_sheet == file["sheet"]:
            df = self.cached_df.copy()
        else:
            try:
                df = pd.read_excel(file["path"], sheet_name=file["sheet"], header=file["header_row"]-1)
                self.cached_df = df.copy()
                self.cached_file_path = file["path"]
                self.cached_sheet = file["sheet"]
            except Exception as e:
                print(f"Error reading Excel for filters: {e}")
                return

        df.columns = [str(c) for c in df.columns]

        # --- CASCADING "SUB FILTER" LOGIC ---
        # Apply all OTHER active filters to the dataframe before extracting values for THIS filter
        for other_ui in self.active_ui_filters:
            if other_ui is ui_obj:
                continue 
            
            other_col = other_ui["col_var"].get()
            other_vals = [val for val, var in other_ui["check_vars"].items() if var.get()]
            
            if other_col and other_vals and other_col in df.columns:
                df = df[df[other_col].astype(str).isin([str(v) for v in other_vals])]
        # ------------------------------------

        if col in df.columns:
            vals = sorted(df[col].dropna().unique().astype(str))
        else:
            vals = []
        
        for child in ui_obj["val_scroll"].winfo_children(): 
            child.destroy()
            
        ui_obj["check_vars"] = {}
        
        # Auto-save function triggered whenever a checkbox is clicked
        def on_check(ui=ui_obj):
            ui["data_ref"]["selected_values"] = [val for val, var in ui["check_vars"].items() if var.get()]
            
        for v in vals:
            is_checked = v in ui_obj["data_ref"].get("selected_values", [])
            # Explicit master assignment prevents Tkinter variables from overlapping
            var = tk.BooleanVar(master=ui_obj["val_scroll"], value=is_checked)
            ctk.CTkCheckBox(ui_obj["val_scroll"], text=v, variable=var, command=on_check).pack(anchor="w", pady=2, padx=5)
            ui_obj["check_vars"][v] = var

    def confirm_filter(self, ui_obj):
        ui_obj["data_ref"]["column"] = ui_obj["col_var"].get()
        ui_obj["data_ref"]["selected_values"] = [val for val, var in ui_obj["check_vars"].items() if var.get()]
        messagebox.showinfo("Saved", "Filter logic saved successfully.")

    def delete_filter(self, ui_obj):
        file = self.excel_files[self.active_index]
        if ui_obj["data_ref"] in file["filters"]:
            file["filters"].remove(ui_obj["data_ref"])
        if ui_obj in self.active_ui_filters:
            self.active_ui_filters.remove(ui_obj)
        ui_obj["card"].destroy()
        if not file["filters"]:
            self.refresh_filter_ui() 

    # --- Step 4: Email Layout & Drafting ---
    
    def setup_email_frame(self):
        f = self.frames[3]
        f.grid_columnconfigure(0, weight=1)
        f.grid_rowconfigure(1, weight=1)
        
        header = ctk.CTkFrame(f, fg_color="transparent")
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ctk.CTkLabel(header, text="Email Configuration", font=ctk.CTkFont(size=24, weight="bold")).pack(side="left")

        layout_card = ctk.CTkFrame(f, fg_color=("#F6F8FA", "#21262d"), corner_radius=10, border_width=1, border_color=("#D1D5DB", "#30363d"))
        layout_card.grid(row=1, column=0, sticky="nsew")
        layout_card.grid_columnconfigure(0, weight=1)
        layout_card.grid_rowconfigure(1, weight=1)
        
        mode_frame = ctk.CTkFrame(layout_card, fg_color=("#FFFFFF", "#0d1117"), corner_radius=8, border_width=1, border_color=("#D1D5DB", "#30363d"))
        mode_frame.grid(row=0, column=0, sticky="ew", padx=20, pady=20)
        ctk.CTkLabel(mode_frame, text="Drafting Mode:", font=ctk.CTkFont(weight="bold")).pack(side="left", padx=20, pady=15)
        ctk.CTkRadioButton(mode_frame, text="Consolidated (Single Email)", variable=self.email_mode, value="single").pack(side="left", padx=15)
        ctk.CTkRadioButton(mode_frame, text="Separate (Individual Emails)", variable=self.email_mode, value="individual").pack(side="left", padx=15)

        col_frame = ctk.CTkFrame(layout_card, fg_color="transparent")
        col_frame.grid(row=1, column=0, sticky="nsew", padx=20, pady=(0, 20))
        
        # Header for Column Selection with Buttons
        col_header_row = ctk.CTkFrame(col_frame, fg_color="transparent")
        col_header_row.pack(fill="x", pady=(0, 5))
        
        ctk.CTkLabel(col_header_row, text="Select Columns to Include (Active File):", font=ctk.CTkFont(weight="bold")).pack(side="left")
        
        # "Select All" and "Unselect All" Buttons
        ctk.CTkButton(col_header_row, text="Unselect All", width=100, height=24, 
                      fg_color=("#E1E4E8", "#30363d"), text_color=("black", "white"), 
                      command=self.unselect_all_columns).pack(side="right", padx=5)
        
        ctk.CTkButton(col_header_row, text="Select All", width=100, height=24, 
                      fg_color=("#0969DA", "#1f6feb"), text_color="white", 
                      command=self.select_all_columns).pack(side="right", padx=5)

        self.email_col_scroll = ctk.CTkScrollableFrame(col_frame, fg_color=("#FFFFFF", "#0d1117"), corner_radius=8, border_width=1, border_color=("#D1D5DB", "#30363d"))
        self.email_col_scroll.pack(fill="both", expand=True)
        
        action_frame = ctk.CTkFrame(f, fg_color="transparent")
        action_frame.grid(row=2, column=0, sticky="ew", pady=(20, 0))
        ctk.CTkButton(action_frame, text="GENERATE OUTLOOK DRAFTS", height=55, fg_color=("#2DA44E", "#238636"), hover_color=("#2C974B", "#2ea043"), text_color="white", font=ctk.CTkFont(size=16, weight="bold"), command=self.run_drafting).pack(fill="x")
        
        self.p_bar = ctk.CTkProgressBar(action_frame, height=8, progress_color=("#0969DA", "#1f6feb"))
        self.p_bar.pack(fill="x", pady=(10, 0))
        self.p_bar.set(0)

    def refresh_email_list(self):
        for child in self.email_col_scroll.winfo_children(): 
            child.destroy()
        
        if self.active_index == -1: return
        
        file = self.excel_files[self.active_index]
        self.email_col_vars = {} # Clear and rebuild variable dictionary

        for h in file["headers"]:
            is_checked = file["columns"].get(h, True)
            var = tk.BooleanVar(value=is_checked)
            self.email_col_vars[h] = var # Store reference

            cb = ctk.CTkCheckBox(self.email_col_scroll, text=h, variable=var, 
                                 command=lambda h=h, v=var: file["columns"].update({h: v.get()}))
            cb.pack(anchor="w", padx=20, pady=5)

    def select_all_columns(self):
        if self.active_index == -1: return
        file = self.excel_files[self.active_index]
        for h, var in self.email_col_vars.items():
            var.set(True)
            file["columns"][h] = True

    def unselect_all_columns(self):
        if self.active_index == -1: return
        file = self.excel_files[self.active_index]
        for h, var in self.email_col_vars.items():
            var.set(False)
            file["columns"][h] = False

    def run_drafting(self):
        ready_files = [f for f in self.excel_files if f["sheet"] is not None and os.path.exists(f["path"])]
        if not ready_files: 
            messagebox.showwarning("Warning", "No files have been fully configured and found on disk yet.")
            return

        # --- PRE-PROCESS OPEN FILE CHECK ---
        open_workbooks_to_close = []
        excel_app_active = None
        if OUTLOOK_AVAILABLE:
            try:
                # Attempt to bind to a running instance of Excel
                excel_app_active = win32.GetActiveObject("Excel.Application")
            except Exception:
                pass

        if excel_app_active:
            try:
                for w_idx in range(1, excel_app_active.Workbooks.Count + 1):
                    wb = excel_app_active.Workbooks(w_idx)
                    wb_name = wb.Name.lower()
                    wb_path = wb.FullName.lower()
                    
                    for f_data in ready_files:
                        f_path = f_data["path"].lower()
                        f_name = os.path.basename(f_data["path"]).lower()
                        
                        # Match by full path or name-only
                        if wb_path == f_path or wb_name == f_name:
                            open_workbooks_to_close.append(wb)
                            break
            except Exception as check_err:
                print(f"Error scanning open workbooks: {check_err}")

        if open_workbooks_to_close:
            file_names = "\n".join([f"• {wb.Name}" for wb in open_workbooks_to_close])
            confirm = messagebox.askyesno(
                "Open Excel Files Detected",
                f"The following Excel files (or files with matching names) are currently open in Excel:\n\n{file_names}\n\n"
                "Would you like to close these specific files automatically before starting the process?\n"
                "(Click 'Yes' to close them and proceed, or 'No' to cancel the process so you can save manually.)"
            )
            if not confirm:
                return # User cancelled, exit process safely
            
            # Close files and save any pending changes
            for wb in open_workbooks_to_close:
                try:
                    wb.Close(SaveChanges=True)
                except Exception as close_err:
                    print(f"Failed to close {wb.Name}: {close_err}")
        # ------------------------------------
        
        excel_app = None
        failed_files = [] # Track files that fail during processing
        drafts_created = 0 # Track successful drafts
        
        try:
            # Use DispatchEx to ensure a separate, clean instance of Excel is created in the background
            excel_app = win32.DispatchEx('Excel.Application')
                
            excel_app.DisplayAlerts = False       
            excel_app.EnableEvents = False        
            excel_app.AutomationSecurity = 3 # Force disable macros for security and speed      
            excel_app.Visible = False # Do not display Excel files during execution
            excel_app.ScreenUpdating = False # Disable screen updating to run completely in the background

            outlook_app = None
            if OUTLOOK_AVAILABLE:
                try:
                    outlook_app = win32.Dispatch('Outlook.Application')
                except Exception as outlook_err:
                    # Capture and display error message if unable to start Outlook
                    messagebox.showwarning("Outlook Error", 
                        f"Unable to connect to Outlook. Drafting will fall back to Clipboard mode.\n\n"
                        f"Details: {outlook_err}")
            
            word_editor = None
            if self.email_mode.get() == "single" and outlook_app:
                try:
                    mail_item = outlook_app.CreateItem(0)
                    mail_item.Subject = f"Consolidated Safety Report - {datetime.now().strftime('%d-%b-%Y')}"
                    mail_item.Display()
                    word_editor = mail_item.GetInspector.WordEditor
                    word_editor.Range(0, 0).InsertBefore("Hello,\n\nPlease see the consolidated project status update below:\n")
                except Exception as single_draft_err:
                    messagebox.showerror("Consolidated Draft Error", 
                        f"Failed to initialize consolidated draft in Outlook:\n\n{single_draft_err}")
                    outlook_app = None # Revert to clipboard backup

            # Clear clipboard once at start of fallback copy operation
            if not outlook_app:
                try:
                    self.clipboard_clear()
                except:
                    pass

            for i, f_data in enumerate(ready_files):
                self.p_bar.set((i+1)/len(ready_files))
                self.update()
                
                file_path = f_data["path"]
                file_name = os.path.basename(file_path)
                
                wb = None
                ws = None
                
                try:
                    # Open the workbook in ReadOnly mode to prevent locking issues and prompts
                    wb = excel_app.Workbooks.Open(file_path, ReadOnly=True)
                    
                    # --- CONVERT EXCEL TABLES (LISTOBJECTS) ON ALL TABS ---
                    for sheet in wb.Sheets:
                        if sheet.ListObjects.Count > 0:
                            for tbl in list(sheet.ListObjects):
                                try:
                                    tbl.Unlist()
                                except Exception as unlist_err:
                                    print(f"Skipping table unlist on sheet '{sheet.Name}': {unlist_err}")

                        # Delete Data Validation rules on all tabs
                        try:
                            sheet.Cells.Validation.Delete()
                        except Exception as val_err:
                            print(f"Skipping validation removal for sheet '{sheet.Name}' in '{file_name}': {val_err}")

                    ws = wb.Sheets(f_data["sheet"])

                    # Safely reset any existing filters
                    try:
                        if ws.AutoFilterMode:
                            ws.AutoFilterMode = False
                    except:
                        pass

                    # --- SAFE RANGE CALCULATION ---
                    try:
                        last_row = max(ws.Cells.SpecialCells(11).Row, f_data["header_row"])
                    except:
                        last_row = ws.Cells(ws.Rows.Count, 1).End(3).Row

                    # Ensure columns align perfectly with known headers to prevent out-of-bounds indices
                    last_col = len(f_data["headers"])
                    if last_col == 0:
                        last_col = ws.Cells(f_data["header_row"], ws.Columns.Count).End(1).Column

                    data_range = ws.Range(ws.Cells(f_data["header_row"], 1), ws.Cells(last_row, last_col))

                    # Apply filters safely
                    for f in f_data["filters"]:
                        col_name = f.get("column")
                        vals = f.get("selected_values", [])
                        if col_name and vals:
                            try:
                                col_idx = f_data["headers"].index(col_name) + 1
                                if col_idx <= last_col:
                                    data_range.AutoFilter(Field=col_idx, Criteria1=tuple(map(str, vals)), Operator=7)
                            except ValueError:
                                pass 

                    # --- DETECT EMPTY/NIL FILTERED DATA (Requirement 1) ---
                    no_data_available = False
                    reason = ""

                    if last_row <= f_data["header_row"]:
                        no_data_available = True
                        reason = "No data rows exist in the worksheet."
                    else:
                        try:
                            # Isolate only data rows (excluding header)
                            data_only_range = ws.Range(ws.Cells(f_data["header_row"] + 1, 1), ws.Cells(last_row, last_col))
                            visible_data = data_only_range.SpecialCells(12)
                            if visible_data is None or visible_data.Count == 0:
                                no_data_available = True
                                reason = "No data rows matched the applied status filters."
                        except:
                            no_data_available = True
                            reason = "No data rows matched the applied status filters."

                    # Color code cell fonts with critical keywords
                    if not no_data_available:
                        error_keywords = ["error", "late", "overdue", "critical", "delayed", "failed", "blocked"]
                        try:
                            visible_cells = data_range.SpecialCells(12) 
                            for cell in visible_cells:
                                if any(keyword in str(cell.Value).lower() for keyword in error_keywords):
                                    cell.Font.Color = 255 
                        except:
                            pass 

                    # Hide unselected columns
                    for col_idx, h in enumerate(f_data["headers"], 1):
                        ws.Columns(col_idx).Hidden = not f_data["columns"].get(h, True)

                    # --- EXCLUSION COMMENT LOGIC & PROCEED (Requirement 1) ---
                    if no_data_available:
                        comment_text = f"[File Excluded: {reason}]"
                        
                        if self.email_mode.get() == "individual" and outlook_app:
                            m = outlook_app.CreateItem(0)
                            m.Subject = f"Status Update: {os.path.basename(f_data['path'])}"
                            m.Display()
                            editor = m.GetInspector.WordEditor
                            editor.Range(0, 0).InsertBefore(
                                f"Hello,\n\nPlease see the update for {os.path.basename(f_data['path'])}:\n\n"
                                f"{comment_text}\n\n"
                            )
                            drafts_created += 1
                        elif self.email_mode.get() == "single" and word_editor:
                            rng = word_editor.Range(word_editor.Characters.Count - 1)
                            rng.InsertAfter(f"\n\n--- Data from {os.path.basename(f_data['path'])} ---\n")
                            time.sleep(0.2)
                            rng = word_editor.Range(word_editor.Characters.Count - 1)
                            rng.InsertAfter(f"{comment_text}\n")
                            drafts_created += 1
                        else:
                            # Clipboard fallback mode
                            fallback_text = f"\n\n--- Data from {os.path.basename(f_data['path'])} ---\n{comment_text}\n"
                            try:
                                self.clipboard_append(fallback_text)
                            except:
                                pass
                            drafts_created += 1
                    else:
                        # Copy the visible, filtered raw cells
                        data_range.SpecialCells(12).Copy()
                        
                        if self.email_mode.get() == "individual" and outlook_app:
                            m = outlook_app.CreateItem(0)
                            m.Subject = f"Status Update: {os.path.basename(f_data['path'])}"
                            m.Display()
                            editor = m.GetInspector.WordEditor
                            editor.Range(0, 0).InsertBefore(f"Hello,\n\nPlease see the update for {os.path.basename(f_data['path'])}:\n\n")
                            time.sleep(0.5)
                            editor.Range(editor.Characters.Count - 1).Paste()
                            drafts_created += 1
                        elif self.email_mode.get() == "single" and word_editor:
                            rng = word_editor.Range(word_editor.Characters.Count - 1)
                            rng.InsertAfter(f"\n\n--- Data from {os.path.basename(f_data['path'])} ---\n")
                            time.sleep(0.5)
                            rng = word_editor.Range(word_editor.Characters.Count - 1)
                            rng.Paste()
                            drafts_created += 1
                        else:
                            drafts_created += 1 # Clipboard fallback success

                except Exception as file_err:
                    # Capture exact error message for this file
                    failed_files.append((file_name, str(file_err)))

                finally:
                    # --- REMOVE FILTERS & RESTORE EXCEL TO NORMAL VISUAL STATE (Requirement 3) ---
                    if ws is not None:
                        try:
                            # Restore hidden columns back to unhidden (normal state)
                            for col_idx in range(1, len(f_data["headers"]) + 1):
                                try:
                                    ws.Columns(col_idx).Hidden = False
                                except:
                                    pass
                            
                            # Safely show all data and turn off AutoFilter completely
                            if ws.AutoFilterMode:
                                try:
                                    ws.ShowAllData()
                                except:
                                    pass
                                ws.AutoFilterMode = False
                        except Exception as restore_err:
                            print(f"Failed to restore worksheet state: {restore_err}")

                    # Close the workbook in our private instance, discarding changes
                    if wb:
                        try:
                            wb.Close(False) # Discards validation deletion and table conversions
                        except:
                            pass

            excel_app.DisplayAlerts = True
            excel_app.EnableEvents = True
            excel_app.ScreenUpdating = True
            excel_app.AutomationSecurity = 2 
            
            # Since we are using DispatchEx, we always quit our private background process
            excel_app.Quit()
            
            # --- Final Status Reporting / Error Display ---
            if failed_files:
                err_summary = "\n".join([f"• {name}: {err}" for name, err in failed_files])
                if drafts_created > 0:
                    # Partial success warning
                    messagebox.showwarning("Partial Success", 
                        f"Drafting completed with errors.\n\n"
                        f"Successfully drafted: {drafts_created} file(s).\n\n"
                        f"Failed files:\n{err_summary}")
                else:
                    # Total failure error message
                    messagebox.showerror("Drafting Failed", 
                        f"Unable to generate any draft emails.\n\n"
                        f"Errors encountered:\n{err_summary}")
            else:
                if not outlook_app:
                    messagebox.showinfo("Action Required", "Outlook not found. Data copied to clipboard.")
                else:
                    messagebox.showinfo("Success", "Drafting completed successfully.")
            
            self.p_bar.set(0)
            
        except Exception as e:
            messagebox.showerror("Error", f"Process failed: {e}")
            self.p_bar.set(0)
            if excel_app:
                try:
                    excel_app.DisplayAlerts = True
                    excel_app.EnableEvents = True
                    excel_app.ScreenUpdating = True
                    excel_app.AutomationSecurity = 2
                    excel_app.Quit()
                except:
                    pass

    # --- Setup Persistence ---
    
    def save_setup(self):
        if not self.excel_files:
            messagebox.showwarning("Warning", "No files to save.")
            return

        save_data = []
        for f in self.excel_files:
            save_data.append({
                "path": f["path"],
                "sheet": f["sheet"],
                "header_row": f["header_row"],
                "columns": f["columns"],
                "filters": f["filters"] 
            })
        
        path = os.path.join(self.current_setup_path.get(), f"Setup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json")
        try:
            with open(path, 'w') as file_out:
                json.dump(save_data, file_out, indent=4)
            messagebox.showinfo("Saved", f"Configuration saved to:\n{path}")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save setup: {e}")

    def retrieve_setup(self):
        path = filedialog.askopenfilename(filetypes=[("JSON", "*.json")])
        if not path: return
        
        try:
            with open(path, 'r') as f:
                data = json.load(f)
            
            temp_excel_files = []
            json_dir = os.path.dirname(path)
            
            for item in data:
                file_path = item.get("path", "")
                
                # Smart relocation fallback checks:
                if not os.path.exists(file_path):
                    file_name = os.path.basename(file_path)
                    candidate_1 = os.path.join(json_dir, file_name)
                    candidate_2 = os.path.join(self.current_setup_path.get(), file_name)
                    
                    if os.path.exists(candidate_1):
                        file_path = os.path.abspath(candidate_1)
                    elif os.path.exists(candidate_2):
                        file_path = os.path.abspath(candidate_2)
                
                new_file = {
                    "path": file_path,
                    "sheet": item.get("sheet"),
                    "header_row": item.get("header_row", 1),
                    "columns": item.get("columns", {}),
                    "filters": item.get("filters", []), 
                    "headers": []
                }
                
                # Attempt to extract headers if file is found
                if os.path.exists(file_path) and new_file["sheet"]:
                    try:
                        df = pd.read_excel(file_path, sheet_name=new_file["sheet"], header=new_file["header_row"]-1)
                        new_file["headers"] = [str(c) for c in df.columns]
                    except Exception as e:
                        print(f"Error reading headers for {file_path}: {e}")
                
                temp_excel_files.append(new_file)
            
            # Automatically accept all inputs without asking the user
            self.excel_files = temp_excel_files
            
            # Setup active configurations index seamlessly to prevent blockages
            if self.excel_files:
                self.active_index = 0
            else:
                self.active_index = -1
                
            self.refresh_file_list_ui()
            
            # Show load results
            if self.excel_files:
                missing_count = sum(1 for f in self.excel_files if not os.path.exists(f["path"]))
                if missing_count > 0:
                    messagebox.showwarning("Setup Loaded", 
                        f"Setup loaded successfully, but {missing_count} file(s) could not be located.\n\n"
                        "Please use the 'Relocate' button next to the missing files to select their new paths.")
                else:
                    messagebox.showinfo("Success", "Setup loaded successfully. Directing to Email Layout.")
                
                # Directly navigate to Email Layout page
                self.select_frame_by_index(3)
            else:
                messagebox.showwarning("Notice", "Setup loaded, but no valid Excel files were found to import.")
                self.select_frame_by_index(0)
            
        except Exception as e:
            messagebox.showerror("Error", f"Failed to load setup: {e}")


if __name__ == "__main__":
    app = ModernSafetyApp()
    app.mainloop()
