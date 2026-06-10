"""
ARGUS XML to Excel Converter
============================
Interactive GUI application to convert XML defect reports to Excel format.

Features:
- Select folder containing XML files
- Preview available files
- Choose how many files to convert
- Export data to Excel with multiple sheets

Author: Pradeep Buchadi

"""

import os
import sys
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox
import threading
import re
import subprocess

# Auto-install dependencies
def install_package(package):
    try:
        __import__(package)
    except ImportError:
        print(f"Installing required package: {package}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package])

install_package("openpyxl")
install_package("customtkinter")

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import customtkinter as ctk

# Configure Modern Appearance
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("dark-blue")

class XMLToExcelConverter:
    """Main application class for XML to Excel conversion."""
    
    def __init__(self, root):
        self.root = root
        self.root.title("ARGUS Data Analyzer")
        self.root.geometry("1000x800")
        
        # Variables
        self.folder_path = tk.StringVar()
        self.xml_files = []
        self.filtered_xml_files = []
        self.days_to_convert = tk.StringVar(value="1")  # Changed to string for Entry
        self.output_file = tk.StringVar()
        
        # Create UI
        self.create_widgets()
        
    def create_widgets(self):
        """Create modern UI widgets."""
        # Main Layout - Grid configuration
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=1)
        
        # Scrollable container for the entire content
        self.main_scroll = ctk.CTkScrollableFrame(self.root, fg_color="transparent")
        self.main_scroll.grid(row=0, column=0, sticky="nsew", padx=0, pady=0)
        
        # 1. Header Section
        header_frame = ctk.CTkFrame(self.main_scroll, fg_color="transparent")
        header_frame.pack(fill="x", padx=20, pady=(20, 10))
        
        title = ctk.CTkLabel(
            header_frame, 
            text="ARGUS Data Analyzer", 
            font=("Roboto Medium", 28),
            text_color="white"
        )
        title.pack(anchor="w")
        
        subtitle = ctk.CTkLabel(
            header_frame, 
            text="Processing & Analytics Dashboard", 
            font=("Roboto", 14),
            text_color="#a0a0a0"
        )
        subtitle.pack(anchor="w")
        
        # 2. Input Section (Step 1)
        step1_frame = ctk.CTkFrame(self.main_scroll)
        step1_frame.pack(fill="x", padx=20, pady=10)
        
        ctk.CTkLabel(step1_frame, text="SOURCE DATA", font=("Roboto Medium", 12), text_color="#60a5fa").pack(anchor="w", padx=15, pady=(15, 5))
        
        input_inner = ctk.CTkFrame(step1_frame, fg_color="transparent")
        input_inner.pack(fill="x", padx=15, pady=(0, 15))
        
        self.folder_entry = ctk.CTkEntry(
            input_inner, 
            textvariable=self.folder_path, 
            placeholder_text="Select folder containing XML files...",
            height=40,
            font=("Roboto", 12)
        )
        self.folder_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        browse_btn = ctk.CTkButton(
            input_inner, 
            text="Browse Folder", 
            command=self.browse_folder,
            width=120,
            height=40,
            fg_color="#2563eb",
            hover_color="#1d4ed8"
        )
        browse_btn.pack(side="right")
        
        # File List Preview
        self.files_info_label = ctk.CTkLabel(step1_frame, text="No folder selected", text_color="#888", font=("Roboto", 12))
        self.files_info_label.pack(anchor="w", padx=15, pady=(0, 5))
        
        self.file_preview = ctk.CTkTextbox(
            step1_frame, 
            height=150, 
            text_color="#d1d5db",
            font=("Consolas", 12),
            state="disabled",
            fg_color="#18181b"  # Darker background for code/list
        )
        self.file_preview.pack(fill="x", padx=15, pady=(0, 15))

        # 3. Configuration Section (Step 2)
        step2_frame = ctk.CTkFrame(self.main_scroll)
        step2_frame.pack(fill="x", padx=20, pady=10)
        
        ctk.CTkLabel(step2_frame, text="ANALYSIS CONFIGURATION", font=("Roboto Medium", 12), text_color="#60a5fa").pack(anchor="w", padx=15, pady=(15, 5))
        
        config_inner = ctk.CTkFrame(step2_frame, fg_color="transparent")
        config_inner.pack(fill="x", padx=15, pady=(0, 15))
        
        # Date Filter
        ctk.CTkLabel(config_inner, text="Analyze data from the last:", font=("Roboto", 13)).pack(side="left")
        
        self.days_entry = ctk.CTkEntry(
            config_inner,
            textvariable=self.days_to_convert,
            width=60,
            justify="center",
            font=("Roboto Medium", 13)
        )
        self.days_entry.pack(side="left", padx=10)
        self.days_entry.bind("<KeyRelease>", self.update_filtered_files) # Auto update on type
        
        ctk.CTkLabel(config_inner, text="days", font=("Roboto", 13)).pack(side="left")
        
        self.convert_all_btn = ctk.CTkButton(
            config_inner, 
            text="Select All Data", 
            command=self.set_convert_all,
            fg_color="#4b5563",
            hover_color="#374151",
            width=100,
            height=32
        )
        self.convert_all_btn.pack(side="left", padx=20)
        
        self.filtered_info_label = ctk.CTkLabel(config_inner, text="", text_color="#fbbf24", font=("Roboto", 12))
        self.filtered_info_label.pack(side="left", padx=10)

        # 4. Output Section (Step 3)
        step3_frame = ctk.CTkFrame(self.main_scroll)
        step3_frame.pack(fill="x", padx=20, pady=10)
        
        ctk.CTkLabel(step3_frame, text="EXPORT DESTINATION", font=("Roboto Medium", 12), text_color="#60a5fa").pack(anchor="w", padx=15, pady=(15, 5))
        
        output_inner = ctk.CTkFrame(step3_frame, fg_color="transparent")
        output_inner.pack(fill="x", padx=15, pady=(0, 15))
        
        self.output_entry = ctk.CTkEntry(
            output_inner, 
            textvariable=self.output_file, 
            placeholder_text="Output Excel file path...",
            height=40
        )
        self.output_entry.pack(side="left", fill="x", expand=True, padx=(0, 10))
        
        output_btn = ctk.CTkButton(
            output_inner, 
            text="Save As...", 
            command=self.browse_output,
            width=100,
            height=40,
            fg_color="#4b5563",
            hover_color="#374151"
        )
        output_btn.pack(side="right")
        
        # 5. Action Section
        self.progress_bar = ctk.CTkProgressBar(self.main_scroll, height=15, progress_color="#10b981")
        self.progress_bar.set(0)
        self.progress_bar.pack(fill="x", padx=20, pady=(20, 5))
        
        self.progress_label = ctk.CTkLabel(self.main_scroll, text="Ready to start", text_color="#a0a0a0")
        self.progress_label.pack(padx=20, pady=(0, 10))
        
        self.convert_btn = ctk.CTkButton(
            self.main_scroll, 
            text="ROCKET LAUNCH ANALYSIS 🚀", 
            command=self.start_conversion,
            width=300,
            height=50,
            font=("Roboto Medium", 16),
            fg_color="#059669",
            hover_color="#047857",
            corner_radius=25
        )
        self.convert_btn.pack(pady=20)

    def browse_folder(self):
        """Open folder browser dialog."""
        folder = filedialog.askdirectory(title="Select folder containing XML files")
        if folder:
            self.folder_path.set(folder)
            self.scan_folder(folder)
            
    def extract_date_from_filename(self, filename):
        """Extract date from filename using regex."""
        match = re.search(r'(\d{4})[-/](\d{2})[-/](\d{2})', str(filename))
        if match:
            try:
                year, month, day = match.groups()
                return datetime(int(year), int(month), int(day))
            except ValueError:
                return None
        return None
    
    def scan_folder(self, folder):
        """Scan folder for XML files."""
        self.xml_files = []
        self.filtered_xml_files = []
        
        # Clear textbox
        self.file_preview.configure(state="normal")
        self.file_preview.delete("0.0", "end")
        
        folder_path = Path(folder)
        if folder_path.exists():
            self.xml_files = sorted(folder_path.glob("*.xml"), reverse=True)  # Most recent first
            
            if self.xml_files:
                self.files_info_label.configure(text=f"✅ Found {len(self.xml_files)} XML files", text_color="#4ade80")
                
                # Display files
                preview_text = ""
                for i, xml_file in enumerate(self.xml_files[:100]):
                    file_date = self.extract_date_from_filename(xml_file.name)
                    date_str = file_date.strftime('%Y-%m-%d') if file_date else "No Date"
                    preview_text += f"{i+1:03d} | {date_str} | {xml_file.name}\n"
                
                if len(self.xml_files) > 100:
                    preview_text += f"\n... and {len(self.xml_files) - 100} more files"
                
                self.file_preview.insert("0.0", preview_text)
                
                # Set default output
                default_output = folder_path / f"ARGUS_Analysis_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
                self.output_file.set(str(default_output))
                
                # Trigger filter
                self.update_filtered_files()
            else:
                self.files_info_label.configure(text="⚠️ No XML files found", text_color="#f87171")
                self.file_preview.insert("0.0", "No XML files found in selected directory.")
        
        self.file_preview.configure(state="disabled")

    def update_filtered_files(self, *args):
        """Update the list of files based on selected date range."""
        if not self.xml_files:
            return
        
        try:
            days = int(self.days_to_convert.get())
        except ValueError:
            return # Wait for valid input
        
        # Find dates and filter (logic same as before)
        file_dates = []
        for xml_file in self.xml_files:
            file_date = self.extract_date_from_filename(xml_file.name)
            if file_date:
                file_dates.append((xml_file, file_date))
        
        if not file_dates:
            self.filtered_info_label.configure(text="No dated files found", text_color="#f87171")
            self.filtered_xml_files = []
            return
        
        file_dates.sort(key=lambda x: x[1], reverse=True)
        most_recent_date = file_dates[0][1]
        cutoff_date = most_recent_date - timedelta(days=days - 1)
        
        self.filtered_xml_files = [x for x, d in file_dates if d >= cutoff_date]
        
        if self.filtered_xml_files:
            start_str = cutoff_date.strftime('%Y-%m-%d')
            end_str = most_recent_date.strftime('%Y-%m-%d')
            self.filtered_info_label.configure(
                text=f"📅 Analyzing {len(self.filtered_xml_files)} files ({start_str} → {end_str})",
                text_color="#fbbf24"
            )
        else:
             self.filtered_info_label.configure(text="⚠️ No files in range", text_color="#f87171")

    def set_convert_all(self):
        """Set to convert all files."""
        if not self.xml_files: return
        
        file_dates = []
        for xml_file in self.xml_files:
            d = self.extract_date_from_filename(xml_file.name)
            if d: file_dates.append(d)
        
        if file_dates:
            file_dates.sort()
            days = (file_dates[-1] - file_dates[0]).days + 1
            self.days_to_convert.set(str(max(365, days)))
            self.update_filtered_files()
        
    def browse_output(self):
        """Open save file dialog."""
        file_path = filedialog.asksaveasfilename(
            title="Save Excel file as",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")],
            initialfile=f"ARGUS_Export_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        if file_path:
            self.output_file.set(file_path)
            
    def start_conversion(self):
        """Start the conversion process in a separate thread."""
        if not self.xml_files:
            messagebox.showerror("Error", "Please select a folder containing XML files first!")
            return
        
        if not self.filtered_xml_files:
            messagebox.showerror("Error", "No files in the selected date range! Please adjust the days.")
            return
            
        if not self.output_file.get():
            messagebox.showerror("Error", "Please specify an output file location!")
            return
        
        # Disable convert button
        self.convert_btn.configure(state="disabled")
        
        # Start conversion in thread
        thread = threading.Thread(target=self.convert_files)
        thread.daemon = True
        thread.start()
        
    def convert_files(self):
        """Convert XML files to Excel."""
        try:
            # Use filtered files based on date range
            files_to_process = self.filtered_xml_files
            num_files = len(files_to_process)
            
            self.progress_bar['maximum'] = num_files
            self.progress_bar['value'] = 0
            
            # Parse XML files
            rolls_data = []
            all_defects = []
            
            for i, xml_file in enumerate(files_to_process):
                self.update_progress(i + 1, num_files, f"Parsing: {xml_file.name}")
                
                roll_data, defects = self.parse_xml_file(xml_file)
                if roll_data:
                    rolls_data.append(roll_data)
                    all_defects.extend(defects)
            
            # Create Excel workbook
            self.update_progress(num_files, num_files, "Creating Excel file...")
            self.create_excel(rolls_data, all_defects)
            
            # Done
            self.root.after(0, self.conversion_complete)
            
        except Exception as e:
            self.root.after(0, lambda: self.conversion_error(str(e)))
            
    def parse_xml_file(self, file_path):
        """Parse a single XML file and extract roll and defect information."""
        try:
            tree = ET.parse(file_path)
            root = tree.getroot()
            
            # Extract Roll Info
            roll_info = root.find('Roll_Info')
            if roll_info is None:
                return None, []
                
            # Extract stop time - try multiple possible field names
            stop_time = (
                roll_info.findtext('STOP_TIME_MINUTE', '') or
                roll_info.findtext('STOP_DURATION', '') or
                roll_info.findtext('TOTAL_STOP_TIME', '') or
                roll_info.findtext('STOP_TIME_SEC', '') or
                roll_info.findtext('STOP_TIME_MIN', '') or
                '0'
            )
            
            # Convert to float, handling various formats
            try:
                stop_time_value = float(stop_time)
            except (ValueError, TypeError):
                stop_time_value = 0
            
            roll_data = {
                'File Name': file_path.name,
                'Roll ID': roll_info.findtext('ROLL_ID', ''),
                'Brand ID': roll_info.findtext('BRAND_ID', ''),
                'Department ID': roll_info.findtext('DEPARTMENT_ID', ''),
                'Machine ID': roll_info.findtext('MACHINE_ID', ''),
                'Operator ID': roll_info.findtext('OPERATOR_ID', '').strip(),
                'Start Time': roll_info.findtext('START_TIME', ''),
                'End Time': roll_info.findtext('END_TIME', ''),
                'Fabric Name': roll_info.findtext('FABRIC_NAME', ''),
                'Roll Length (m)': float(roll_info.findtext('ROLL_LENGTH_M', '0') or 0),
                'Roll Width (mm)': float(roll_info.findtext('ROLL_WIDTH_MM', '0') or 0),
                'Defects Count': int(roll_info.findtext('DEFECTS_NUM', '0') or 0),
                'Events Count': int(roll_info.findtext('EVENTS_NUM', '0') or 0),
                'Stop Count': int(roll_info.findtext('STOP_COUNT', '0') or 0),
                'Stop Time': stop_time_value,
                'Roll Severity': float(roll_info.findtext('ROLL_SEVERITY', '0') or 0),
                'Roll Total Score': float(roll_info.findtext('ROLL_TOTAL_SCORE', '0') or 0),
                'Comment': roll_info.findtext('COMMENT', '')
            }
            
            # Calculate defects per meter
            if roll_data['Roll Length (m)'] > 0:
                roll_data['Defects per Meter'] = round(roll_data['Defects Count'] / roll_data['Roll Length (m)'], 4)
            else:
                roll_data['Defects per Meter'] = 0
            
            # Extract Defects
            defects = []
            defects_elem = root.find('Defects')
            if defects_elem is not None:
                for defect in defects_elem.findall('Defect'):
                    defect_data = {
                        'Roll ID': roll_data['Roll ID'],
                        'Defect Name': defect.findtext('TYPE_DESCRIPTION', '') or f"Type {defect.findtext('TYPE', '0')}",
                        'File Name': file_path.name,
                        'Camera Number': int(defect.findtext('CAM_NUM', '0') or 0),
                        'Type Code': int(defect.findtext('TYPE', '0') or 0),
                        'Color Code': int(defect.findtext('COLOR', '0') or 0),
                        'Y Position (m)': float(defect.findtext('Y_M', '0') or 0),
                        'X Position (mm)': float(defect.findtext('X_MM', '0') or 0),
                        'Length (mm)': float(defect.findtext('LENGTH_MM', '0') or 0),
                        'Width (mm)': float(defect.findtext('WIDTH_MM', '0') or 0),
                        'Area (mm²)': float(defect.findtext('AREA_MM2', '0') or 0),
                        'Score': float(defect.findtext('RATE_SCORES', '0') or 0),
                        'Time': defect.findtext('TIME', '')
                    }
                    defects.append(defect_data)
            
            return roll_data, defects
            
        except ET.ParseError as e:
            print(f"XML Parse Error in {file_path}: {e}")
            return None, []
        except Exception as e:
            print(f"Error processing {file_path}: {e}")
            return None, []
            
    def create_excel(self, rolls_data, defects_data):
        """Create Excel workbook with multiple sheets."""
        wb = Workbook()
        
        # Define styles
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="4A6CF7", end_color="4A6CF7", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # Sheet 1: Rolls Summary
        ws_rolls = wb.active
        ws_rolls.title = "Rolls Summary"
        
        if rolls_data:
            # Write headers
            headers = list(rolls_data[0].keys())
            for col, header in enumerate(headers, 1):
                cell = ws_rolls.cell(row=1, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
                cell.border = thin_border
            
            # Write data
            for row, roll in enumerate(rolls_data, 2):
                for col, key in enumerate(headers, 1):
                    cell = ws_rolls.cell(row=row, column=col, value=roll.get(key, ''))
                    cell.border = thin_border
                    
            # Auto-adjust column widths
            for col in range(1, len(headers) + 1):
                ws_rolls.column_dimensions[chr(64 + col) if col <= 26 else f'A{chr(64 + col - 26)}'].width = 15
                
        # Sheet 2: All Defects
        ws_defects = wb.create_sheet("Defects Detail")
        
        if defects_data:
            # Write headers
            headers = list(defects_data[0].keys())
            for col, header in enumerate(headers, 1):
                cell = ws_defects.cell(row=1, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
                cell.border = thin_border
            
            # Write data
            for row, defect in enumerate(defects_data, 2):
                for col, key in enumerate(headers, 1):
                    cell = ws_defects.cell(row=row, column=col, value=defect.get(key, ''))
                    cell.border = thin_border
                    
            # Auto-adjust column widths
            for col in range(1, len(headers) + 1):
                ws_defects.column_dimensions[chr(64 + col) if col <= 26 else f'A{chr(64 + col - 26)}'].width = 15
        
        
        # Sheet 3: Downtime Analysis (NEW)
        ws_downtime = wb.create_sheet("Downtime Analysis")
        
        # Group rolls by date
        daily_data = {}
        for r in rolls_data:
            # Extract date from start time or filename
            start_time_str = r.get('Start Time', '')
            if start_time_str:
                try:
                    # Parse date from start time (format: YYYY/MM/DD HH:MM)
                    date_part = start_time_str.split(' ')[0]
                    date_key = date_part.replace('/', '-')
                except:
                    date_key = 'Unknown'
            else:
                # Try to extract from filename
                file_date = self.extract_date_from_filename(r.get('File Name', ''))
                date_key = file_date.strftime('%Y-%m-%d') if file_date else 'Unknown'
            
            if date_key not in daily_data:
                daily_data[date_key] = {
                    'rolls': [],
                    'total_runtime_min': 0,
                    'total_stoptime_min': 0,
                    'total_stops': 0,
                    'start_times': [],
                    'end_times': []
                }
            
            # Calculate runtime for this roll
            start_time_str = r.get('Start Time', '')
            end_time_str = r.get('End Time', '')
            stop_time_min = r.get('Stop Time', 0)
            
            runtime_min = 0
            if start_time_str and end_time_str:
                try:
                    start_dt = datetime.strptime(start_time_str, '%Y/%m/%d %H:%M')
                    end_dt = datetime.strptime(end_time_str, '%Y/%m/%d %H:%M')
                    total_time_min = (end_dt - start_dt).total_seconds() / 60
                    runtime_min = total_time_min - stop_time_min
                except:
                    runtime_min = 0
            
            daily_data[date_key]['rolls'].append({
                'Roll ID': r.get('Roll ID', ''),
                'Machine': r.get('Machine ID', ''),
                'Start': start_time_str,
                'End': end_time_str,
                'Stop Time (min)': stop_time_min,
                'Stop Count': r.get('Stop Count', 0)
            })
            daily_data[date_key]['total_runtime_min'] += runtime_min
            daily_data[date_key]['total_stoptime_min'] += stop_time_min
            daily_data[date_key]['total_stops'] += r.get('Stop Count', 0)
            if start_time_str:
                daily_data[date_key]['start_times'].append(start_time_str)
            if end_time_str:
                daily_data[date_key]['end_times'].append(end_time_str)
        
        # Write header
        downtime_headers = ['Date', 'Total Runtime (min)', 'Total Downtime (min)', 'Total Stops', 
                           'Uptime %', 'Downtime %', 'First Start', 'Last End', 'Rolls Count']
        for col, header in enumerate(downtime_headers, 1):
            cell = ws_downtime.cell(row=1, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
        
        # Write daily summary data
        row_idx = 2
        for date_key in sorted(daily_data.keys(), reverse=True):  # Most recent first
            data = daily_data[date_key]
            total_time = data['total_runtime_min'] + data['total_stoptime_min']
            uptime_pct = (data['total_runtime_min'] / total_time * 100) if total_time > 0 else 0
            downtime_pct = (data['total_stoptime_min'] / total_time * 100) if total_time > 0 else 0
            
            first_start = min(data['start_times']) if data['start_times'] else 'N/A'
            last_end = max(data['end_times']) if data['end_times'] else 'N/A'
            
            row_data = [
                date_key,
                round(data['total_runtime_min'], 2),
                round(data['total_stoptime_min'], 2),
                data['total_stops'],
                round(uptime_pct, 2),
                round(downtime_pct, 2),
                first_start,
                last_end,
                len(data['rolls'])
            ]
            
            for col, value in enumerate(row_data, 1):
                cell = ws_downtime.cell(row=row_idx, column=col, value=value)
                cell.border = thin_border
                # Highlight downtime percentage if high
                if col == 6 and isinstance(value, (int, float)) and value > 20:
                    cell.fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
            
            row_idx += 1
            
            # Add detailed roll information for this day
            ws_downtime.cell(row=row_idx, column=1, value=f"  Details for {date_key}:").font = Font(italic=True, color="666666")
            row_idx += 1
            
            # Detail headers
            detail_headers = ['Roll ID', 'Machine', 'Start Time', 'End Time', 'Stop Time (min)', 'Stop Count']
            for col, header in enumerate(detail_headers, 2):
                cell = ws_downtime.cell(row=row_idx, column=col, value=header)
                cell.font = Font(bold=True, size=9)
                cell.fill = PatternFill(start_color="E8E8E8", end_color="E8E8E8", fill_type="solid")
                cell.border = thin_border
            row_idx += 1
            
            # Detail data
            for roll in data['rolls']:
                detail_row = [
                    roll['Roll ID'],
                    roll['Machine'],
                    roll['Start'],
                    roll['End'],
                    roll['Stop Time (min)'],
                    roll['Stop Count']
                ]
                for col, value in enumerate(detail_row, 2):
                    cell = ws_downtime.cell(row=row_idx, column=col, value=value)
                    cell.border = thin_border
                    cell.font = Font(size=9)
                row_idx += 1
            
            row_idx += 1  # Blank row between days
        
        # Adjust column widths
        ws_downtime.column_dimensions['A'].width = 15
        ws_downtime.column_dimensions['B'].width = 18
        ws_downtime.column_dimensions['C'].width = 18
        ws_downtime.column_dimensions['D'].width = 12
        ws_downtime.column_dimensions['E'].width = 12
        ws_downtime.column_dimensions['F'].width = 12
        ws_downtime.column_dimensions['G'].width = 18
        ws_downtime.column_dimensions['H'].width = 18
        ws_downtime.column_dimensions['I'].width = 12
        
        
        # Sheet 4: Vision Shutdown Gaps (NEW)
        ws_shutdown = wb.create_sheet("Vision Shutdowns")
        
        # 1. Organize rolls by Machine and Parse Times
        machine_rolls = {}
        for r in rolls_data:
            machine = r.get('Machine ID', 'Unknown')
            if machine not in machine_rolls: machine_rolls[machine] = []
            
            try:
                # Add parsed datetime objects for comparison (temporary keys)
                start_str = r.get('Start Time', '')
                end_str = r.get('End Time', '')
                if start_str and end_str:
                    r['_start_dt'] = datetime.strptime(start_str, '%Y/%m/%d %H:%M')
                    r['_end_dt'] = datetime.strptime(end_str, '%Y/%m/%d %H:%M')
                    machine_rolls[machine].append(r)
            except:
                continue # Skip rolls with invalid times
        
        # 2. Find Gaps (Turned Off Vision)
        all_gaps = []
        MIN_GAP_MINUTES = 5  # Threshold to ignore normal roll changes
        daily_shutdown_stats = {}
        
        for machine, rolls in machine_rolls.items():
            # Sort by start time
            rolls.sort(key=lambda x: x['_start_dt'])
            
            for i in range(1, len(rolls)):
                curr = rolls[i]
                prev = rolls[i-1]
                
                # Calculate gap: Current Start - Previous End
                gap_start = prev['_end_dt']
                gap_end = curr['_start_dt']
                
                if gap_end > gap_start:
                    duration_min = (gap_end - gap_start).total_seconds() / 60
                    
                    if duration_min > MIN_GAP_MINUTES:
                        date_key = gap_start.strftime('%Y-%m-%d')
                        
                        # Add to Detailed List
                        all_gaps.append({
                            'Date': date_key,
                            'Machine': machine,
                            'Gap Start': gap_start.strftime('%Y-%m-%d %H:%M'),
                            'Gap End': gap_end.strftime('%Y-%m-%d %H:%M'),
                            'Duration (min)': round(duration_min, 2),
                            'Prev Roll': prev.get('Roll ID', ''),
                            'Next Roll': curr.get('Roll ID', '')
                        })
                        
                        # Add to Daily Stats
                        if date_key not in daily_shutdown_stats:
                            daily_shutdown_stats[date_key] = {
                                'total_shutdown_min': 0,
                                'shutdown_count': 0,
                                'max_shutdown_min': 0
                            }
                        
                        stats = daily_shutdown_stats[date_key]
                        stats['total_shutdown_min'] += duration_min
                        stats['shutdown_count'] += 1
                        stats['max_shutdown_min'] = max(stats['max_shutdown_min'], duration_min)

        # 3. Write Daily Summary
        ws_shutdown.cell(row=1, column=1, value="DAILY SHUTDOWN SUMMARY").font = Font(bold=True, size=12)
        
        summary_headers = ['Date', 'Total Shutdown Time (hrs)', 'Count', 'Max Shutdown (min)', '% of 24h Offline']
        for col, header in enumerate(summary_headers, 1):
            cell = ws_shutdown.cell(row=2, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
            
        row_idx = 3
        for date_key in sorted(daily_shutdown_stats.keys(), reverse=True):
            stats = daily_shutdown_stats[date_key]
            total_min = stats['total_shutdown_min']
            pct_offline = (total_min / (24 * 60)) * 100
            
            row_data = [
                date_key,
                round(total_min / 60, 2),  # Convert to hours
                stats['shutdown_count'],
                round(stats['max_shutdown_min'], 2),
                round(pct_offline, 2)
            ]
            
            for col, value in enumerate(row_data, 1):
                cell = ws_shutdown.cell(row=row_idx, column=col, value=value)
                cell.border = thin_border
                # Highlight if offline > 10% of the day
                if col == 5 and value > 10:
                    cell.fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
            row_idx += 1
            
        # 4. Write Detailed Gaps
        row_idx += 2
        ws_shutdown.cell(row=row_idx, column=1, value="DETAILED SHUTDOWN EVENTS").font = Font(bold=True, size=12)
        row_idx += 1
        
        gap_headers = ['Date', 'Machine', 'Shutdown Start', 'Shutdown End', 'Duration (min)', 'Previous Roll', 'Next Roll']
        for col, header in enumerate(gap_headers, 1):
            cell = ws_shutdown.cell(row=row_idx, column=col, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
            
        row_idx += 1
        # Sort gaps by Gap Start (descending)
        all_gaps.sort(key=lambda x: x['Gap Start'], reverse=True)
        
        for gap in all_gaps:
            row_data = [
                gap['Date'],
                gap['Machine'],
                gap['Gap Start'],
                gap['Gap End'],
                gap['Duration (min)'],
                gap['Prev Roll'],
                gap['Next Roll']
            ]
            
            for col, value in enumerate(row_data, 1):
                cell = ws_shutdown.cell(row=row_idx, column=col, value=value)
                cell.border = thin_border
                
                # Highlight long shutdowns (> 60 min)
                if col == 5 and isinstance(value, (int, float)) and value > 60:
                     cell.fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
            row_idx += 1
            
        # Auto-adjust column widths
        ws_shutdown.column_dimensions['A'].width = 15
        ws_shutdown.column_dimensions['B'].width = 15
        ws_shutdown.column_dimensions['C'].width = 20
        ws_shutdown.column_dimensions['D'].width = 20
        ws_shutdown.column_dimensions['E'].width = 15
        ws_shutdown.column_dimensions['F'].width = 25
        ws_shutdown.column_dimensions['G'].width = 25

        # Sheet 5: Summary Statistics (Renamed)
        ws_stats = wb.create_sheet("Statistics")
        
        # Calculate statistics
        total_rolls = len(rolls_data)
        total_defects = sum(r.get('Defects Count', 0) for r in rolls_data)
        total_length = sum(r.get('Roll Length (m)', 0) for r in rolls_data)
        avg_defects = total_defects / total_rolls if total_rolls > 0 else 0
        
        # Defects by type
        defect_types = {}
        for d in defects_data:
            dtype = d.get('Defect Name', 'Unknown')
            defect_types[dtype] = defect_types.get(dtype, 0) + 1
            
        # Defects by machine
        machine_stats = {}
        for r in rolls_data:
            machine = r.get('Machine ID', 'Unknown')
            if machine not in machine_stats:
                machine_stats[machine] = {'rolls': 0, 'defects': 0, 'length': 0}
            machine_stats[machine]['rolls'] += 1
            machine_stats[machine]['defects'] += r.get('Defects Count', 0)
            machine_stats[machine]['length'] += r.get('Roll Length (m)', 0)
        
        # Write summary
        stats_data = [
            ["OVERVIEW STATISTICS", ""],
            ["", ""],
            ["Total Rolls Processed", total_rolls],
            ["Total Defects Found", total_defects],
            ["Total Length Inspected (m)", round(total_length, 2)],
            ["Average Defects per Roll", round(avg_defects, 2)],
            ["Defects per 100m", round(total_defects / total_length * 100, 2) if total_length > 0 else 0],
            ["", ""],
            ["DEFECTS BY TYPE", "Count"],
        ]
        
        for dtype, count in sorted(defect_types.items(), key=lambda x: -x[1]):
            stats_data.append([dtype, count])
            
        stats_data.extend([
            ["", ""],
            ["MACHINE STATISTICS", "Rolls", "Defects", "Length (m)", "Defects/Roll"],
        ])
        
        for machine, data in sorted(machine_stats.items()):
            dproll = data['defects'] / data['rolls'] if data['rolls'] > 0 else 0
            stats_data.append([machine, data['rolls'], data['defects'], round(data['length'], 2), round(dproll, 2)])
        
        # Write to sheet
        for row_idx, row_data in enumerate(stats_data, 1):
            for col_idx, value in enumerate(row_data, 1):
                cell = ws_stats.cell(row=row_idx, column=col_idx, value=value)
                if row_idx == 1 or value in ["OVERVIEW STATISTICS", "DEFECTS BY TYPE", "MACHINE STATISTICS"]:
                    cell.font = Font(bold=True, size=12)
                    cell.fill = header_fill
                    cell.font = header_font
                cell.border = thin_border
        
        # Adjust column widths
        ws_stats.column_dimensions['A'].width = 30
        ws_stats.column_dimensions['B'].width = 15
        ws_stats.column_dimensions['C'].width = 15
        ws_stats.column_dimensions['D'].width = 15
        ws_stats.column_dimensions['E'].width = 15
        
        # Save workbook
        wb.save(self.output_file.get())
        
    def update_progress(self, current, total, message):
        """Update progress bar and label."""
        def update():
            progress_val = current / total if total > 0 else 0
            self.progress_bar.set(progress_val)
            self.progress_label.configure(text=f"{message} ({current}/{total})")
        self.root.after(0, update)
        
    def conversion_complete(self):
        """Handle conversion completion."""
        self.progress_label.configure(text="✅ Conversion complete!", text_color="#10b981")
        self.convert_btn.configure(state="normal")
        
        # Use standard tkinter messagebox for dialogs as CTK doesn't have a native one yet
        result = messagebox.askyesno(
            "Success!", 
            f"Successfully converted files to Excel!\n\nOutput file: {self.output_file.get()}\n\nWould you like to open the file?"
        )
        
        if result:
            os.startfile(self.output_file.get())
            
    def conversion_error(self, error_message):
        """Handle conversion error."""
        self.progress_label.configure(text=f"❌ Error: {error_message}", text_color="#ef4444")
        self.convert_btn.configure(state="normal")
        messagebox.showerror("Conversion Error", f"An error occurred during conversion:\n\n{error_message}")


def main():
    """Main entry point."""
    app = ctk.CTk()
    
    # Set window icon if available
    try:
        app.iconbitmap(default='')
    except:
        pass
    
    # Center window on screen handled by geometry somewhat, but explicit placement:
    app.update_idletasks()
    width = 1000
    height = 800
    x = (app.winfo_screenwidth() // 2) - (width // 2)
    y = (app.winfo_screenheight() // 2) - (height // 2)
    app.geometry(f'{width}x{height}+{x}+{y}')
    
    converter = XMLToExcelConverter(app)
    app.mainloop()


if __name__ == "__main__":
    main()
