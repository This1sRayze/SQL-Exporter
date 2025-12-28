import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import pandas as pd
from pathlib import Path
import os
import re


class SQLExporterUI:
    def __init__(self, root):
        self.root = root
        self.root.title('SQL Exporter')
        self.root.geometry('500x650')
        self.root.configure(bg='#f0f0f0')

        self.input_path = None
        self.df = None
        self.filter_var = tk.StringVar()

        self.setup_style()
        self.build_ui()

    def setup_style(self):
        style = ttk.Style(self.root)
        try:
            style.theme_use('clam')
        except Exception:
            pass
        
        bg_color = '#f0f0f0'
        frame_bg = '#ffffff'
        
        style.configure('Title.TLabel', font=('Segoe UI', 16, 'bold'), background=bg_color, foreground='#2c3e50')
        style.configure('TButton', font=('Segoe UI', 10))
        style.configure('TLabel', font=('Segoe UI', 10), background=frame_bg)
        style.configure('Header.TLabel', font=('Segoe UI', 10, 'bold'), background=frame_bg)
        style.configure('Info.TLabel', font=('Segoe UI', 9), background=frame_bg, foreground='#555555')
        style.configure('Card.TLabelframe', background=frame_bg, relief='solid', borderwidth=1)
        style.configure('Card.TLabelframe.Label', font=('Segoe UI', 10, 'bold'), foreground='#2c3e50', background=frame_bg)

    def build_ui(self):
        outer_container = tk.Frame(self.root, bg='#f0f0f0')
        outer_container.pack(fill="both", expand=True, padx=20, pady=20)
        
        main_container = tk.Frame(outer_container, bg='#f0f0f0')
        main_container.pack(fill="both", expand=True, anchor="center")
        
        # Title
        title_label = ttk.Label(main_container, text="📊 SQL Exporter", style='Title.TLabel')
        title_label.pack(pady=(0, 15))
        
        # File Selection
        file_frame = ttk.LabelFrame(main_container, text="📁 File Selection", style='Card.TLabelframe', padding=15)
        file_frame.pack(fill="x", pady=(0, 15))
        
        file_row = tk.Frame(file_frame, bg='#ffffff', height=50)
        file_row.pack(fill="x", pady=5)
        file_row.pack_propagate(False) 
        
        self.select_btn = tk.Button(file_row, text="Select Input Excel", command=self.select_file,
                                   bg='#0078d4', fg='white', font=('Segoe UI', 9, 'bold'),
                                   relief='flat', padx=15, pady=8, cursor='hand2', width=15)
        self.select_btn.pack(side="left", padx=(0, 10), pady=5)
        
        self.file_label = ttk.Label(file_row, text="No file selected", style='Info.TLabel', wraplength=250)
        self.file_label.pack(side="left", fill="both", expand=True, pady=5)
        
        # Workflow Info
        workflow_frame = ttk.LabelFrame(main_container, text="ℹ️ Workflow", style='Card.TLabelframe', padding=15)
        workflow_frame.pack(fill="x", pady=(0, 15))
        
        workflow_text = ("1. Open your tagged Excel file\n"
                        "2. Fill Signal Type in each area tab\n"
                        "3. Mark Is Alarm = TRUE for alarm rows\n"
                        "4. Load file here → review log\n"
                        "5. Click Export to generate CSV")
        workflow_label = ttk.Label(workflow_frame, text=workflow_text, style='Info.TLabel', justify="left")
        workflow_label.pack(anchor="w")
        
        # Log Display
        log_frame = ttk.LabelFrame(main_container, text="📝 Analysis Log", style='Card.TLabelframe', padding=10)
        log_frame.pack(fill="both", expand=True, pady=(0, 15))
        
        log_container = tk.Frame(log_frame, bg='#ffffff')
        log_container.pack(fill="both", expand=True)
        
        self.log_text = tk.Text(log_container, height=8, wrap='word', bg='#f8f9fa',
                               fg='#2c3e50', font=('Consolas', 9), relief='flat', padx=10, pady=10)
        self.log_text.pack(side='left', fill='both', expand=True)
        
        scrollbar = ttk.Scrollbar(log_container, command=self.log_text.yview)
        scrollbar.pack(side='right', fill='y')
        self.log_text.config(yscrollcommand=scrollbar.set)
        
        # Button
        bottom_frame = tk.Frame(main_container, bg='#f0f0f0', height=70)
        bottom_frame.pack(fill="x", pady=(15, 0))
        bottom_frame.pack_propagate(False)
        
        button_row = tk.Frame(bottom_frame, bg='#f0f0f0')
        button_row.pack(expand=True)
        
        self.export_btn = tk.Button(
            button_row,
            text='💾 Export to CSV',
            command=self.export_file,
            bg='#28a745',
            fg='white',
            font=('Segoe UI', 11, 'bold'),
            relief='flat',
            padx=30,
            pady=12,
            cursor='hand2',
            activeforeground='white',
            width=15
        )
        self.export_btn.pack(side='left', padx=5)

    def log(self, message):
        self.log_text.insert('end', message + '\n')
        self.log_text.see('end')
        self.root.update()

    def select_file(self):
        file = filedialog.askopenfilename(title='Select tagged Excel file', filetypes=[('Excel files', '*.xlsx *.xls')])
        if not file:
            return
        self.input_path = Path(file)
        self.file_label.config(text=f'✓ {self.input_path.name}')
        self.log_text.delete('1.0', 'end')
        self.log(f'✓ Selected: {self.input_path.name}')
        self.analyze_file()

    def analyze_file(self):
        """Analyze file and show what will be exported"""
        if not self.input_path:
            return

        try:
            sheets = pd.read_excel(self.input_path, sheet_name=None)
            if 'SCADA_SIGNAL' not in sheets:
                self.log('✗ SCADA_SIGNAL sheet not found')
                return
            
            self.log(f'\n📊 Analyzing {self.input_path.name}...\n')
            
            sql_df = sheets['SCADA_SIGNAL'].copy()
            self.log(f'SCADA_SIGNAL sheet: {len(sql_df)} rows')

            # Build alarm_set from area tabs
            alarm_set = set()
            base_to_signal = {}
            
            def is_truthy(v):
                if pd.isna(v):
                    return False
                if isinstance(v, (bool, int, float)):
                    return bool(v)
                return str(v).strip().lower() in ('true', '1', 'yes', 'y', 'x')

            area_count = 0
            for name, sheet in sheets.items():
                if name == 'SCADA_SIGNAL':
                    continue
                if not isinstance(sheet, pd.DataFrame):
                    continue
                
                # Flexible column matching
                has_data_block = any(col.lower() in ['data block', 'db', 'block'] for col in sheet.columns)
                has_tag_name = any(col.lower() in ['tag name', 'tag', 'tagname'] for col in sheet.columns)
                has_is_alarm = any(col.lower() in ['is alarm', 'alarm'] for col in sheet.columns)
                
                if has_data_block and has_tag_name and has_is_alarm:
                    area_count += 1
                    # Find the actual column names
                    data_block_col = next((col for col in sheet.columns if col.lower() in ['data block', 'db', 'block']), None)
                    tag_name_col = next((col for col in sheet.columns if col.lower() in ['tag name', 'tag', 'tagname']), None)
                    is_alarm_col = next((col for col in sheet.columns if col.lower() in ['is alarm', 'alarm']), None)
                    
                    alarm_in_area = 0
                    for _, r in sheet.iterrows():
                        if is_truthy(r.get(is_alarm_col)):
                            db = str(r.get(data_block_col) or '').strip()
                            tag = str(r.get(tag_name_col) or '').strip()
                            if db and tag:
                                base = f"{db}.{tag}"
                                alarm_set.add(base)
                                alarm_in_area += 1
                                if 'Signal Type' in sheet.columns and pd.notna(r.get('Signal Type')):
                                    base_to_signal[base] = str(r.get('Signal Type')).strip()
                    if alarm_in_area > 0:
                        self.log(f'  📍 {name}: {alarm_in_area} alarms marked')

            self.log(f'\n✓ Found {len(alarm_set)} unique alarm base-tags')
            self.log(f'✓ These will be exported to CSV (one row per base-tag)')
            
            self.export_btn.config(state='normal')

        except Exception as e:
            self.log(f'✗ Error: {str(e)}')

    def export_file(self):
        if not self.input_path:
            messagebox.showinfo('No file', 'No file selected.')
            return

        default_out = self.input_path.parent / f"{self.input_path.stem}_sql_export.csv"
        out_file = filedialog.asksaveasfilename(defaultextension='.csv', initialfile=default_out.name, filetypes=[('CSV files', '*.csv')])
        if not out_file:
            return

        try:
            self.log(f'\n⏳ Processing started...')
            self.export_btn.config(state='disabled')
            self.root.update()
            
            self.log(f'💾 Exporting to CSV...')
            result = export_sql_subset(str(self.input_path), out_path=out_file, log_func=self.log)
            self.log(f'✓ Export complete: {Path(result).name}')
            messagebox.showinfo('Exported', f'Exported to:\n{result}')
            try:
                os.startfile(Path(result).parent)
            except Exception:
                pass
            
            self.log(f'✓ Processing completed successfully')
            self.export_btn.config(state='normal')
        except Exception as e:
            self.log(f'✗ Export failed: {str(e)}')
            messagebox.showerror('Error', f'Failed to export:\n{e}')
            self.export_btn.config(state='normal')

    def on_tree_double_click(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        item = sel[0]
        tag = self.preview_index_map.get(item)
        old = self.preview_interlocks.get(str(tag), '')
        new = simpledialog.askstring('Edit Interlock', f'Interlock for {tag}:', initialvalue=old)
        if new is not None:
            self.preview_interlocks[str(tag)] = new
            self.tree.set(item, column='Interlock', value=new)

    def fill_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo('No selection', 'Select rows to fill.')
            return
        value = simpledialog.askstring('Fill Interlock', 'Enter value for selected:')
        if value is None:
            return
        for item in sel:
            tag = self.preview_index_map.get(item)
            self.preview_interlocks[str(tag)] = value


def export_sql_subset(input_path: str, out_path: str = None, log_func=None, interlocks: dict = None):
    """Export alarms from tagged Excel to CSV.
    
    Workflow:
    1. Scans all area tabs (sheets except SCADA_SIGNAL) for rows where Is Alarm=TRUE
    2. Builds alarm_set of base-tags (DB.TagName) and mappings for Signal Type, UDT Type, Area
    3. Filters SCADA_SIGNAL sheet to only rows matching alarm_set base-tags
    4. Collapses to one row per base-tag (drop_duplicates, keep first)
    5. Conditionally sets Enabled fields and value fields based on UDT Type:
       - ANL/ANL_TANK types: Enabled=True, Min/Max/Unit/HiHi/Hi/Lo/LoLo=0
       - Other types: Enabled='N/A', all values='N/A'
    6. Exports CSV with Group (area), Signal Type (from area tab), State ('N/O'), etc.
    """
    
    def log_msg(msg):
        if log_func:
            log_func(msg)
    
    inp = Path(input_path)
    if out_path is None:
        out_path = str(inp.parent / f"{inp.stem}_sql_export.csv")

    try:
        sheets = pd.read_excel(inp, sheet_name=None)
    except Exception as e:
        raise

    # Get sheet names in tab order
    try:
        from openpyxl import load_workbook
        wb = load_workbook(inp)
        sheet_names_ordered = wb.sheetnames
    except Exception:
        sheet_names_ordered = list(sheets.keys())

    if 'SCADA_SIGNAL' not in sheets:
        raise ValueError('SCADA_SIGNAL sheet missing')

    sql_df = sheets['SCADA_SIGNAL'].copy()

    if 'Origin' not in sql_df.columns:
        sql_df['Origin'] = 'N/D'

    # Build alarm_set from area tabs - maintain order
    def is_truthy(v):
        if pd.isna(v):
            return False
        if isinstance(v, (bool, int, float)):
            return bool(v)
        return str(v).strip().lower() in ('true', '1', 'yes', 'y', 'x')

    # Maintain order of alarms as they appear in tabs
    alarm_order = []  # List of bases in tab order
    alarm_set = set()  
    base_to_area = {}  
    base_to_signal = {}  
    base_to_udt = {}  
    base_to_description = {}  
    base_to_origin = {}  
    
    for name in sheet_names_ordered:
        if name == 'SCADA_SIGNAL':
            continue
        sheet = sheets.get(name)
        if not isinstance(sheet, pd.DataFrame):
            continue
        # Check for required columns (flexible matching)
        has_data_block = any(col.lower() in ['data block', 'db', 'block'] for col in sheet.columns)
        has_tag_name = any(col.lower() in ['tag name', 'tag', 'tagname'] for col in sheet.columns)
        has_is_alarm = any(col.lower() in ['is alarm', 'alarm'] for col in sheet.columns)
        
        
        if has_data_block and has_tag_name and has_is_alarm:
            # Find the actual column names
            data_block_col = next((col for col in sheet.columns if col.lower() in ['data block', 'db', 'block']), None)
            tag_name_col = next((col for col in sheet.columns if col.lower() in ['tag name', 'tag', 'tagname']), None)
            is_alarm_col = next((col for col in sheet.columns if col.lower() in ['is alarm', 'alarm']), None)
            origin_col = next((col for col in sheet.columns if col.lower() in ['origin', 'original']), None)
            
            log_msg(f'  Using: DB={data_block_col}, Tag={tag_name_col}, Alarm={is_alarm_col}, Origin={origin_col}')
            
            alarm_count = 0
            for idx, r in sheet.iterrows():
                is_alarm_val = r.get(is_alarm_col)
                if is_truthy(is_alarm_val):
                    db = str(r.get(data_block_col) or '').strip()
                    tag = str(r.get(tag_name_col) or '').strip()
                    log_msg(f'    Row {idx}: DB={db}, Tag={tag}, Alarm={is_alarm_val}')
                    if db and tag:
                        base = f"{db}.{tag}"
                        if base not in alarm_set:
                            alarm_order.append(base)
                            alarm_set.add(base)
                        base_to_area[base] = name
                        alarm_count += 1
                        if 'Signal Type' in sheet.columns and pd.notna(r.get('Signal Type')):
                            base_to_signal[base] = str(r.get('Signal Type')).strip()
                        if 'UDT Type' in sheet.columns and pd.notna(r.get('UDT Type')):
                            base_to_udt[base] = str(r.get('UDT Type')).strip()
                        if 'Description' in sheet.columns and pd.notna(r.get('Description')):
                            base_to_description[base] = str(r.get('Description')).strip()
                        if origin_col and pd.notna(r.get(origin_col)):
                            base_to_origin[base] = str(r.get(origin_col)).strip()
            
            if alarm_count > 0:
                log_msg(f'  ✓ Added {alarm_count} alarms from {name}')
        else:
            log_msg(f'  ✗ Missing required columns')

    def base_from_sql_path(p):
        """Extract base-tag (DB.TagName) from SCADA tag path.
        Removes array indices (e.g., 'DB.Signal[0]' -> 'DB.Signal')
        """
        p = str(p or '')
        parts = p.split('.') if p else []
        if len(parts) >= 2:
            tag_part = parts[1]
            tag_clean = re.sub(r"\[\d+\]", '', tag_part)  # Remove [0], [1], etc.
            return f"{parts[0]}.{tag_clean}"
        return p


    log_msg(f'  Filtering {len(sql_df)} SCADA rows to {len(alarm_set)} alarms...')
    
    def is_array_udt(base):
        udt = base_to_udt.get(base, '')
        return 'ARRAY' in str(udt).upper() or '[]' in str(udt).upper()
    
    # Separate array and non-array alarms
    array_alarms = {base for base in alarm_set if is_array_udt(base)}
    non_array_alarms = {base for base in alarm_set if not is_array_udt(base)}
    
    log_msg(f'  Array alarms: {len(array_alarms)}, Non-array alarms: {len(non_array_alarms)}')
    
    # Process only array alarms from SCADA_SIGNAL
    sql_df['__base'] = sql_df['Scada Tag Path'].apply(base_from_sql_path)
    sql_df = sql_df[sql_df['__base'].isin(array_alarms)].copy()
    log_msg(f'  Found {len(sql_df)} array rows in SCADA_SIGNAL')
    
    log_msg(f'  Processing rows (keeping all array elements)...')
    def extract_array_index(tag_path):
        """Extract numeric array index from tag path (e.g., 'DB.Signal[5]' -> 5)"""
        match = re.search(r'\[(\d+)\]', str(tag_path))
        return int(match.group(1)) if match else float('inf')
    
    rows_to_keep = []
    for base, group in sql_df.groupby('__base'):
        if is_array_udt(base):
            group = group.sort_values('Scada Tag Path', key=lambda x: x.apply(extract_array_index))
            rows_to_keep.append(group) 
        else:
            rows_to_keep.append(group.iloc[[0]])  
    
    sql_df = pd.concat(rows_to_keep, ignore_index=True) if rows_to_keep else sql_df.iloc[0:0]
    
    # Add non-array alarms as direct rows (not from SCADA_SIGNAL)
    log_msg(f'  Adding {len(non_array_alarms)} non-array alarms directly...')
    non_array_rows = []
    for base in non_array_alarms:
        db_part = base.split('.')[0] if '.' in base else ''
        tag_part = base.split('.')[1] if '.' in base else ''
        non_array_rows.append({
            'Scada Tag Path': f"{db_part}.{tag_part}",
            'Group': base_to_area.get(base, ''),
            'Signal Type': base_to_signal.get(base, ''),
            'DB': db_part,
            '__base': base
        })
    
    if non_array_rows:
        non_array_df = pd.DataFrame(non_array_rows)
        sql_df = pd.concat([sql_df, non_array_df], ignore_index=True)
    
    sql_df = sql_df.reset_index(drop=True)

    out_df = sql_df.copy()
    out_df['Interlock'] = ''

    if interlocks:
        for tag, val in interlocks.items():
            mask = out_df['Scada Tag Path'].astype(str) == str(tag)
            out_df.loc[mask, 'Interlock'] = val

    # Build CSV in tab order
    from datetime import datetime
    now_iso = datetime.utcnow().isoformat(sep=' ', timespec='seconds')
    csv_rows = []

    log_msg(f'  Building CSV with {len(alarm_order)} alarms in tab order...')
    
    for base in alarm_order:
        sql_path = ''
        db = base.split('.')[0] if '.' in base else ''
        tag = base.split('.')[1] if '.' in base else ''
        
        # For array UDTs, try to get all array elements from SCADA_SIGNAL
        if is_array_udt(base):
            matching_rows = sql_df[sql_df['__base'] == base] if '__base' in sql_df.columns else pd.DataFrame()
            if not matching_rows.empty:
                # Keep arrays in SCADA_SIGNAL order, don't sort
                for _, row in matching_rows.iterrows():
                    sql_path = str(row.get('Scada Tag Path', '') or '')
                    tag_part = sql_path.split('.')[1] if '.' in sql_path else tag
                    
                    # For arrays, use everything directly from SCADA_SIGNAL as-is
                    signal_type = str(row.get('Signal Type', '') or '').strip()
                    description = str(row.get('Description', '') or '').strip()
                    description = description.replace(' ACK', '').rstrip()
                    
                    # Get Origin from area tabs first
                    original_val = base_to_origin.get(base, '').strip()
                    if not original_val:
                        orig = row.get('Origin', '')
                        if pd.notna(orig):
                            original_val = str(orig).strip()
                    if not original_val:
                        original_val = 'N/D'
                    
                    udt_type = base_to_udt.get(base, '')
                    udt_upper = str(udt_type).upper()
                    is_anl_or_tank = 'ANL' in udt_upper or 'ANL_TANK' in udt_upper
                    
                    if is_anl_or_tank:
                        min_val, max_val, hihi_val, hi_val, lo_val, lolo_val = 0, 0, 0, 0, 0, 0
                        hihi_alarm, hi_alarm, lo_alarm, lolo_alarm = '1', '1', '1', '1'
                    else:
                        min_val, max_val, hihi_val, hi_val, lo_val, lolo_val = 'NULL', 'NULL', 'NULL', 'NULL', 'NULL', 'NULL'
                        hihi_alarm, hi_alarm, lo_alarm, lolo_alarm = '0', '1', '0', '0'
                    
                    array_idx = extract_array_index(sql_path)
                    csv_rows.append({
                        'ID': len(csv_rows) + 1,
                        'Description': description,
                        'Status': 'NORMAL',
                        'State': '0',
                        'Inhibit': 0,
                        'Delay': 0,
                        'HiHiLimit': hihi_val,
                        'HiLimit': hi_val,
                        'LoLimit': lo_val,
                        'LoLoLimit': lolo_val,
                        'HiHiAlarm': hihi_alarm,
                        'HiAlarm': hi_alarm,
                        'LoAlarm': lo_alarm,
                        'LoLoAlarm': lolo_alarm,
                        'MinVal': min_val,
                        'MaxVal': max_val,
                        'Unit': 'Unit',
                        'Group': base_to_area.get(base, ''),
                        'TagName': tag_part,
                        'DBName': db,
                        'SignalType': signal_type,
                        'DrawingSignal': original_val,
                        'Interlock': 0,
                        'LastUpdated': now_iso,
                        '__array_idx': array_idx
                    })
            else:
                # Array UDT but no data in SCADA_SIGNAL - create single row
                signal_type = base_to_signal.get(base, '')
                original_val = base_to_origin.get(base, '').strip()
                if not original_val:
                    original_val = 'N/D'
                
                udt_type = base_to_udt.get(base, '')
                udt_upper = str(udt_type).upper()
                is_anl_or_tank = 'ANL' in udt_upper or 'ANL_TANK' in udt_upper
                
                if is_anl_or_tank:
                    min_val, max_val, hihi_val, hi_val, lo_val, lolo_val = 0, 0, 0, 0, 0, 0
                    hihi_alarm, hi_alarm, lo_alarm, lolo_alarm = '1', '1', '1', '1'
                else:
                    min_val, max_val, hihi_val, hi_val, lo_val, lolo_val = 'NULL', 'NULL', 'NULL', 'NULL', 'NULL', 'NULL'
                    hihi_alarm, hi_alarm, lo_alarm, lolo_alarm = '0', '1', '0', '0'
                
                csv_rows.append({
                    'ID': len(csv_rows) + 1,
                    'Description': base_to_description.get(base, '').replace(' ACK', '').rstrip(),
                    'Status': 'NORMAL',
                    'State': '0',
                    'Inhibit': 0,
                    'Delay': 0,
                    'HiHiLimit': hihi_val,
                    'HiLimit': hi_val,
                    'LoLimit': lo_val,
                    'LoLoLimit': lolo_val,
                    'HiHiAlarm': hihi_alarm,
                    'HiAlarm': hi_alarm,
                    'LoAlarm': lo_alarm,
                    'LoLoAlarm': lolo_alarm,
                    'MinVal': min_val,
                    'MaxVal': max_val,
                    'Unit': 'Unit',
                    'Group': base_to_area.get(base, ''),
                    'TagName': tag,
                    'DBName': db,
                    'SignalType': signal_type,
                    'DrawingSignal': original_val,
                    'Interlock': 0,
                    'LastUpdated': now_iso
                })
        else:
            # Non-array alarm - single row
            signal_type = base_to_signal.get(base, '')
            original_val = base_to_origin.get(base, '').strip()
            if not original_val:
                original_val = 'N/D'
            
            udt_type = base_to_udt.get(base, '')
            udt_upper = str(udt_type).upper()
            is_anl_or_tank = 'ANL' in udt_upper or 'ANL_TANK' in udt_upper
            
            if is_anl_or_tank:
                min_val, max_val, hihi_val, hi_val, lo_val, lolo_val = 0, 0, 0, 0, 0, 0
                hihi_alarm, hi_alarm, lo_alarm, lolo_alarm = '1', '1', '1', '1'
            else:
                min_val, max_val, hihi_val, hi_val, lo_val, lolo_val = 'NULL', 'NULL', 'NULL', 'NULL', 'NULL', 'NULL'
                hihi_alarm, hi_alarm, lo_alarm, lolo_alarm = '0', '1', '0', '0'
            
            csv_rows.append({
                'ID': len(csv_rows) + 1,
                'Description': base_to_description.get(base, '').replace(' ACK', '').rstrip(),
                'Status': 'NORMAL',
                'State': '0',
                'Inhibit': 0,
                'Delay': 0,
                'HiHiLimit': hihi_val,
                'HiLimit': hi_val,
                'LoLimit': lo_val,
                'LoLoLimit': lolo_val,
                'HiHiAlarm': hihi_alarm,
                'HiAlarm': hi_alarm,
                'LoAlarm': lo_alarm,
                'LoLoAlarm': lolo_alarm,
                'MinVal': min_val,
                'MaxVal': max_val,
                'Unit': 'Unit',
                'Group': base_to_area.get(base, ''),
                'TagName': tag,
                'DBName': db,
                'SignalType': signal_type,
                'DrawingSignal': original_val,
                'Interlock': 0,
                'LastUpdated': now_iso,
                '__array_idx': float('inf')
            })

    # Separate arrays and non-arrays, keep arrays in SCADA_SIGNAL order (no sorting)
    array_rows = [row for row in csv_rows if row.get('__array_idx', float('inf')) != float('inf')]
    non_array_rows = [row for row in csv_rows if row.get('__array_idx', float('inf')) == float('inf')]
    
    # Sort only non-array rows by group, db, description
    def sort_key_non_array(row):
        return (row.get('Group', ''), row.get('DBName', ''), row.get('Description', ''))
    
    non_array_rows.sort(key=sort_key_non_array)
    
    # Combine back: arrays first (in SCADA_SIGNAL order), then non-arrays (sorted)
    csv_rows = array_rows + non_array_rows
    
    # Remove the temporary __array_idx field before export
    for row in csv_rows:
        row.pop('__array_idx', None)
    
    # Reassign IDs after sorting
    for idx, row in enumerate(csv_rows, 1):
        row['ID'] = idx

    csv_df = pd.DataFrame(csv_rows)
    out_path_p = Path(out_path)
    try:
        csv_df.to_csv(out_path_p, index=False)
        log_msg(f'  Saved {len(csv_df)} rows to {out_path_p.name}')
        return str(out_path_p)
    except PermissionError:
        alt = out_path_p.with_name(out_path_p.stem + '_export2' + out_path_p.suffix)
        csv_df.to_csv(alt, index=False)
        log_msg(f'  Saved {len(csv_df)} rows to {alt.name}')
        return str(alt)


def main():
    root = tk.Tk()
    app = SQLExporterUI(root)
    root.mainloop()


if __name__ == '__main__':
    main()
