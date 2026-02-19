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
        self.root.geometry('500x700')
        self.root.configure(bg='#f0f0f0')

        self.input_path = None
        self.udt_mapping_path = None  # Path to UDT mapping file
        self.udt_array_map = {}  # Dictionary: UDT name -> is_array (bool)
        self.udt_alarm_signals = {}  # Dictionary: UDT name -> set of signal types to export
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
        
        # UDT Mapping File Selection
        udt_frame = tk.Frame(file_frame, bg='#ffffff', height=50)
        udt_frame.pack(fill="x", pady=5)
        udt_frame.pack_propagate(False)
        
        self.udt_btn = tk.Button(udt_frame, text="Select UDT Mapping", command=self.select_udt_mapping,
                                bg='#6c757d', fg='white', font=('Segoe UI', 9, 'bold'),
                                relief='flat', padx=15, pady=8, cursor='hand2', width=15)
        self.udt_btn.pack(side="left", padx=(0, 10), pady=5)
        
        self.udt_label = ttk.Label(udt_frame, text="(Optional) No UDT mapping file", style='Info.TLabel', wraplength=250)
        self.udt_label.pack(side="left", fill="both", expand=True, pady=5)
        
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

    def select_udt_mapping(self):
        """Select and load UDT mapping file with Is Alarm column"""
        file = filedialog.askopenfilename(
            title='Select UDT Mapping file',
            filetypes=[('Excel files', '*.xlsx *.xls'), ('CSV files', '*.csv'), ('All files', '*.*')]
        )
        if not file:
            return
        
        try:
            self.udt_mapping_path = Path(file)
            self.udt_array_map, self.udt_alarm_signals = self.load_udt_mapping(str(self.udt_mapping_path))
            total_udts = len(self.udt_array_map)
            total_signals = sum(len(sigs) for sigs in self.udt_alarm_signals.values())
            self.udt_label.config(text=f'✓ {self.udt_mapping_path.name} ({total_udts} UDTs, {total_signals} signals)')
            self.log(f'✓ Loaded UDT mapping: {self.udt_mapping_path.name}')
            self.log(f'  - {total_udts} UDT definitions')
            self.log(f'  - {total_signals} alarm signals to export')
        except Exception as e:
            self.log(f'✗ Error loading UDT mapping: {str(e)}')
            messagebox.showerror('Error', f'Failed to load UDT mapping:\n{str(e)}')
    
    def load_udt_mapping(self, file_path):
        """Load UDT mapping file. Expects columns for UDT Type, Signal Type, Data Type, and Is Alarm.
        Determines if UDT is array by checking if Data Type contains 'Array['
        Builds a mapping of which Signal Types should be exported per UDT based on Is Alarm column.
        
        Accepts format:
        - UDT Type | Signal Type | Data Type | Is Alarm
        - FIRE_DETECT | Alarm | Array[0..60] of BOOL | TRUE
        - FIRE_DETECT | Fault | Array[0..60] of BOOL | TRUE
        - ANALOG | Value | REAL | FALSE
        
        Returns: tuple (udt_array_map, udt_alarm_signals_map)
          - udt_array_map: {udt_name -> is_array_bool}
          - udt_alarm_signals_map: {udt_name -> set of signal types to export}
        """
        udt_array_map = {}
        udt_alarm_signals_map = {}  # New: {UDT: set of Signal Types to export}
        
        # Try to read as CSV or Excel
        try:
            if file_path.lower().endswith('.csv'):
                df = pd.read_csv(file_path)
            elif file_path.lower().endswith(('.xlsx', '.xls')):
                df = pd.read_excel(file_path, sheet_name=0)
            else:
                # Try Excel first, then CSV
                try:
                    df = pd.read_excel(file_path, sheet_name=0)
                except:
                    df = pd.read_csv(file_path)
            
            # Find the column names (case-insensitive)
            udt_col = None
            data_type_col = None
            signal_type_col = None
            is_alarm_col = None
            
            for col in df.columns:
                col_lower = str(col).lower()
                if 'udt' in col_lower and 'type' in col_lower:
                    udt_col = col
                if 'data' in col_lower and 'type' in col_lower:
                    data_type_col = col
                if 'signal' in col_lower and 'type' in col_lower:
                    signal_type_col = col
                if 'is alarm' in col_lower or 'is_alarm' in col_lower or (col_lower == 'alarm'):
                    is_alarm_col = col
            
            if not udt_col:
                raise ValueError('Could not find UDT Type column')
            if not data_type_col:
                raise ValueError('Could not find Data Type column')
            if not signal_type_col:
                raise ValueError('Could not find Signal Type column')
            if not is_alarm_col:
                raise ValueError('Could not find Is Alarm column')
            
            # Build mapping
            seen_udts = {}
            for idx, row in df.iterrows():
                udt_name = str(row[udt_col]).strip()
                data_type = str(row.get(data_type_col, '')).strip()
                signal_type = str(row.get(signal_type_col, '')).strip()
                is_alarm_val = row.get(is_alarm_col)
                
                # Determine if this is an array UDT (only first time we see it)
                if udt_name not in seen_udts:
                    is_array = 'Array[' in data_type
                    seen_udts[udt_name] = is_array
                    udt_array_map[udt_name] = is_array
                    udt_alarm_signals_map[udt_name] = set()
                
                # Convert is_alarm to boolean
                is_alarm = False
                if pd.notna(is_alarm_val):
                    if isinstance(is_alarm_val, bool):
                        is_alarm = is_alarm_val
                    elif isinstance(is_alarm_val, (int, float)):
                        is_alarm = bool(is_alarm_val)
                    else:
                        is_alarm = str(is_alarm_val).strip().lower() in ('true', '1', 'yes', 'y', 'x')
                
                # Add signal type if Is Alarm = TRUE
                if is_alarm and signal_type:
                    udt_alarm_signals_map[udt_name].add(signal_type)
        
        except Exception as e:
            raise Exception(f'Failed to parse UDT mapping file: {str(e)}')
        
        return (udt_array_map, udt_alarm_signals_map)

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
                    signal_type_col = next((col for col in sheet.columns if col.lower() in ['signal type', 'signal', 'type']), None)
                    
                    alarm_in_area = 0
                    for _, r in sheet.iterrows():
                        if is_truthy(r.get(is_alarm_col)):
                            db = str(r.get(data_block_col) or '').strip()
                            tag = str(r.get(tag_name_col) or '').strip()
                            if db and tag:
                                base = f"{db}.{tag}"
                                alarm_set.add(base)
                                alarm_in_area += 1
                                if signal_type_col and pd.notna(r.get(signal_type_col)):
                                    base_to_signal[base] = str(r.get(signal_type_col)).strip()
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
            result = export_sql_subset(str(self.input_path), out_path=out_file, log_func=self.log, 
                                     udt_array_map=self.udt_array_map, udt_alarm_signals=self.udt_alarm_signals)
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


def export_sql_subset(input_path: str, out_path: str = None, log_func=None, interlocks: dict = None, udt_array_map: dict = None, udt_alarm_signals: dict = None):
    """Export alarms from tagged Excel to CSV.
    
    Args:
        input_path: Path to Excel file
        out_path: Output CSV path (default: input_stem_sql_export.csv)
        log_func: Function to call for logging messages
        interlocks: Optional dict of interlock settings
        udt_array_map: Optional dict mapping UDT names to is_array boolean (e.g., {'DIG_ALR': False, 'FIRE_DETECT': True})
        udt_alarm_signals: Optional dict mapping UDT names to set of signal types to export (e.g., {'FIRE_DETECT': {'Alarm', 'Fault'}, 'ANALOG': {'Status', 'Value'}})
    """
    
    # ============================================================================
    # CONFIGURATION: Customize alarm values for different signal types here
    # ============================================================================
    # Format: (min_val, max_val, hihi_val, hi_val, lo_val, lolo_val, hihi_alarm, hi_alarm, lo_alarm, lolo_alarm, state, unit)
    ALARM_CONFIG = {
        'ANALOG': {
            'min_val': 0,
            'max_val': 0,
            'hihi_val': 0.0,
            'hi_val': 0.0,
            'lo_val': 0.0,
            'lolo_val': 0.0,
            'hihi_alarm': 'ENABLED',
            'hi_alarm': 'ENABLED',
            'lo_alarm': 'ENABLED',
            'lolo_alarm': 'ENABLED',
            'state': 'N/D',
            'unit': 'Unit'
        },
        'DIGITAL': {
            'min_val': 'N/D',
            'max_val': 'N/D',
            'hihi_val': 'N/D',
            'hi_val': 'N/D',
            'lo_val': 'N/D',
            'lolo_val': 'N/D',
            'hihi_alarm': 'DISABLED',
            'hi_alarm': 'ENABLED',
            'lo_alarm': 'ENABLED',
            'lolo_alarm': 'DISABLED',
            'state': 'N/O',
            'unit': 'N/D'
        },
        'OTHER': {
            'min_val': 'N/D',
            'max_val': 'N/D',
            'hihi_val': 'N/D',
            'hi_val': 0,
            'lo_val': 0,
            'lolo_val': 'N/D',
            'hihi_alarm': 'DISABLED',
            'hi_alarm': 'ENABLED',
            'lo_alarm': 'ENABLED',
            'lolo_alarm': 'DISABLED',
            'state': 'N/D',
            'unit': 'N/D'
        }
    }
    # ============================================================================
    
    if udt_array_map is None:
        udt_array_map = {}
    if udt_alarm_signals is None:
        udt_alarm_signals = {}
    
    def get_alarm_values(signal_type: str, udt_type: str):
        """Get alarm values based on signal type from configuration.
        
        Returns: (min_val, max_val, hihi_val, hi_val, lo_val, lolo_val, hihi_alarm, hi_alarm, lo_alarm, lolo_alarm, state, unit)
        """
        signal_type_upper = str(signal_type).upper() if signal_type else ''
        udt_upper = str(udt_type).upper() if udt_type else ''
        
        # Determine signal classification
        is_analog = 'ANALOG' in udt_upper or 'ANALOG' in signal_type_upper or 'TANK' in udt_upper
        is_digital = 'DIGITAL' in signal_type_upper and 'ANALOG' not in signal_type_upper
        
        # Get config for this type
        if is_analog:
            cfg = ALARM_CONFIG['ANALOG']
        elif is_digital:
            cfg = ALARM_CONFIG['DIGITAL']
        else:
            cfg = ALARM_CONFIG['OTHER']
        
        return (cfg['min_val'], cfg['max_val'], cfg['hihi_val'], cfg['hi_val'], 
                cfg['lo_val'], cfg['lolo_val'], cfg['hihi_alarm'], cfg['hi_alarm'], 
                cfg['lo_alarm'], cfg['lolo_alarm'], cfg['state'], cfg['unit'])
    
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

    def base_from_sql_path(p):
        """Extract base tag from SCADA tag path.
        Keeps array indices (e.g., 'DB.Signal[0]') and nested properties (e.g., '.Alarm', '.Fault')
        """
        return str(p or '')

    def extract_core_base(p):
        """Extract core base tag (DB.TagName) from any SCADA path.
        Removes array indices and nested properties.
        E.g., 'DB.Signal[5].Alarm' -> 'DB.Signal'
        """
        p = str(p or '')
        # Remove array indices
        p_clean = re.sub(r'\[\d+\]', '', p)
        # Remove nested properties
        parts = p_clean.split('.')
        if len(parts) >= 2:
            return f"{parts[0]}.{parts[1]}"
        return p_clean

    # Maintain order of alarms as they appear in tabs
    alarm_order = []  # List of bases in tab order
    alarm_set = set()  
    base_to_area = {}  
    base_to_signal = {}  
    base_to_udt = {}  
    base_to_description = {}  
    base_to_origin = {}  
    
    total_rows_scanned = 0
    total_is_alarm_true = 0
    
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
            # Find the actual column names (flexible matching)
            data_block_col = next((col for col in sheet.columns if col.lower() in ['data block', 'db', 'block']), None)
            tag_name_col = next((col for col in sheet.columns if col.lower() in ['tag name', 'tag', 'tagname']), None)
            is_alarm_col = next((col for col in sheet.columns if col.lower() in ['is alarm', 'alarm']), None)
            origin_col = next((col for col in sheet.columns if col.lower() in ['origin', 'original', 'drawing signal', 'drawing', 'source', 'ref', 'reference']), None)
            signal_type_col = next((col for col in sheet.columns if col.lower() in ['signal type', 'signal', 'type']), None)
            udt_type_col = next((col for col in sheet.columns if col.lower() in ['udt type', 'udt', 'datatype']), None)
            description_col = next((col for col in sheet.columns if col.lower() in ['description', 'desc', 'remarks']), None)
            
            log_msg(f'  {name}: Scanning {len(sheet)} rows (DB={data_block_col}, Tag={tag_name_col}, Alarm={is_alarm_col})')
            total_rows_scanned += len(sheet)
            
            alarm_count = 0
            for idx, r in sheet.iterrows():
                is_alarm_val = r.get(is_alarm_col)
                if is_truthy(is_alarm_val):
                    total_is_alarm_true += 1
                    db = str(r.get(data_block_col) or '').strip()
                    tag = str(r.get(tag_name_col) or '').strip()
                    if db and tag:
                        base = f"{db}.{tag}"
                        if base not in alarm_set:
                            alarm_order.append(base)
                            alarm_set.add(base)
                        base_to_area[base] = name
                        alarm_count += 1
                        if signal_type_col and pd.notna(r.get(signal_type_col)):
                            base_to_signal[base] = str(r.get(signal_type_col)).strip()
                        if udt_type_col and pd.notna(r.get(udt_type_col)):
                            base_to_udt[base] = str(r.get(udt_type_col)).strip()
                        if description_col and pd.notna(r.get(description_col)):
                            base_to_description[base] = str(r.get(description_col)).strip()
                        if origin_col and pd.notna(r.get(origin_col)):
                            base_to_origin[base] = str(r.get(origin_col)).strip()
            
            if alarm_count > 0:
                log_msg(f'    ✓ Added {alarm_count} alarms from {name}')
        else:
            log_msg(f'    ✗ Missing required columns in {name}')
    
    # Also scan SCADA_SIGNAL sheet directly for rows marked Is Alarm = TRUE
    log_msg(f'\n  Also scanning SCADA_SIGNAL sheet for marked alarms...')
    scada_sheet = sheets.get('SCADA_SIGNAL', pd.DataFrame())
    has_is_alarm_scada = 'Is Alarm' in scada_sheet.columns or any(col.lower() == 'is alarm' for col in scada_sheet.columns)
    
    if has_is_alarm_scada and len(scada_sheet) > 0:
        is_alarm_col_scada = next((col for col in scada_sheet.columns if col.lower() == 'is alarm'), 'Is Alarm')
        scada_alarm_count = 0
        
        for idx, r in scada_sheet.iterrows():
            is_alarm_val = r.get(is_alarm_col_scada)
            if is_truthy(is_alarm_val):
                # Extract core base tag from Scada Tag Path (DB.TagName only)
                scada_path = str(r.get('Scada Tag Path', '') or '').strip()
                if scada_path:
                    base = extract_core_base(scada_path)
                    if base and base not in alarm_set:
                        alarm_order.append(base)
                        alarm_set.add(base)
                        scada_alarm_count += 1
                        # Get metadata from SCADA_SIGNAL row
                        if 'Signal Type' in scada_sheet.columns and pd.notna(r.get('Signal Type')):
                            base_to_signal[base] = str(r.get('Signal Type')).strip()
                        if 'UDT Type' in scada_sheet.columns and pd.notna(r.get('UDT Type')):
                            base_to_udt[base] = str(r.get('UDT Type')).strip()
                        if 'Description' in scada_sheet.columns and pd.notna(r.get('Description')):
                            base_to_description[base] = str(r.get('Description')).strip()
                        if 'Origin' in scada_sheet.columns and pd.notna(r.get('Origin')):
                            base_to_origin[base] = str(r.get('Origin')).strip()
        
        if scada_alarm_count > 0:
            log_msg(f'    ✓ Added {scada_alarm_count} additional alarms from SCADA_SIGNAL')
    
    log_msg(f'\n  SCAN SUMMARY: Scanned {total_rows_scanned} total rows, {total_is_alarm_true} marked as alarm, {len(alarm_set)} unique bases found')
    log_msg(f'  Origin/Drawing Signal mappings loaded: {len(base_to_origin)}')

    # BUILD base_to_udt_from_scada FIRST, before filtering
    # This must be done from ORIGINAL SCADA_SIGNAL to map bases to their actual UDT types
    base_to_udt_from_scada = {}
    original_sql_df = sheets['SCADA_SIGNAL'].copy()
    for _, row in original_sql_df.iterrows():
        core_base = extract_core_base(str(row.get('Scada Tag Path', '')))
        if core_base not in base_to_udt_from_scada:
            udt_type = row.get('UDT Type', '')
            if pd.notna(udt_type):
                base_to_udt_from_scada[core_base] = str(udt_type).strip()
    
    # First pass: identify which bases have matches in SCADA_SIGNAL (nested properties OR array elements)
    bases_with_nested_props = set()
    
    # Use udt_alarm_signals if provided, otherwise use backward compat suffixes
    if udt_alarm_signals:
        log_msg(f'  Using alarm signals from UDT mapping file')
        for base in alarm_set:
            # Get the ACTUAL UDT TYPE from SCADA_SIGNAL mapping
            actual_udt_type = base_to_udt_from_scada.get(base)
            
            # Fall back to extracting from base name
            if not actual_udt_type:
                if '.' in base:
                    actual_udt_type = base.split('.')[-1]
                else:
                    actual_udt_type = base
            
            # Check if this UDT is in the mapping file
            is_in_mapping = actual_udt_type in udt_alarm_signals
            
            # Check if this is a non-array UDT in mapping
            is_non_array = actual_udt_type in udt_array_map and not udt_array_map[actual_udt_type]
            
            # For non-arrays: include if UDT is in mapping (these don't have nested properties)
            if is_non_array:
                bases_with_nested_props.add(base)
                log_msg(f'    Including non-array UDT: {actual_udt_type}')
                continue
            
            alarm_signals = udt_alarm_signals.get(actual_udt_type, set())
            if not alarm_signals:
                if is_in_mapping:
                    log_msg(f'    Skipping {base} - {actual_udt_type} in mapping but no alarm signals')
                continue
            
            # For arrays: check if ANY path matches this base (with or without suffixes)
            found_match = False
            for _, row in sql_df.iterrows():
                scada_path = str(row.get('Scada Tag Path', ''))
                core_base_no_index = re.sub(r'\[\d+\]', '', scada_path)
                
                # Check for nested property suffix
                for signal_type in alarm_signals:
                    suffix = f'.{signal_type}' if not signal_type.startswith('.') else signal_type
                    if core_base_no_index == base + suffix:
                        bases_with_nested_props.add(base)
                        found_match = True
                        break
                
                # Also check if base itself matches (for arrays without nested properties)
                if not found_match and core_base_no_index == base:
                    bases_with_nested_props.add(base)
                    found_match = True
                    break
                
                # Check for direct array element match (DB.TAG[0] where base=DB.TAG)
                if not found_match:
                    base_with_index = re.match(r'^' + re.escape(base) + r'\[\d+\]', scada_path)
                    if base_with_index:
                        bases_with_nested_props.add(base)
                        found_match = True
                        break
                
                if found_match:
                    break
            
            # If UDT is in mapping but no SCADA_SIGNAL rows found, still include it
            # (it might only be in area tabs)
            if not found_match and is_in_mapping:
                bases_with_nested_props.add(base)
                log_msg(f'    Including {base} - UDT {actual_udt_type} in mapping (not found in SCADA_SIGNAL, will use area tab data)')
    else:
        # Backward compatibility: use hardcoded suffixes
        log_msg(f'  No UDT mapping provided, using default suffixes')
        required_suffixes = ['.Status', '.Alarm', '.Fault', '.PortAlarms', '.HiAlarm', '.LoAlarm', '.HiHiAlarm', '.LoLoAlarm', '.AckAlarm', '.AckFault', '.AckPortAlarms']
        for _, row in sql_df.iterrows():
            scada_path = str(row.get('Scada Tag Path', ''))
            core_base_no_index = re.sub(r'\[\d+\]', '', scada_path)
            
            for base in alarm_set:
                # Check for nested property suffix
                for suffix in required_suffixes:
                    if core_base_no_index == base + suffix:
                        bases_with_nested_props.add(base)
                        break
                
                # Check for direct array element match (DB.TAG[0] where base=DB.TAG)
                if base not in bases_with_nested_props:
                    base_with_index = re.match(r'^' + re.escape(base) + r'\[\d+\]', scada_path)
                    if base_with_index:
                        bases_with_nested_props.add(base)
    
    # Keep ALL bases from area tabs + add any new ones found in SCADA_SIGNAL
    # Don't remove bases just because they don't have nested properties
    
    # Merge: keep area tab bases + add SCADA_SIGNAL bases with nested properties
    new_bases_from_scada = bases_with_nested_props - alarm_set  # Only NEW bases found in SCADA
    alarm_set = alarm_set | bases_with_nested_props  # Union: keep all
    
    # Add new bases to alarm_order (in same order they appear)
    for base in sorted(new_bases_from_scada):
        if base not in alarm_order:
            alarm_order.append(base)
    
    # Remove any duplicates in alarm_order while preserving order
    seen_in_order = set()
    alarm_order_deduped = []
    for base in alarm_order:
        if base not in seen_in_order:
            alarm_order_deduped.append(base)
            seen_in_order.add(base)
    alarm_order = alarm_order_deduped
    
    def matches_alarm_base(scada_path, base, is_array_base=False, has_alarm_fields=False, udt_type_override=None):
        """Check if a SCADA path belongs to an alarmed base tag.
        Handles patterns like:
        - DB.TAG[0].Property (index then property)
        - DB.TAG.Property[0] (property then index)  
        - DB.TAG[0] (array element without nested property) ← NEW
        - DB.Instance.Property[0] (instance name then property with index)
        """
        # Remove array indices to normalize the path
        core_base_no_index = re.sub(r'\[\d+\]', '', scada_path)
        
        # Use the actual UDT type if provided (from SCADA_SIGNAL), otherwise extract from base
        udt_name = udt_type_override
        
        # If not provided, try to extract from base (last part after dot)
        if not udt_name:
            if '.' in base:
                udt_name = base.split('.')[-1]
            else:
                udt_name = base
        
        # Get which signal types should be exported for this UDT
        alarm_signals_for_udt = udt_alarm_signals.get(udt_name, set())
        
        # If UDT mapping is being used but this UDT is not in it AND no default suffixes match,
        # only then reject it. But first try default suffixes for any missing signal types.
        if not alarm_signals_for_udt:
            # Use default suffixes as fallback for backward compatibility
            alarm_signals_for_udt = ['.Status', '.Alarm', '.Fault', '.PortAlarm', '.HiAlarm', '.LoAlarm', '.HiHiAlarm', '.LoLoAlarm', '.AckAlarm', '.AckFault', '.AckPortAlarms']
        
        # Check if this is a non-array UDT
        is_non_array = udt_name in udt_array_map and not udt_array_map[udt_name]
        
        if is_non_array:
            # For non-arrays: ONLY match the base itself (no suffixes like .Status, .Alarm, etc.)
            if core_base_no_index == base:
                return True
            return False
        else:
            # For arrays, check multiple patterns:
            # Pattern 1: Nested property match - DB.TAG[0].Property → core_base_no_index = DB.TAG.Property
            for signal_type in alarm_signals_for_udt:
                suffix = f'.{signal_type}' if not signal_type.startswith('.') else signal_type
                if core_base_no_index == base + suffix:
                    return True
            
            # Pattern 2: Just the base itself (arrays without nested properties)
            if core_base_no_index == base:
                return True
            
            # Pattern 3: Array element with index - DB.TAG[0] matches base=DB.TAG
            # This handles area tab alarms that appear as arrays in SCADA_SIGNAL
            base_with_index = re.match(r'^' + re.escape(base) + r'\[\d+\]', scada_path)
            if base_with_index:
                return True
            
            return False


    log_msg(f'  Filtering {len(sql_df)} SCADA rows to {len(alarm_set)} alarms...')
    
    def is_array_udt(base):
        """Check if a base tag is an array UDT.
        Priority:
        1. Look up base in base_to_udt_from_scada to get actual UDT TYPE
        2. Check if that UDT TYPE is in udt_array_map (from imported file if provided)
        3. Fall back to checking if 'ARRAY' or '[]' in UDT Type string
        """
        # First try to get the actual UDT TYPE from SCADA_SIGNAL
        actual_udt_type = base_to_udt_from_scada.get(base)
        
        if actual_udt_type and udt_array_map:
            # Check if this actual UDT type is in the mapping
            if actual_udt_type in udt_array_map:
                return udt_array_map[actual_udt_type]
        
        # Fall back to checking UDT Type string for ARRAY pattern
        if actual_udt_type:
            return 'ARRAY' in str(actual_udt_type).upper() or '[]' in str(actual_udt_type).upper()
        
        # Last resort: check base_to_udt
        udt = base_to_udt.get(base, '')
        return 'ARRAY' in str(udt).upper() or '[]' in str(udt).upper()
    
    # Build a map of which bases have alarm fields
    base_has_alarm_fields = {}
    alarm_cols = ['HiAlarm', 'LoAlarm', 'HiHiAlarm', 'LoLoAlarm']
    for base in alarm_set:
        base_has_alarm_fields[base] = False
    
    # Separate array and non-array alarms
    array_alarms = {base for base in alarm_set if is_array_udt(base)}
    non_array_alarms = {base for base in alarm_set if not is_array_udt(base)}
    
    log_msg(f'  Looking for array alarms: {list(array_alarms)[:3]}...')
    log_msg(f'\n  UDT TYPE CLASSIFICATION:')
    log_msg(f'  Array alarms: {len(array_alarms)} - {sorted(list(array_alarms))}')
    log_msg(f'  Non-array alarms: {len(non_array_alarms)} - {sorted(list(non_array_alarms))}')
    
    # For each array alarm, show what UDT type it maps to
    log_msg(f'\n  ARRAY UDT DETAILS:')
    for base in sorted(array_alarms):
        udt_from_mapping = None
        udt_from_scada = base_to_udt_from_scada.get(base)
        parts = base.split('.')
        if len(parts) >= 2:
            instance_name = parts[-1]
            if instance_name in udt_array_map:
                udt_from_mapping = instance_name
        
        log_msg(f'    {base}:')
        log_msg(f'      from mapping: {udt_from_mapping}')
        log_msg(f'      from SCADA: {udt_from_scada}')
    if udt_alarm_signals:
        log_msg(f'  ✓ Using UDT mapping with {len(udt_alarm_signals)} UDTs and alarm signal definitions')
        for udt_name, signals in list(udt_alarm_signals.items())[:5]:
            log_msg(f'    {udt_name}: {", ".join(sorted(signals))}')
    
    # Show sample of UDT types
    udt_types_found = {}
    for base, udt in base_to_udt.items():
        udt_key = str(udt).strip() if udt else 'EMPTY'
        udt_types_found[udt_key] = udt_types_found.get(udt_key, 0) + 1
    
    log_msg(f'  UDT Type distribution:')
    for udt_type, count in sorted(udt_types_found.items(), key=lambda x: -x[1])[:10]:
        is_arr = 'ARRAY' in str(udt_type).upper() or '[]' in str(udt_type).upper()
        log_msg(f'    {udt_type}: {count} alarms (array={is_arr})')
    
    if array_alarms:
        for base in list(array_alarms)[:5]:  # Show first 5
            log_msg(f'    Array: {base} (UDT: {base_to_udt.get(base, "N/A")})')
    if non_array_alarms:
        for base in list(non_array_alarms)[:5]:  # Show first 5
            log_msg(f'    Non-array: {base} (UDT: {base_to_udt.get(base, "N/A")})')
    
    # Filter SCADA_SIGNAL to include base tags + array indices + nested properties
    def belongs_to_alarm(scada_path):
        """Check if a SCADA path belongs to any alarmed base tag"""
        # Skip any paths with 'ack' in the tag name (case-insensitive)
        if 'ack' in scada_path.lower():
            return False
        
        for base in alarm_set:
            is_array = is_array_udt(base)
            has_alarm_fields = base_has_alarm_fields.get(base, False)
            # Get the actual UDT Type from SCADA_SIGNAL for this path
            core_base = extract_core_base(scada_path)
            udt_type = base_to_udt_from_scada.get(core_base)
            if matches_alarm_base(scada_path, base, is_array_base=is_array, has_alarm_fields=has_alarm_fields, udt_type_override=udt_type):
                return True
        
        # If rejected, log why (for debugging)
        if 'PortAlarms' in str(scada_path) or 'AckPortAlarms' in str(scada_path) or '[' in str(scada_path):
            core_base = extract_core_base(scada_path)
            log_msg(f'      REJECT: {scada_path[:80]}')
            log_msg(f'        core_base: {core_base}')
            log_msg(f'        in alarm_set? {core_base in alarm_set}')
            log_msg(f'        udt_type_from_scada: {base_to_udt_from_scada.get(core_base, "NOT FOUND")}')
            udt_type = base_to_udt_from_scada.get(core_base)
            if udt_type:
                log_msg(f'        signals for {udt_type}: {udt_alarm_signals.get(udt_type, "NOT IN MAPPING")}')
        
        return False
    
    sql_df['__base'] = sql_df['Scada Tag Path'].apply(base_from_sql_path)
    sql_df['__belongs_to_alarm'] = sql_df['Scada Tag Path'].apply(belongs_to_alarm)
    
    sql_df = sql_df[sql_df['__belongs_to_alarm']].copy()
    def extract_array_index(tag_path):
        """Extract numeric array index from tag path (e.g., 'DB.Signal[5]' -> 5)"""
        match = re.search(r'\[(\d+)\]', str(tag_path))
        return int(match.group(1)) if match else float('inf')
    
    # Add base tag for nested properties (for grouping purposes)
    def get_base_for_nested(scada_path, base_from_path):
        """For nested properties, return the original base tag"""
        core_base = extract_core_base(scada_path)
        udt_type = base_to_udt_from_scada.get(core_base)
        for base in alarm_set:
            is_array = is_array_udt(base)
            has_alarm_fields = base_has_alarm_fields.get(base, False)
            if matches_alarm_base(scada_path, base, is_array_base=is_array, has_alarm_fields=has_alarm_fields, udt_type_override=udt_type):
                return base
        return base_from_path
    
    # Use list comprehension instead of apply to avoid pandas assignment issues
    base_for_group_list = [
        get_base_for_nested(scada_path, base_path)
        for scada_path, base_path in zip(sql_df['Scada Tag Path'], sql_df['__base'])
    ]
    sql_df['__base_for_group'] = base_for_group_list
    
    # Update base_to_udt from actual SCADA_SIGNAL rows
    if 'UDT Type' in sql_df.columns:
        for base, group in sql_df.groupby('__base_for_group'):
            udt_type = group['UDT Type'].iloc[0]
            if pd.notna(udt_type):
                base_to_udt[base] = str(udt_type).strip()
    
    rows_to_keep = []
    for base, group in sql_df.groupby('__base_for_group'):
        # Check if this group actually contains array indices in the paths
        has_array_indices = any('[' in str(path) for path in group['Scada Tag Path'])
        is_arr = has_array_indices or is_array_udt(base)
        if is_arr:
            # For array types, keep all elements sorted by array index
            group['__sort_idx'] = group['Scada Tag Path'].apply(extract_array_index)
            group = group.sort_values('__sort_idx')
            group = group.drop('__sort_idx', axis=1)
            rows_to_keep.append(group)
        else:
            # For non-array types, keep only first row (dedup by base tag)
            rows_to_keep.append(group.iloc[[0]])
    
    sql_df = pd.concat(rows_to_keep, ignore_index=True) if rows_to_keep else sql_df.iloc[0:0]
    sql_df = sql_df.reset_index(drop=True)

    out_df = sql_df.copy()
    out_df['Interlock'] = ''

    if interlocks:
        for tag, val in interlocks.items():
            mask = out_df['Scada Tag Path'].astype(str) == str(tag)
            out_df.loc[mask, 'Interlock'] = val

    # Build CSV in tab order
    now_iso = "NULL"
    csv_rows = []
    
    # Track which bases were actually found in SCADA_SIGNAL
    bases_exported = set()
    
    for base in alarm_order:
        sql_path = ''
        db = base.split('.')[0] if '.' in base else ''
        tag = base.split('.')[1] if '.' in base else ''
        
        # Get all rows belonging to this base (includes array elements + nested properties)
        matching_rows = sql_df[sql_df['__base_for_group'] == base] if '__base_for_group' in sql_df.columns else pd.DataFrame()
        
        if not matching_rows.empty:
            bases_exported.add(base)
        
        if not matching_rows.empty:
            # For array UDTs, keep all elements in order; for non-array, keep all nested properties
            for _, row in matching_rows.iterrows():
                sql_path = str(row.get('Scada Tag Path', '') or '')
                # Extract tag part with nested properties and array indices
                # E.g., 'DB.FIRE_DETECT[0].Alarm' -> 'FIRE_DETECT[0].Alarm' (for arrays)
                # E.g., 'DB.FIRE_DETECT.Status' -> 'FIRE_DETECT' (for non-arrays, remove suffix)
                parts = sql_path.split('.', 1)  # Split on first dot only
                full_tag_part = parts[1] if len(parts) > 1 else sql_path
                
                # Check if this is an array - look at the actual path data (more reliable)
                is_this_array = '[' in sql_path or is_array_udt(base)
                
                # For non-arrays: remove any nested properties (suffixes like .Status, .Alarm, etc.)
                if not is_this_array:
                    # Remove anything after the last array index or property
                    # E.g., 'FIRE_DETECT.Status' -> 'FIRE_DETECT'
                    # E.g., 'FIRE_DETECT[0].Status' -> 'FIRE_DETECT[0]'
                    full_tag_part = re.sub(r'\.[A-Za-z][A-Za-z0-9]*$', '', full_tag_part)
                
                # Get signal type: prefer area tab value, fall back to SCADA_SIGNAL
                signal_type = base_to_signal.get(base, '')  # Get from area tabs first
                if not signal_type:  # If not in area tabs, get from SCADA_SIGNAL row
                    signal_type = str(row.get('Signal Type', '') or '').strip()
                
                
                # For arrays: ALWAYS use SCADA_SIGNAL description (one per array element)
                # For non-arrays: use area tab description
                if is_this_array:
                    description = str(row.get('Description', '') or '').strip()
                    if not description or description.lower() == 'nan':
                        description = base_to_description.get(base, '').strip()
                else:
                    description = base_to_description.get(base, '').strip()
                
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
                min_val, max_val, hihi_val, hi_val, lo_val, lolo_val, hihi_alarm, hi_alarm, lo_alarm, lolo_alarm, state, unit = get_alarm_values(signal_type, udt_type)
                
                array_idx = extract_array_index(sql_path)
                csv_rows.append({
                    'ID': len(csv_rows) + 1,
                    'Description': description,
                    'Status': 'NORMAL',
                    'State': state,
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
                    'Unit': unit,
                    'Group': base_to_area.get(base, ''),
                    'TagName': full_tag_part,
                    'DBName': db,
                    'SignalType': signal_type,
                    'DrawingSignal': original_val,
                    'Interlock': 0,
                    'LastUpdated': now_iso,
                    '__array_idx': array_idx,
                    '__is_array_type': is_array_udt(base)
                })
        else:
            # Base not found in SCADA_SIGNAL - create single row for it
            bases_exported.add(base)  # Prevent duplicate addition in bases_missing
            signal_type = base_to_signal.get(base, '')
            original_val = base_to_origin.get(base, '').strip()
            if not original_val:
                original_val = 'N/D'
            
            udt_type = base_to_udt.get(base, '')
            min_val, max_val, hihi_val, hi_val, lo_val, lolo_val, hihi_alarm, hi_alarm, lo_alarm, lolo_alarm, state, unit = get_alarm_values(signal_type, udt_type)
            
            csv_rows.append({
                'ID': len(csv_rows) + 1,
                'Description': base_to_description.get(base, '').replace(' ACK', '').rstrip(),
                'Status': 'NORMAL',
                'State': state,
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
                'Unit': unit,
                'Group': base_to_area.get(base, ''),
                'TagName': tag,
                'DBName': db,
                'SignalType': signal_type,
                'DrawingSignal': original_val,
                'Interlock': 0,
                'LastUpdated': now_iso,
                '__array_idx': float('inf'),
                '__is_array_type': is_array_udt(base)
            })
    
    # Handle bases that are in alarm_set but weren't exported (not in SCADA_SIGNAL)
    bases_missing = alarm_set - bases_exported
    if bases_missing:
        for base in sorted(bases_missing):
            db = base.split('.')[0] if '.' in base else ''
            tag = base.split('.')[1] if '.' in base else ''
            
            signal_type = base_to_signal.get(base, '')
            original_val = base_to_origin.get(base, '').strip()
            if not original_val:
                original_val = 'N/D'
            
            udt_type = base_to_udt.get(base, '')
            min_val, max_val, hihi_val, hi_val, lo_val, lolo_val, hihi_alarm, hi_alarm, lo_alarm, lolo_alarm, state, unit = get_alarm_values(signal_type, udt_type)
            
            csv_rows.append({
                'ID': len(csv_rows) + 1,
                'Description': base_to_description.get(base, '').replace(' ACK', '').rstrip(),
                'Status': 'NORMAL',
                'State': state,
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
                'Unit': unit,
                'Group': base_to_area.get(base, ''),
                'TagName': tag,
                'DBName': db,
                'SignalType': signal_type,
                'DrawingSignal': original_val,
                'Interlock': 0,
                'LastUpdated': now_iso,
                '__array_idx': float('inf'),
                '__is_array_type': is_array_udt(base)
            })

    # Separate arrays and non-arrays
    array_rows = [row for row in csv_rows if row.get('__is_array_type', False)]
    non_array_rows = [row for row in csv_rows if not row.get('__is_array_type', False)]
    
    # Define signal type category priority
    def get_signal_type_category(signal_type):
        """Return priority (0-4) for signal type sorting"""
        signal_type = str(signal_type).upper() if signal_type else ''
        if 'ANALOG' in signal_type or 'ANL' in signal_type:
            return (0, 'ANALOG')
        elif 'DIGITAL' in signal_type or 'DIG' in signal_type:
            return (1, 'DIGITAL')
        elif 'COMM' in signal_type:
            return (2, 'COMM')
        elif 'CALCULATED' in signal_type or 'CALC' in signal_type:
            return (3, 'CALCULATED')
        else:
            return (4, 'OTHER')
    
    # For arrays: group by (base tag + property), sort indices within each, then sort groups by category, area, db
    if array_rows:
        def extract_array_base_and_prop(tag_name):
            """Extract base tag and property from TagName.
            E.g., 'FIRE_DETECT[0].Alarm' -> ('FIRE_DETECT', 'Alarm')
            E.g., 'FIRE_DETECT[0]' -> ('FIRE_DETECT', '')
            """
            # Remove array indices first
            without_indices = re.sub(r'\[\d+\]', '', str(tag_name))
            parts = without_indices.split('.')
            if len(parts) > 1:
                return parts[0], '.'.join(parts[1:])  # base, property
            else:
                return without_indices, ''
        
        # Group by (base, property) to keep TAG.ALARM and TAG.FAULT separate
        array_groups = {}
        for row in array_rows:
            tag_name = row.get('TagName', '')
            base, prop = extract_array_base_and_prop(tag_name)
            key = (base, prop)
            if key not in array_groups:
                array_groups[key] = []
            array_groups[key].append(row)
        
        # Sort indices within each (base, property) group
        for (base, prop) in array_groups.keys():
            group = array_groups[(base, prop)]
            group.sort(key=lambda row: row.get('__array_idx', float('inf')))
        
        # Sort the GROUPS by category, area, db (using first row of each group)
        sorted_group_keys = sorted(
            array_groups.keys(),
            key=lambda key: (
                get_signal_type_category(array_groups[key][0].get('SignalType', ''))[0],
                array_groups[key][0].get('Group', ''),
                array_groups[key][0].get('DBName', '')
            )
        )
        
        # Build final array by concatenating sorted groups
        sorted_array_rows = []
        for key in sorted_group_keys:
            sorted_array_rows.extend(array_groups[key])
        
        array_rows = sorted_array_rows
    
    # Sort non-array rows by signal type category, then area, then db
    def sort_key_all(row):
        category = get_signal_type_category(row.get('SignalType', ''))[0]
        return (category, row.get('Group', ''), row.get('DBName', ''))
    
    non_array_rows.sort(key=sort_key_all)
    
    # Combine back: arrays (already sorted by groups) + non-arrays
    csv_rows = array_rows + non_array_rows
    
    # Remove the temporary fields before export
    for row in csv_rows:
        row.pop('__array_idx', None)
        row.pop('__is_array_type', None)
    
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
