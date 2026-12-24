import copy
import queue
import threading
import json
import math
import os
import shutil
import subprocess
import sys
from time import perf_counter
from datetime import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
from credential_store import load_token, save_token
# Keep report-generation dependencies out of the GUI startup path.
CONFIG_DIR = (Path(sys.executable).resolve().parent if getattr(sys, 'frozen', False)
              else Path(__file__).resolve().parent)
CONFIG_PATH = CONFIG_DIR / 'config.json' 

UNIT_INCHES = {'inch': 1.0, 'cm': 1 / 2.54, 'mm': 1 / 25.4}
DIMENSION_PATHS = [('report_settings', 'gutter'), ('report_settings', 'image_cell_padding')]
DIMENSION_PATHS += [('report_settings', 'page_margins', side) for side in ('top', 'bottom', 'left', 'right')]
DIMENSION_PATHS += [('report_settings', 'table_column_widths', i) for i in range(6)]

def friendly_report_error(error):
    """Provide actionable messages without exposing API tokens or response bodies."""
    import requests
    if isinstance(error, requests.HTTPError):
        status = error.response.status_code if error.response is not None else None
        messages = {
            400: 'Jira rejected the request. Check the JQL query and configured fields.',
            401: 'Jira authentication failed. Check your email and API token.',
            403: 'Access denied. Check your Jira project and attachment permissions.',
            404: 'Jira endpoint or attachment not found. Check the API URL.',
            429: 'Jira rate limit reached. Retries were unsuccessful. Try again later or reduce download workers.',
            500: 'Jira server error. Please try again later.',
            502: 'Jira gateway error. Please try again later.',
            503: 'Jira service unavailable. Please try again later.',
            504: 'Jira gateway timeout. Please try again later.',
        }
        return messages.get(status, f'Jira HTTP error ({status}). Please check the connection and settings.')
    if isinstance(error, requests.Timeout):
        return 'Connection to Jira timed out after retries. Check the network and try again.'
    if isinstance(error, requests.ConnectionError):
        return 'Unable to connect to Jira after retries. Check your internet connection or VPN.'
    if isinstance(error, PermissionError):
        return 'Cannot write the report. Close the DOCX if it is open in Word and check folder permissions.'
    if isinstance(error, FileNotFoundError):
        return 'Required file not found: ' + str(error.filename or 'Check the status mapping and output paths.')
    return str(error)

def convert_dimensions(data, new_unit):
    result = copy.deepcopy(data)
    old_unit = result['report_settings']['page_unit']
    factor = UNIT_INCHES[old_unit] / UNIT_INCHES[new_unit]
    for path in DIMENSION_PATHS:
        target = result
        for key in path[:-1]: target = target[key]
        target[path[-1]] = round(float(target[path[-1]]) * factor, 6)
    result['report_settings']['page_unit'] = new_unit
    return result

DEFAULTS_PATH = CONFIG_DIR / 'config_defaults.json'

def read(path, default=None):
    if not path.exists() and default is not None:
        return default
    with path.open(encoding='utf-8') as f:
        return json.load(f)

def save(path, data):
    temp = path.with_suffix(path.suffix + '.tmp')
    try:
        temp.write_text(json.dumps(data, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
        os.replace(temp, path)
    finally:
        if temp.exists(): temp.unlink()

def validate(d):
    s,r,v = d['data_sources'],d['report_settings'],d['dev_tools']
    for key in ('url','jql','data_fields','mapping_file'):
        if not s[key].strip(): 
            raise ValueError('Data Sources: ' + key + ' is required')
    if not 1 <= s['max_results'] <= 10000: 
        raise ValueError('Max Results must be 1-10000')
    for key in ('font_size','title_font_size'):
        if not 1 <= r[key] <= 200: 
            raise ValueError(key + ' must be 1-200')
    if not r['font_name'].strip() or not r['report_title'].strip(): 
        raise ValueError('Font and title are required')
    if r['page_orientation'] not in ('landscape','portrait'): 
        raise ValueError('Invalid orientation')
    if r['page_unit'] not in ('inch','cm','mm'): 
        raise ValueError('Invalid unit')
    if r['gutter_position'] not in ('left','top'): 
        raise ValueError('Invalid gutter position')
    widths=r['table_column_widths']
    if len(widths)!=6 or any(not math.isfinite(x) or x<=0 for x in widths): 
        raise ValueError('Six positive column widths required')
    numbers=list(r['page_margins'].values())+[r['gutter'],r['image_cell_padding']]
    if any(not math.isfinite(x) or x<0 for x in numbers): 
        raise ValueError('Margins, gutter and padding cannot be negative')
    if r['image_cell_padding']>=min(widths[4:]): 
        raise ValueError('Image padding exceeds content width')
    if len(r['table_headers'])!=6 or any(not x.strip() for x in r['table_headers']): 
        raise ValueError('Six headers required')
    workers = v.get('image_download_workers', 4)
    if isinstance(workers, bool) or not isinstance(workers, int) or not 1 <= workers <= 8:
        raise ValueError('Image Download Workers must be an integer from 1 to 8')
    if not v['folder'].strip() or not v['settings_file'].strip(): 
        raise ValueError('Dev paths required')

class Editor:
    def __init__(self, host):
        self.saved=read(CONFIG_PATH)
        self.saved['dev_tools'].setdefault('image_download_workers', 4)
        self.fields={}; self.locked=[]
        self.tabs=ttk.Notebook(host); self.tabs.pack(fill='both',expand=True)
        self._switching = False
        self.sources=self.tab('Data Sources'); self.report=self.tab('Report Settings'); self.dev=self.tab('Dev Tools')
        self.unlock=tk.BooleanVar(value=False)
        ttk.Label(self.sources,text='Advanced: changing Jira sources may break retrieval.',foreground='#996000').pack(anchor='w',pady=5)
        ttk.Checkbutton(self.sources,text='Unlock Advanced Settings',variable=self.unlock,command=self.lock_sources).pack(anchor='w')
        for key,label,multi in [('url','Jira API URL',False),('jql','JQL Query',True),('max_results','Max Results',False),('data_fields','Data Fields',True),('mapping_file','Mapping File',False)]:
            self.field(self.sources,('data_sources',key),label,multi=multi,locked=True)
        for key,label,options in [('report_title','Report Title',None),('font_name','Font Name',None),('font_size','Font Size (pt)',None),('title_font_size','Title Size (pt)',None),('page_orientation','Orientation',['landscape','portrait']),('page_unit','Margin Unit',['inch','cm','mm']),('gutter','Gutter',None),('gutter_position','Gutter Position',['left','top']),('image_cell_padding','Image Padding (inches)',None)]:
            self.field(self.report,('report_settings',key),label,options=options)
        ttk.Label(self.report,text='Margins (selected unit)').pack(anchor='w',pady=8)
        for side in ('top','bottom','left','right'):
            self.field(self.report,('report_settings','page_margins',side),side.title()+' Margin')
        headers=['No.','Report Date','Reporter','Status','Reported Issue and Comment','ASL Reply']
        ttk.Label(self.report,text='Column widths (inches)').pack(anchor='w',pady=8)
        for i,name in enumerate(headers): self.field(self.report,('report_settings','table_column_widths',i),name)
        ttk.Label(self.report,text='Table headers').pack(anchor='w',pady=8)
        for i,name in enumerate(headers): self.field(self.report,('report_settings','table_headers',i),'Header '+str(i+1))
        self.field(self.dev,('dev_tools','debug'),'Debug Mode',boolean=True)
        self.field(self.dev,('dev_tools','folder'),'Folder')
        self.field(self.dev,('dev_tools','settings_file'),'Credential Settings File')
        self.field(self.dev,('dev_tools','image_download_workers'),
                   'Image Download Workers (1-8)', options=[str(n) for n in range(1, 9)])
        ttk.Label(self.dev,text='Cleanup actions permanently delete files.').pack(anchor='w',pady=12)
        ttk.Button(self.dev,text='Build EXE',command=self.build_exe).pack(anchor='w',pady=4)
        ttk.Button(self.dev,text='Clear Build Files',command=self.clear_build).pack(anchor='w',pady=4)
        ttk.Button(self.dev,text='Clear Generated Data',command=self.clear_data).pack(anchor='w',pady=4)
        bar=ttk.Frame(host,padding=8);bar.pack(fill='x')
        for title,fn in [('Save Settings',self.save),('Reset Changes',self.reset),('Restore Defaults',self.restore)]:
            ttk.Button(bar,text=title,command=fn).pack(side='left',padx=4)
        self.populate(self.saved)
        self._display_unit = self.saved['report_settings']['page_unit']
        self._saved_snapshot = self.field_snapshot()
        self.fields[('report_settings','page_unit')][1].trace_add('write', self.on_unit_change)

    def on_unit_change(self, *_):
        if getattr(self, '_converting', False): return
        new_unit = self.fields[('report_settings', 'page_unit')][1].get()
        old_unit = getattr(self, '_display_unit', new_unit)
        if new_unit == old_unit or new_unit not in UNIT_INCHES: return
        try:
            values = {}
            for path in DIMENSION_PATHS:
                widget, var, multi = self.fields[path]
                value = float(var.get())
                if not math.isfinite(value): raise ValueError('Enter valid dimensions before changing unit')
                values[path] = round(value * UNIT_INCHES[old_unit] / UNIT_INCHES[new_unit], 6)
        except ValueError as error:
            self._converting = True
            self.fields[('report_settings', 'page_unit')][1].set(old_unit)
            self._converting = False
            messagebox.showerror('Unit Conversion', str(error))
            return
        self._converting = True
        for path, value in values.items(): self.fields[path][1].set(str(value))
        self._display_unit = new_unit
        self._converting = False

    def tab(self,title):
        frame=ttk.Frame(self.tabs);self.tabs.add(frame,text=title)
        canvas=tk.Canvas(frame,highlightthickness=0)
        scroll=ttk.Scrollbar(frame,orient='vertical',command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right',fill='y');canvas.pack(side='left',fill='both',expand=True)
        body=ttk.Frame(canvas,padding=12);wid=canvas.create_window((0,0),window=body,anchor='nw')
        body.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda e:canvas.itemconfigure(wid,width=e.width))
        return body

    def field(self,parent,path,label,multi=False,options=None,boolean=False,locked=False):
        row=ttk.Frame(parent);row.pack(fill='x',pady=3)
        ttk.Label(row,text=label,width=29).pack(side='left')
        var=tk.BooleanVar() if boolean else tk.StringVar()
        if boolean: 
            w=ttk.Checkbutton(row,variable=var)
        elif multi: 
            w=tk.Text(row,height=3,width=45,wrap='word')
        elif options: 
            w=ttk.Combobox(row,textvariable=var,values=options,state='readonly')
        else: 
            w=ttk.Entry(row,textvariable=var)
        w.pack(side='left',fill='x',expand=True)
        self.fields[path]=(w,var,multi)
        if locked:
            self.locked.append((w,multi))

    def lock_sources(self):
        for w,multi in self.locked:
            w.configure(state='normal' if self.unlock.get() else 'disabled')

    def populate(self,data):
        self._converting = True
        for w,_ in self.locked:w.configure(state='normal')
        for path,(w,var,multi) in self.fields.items():
            value=data
            for key in path:value=value[key]
            if multi:
                w.delete('1.0','end');w.insert('1.0',str(value))
            else:
                var.set(value)
        self.lock_sources()
        self._display_unit = data['report_settings']['page_unit']

    def field_snapshot(self):
        return {path: (w.get('1.0', 'end-1c') if multi else var.get())
                for path, (w, var, multi) in self.fields.items()}

    def has_unsaved_changes(self):
        return self.field_snapshot() != self._saved_snapshot

    def confirm_navigation(self):
        if not self.has_unsaved_changes():
            return True
        choice = messagebox.askyesnocancel(
            'Unsaved Configuration Changes',
            'You have unsaved configuration changes.\n\n'
            'Yes: Save changes\nNo: Discard changes\nCancel: Stay here')
        if choice is None:
            return False
        if choice:
            return self.save(show_message=False)
        self.reset()
        return True

    def on_inner_tab_changed(self, event=None):
        if self._switching:
            return
        new_tab = self.tabs.select()
        if new_tab == self._active_tab:
            return
        if self.confirm_navigation():
            self._active_tab = new_tab
        else:
            self._switching = True
            self.tabs.select(self._active_tab)
            self._switching = False

    def collect(self):
        data=copy.deepcopy(self.saved)
        for path,(w,var,multi) in self.fields.items():
            original=data
            for key in path:
                original=original[key]
            raw=w.get('1.0','end-1c').strip() if multi else var.get()
            if isinstance(original,bool):value=bool(raw)
            elif isinstance(original,int):value=int(raw)
            elif isinstance(original,float):value=float(raw)
            else:value=str(raw).strip()
            target=data
            for key in path[:-1]:target=target[key]
            target[path[-1]]=value
        validate(data)
        return data

    def save(self, show_message=True):
        try:
            data = self.collect()
            # Preserve preferences changed by the Generate Report tab since editor initialization.
            current = read(CONFIG_PATH)
            data['ui_preferences'] = current.get('ui_preferences', {'delete_attachments_after_generation': False})
            save(CONFIG_PATH, data)
            self.saved = copy.deepcopy(data)
            self._saved_snapshot = self.field_snapshot()
            if show_message:
                messagebox.showinfo('Saved', 'config.json saved. Changes apply on next generation.')
            return True
        except (ValueError, KeyError, TypeError, OSError) as error:
            messagebox.showerror('Invalid Settings', str(error))
            return False

    def reset(self):
        self.populate(self.saved)
        self._saved_snapshot = self.field_snapshot()

    def restore(self):
        if not messagebox.askyesno('Restore Defaults','Load original defaults? Click Save to apply.'):return
        try:
            data=read(DEFAULTS_PATH);data['dev_tools'].setdefault('image_download_workers', 4);validate(data);self.populate(data)
        except (OSError,ValueError,KeyError) as e:messagebox.showerror('Restore Defaults',str(e))

    def build_exe(self):
        if getattr(sys, 'frozen', False):
            messagebox.showwarning('Build EXE', 'Build EXE is only available when running from Python source.')
            return
        if os.name != 'nt':
            messagebox.showerror('Build EXE', 'build.bat requires Windows.')
            return
        batch = CONFIG_DIR / 'build.bat'
        if not batch.is_file():
            messagebox.showerror('Build EXE', f'Cannot find build.bat in:\n{CONFIG_DIR}')
            return
        if not messagebox.askyesno('Build EXE', 'Run build.bat? Existing release files may be replaced.'):
            return
        try:
            subprocess.Popen(['cmd.exe', '/c', str(batch)], cwd=str(CONFIG_DIR),
                             creationflags=subprocess.CREATE_NEW_CONSOLE)
            messagebox.showinfo('Build EXE', 'Build started in a separate console. Check its output for completion.')
        except OSError as error:
            messagebox.showerror('Build EXE', str(error))

    def clear_build(self):
        if not messagebox.askyesno('Confirm','Permanently delete build/, dist/ and root *.spec files?'):return
        try:
            for name in ('build','dist'):
                p=CONFIG_DIR/name
                if p.is_dir():shutil.rmtree(p)
            for p in CONFIG_DIR.glob('*.spec'):p.unlink()
            messagebox.showinfo('Cleanup','Build files removed.')
        except OSError as e:messagebox.showerror('Cleanup Error',str(e))

    def clear_data(self):
        try:
            folder_name = read(CONFIG_PATH)['dev_tools']['folder']
            if not messagebox.askyesno('Confirm',
                    f'Permanently delete {folder_name}/ and root *.docx files?'):
                return
            cleanup_attachment_folder()
            for document in CONFIG_DIR.glob('*.docx'):
                document.unlink()
            messagebox.showinfo('Cleanup', 'Generated files removed.')
        except (OSError, ValueError, KeyError) as error:
            messagebox.showerror('Cleanup Error', str(error))

def credentials_file():
    return CONFIG_DIR/read(CONFIG_PATH)['dev_tools'].get('settings_file','settings.json')

def cleanup_attachment_folder():
    """Delete only a safe, project-local configured attachment folder."""
    name = read(CONFIG_PATH)['dev_tools']['folder']
    if not isinstance(name, str) or not name.strip():
        raise ValueError('Attachment folder is not configured.')
    relative = Path(name)
    if (relative.is_absolute() or any(part in ('..', '.') for part in relative.parts)
            or ':' in name or '\\' in name):
        raise ValueError('Attachment folder must be a safe relative path.')
    target = (CONFIG_DIR / relative).resolve()
    root = CONFIG_DIR.resolve()
    if target == root or root not in target.parents:
        raise ValueError('Refusing to delete a folder outside the project.')
    if target.is_symlink():
        raise ValueError('Refusing to delete a symbolic link.')
    if target.exists():
        if not target.is_dir():
            raise ValueError('Configured attachment path is not a directory.')
        shutil.rmtree(target)
    return target


def attach_tooltip(widget, text):
    """Show a small hint only while the pointer is over a widget."""
    state = {"popup": None, "timer": None}

    def hide(event=None):
        if state["timer"] is not None:
            widget.after_cancel(state["timer"])
            state["timer"] = None
        if state["popup"] is not None:
            state["popup"].destroy()
            state["popup"] = None

    def show():
        state["timer"] = None
        if state["popup"] is not None or not widget.winfo_exists():
            return
        popup = tk.Toplevel(widget)
        popup.wm_overrideredirect(True)
        popup.wm_geometry(f"+{widget.winfo_rootx() + 18}+{widget.winfo_rooty() + widget.winfo_height() + 4}")
        ttk.Label(popup, text=text, padding=7, relief="solid", wraplength=330).pack()
        state["popup"] = popup

    widget.bind("<Enter>", lambda event: state.update(timer=widget.after(450, show)), add="+")
    widget.bind("<Leave>", hide, add="+")
    widget.bind("<ButtonPress>", hide, add="+")


def apply_theme(root, dark):
    """Apply a consistent palette to ttk and classic Tk widgets."""
    palette = ({'bg': '#20242b', 'surface': '#2c323c', 'fg': '#f1f4f8',
                'field': '#343c48', 'select': '#405b7b', 'accent': '#4f9cf9'} if dark else
               {'bg': '#f3f4f6', 'surface': '#ffffff', 'fg': '#20242b',
                'field': '#ffffff', 'select': '#bcd9ff', 'accent': '#1765b3'})
    style = ttk.Style(root)
    style.theme_use('clam')
    bg, fg, field = palette['bg'], palette['fg'], palette['field']
    root.configure(background=bg)
    style.configure('.', background=bg, foreground=fg)
    for name in ('TFrame', 'TLabelframe', 'TLabelframe.Label', 'TLabel', 'TCheckbutton'):
        style.configure(name, background=bg, foreground=fg)
    style.configure('TButton', background=palette['surface'], foreground=fg, padding=5)
    style.map('TButton', background=[('active', palette['select'])], foreground=[('disabled', '#888888')])
    for name in ('TEntry', 'TCombobox'):
        style.configure(name, fieldbackground=field, background=palette['surface'], foreground=fg)
    style.map('TCombobox', fieldbackground=[('readonly', field)], foreground=[('readonly', fg)])
    style.configure('TNotebook', background=bg)
    style.configure('TNotebook.Tab', background=palette['surface'], foreground=fg, padding=(12, 6))
    style.map('TNotebook.Tab', background=[('selected', palette['select'])], foreground=[('selected', fg)])
    style.configure('Horizontal.TProgressbar', background=palette['accent'], troughcolor=palette['surface'])
    def update(widget):
        if isinstance(widget, tk.Text):
            widget.configure(background=field, foreground=fg, insertbackground=fg,
                             selectbackground=palette['select'])
        elif isinstance(widget, tk.Canvas):
            widget.configure(background=bg)
        elif isinstance(widget, (tk.Frame, tk.Label, tk.Checkbutton)):
            widget.configure(background=bg)
        for child in widget.winfo_children():
            update(child)
    update(root)


def launch_ui(startup_mark=None, startup_finish=None):
    mark = startup_mark or (lambda label: None)
    app_version = str(read(CONFIG_PATH).get('ui_preferences', {}).get('version', '1.34.0'))
    root=tk.Tk();root.title(f'Jira Report Generator v{app_version}');root.geometry('850x660')
    initial_dark = read(CONFIG_PATH).get('ui_preferences', {}).get('dark_mode', False) is True
    apply_theme(root, initial_dark)
    mark('Tk root created')
    tabs=ttk.Notebook(root);tabs.pack(fill='both',expand=True)
    home=ttk.Frame(tabs,padding=15);settings=ttk.Frame(tabs)
    tabs.add(home,text='Generate Report');tabs.add(settings,text='Configuration')
    creds=read(credentials_file(),{})
    legacy_token = creds.get('token', '')
    try:
        secure_token = load_token()
        if legacy_token:
            save_token(creds.get('email', ''), legacy_token)
            secure_token = legacy_token
            safe_creds = dict(creds)
            safe_creds.pop('token', None)
            save(credentials_file(), safe_creds)
    except (OSError, RuntimeError, ValueError) as error:
        secure_token = legacy_token
        messagebox.showwarning('Credential Security',
                               'Could not migrate the token to Windows Credential Manager.\n'
                               'Existing settings were preserved.\n\n' + str(error))
    mark('Credentials configuration loaded')
    default_name = f"UGCS_APWMS_Post_Launch_Issue_{datetime.now().strftime('%Y%m%d')}.docx"
    saved_name = read(CONFIG_PATH).get('ui_preferences', {}).get('output_filename', default_name)
    if not isinstance(saved_name, str) or not saved_name.strip():
        saved_name = default_name
    entries=[]
    for row,(label,value,secret) in enumerate([('Jira Email',creds.get('email',''),False),('Jira API Token',secure_token,True),('Output File',saved_name,False)]):
        ttk.Label(home,text=label).grid(row=row,column=0,sticky='w',pady=5)
        entry=ttk.Entry(home,width=65,show='*' if secret else '')
        entry.grid(row=row,column=1,sticky='ew',pady=5);entry.insert(0,value);entries.append(entry)
    attach_tooltip(entries[2],
        '如果之前已儲存 output_filename，程式會優先使用該名稱。'
        '移除 config.json 中的 ui_preferences.output_filename，'
        '即可恢復每日自動產生日期的預設檔名。')
    log=tk.Text(home,height=15,width=75);log.grid(row=5,column=0,columnspan=2,sticky='nsew',pady=10)
    home.columnconfigure(1,weight=1);home.rowconfigure(5,weight=1)
    progress_area = ttk.Frame(home)
    progress_area.grid(row=6, column=0, columnspan=2, sticky='ew', pady=(0, 5))
    progress_label = ttk.Label(progress_area, text='Ready')
    progress_label.pack(anchor='w')
    progress_bar = ttk.Progressbar(progress_area, mode='determinate', maximum=100)
    progress_bar.pack(fill='x')
    # This preference lives in config.json, independently of the editor's Save Settings.
    preferences = read(CONFIG_PATH).get('ui_preferences', {})
    if not isinstance(preferences, dict):
        preferences = {}
    saved_cleanup = preferences.get('delete_attachments_after_generation', False)
    delete_attachments = tk.BooleanVar(value=saved_cleanup if isinstance(saved_cleanup, bool) else False)
    saved_output_folder = preferences.get('output_folder', '')
    if not isinstance(saved_output_folder, str):
        saved_output_folder = ''
    output_folder = tk.StringVar(value=saved_output_folder or str(CONFIG_DIR))

    def browse_output_folder():
        chosen = filedialog.askdirectory(parent=root, title='Select Report Output Folder',
                                         initialdir=output_folder.get() if Path(output_folder.get()).is_dir() else str(CONFIG_DIR))
        if not chosen:
            return
        try:
            current = read(CONFIG_PATH)
            current.setdefault('ui_preferences', {})['output_folder'] = chosen
            save(CONFIG_PATH, current)
            editor.saved['ui_preferences'] = current['ui_preferences'].copy()
            output_folder.set(chosen)
        except (OSError, ValueError, TypeError) as error:
            messagebox.showerror('Output Folder', f'Unable to save folder preference:\n{error}')

    ttk.Label(home, text='Output Folder').grid(row=3, column=0, sticky='w', pady=5)
    output_folder_row = ttk.Frame(home)
    output_folder_row.grid(row=3, column=1, sticky='ew', pady=5)
    ttk.Entry(output_folder_row, textvariable=output_folder, state='readonly').pack(side='left', fill='x', expand=True)
    ttk.Button(output_folder_row, text='Browse...', command=browse_output_folder).pack(side='left', padx=(8, 0))

    def persist_cleanup_toggle():
        previous = not delete_attachments.get()
        try:
            current = read(CONFIG_PATH)
            current.setdefault('ui_preferences', {})['delete_attachments_after_generation'] = delete_attachments.get()
            save(CONFIG_PATH, current)
            # Keep the editor's saved copy in sync without marking its fields as modified.
            editor.saved['ui_preferences'] = current['ui_preferences'].copy()
        except (OSError, ValueError, TypeError, KeyError) as error:
            delete_attachments.set(previous)
            messagebox.showerror('Save Preference Failed', str(error))
    report_events = queue.Queue()
    running = [False]
    cancel_event = threading.Event()
    closing = [False]
    generate_button = None
    last_report = [None]

    def open_report():
        path = last_report[0]
        if path is None or not path.is_file():
            open_button.configure(state='disabled')
            messagebox.showwarning('Open Report', 'The generated report is no longer available.')
            return
        try:
            if os.name == 'nt':
                os.startfile(str(path))
            else:
                import subprocess
                subprocess.Popen(['xdg-open', str(path)])
        except (OSError, ValueError) as error:
            messagebox.showerror('Open Report', f'Unable to open report:\n{error}')

    def write(message):
        # Only the Tkinter main thread calls this function.
        log.insert('end', str(message) + '\n')
        log.see('end')

    def poll_report_events():
        if closing[0]:
            return
        try:
            while True:
                event, payload = report_events.get_nowait()
                if event == 'log':
                    write(payload)
                elif event == 'progress':
                    stage, done, total = payload
                    start, end, description = {
                        'configuration': (5, 10, 'Loading configuration'),
                        'jira': (10, 25, 'Searching Jira'),
                        'issues': (25, 35, 'Processing issues'),
                        'images': (35, 75, 'Downloading attachments'),
                        'word': (75, 90, 'Building Word document'),
                        'save': (90, 98, 'Saving DOCX'),
                        'complete': (100, 100, 'Complete'),
                    }[stage]
                    fraction = done / total if total else 0
                    percent = round(start + (end - start) * min(1, fraction))
                    progress_bar['value'] = percent
                    detail = f' ({done}/{total})' if stage == 'images' and total else ''
                    progress_label.configure(text=f'{description}{detail} | {percent}%')
                elif event in ('success', 'error', 'cancelled'):
                    running[0] = False
                    generate_button.configure(state='normal')
                    cancel_button.configure(state='disabled')
                    if event == 'error':
                        progress_label.configure(text='Failed')
                    elif event == 'cancelled':
                        progress_label.configure(text='Cancelled')
                    elapsed = payload[0]
                    timing = f'{elapsed:.2f} seconds ({elapsed / 60:.2f} minutes)'
                    if event == 'cancelled':
                        write(f'Report cancelled after {timing}')
                        messagebox.showinfo('Cancelled', 'Report generation was cancelled.')
                    elif event == 'error':
                        write(f'Report failed after {timing}')
                        messagebox.showerror('Error', payload[1])
                    else:
                        output, cleanup_requested = payload[1], payload[2]
                        report_path = Path(output).expanduser().resolve()
                        if report_path.is_file():
                            last_report[0] = report_path
                            open_button.configure(state='normal')
                        write(f'Total report generation time: {timing}')
                        cleanup_note = ''
                        if cleanup_requested:
                            try:
                                deleted_folder = cleanup_attachment_folder()
                                cleanup_note = f'\nAttachment folder cleared: {deleted_folder.name}'
                                write(f'Attachment cleanup completed: {deleted_folder}')
                            except (OSError, ValueError, KeyError) as error:
                                cleanup_note = '\nWARNING: Attachment cleanup failed. See log.'
                                write(f'WARNING: Attachment cleanup failed: {error}')
                        write(f'Report generated successfully: {output}')
                        messagebox.showinfo('Report Generated',
                                            f'Report generated successfully!\n\nFile: {output}\nTotal time: {timing}{cleanup_note}')
                        if last_report[0] is not None:
                            open_report()
                        else:
                            messagebox.showwarning('Open Report', 'The generated DOCX file could not be found.')
        except queue.Empty:
            pass
        root.after(75, poll_report_events)

    def generate():
        if running[0]:
            return
        email, token, filename = [x.get().strip() for x in entries]
        if not all((email, token, filename)):
            messagebox.showerror('Error', 'Email, API Token and Output File are required.')
            return
        folder = Path(output_folder.get()).expanduser()
        if not folder.is_dir():
            messagebox.showerror('Output Folder', 'Selected output folder does not exist.')
            return
        name = Path(filename)
        if name.name != filename or name.suffix.lower() != '.docx' or filename in ('.', '..'):
            messagebox.showerror('Output File', 'Enter a DOCX filename without directory separators.')
            return
        output = str((folder / filename).resolve())
        try:
            save_token(email, token)
            safe_creds = read(credentials_file(), {})
            safe_creds.pop('token', None)
            safe_creds['email'] = email
            save(credentials_file(), safe_creds)
        except OSError as error:
            messagebox.showerror('Error', str(error))
            return
        cleanup_requested = delete_attachments.get()  # Snapshot at start.
        last_report[0] = None
        open_button.configure(state='disabled')
        log.delete('1.0', 'end')
        write('Timer started: generating report...')
        progress_bar['value'] = 0
        progress_label.configure(text='Starting | 0%')
        cancel_event.clear()
        running[0] = True
        generate_button.configure(state='disabled')
        cancel_button.configure(state='normal')
        start_time = perf_counter()

        def worker():
            # No Tkinter operations, dialogs, or widget access in this thread.
            try:
                import_start = perf_counter()
                from report_generator import generate_report
                report_events.put(('log', f'[Performance] Load report generator modules: '
                                          f'{perf_counter() - import_start:.2f}s'))
                generate_report(email, token, output,
                                logger=lambda message: report_events.put(('log', message)),
                                progress=lambda stage, done, total:
                                    report_events.put(('progress', (stage, done, total))),
                                cancel_event=cancel_event)
                report_events.put(('success', (perf_counter() - start_time, output, cleanup_requested)))
            except Exception as error:
                if error.__class__.__name__ == 'ReportCancelled':
                    report_events.put(('cancelled', (perf_counter() - start_time,)))
                else:
                    report_events.put(('error', (perf_counter() - start_time, friendly_report_error(error))))

        try:
            threading.Thread(target=worker, name='JiraReportWorker', daemon=True).start()
        except Exception as error:
            running[0] = False
            generate_button.configure(state='normal')
            messagebox.showerror('Error', str(error))

    root.after(75, poll_report_events)
    action_row = ttk.Frame(home)
    action_row.grid(row=4, column=1, sticky='e', pady=(12, 4))
    toggle_area = ttk.Frame(action_row)
    toggle_area.pack(side='left', padx=(0, 12))
    cleanup_checkbox = ttk.Checkbutton(toggle_area, text='Delete attachments after generation',
                                       variable=delete_attachments, command=persist_cleanup_toggle)
    cleanup_checkbox.pack(anchor='w')
    attach_tooltip(cleanup_checkbox,
                   'Frees storage space; attachments must be downloaded again next time.')
    generate_button = ttk.Button(action_row, text='Generate Report', command=generate)
    generate_button.pack(side='left')
    def cancel_generation():
        if running[0] and not cancel_event.is_set():
            cancel_event.set()
            cancel_button.configure(state='disabled')
            progress_label.configure(text='Cancelling...')
            write('Cancellation requested. Waiting for current operation to finish...')
    cancel_button = ttk.Button(action_row, text='Cancel', command=cancel_generation, state='disabled')
    cancel_button.pack(side='left', padx=(8, 0))
    open_button = ttk.Button(action_row, text='Open Report', command=open_report, state='disabled')
    open_button.pack(side='left', padx=(8, 0))
    editor = Editor(settings)
    # Save only valid filenames when the field loses focus or Enter is pressed.
    last_saved_filename = [saved_name]
    def persist_output_filename(event=None):
        filename = entries[2].get().strip()
        name = Path(filename)
        if (not filename or name.name != filename or name.suffix.lower() != '.docx'
                or '/' in filename or chr(92) in filename or filename in ('.', '..')):
            if event is not None:
                messagebox.showwarning('Output File', 'Enter a DOCX filename without folder separators.')
            return
        if filename == last_saved_filename[0]:
            return
        try:
            current = read(CONFIG_PATH)
            current.setdefault('ui_preferences', {})['output_filename'] = filename
            save(CONFIG_PATH, current)
            editor.saved['ui_preferences'] = current['ui_preferences'].copy()
            last_saved_filename[0] = filename
        except (OSError, ValueError, TypeError) as error:
            messagebox.showerror('Output File', f'Unable to save filename preference:\n{error}')
    entries[2].bind('<FocusOut>', persist_output_filename, add='+')
    entries[2].bind('<Return>', persist_output_filename, add='+')

    # Theme selection is a UI preference, independent of the settings editor.
    dark_mode = tk.BooleanVar(value=initial_dark)
    def persist_theme():
        previous = not dark_mode.get()
        try:
            current = read(CONFIG_PATH)
            current.setdefault('ui_preferences', {})['dark_mode'] = dark_mode.get()
            save(CONFIG_PATH, current)
            editor.saved['ui_preferences'] = current['ui_preferences'].copy()
            apply_theme(root, dark_mode.get())
        except Exception as exc:
            dark_mode.set(previous)
            apply_theme(root, previous)
            messagebox.showerror('Theme Preference', f'Could not save theme preference: {exc}')

    theme_row = ttk.Frame(home)
    theme_row.grid(row=8, column=0, columnspan=2, sticky='w', pady=(4, 8))
    ttk.Checkbutton(theme_row, text='Dark Mode', variable=dark_mode,
                    command=persist_theme).pack(side='left')

    version_row = ttk.Frame(home)
    version_row.grid(row=9, column=0, columnspan=2, sticky='w', pady=(0, 8))
    ttk.Label(version_row, text=f'Version v{app_version}').pack(side='left')
    mark('Configuration editor initialized')
    active_main_tab = [tabs.select()]
    switching_main_tab = [False]

    def on_main_tab_changed(event=None):
        if switching_main_tab[0]:
            return
        target = tabs.select()
        if target == active_main_tab[0]:
            return
        if editor.confirm_navigation():
            active_main_tab[0] = target
        else:
            switching_main_tab[0] = True
            tabs.select(active_main_tab[0])
            switching_main_tab[0] = False

    tabs.bind('<<NotebookTabChanged>>', on_main_tab_changed, add='+')

    def on_close():
        if running[0]:
            messagebox.showwarning('Report Running', 'Please wait until report generation finishes before closing.')
            return
        if editor.confirm_navigation():
            closing[0] = True
            root.destroy()

    root.protocol('WM_DELETE_WINDOW', on_close)
    mark('Widgets constructed; entering event loop')
    if startup_finish is not None:
        root.after_idle(startup_finish)
    root.mainloop()
