# Decompiled with PyLingual (https://pylingual.io)
# Internal filename: 'o.py'
# Bytecode version: 3.12.0rc2 (3531)
# Source timestamp: 1970-01-01 00:00:00 UTC (0)

CURRENT_VERSION = 'v1.2.2'
GITHUB_REPO = 'Ookami910/GO-Flashfill'
import os
import sys
import zipfile
import requests
import io
import re
import time
import subprocess
import threading
import json
import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from docx import Document
import pyperclip
def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath('.')
    return os.path.join(base_path, relative_path)
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
CONFIG_FILE = 'gui_config.json'
IMG_PATTERN = re.compile(r'\[IMG:([^\]]+)\]')
ctk.set_appearance_mode('System')
ctk.set_default_color_theme('blue')
class AutomationApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title('GO Flashfill')
        try:
            self.iconbitmap(resource_path('favicon.ico'))
        except Exception:
            pass
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        app_width = 750
        app_height = int(screen_height * 0.85)
        x = int(screen_width / 2 - app_width / 2)
        y = int(screen_height / 2 - app_height / 2)
        self.geometry(f'{app_width}x{app_height}+{x}+{y}')
        self.user_action_event = threading.Event()
        self.user_action_choice = None
        self.jump_target = None
        self.inputted_rows = set()
        self.config_entries = {}
        self.tabview = ctk.CTkTabview(self)
        self.tabview.pack(expand=True, fill='both', padx=10, pady=10)
        self.tab_cfg = self.tabview.add('Browser & Config')
        self.tab_conv = self.tabview.add('Convert Docx')
        self.tab_fill = self.tabview.add('Fill Form')
        self.tab_ext = self.tabview.add('Extract IDs')
        self.init_config_tab()
        self.init_convert_tab()
        self.init_filler_tab()
        self.init_extractor_tab()
        self.load_saved_config()
        self.btn_update = ctk.CTkButton(self, text='Check for Updates', width=120, height=28, fg_color='transparent', border_width=1, text_color='gray', hover_color=('gray70', 'gray30'), command=lambda: self.check_for_updates(manual=True))
        self.btn_update.place(relx=1.0, rely=0.0, anchor='ne', x=(-15), y=10)
        self.btn_toggle_log = ctk.CTkButton(self, text='Show Log', width=80, height=28, fg_color='transparent', border_width=1, text_color='gray', hover_color=('gray70', 'gray30'), command=self.toggle_log)
        self.btn_toggle_log.place(relx=1.0, rely=0.0, anchor='ne', x=(-145), y=10)
        self._log_visible = False
        self._log_panel = ctk.CTkFrame(self, fg_color=('gray90', 'gray15'), corner_radius=6)
        log_header = ctk.CTkFrame(self._log_panel, fg_color='transparent')
        log_header.pack(fill='x', padx=6, pady=(6, 0))
        ctk.CTkLabel(log_header, text='Log', font=('Arial', 12, 'bold')).pack(side='left')
        ctk.CTkButton(log_header, text='Clear', width=50, height=22, fg_color='transparent', border_width=1, text_color='gray', hover_color=('gray70', 'gray30'), command=self.clear_log).pack(side='right')
        self._log_box = ctk.CTkTextbox(self._log_panel, font=('Consolas', 11), state='disabled', wrap='word')
        self._log_box.pack(fill='both', expand=True, padx=6, pady=6)
        self.user_action_event = threading.Event()
        self.check_for_updates()
    def check_for_updates(self, manual=False):
        def run_update():
            try:
                api_url = f'https://api.github.com/repos/{GITHUB_REPO}/releases/latest'
                response = requests.get(api_url, timeout=5)
                if response.status_code != 200:
                    if manual:
                        messagebox.showerror('Error', f'Could not find releases for {GITHUB_REPO}. Check repo name or privacy settings.')
                    return
                data = response.json()
                latest_version = data.get('tag_name')
                if latest_version and latest_version != CURRENT_VERSION:
                    if not messagebox.askyesno('Update Available', f'Version {latest_version} is available.\nYou have {CURRENT_VERSION}.\n\nUpdate now?'):
                        return
                    dialog = ctk.CTkToplevel(self)
                    dialog.title('Updating GO Flashfill')
                    dialog.geometry('380x160')
                    dialog.resizable(False, False)
                    dialog.grab_set()
                    dialog.protocol('WM_DELETE_WINDOW', lambda: None)
                    self.update_idletasks()
                    dx = self.winfo_x() + self.winfo_width() // 2 - 190
                    dy = self.winfo_y() + self.winfo_height() // 2 - 80
                    dialog.geometry(f'+{dx}+{dy}')
                    lbl_step = ctk.CTkLabel(dialog, text='Preparing download...', font=('Arial', 13))
                    lbl_step.pack(pady=(24, 6), padx=20)
                    lbl_detail = ctk.CTkLabel(dialog, text='', font=('Arial', 11), text_color='gray')
                    lbl_detail.pack(pady=(0, 8), padx=20)
                    pbar = ctk.CTkProgressBar(dialog, width=340)
                    pbar.pack(padx=20, pady=(0, 10))
                    pbar.set(0)
                    def set_step(text, detail=''):
                        dialog.after(0, lambda : lbl_step.configure(text=text))
                        dialog.after(0, lambda : lbl_detail.configure(text=detail))
                    def set_progress(val):
                        dialog.after(0, lambda : pbar.set(val))
                    asset_url = data['assets'][0]['browser_download_url']
                    asset_name = data['assets'][0].get('name', 'update.zip')
                    asset_size = data['assets'][0].get('size', 0)
                    self.log(f'Downloading update {latest_version}: {asset_name} ({asset_size / 1048576:.1f} MB)')
                    set_step('Downloading update...', f'{asset_name}  ({asset_size / 1048576:.1f} MB)')
                    r = requests.get(asset_url, stream=True)
                    chunks = []
                    downloaded = 0
                    for chunk in r.iter_content(chunk_size=8192):
                        if chunk:
                            chunks.append(chunk)
                            downloaded += len(chunk)
                            if asset_size > 0:
                                frac = downloaded / asset_size
                                set_progress(frac)
                                set_step('Downloading update...', f'{downloaded / 1048576:.1f} / {asset_size / 1048576:.1f} MB  ({frac * 100:.0f}%)')
                    set_progress(1.0)
                    self.log('Download complete. Extracting...')
                    set_step('Installing...', 'Extracting files, please wait.')
                    file_bytes = b''.join(chunks)
                    if asset_name.endswith('.7z'):
                        import py7zr
                        import tempfile
                        with tempfile.NamedTemporaryFile(delete=False, suffix='.7z') as tmp:
                            tmp.write(file_bytes)
                            tmp_path = tmp.name
                        with py7zr.SevenZipFile(tmp_path, mode='r') as z:
                            z.extractall('update_temp')
                        os.remove(tmp_path)
                    else:
                        with zipfile.ZipFile(io.BytesIO(file_bytes)) as z:
                            z.extractall('update_temp')
                    self.log('Extraction done. Preparing restart...')
                    set_step('Almost done!', 'The app will restart in a moment.')
                    exe_name = os.path.basename(sys.executable)
                    bat_content = f'@echo off\ntimeout /t 2 /nobreak > NUL\nxcopy /s /y \"update_temp\\*\" \"%~dp0\"\nrmdir /s /q \"update_temp\"\nstart \"\" \"{exe_name}\"\ndel \"%~f0\"\n'
                    with open('updater.bat', 'w') as f:
                        f.write(bat_content)
                    subprocess.Popen('updater.bat', shell=True)
                    dialog.after(800, lambda: (dialog.destroy(), self.destroy(), sys.exit()))
                    return
                if manual:
                    messagebox.showinfo('Up to Date', f'You are currently running the latest version ({CURRENT_VERSION}).')
            except Exception as e:
                if manual:
                    messagebox.showerror('Update Check Failed', f'An error occurred:\n{e}')
                self.log(f'Update check failed: {e}')
        threading.Thread(target=run_update, daemon=True).start()
    def log(self, message):
        import datetime
        timestamp = datetime.datetime.now().strftime('%H:%M:%S')
        entry = f'[{timestamp}] {message}\n'
        def _write():
            self._log_box.configure(state='normal')
            self._log_box.insert(tk.END, entry)
            self._log_box.see(tk.END)
            self._log_box.configure(state='disabled')
        self.after(0, _write)
    def toggle_log(self):
        if self._log_visible:
            self._log_panel.place_forget()
            self.btn_toggle_log.configure(text='Show Log')
            self._log_visible = False
        else:
            self._log_panel.place(relx=1.0, rely=1.0, anchor='se', x=(-15), y=(-15), relwidth=0.45, relheight=0.35)
            self.btn_toggle_log.configure(text='Hide Log')
            self._log_visible = True
    def clear_log(self):
        self._log_box.configure(state='normal')
        self._log_box.delete('1.0', tk.END)
        self._log_box.configure(state='disabled')
    def init_config_tab(self):
        scroll_cfg = ctk.CTkScrollableFrame(self.tab_cfg, fg_color='transparent')
        scroll_cfg.pack(fill='both', expand=True)
        ctk.CTkLabel(scroll_cfg, text='1. Browser Control', font=('Arial', 14, 'bold')).pack(pady=10)
        ctk.CTkButton(scroll_cfg, text='Launch Browser with Debug Port (9222)', command=self.launch_browser).pack(pady=5, padx=20, fill='x')
        ctk.CTkLabel(scroll_cfg, text='2. Default Form Templates', font=('Arial', 14, 'bold')).pack(pady=10)
        fields = [('BROWSER_PATH', 'Browser Executable Path', None), ('TIPE_SOAL', 'Tipe Soal', ['PGB', 'PGBSKD (BOBOT)', 'PBK', 'PBT', 'PBB', 'PBM', 'PBCT', 'ESSAY NUMERIC', 'ESSAY ALPHANUMERIC', 'ESSAY MAJEMUK', 'ESSAY UPLOAD']), ('LEVEL_KOGNITIF', 'Level Kognitif', ['C1 - MENGINGAT', 'C2 - MEMAHAMI', 'C3 - MENERAPKAN', 'C4 - MENGANALISA', 'C5 - MENGEVALUASI', 'C6 - MENCIPTA']), ('TINGKAT_KESULITAN', 'Tingkat Kesulitan', ['1', '2', '3', '4', '5']), ('METODE_PENGAMBILAN', 'Metode Pengambilan', ['ASLI', 'REKONSTRUKSI', 'MODIFIKASI']), ('TINGKAT_KELAS', 'Tingkat Kelas', ['7 SMP', '8 SMP', '9 SMP', '10 SMA', '11 SMA', '12 SMA']), ('SEMESTER', 'Semester', ['1', '2', '3', '4', '5', '6']), ('KOTA', 'Kota', ['CIBADAK', 'SUKABUMI']), ('ASAL_SEKOLAH', 'Asal Sekolah', ['MA AL-MATUQ', 'MAN 1 SUKABUMI', 'MAN 2 SUKABUMI', 'SMA HAYATAN THAYYIBAH', 'SMA ISLAM AL AZHAR 21', 'SMA KRISTEN BPK PENABUR', 'SMA MARDI YUANA', 'SMA TERPADU DARUL AMAL', 'SMAIT ADZKIA', 'SMAN 1 CISAAT', 'SMAN 1 SUKABUMI', 'SMAN 1 SUKARAJA', 'SMAN 2 KOTA SUKABUMI', 'SMAN 3 SUKABUMI', 'SMAN 4 SUKABUMI', 'SMAN 5 SUKABUMI', 'SMP IT Adzkia', 'SMP IT HAYATAN THAYYIBAH SUKABUMI', 'SMPN 1 CISAAT', 'SMPN 1 SUKABUMI', 'SMPN 2 SUKABUMI', 'SMPN 7 SUKABUMI']), ('WAKTU_PENGERJAAN', 'Waktu Pengerjaan', ['< 1,5-MENIT', '1,5 S.D 2 MENIT', '2 MENIT S.D 5 MENIT', '> 5 MENIT'])]
        for key, label, options in fields:
            frame = ctk.CTkFrame(scroll_cfg, fg_color='transparent')
            frame.pack(fill='x', padx=10, pady=2)
            ctk.CTkLabel(frame, text=label, width=150, anchor='w').pack(side='left')
            if key == 'BROWSER_PATH':
                entry = ctk.CTkEntry(frame)
                entry.pack(side='left', expand=True, fill='x', padx=5)
                ctk.CTkButton(frame, text='Browse', width=70, command=self.browse_exe).pack(side='right')
            else:
                if options:
                    entry = ctk.CTkComboBox(frame, values=options)
                    entry.pack(side='left', expand=True, fill='x', padx=5)
                else:
                    entry = ctk.CTkEntry(frame)
                    entry.pack(side='left', expand=True, fill='x', padx=5)
            self.config_entries[key] = entry
        ctk.CTkButton(scroll_cfg, text='Save Default Templates', command=self.save_config_to_file).pack(pady=20)
    def browse_exe(self):
        path = filedialog.askopenfilename(filetypes=[('Executable Files', '*.exe')])
        if path:
            self.config_entries['BROWSER_PATH'].delete(0, tk.END)
            self.config_entries['BROWSER_PATH'].insert(0, os.path.normpath(path))
    def launch_browser(self):
        browser_path = self.config_entries.get('BROWSER_PATH').get().strip()
        if not browser_path or not os.path.exists(browser_path):
            messagebox.showwarning('Warning', 'Please set a valid Browser Executable Path in the config.')
            return
        else:
            def run():
                try:
                    exe_name = os.path.basename(browser_path)
                    self.log(f'Killing existing {exe_name} processes...')
                    subprocess.run(f'taskkill /F /IM {exe_name}', shell=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                    time.sleep(1)
                    profile_dir = os.path.join(os.path.expanduser('~'), 'AutomationProfile')
                    self.log('Launching browser with debug port 9222...')
                    self.log(f'Profile dir: {profile_dir}')
                    subprocess.Popen([browser_path, '--remote-debugging-port=9222', f'--user-data-dir={profile_dir}', '--no-first-run', '--no-default-browser-check'])
                    self.log('Browser launched successfully.')
                except Exception as e:
                    self.log(f'ERROR launching browser: {e}')
                    messagebox.showerror('Error', f'Failed to launch browser: {e}')
            threading.Thread(target=run, daemon=True).start()
    def save_config_to_file(self):
        cfg = {k: v.get().strip() for k, v in self.config_entries.items()}
        with open(CONFIG_FILE, 'w') as f:
            json.dump(cfg, f, indent=4)
        messagebox.showinfo('Saved', 'Configurations saved successfully.')
    def load_saved_config(self):
        if os.path.exists(CONFIG_FILE):
            try:
                with open(CONFIG_FILE, 'r') as f:
                    cfg = json.load(f)
                for k, entry in self.config_entries.items():
                    if k in cfg:
                        if isinstance(entry, ctk.CTkComboBox):
                            entry.set(cfg[k])
                        else:
                            entry.insert(0, cfg[k])
            except Exception:
                return None
    def init_convert_tab(self):
        scroll_conv = ctk.CTkScrollableFrame(self.tab_conv, fg_color='transparent')
        scroll_conv.pack(fill='both', expand=True)
        instruction_frame = ctk.CTkFrame(scroll_conv, fg_color='transparent')
        instruction_frame.pack(fill='x', padx=10, pady=10)
        ctk.CTkLabel(instruction_frame, text='Formatting Manual & AI Prompts', font=('Arial', 14, 'bold')).pack(pady=(0, 10))
        prompt_ref = 'Please convert this file into a problem set docx with a specific format:\n- Every question starts with a number, dot, then the question itself.\n- It has 5 options from A to E.\n- The correct answer is bolded.\n- The Pembahasan sits after the answer choices. If there aren\'t any pembahasan in the source file, generate it.'
        ctk.CTkLabel(instruction_frame, text='If you have a reference problem set:', font=('Arial', 12, 'bold'), anchor='w').pack(fill='x')
        txt_ref = ctk.CTkTextbox(instruction_frame, height=100)
        txt_ref.pack(fill='x', pady=(2, 5))
        txt_ref.insert('1.0', prompt_ref)
        ctk.CTkButton(instruction_frame, text='Copy Problem Set Prompt', command=lambda: pyperclip.copy(prompt_ref)).pack(anchor='e', pady=(0, 15))
        prompt_kisi = 'Please generate a [NUMBER OF QUESTIONS] question problem set following the topics on the attached file, along with the pembahasan.\n- The questions should follow the format:\n- Every question starts with a number, dot, then the question itself.\n- It has 5 options from A to E.\n- The correct answer is bolded.\n- The Pembahasan sits after the answer choices.'
        ctk.CTkLabel(instruction_frame, text='If the problem set is only kisi-kisi/materials:', font=('Arial', 12, 'bold'), anchor='w').pack(fill='x')
        txt_kisi = ctk.CTkTextbox(instruction_frame, height=120)
        txt_kisi.pack(fill='x', pady=(2, 5))
        txt_kisi.insert('1.0', prompt_kisi)
        ctk.CTkButton(instruction_frame, text='Copy Kisi-kisi Prompt', command=lambda: pyperclip.copy(prompt_kisi)).pack(anchor='e', pady=(0, 10))
        conv_frame = ctk.CTkFrame(scroll_conv, fg_color='transparent')
        conv_frame.pack(fill='both', expand=True, pady=5)
        ctk.CTkLabel(conv_frame, text='Convert Question Document (.docx) to Excel (.xlsx)', font=('Arial', 14, 'bold')).pack(pady=10)
        self.lbl_selected_docx = ctk.CTkLabel(conv_frame, text='No file selected', text_color='gray')
        self.lbl_selected_docx.pack(pady=5)
        ctk.CTkButton(conv_frame, text='Browse .docx File', command=self.browse_docx).pack(pady=5)
        ctk.CTkButton(conv_frame, text='Convert to Excel', command=self.process_conversion).pack(pady=10)
    def browse_docx(self):
        path = filedialog.askopenfilename(filetypes=[('Word Documents', '*.docx')])
        if path:
            self.lbl_selected_docx.configure(text=path, text_color=('black', 'white'))
            self.docx_path = path
    def process_conversion(self):
        if not hasattr(self, 'docx_path') or not self.docx_path:
            return None
        else:
            def run():
                try:
                    out_path = os.path.splitext(self.docx_path)[0] + '.xlsx'
                    self.log(f'Parsing docx: {os.path.basename(self.docx_path)}')
                    questions = self.parse_docx(self.docx_path)
                    self.log(f'Parsed {len(questions)} question(s).')
                    self.write_excel(questions, out_path)
                    self.log(f'Excel saved: {os.path.basename(out_path)}')
                    messagebox.showinfo('Success', f'Converted successfully!\nSaved to:\n{out_path}')
                except Exception as e:
                    self.log(f'ERROR during conversion: {e}')
                    messagebox.showerror('Error', f'Conversion failed: {e}')
                    return
            threading.Thread(target=run, daemon=True).start()
    def _normalize_image(self, blob, ext):
        ext = (ext or '.png').lower()
        if ext == '.jpeg':
            ext = '.jpg'
        if ext in ('.png', '.jpg', '.gif', '.bmp'):
            return (blob, ext)
        try:
            from PIL import Image
            im = Image.open(io.BytesIO(blob))
            im.load()
            buf = io.BytesIO()
            im.save(buf, 'PNG')
            return (buf.getvalue(), '.png')
        except Exception as e:
            self.log(f'  WARNING: Could not convert {ext} image to PNG ({e}). Keeping the original; it may not display in the browser.')
            return (blob, ext)
    def _para_content(self, doc, p):
        """Return (text, imgs). imgs is a list of (blob, ext); each image's position in the text is marked with a temporary marker."""
        img_xpath = ".//*[(local-name()='blip' or local-name()='imagedata') and not(ancestor::*[local-name()='Fallback'])]"
        if not p._p.xpath(img_xpath):
            return (p.text, [])
        from docx.text.run import Run
        r_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
        parts = []
        imgs = []
        for r in p._p.xpath('.//w:r'):
            parts.append(Run(r, p).text)
            for el in r.xpath(img_xpath):
                rid = el.get('{' + r_ns + '}embed') or el.get('{' + r_ns + '}id')
                if not rid:
                    continue
                try:
                    part = doc.part.related_parts[rid]
                    ext = os.path.splitext(str(part.partname))[1]
                    blob, ext = self._normalize_image(part.blob, ext)
                except Exception as e:
                    self.log(f'  WARNING: Could not read an image from the document ({e}).')
                    continue
                parts.append('\ue000IMG' + str(len(imgs)) + '\ue001')
                imgs.append((blob, ext))
        return (''.join(parts), imgs)
    def parse_docx(self, path):
        doc = Document(path)
        self.parsed_images = {}
        contents = []
        for p in doc.paragraphs:
            text, imgs = self._para_content(doc, p)
            if text.strip():
                contents.append((text, imgs, p))
        texts = [c[0] for c in contents]
        paragraphs = [c[2] for c in contents]
        questions = []
        i = 0
        qstate = {'n': 0, 'imgs': {}, 'cnt': {}}
        def fin(idx, field):
            text, imgs = contents[idx][0], contents[idx][1]
            for n, (blob, ext) in enumerate(imgs):
                qstate['cnt'][field] = qstate['cnt'].get(field, 0) + 1
                key = f"q{qstate['n']}_{field}_{qstate['cnt'][field]}{ext}"
                qstate['imgs'][key] = blob
                text = text.replace('\ue000IMG' + str(n) + '\ue001', '[IMG:' + key + ']')
            return text
        def para_is_correct(p):
            return any((r.bold or r.underline for r in p.runs if r.text.strip()))
        def is_q(t):
            return bool(re.match('^\\d+\\.\\s*\\S', t.strip()))
        def is_c(t):
            return bool(re.match('^[A-Ea-e]\\.\\s*\\S', t.strip()))
        def is_pembahasan(t):
            return bool(re.match('^pembahasan', t.strip(), re.IGNORECASE))
        while i < len(paragraphs):
            text = texts[i].strip()
            if is_q(text):
                qstate['n'] = len(questions) + 1
                qstate['imgs'] = {}
                qstate['cnt'] = {}
                parts = [re.sub('^\\d+\\.\\s*', '', fin(i, 'soal').strip())]
                j = i + 1
                while j < len(paragraphs):
                    nt = texts[j].strip()
                    if is_q(nt) or is_c(nt) or is_pembahasan(nt):
                        break
                    parts.append(fin(j, 'soal').strip())
                    j += 1
                choices = []
                while j < len(paragraphs) and len(choices) < 5:
                    np = paragraphs[j]
                    nt = texts[j].strip()
                    if is_q(nt) or is_pembahasan(nt):
                        break
                    if is_c(nt):
                        choice_text = fin(j, 'ABCDE'[len(choices)]).strip()
                        choices.append((re.sub('^[A-Ea-e]\\.\\s*', '', choice_text), para_is_correct(np)))
                    j += 1
                solusi_parts = []
                if j < len(paragraphs) and is_pembahasan(texts[j].strip()):
                    inline = re.sub('^pembahasan\\s*:\\s*', '', fin(j, 'solusi').strip(), flags=re.IGNORECASE).strip()
                    if inline:
                        solusi_parts.append(inline)
                    j += 1
                    while j < len(paragraphs):
                        nt = texts[j].strip()
                        if is_q(nt):
                            break
                        solusi_parts.append(fin(j, 'solusi').strip())
                        j += 1
                if len(choices) >= 2:
                    ans = 'A'
                    c_texts = []
                    for idx, (ct, corr) in enumerate(choices):
                        c_texts.append(ct)
                        if corr:
                            ans = 'ABCDE'[idx]
                    if not any((corr for _, corr in choices)):
                        self.log(f'  WARNING: No bold/underline answer found for Q{len(questions) + 1}, defaulting to A.')
                    else:
                        self.log(f'  Q{len(questions) + 1}: answer={ans}, choices={len(choices)}')
                    while len(c_texts) < 5:
                        c_texts.append('')
                    questions.append({'Soal': ' '.join(parts), 'A': c_texts[0], 'B': c_texts[1], 'C': c_texts[2], 'D': c_texts[3], 'E': c_texts[4], 'Jawaban': ans, 'Solusi': ' '.join(solusi_parts), 'Level_Kognitif': '', 'Tingkat_Kesulitan': ''})
                    self.parsed_images.update(qstate['imgs'])
                    i = j
                    continue
            i += 1
        if self.parsed_images:
            self.log(f'  Extracted {len(self.parsed_images)} image(s) from the document.')
        return questions
    def write_excel(self, questions, output_path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = 'Soal'
        wsc = wb.create_sheet(title='Config')
        wsc.append(['Key', 'Value'])
        for k, v in self.config_entries.items():
            wsc.append([k, v.get().strip()])
        columns = [('No', 6), ('Soal', 60), ('A', 40), ('B', 40), ('C', 40), ('D', 40), ('E', 40), ('Jawaban', 10), ('Solusi', 60), ('Level_Kognitif', 18), ('Tingkat_Kesulitan', 20)]
        for col_idx, (name, width) in enumerate(columns, start=1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width
            cell = ws.cell(row=1, column=col_idx, value=name)
            cell.font = Font(bold=True, color='FFFFFF', name='Arial')
            cell.fill = PatternFill('solid', start_color='2F5496')
            cell.alignment = Alignment(horizontal='center')
        for row_idx, q in enumerate(questions, start=2):
            ws.cell(row=row_idx, column=1, value=row_idx - 1)
            for c_idx, key in enumerate(['Soal', 'A', 'B', 'C', 'D', 'E', 'Jawaban', 'Solusi', 'Level_Kognitif', 'Tingkat_Kesulitan'], start=2):
                ws.cell(row=row_idx, column=c_idx, value=q[key])
        images = getattr(self, 'parsed_images', None) or {}
        if images:
            try:
                import PIL
                from openpyxl.drawing.image import Image as XLImage
            except ImportError:
                raise RuntimeError('Pillow is required to store images in the Excel file. Install it with: pip install pillow')
            wsi = wb.create_sheet(title='Images')
            wsi.column_dimensions['A'].width = 28
            wsi.column_dimensions['B'].width = 50
            for col_idx, name in enumerate(['Key', 'Image'], start=1):
                cell = wsi.cell(row=1, column=col_idx, value=name)
                cell.font = Font(bold=True, color='FFFFFF', name='Arial')
                cell.fill = PatternFill('solid', start_color='2F5496')
                cell.alignment = Alignment(horizontal='center')
            img_row = 2
            for key, blob in images.items():
                try:
                    probe = XLImage(io.BytesIO(blob))
                    probe._data()
                    xl_img = XLImage(io.BytesIO(blob))
                except Exception as e:
                    self.log(f'  WARNING: Could not store image {key} in Excel ({e}). It will be missing in the form.')
                    continue
                ratio = min(1.0, 360 / xl_img.width, 400 / xl_img.height)
                xl_img.width = max(1, int(xl_img.width * ratio))
                xl_img.height = max(1, int(xl_img.height * ratio))
                wsi.cell(row=img_row, column=1, value=key)
                wsi.add_image(xl_img, f'B{img_row}')
                wsi.row_dimensions[img_row].height = max(15, xl_img.height * 0.75 + 4)
                img_row += 1
        wb.save(output_path)
    def init_filler_tab(self):
        self.lbl_selected_xlsx = ctk.CTkLabel(self.tab_fill, text='No Excel file selected', text_color='gray')
        self.lbl_selected_xlsx.pack(pady=5)
        ctk.CTkButton(self.tab_fill, text='Browse Data Excel (.xlsx)', command=self.browse_xlsx).pack(pady=5)
        nav_frame = ctk.CTkFrame(self.tab_fill)
        nav_frame.pack(fill='x', padx=10, pady=10)
        ctk.CTkLabel(nav_frame, text='Jump to #:').pack(side='left', padx=(10, 5))
        self.spn_jump = ctk.CTkEntry(nav_frame, width=60)
        self.spn_jump.pack(side='left', padx=5)
        self.btn_jump = ctk.CTkButton(nav_frame, text='Go', width=40, state='disabled', command=self._do_jump)
        self.btn_jump.pack(side='left', padx=5)
        ctk.CTkLabel(nav_frame, text='Pick:').pack(side='left', padx=(15, 5))
        self.cmb_qlist = ctk.CTkComboBox(nav_frame, width=350, state='disabled', command=self._cmb_jump_selected)
        self.cmb_qlist.pack(side='left', padx=5)
        self.progress_bar = ctk.CTkProgressBar(self.tab_fill)
        self.progress_bar.pack(fill='x', padx=10, pady=10)
        self.progress_bar.set(0)
        self.lbl_status = ctk.CTkLabel(self.tab_fill, text='Status: Ready', font=('Arial', 12, 'bold'))
        self.lbl_status.pack(pady=5)
        self.btn_start_fill = ctk.CTkButton(self.tab_fill, text='Start Form Automation Loop', command=self.start_filler_loop)
        self.btn_start_fill.pack(fill='x', padx=10, pady=5)
        act_frame = ctk.CTkFrame(self.tab_fill, fg_color='transparent')
        act_frame.pack(fill='x', padx=10, pady=5)
        self.btn_action_fill = ctk.CTkButton(act_frame, text='Fill Current', state='disabled', command=lambda: self.resume_worker('fill'))
        self.btn_action_fill.pack(side='left', expand=True, fill='x', padx=2)
        self.btn_action_submit = ctk.CTkButton(act_frame, text='Submit & Next', state='disabled', command=lambda: self.resume_worker('submit'))
        self.btn_action_submit.pack(side='left', expand=True, fill='x', padx=2)
        self.btn_action_skip = ctk.CTkButton(act_frame, text='Skip', state='disabled', command=lambda: self.resume_worker('skip'))
        self.btn_action_skip.pack(side='left', expand=True, fill='x', padx=2)
        self.btn_action_stop = ctk.CTkButton(act_frame, text='Stop', state='disabled', command=lambda: self.resume_worker('stop'))
        self.btn_action_stop.pack(side='left', expand=True, fill='x', padx=2)
        self.text_preview = ctk.CTkTextbox(self.tab_fill, height=250, state='disabled', font=('Consolas', 12))
        self.text_preview.pack(fill='both', expand=True, padx=10, pady=10)
    def browse_xlsx(self):
        path = filedialog.askopenfilename(filetypes=[('Excel Files', '*.xlsx')])
        if path:
            self.lbl_selected_xlsx.configure(text=path, text_color=('black', 'white'))
            self.xlsx_path = path
            self._populate_question_navigator(path)
    def _populate_question_navigator(self, path):
        try:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb['Soal']
            headers = [cell.value for cell in next(ws.iter_rows(min_row=1, max_row=1))]
            soal_idx = headers.index('Soal') if 'Soal' in headers else 1
            no_idx = headers.index('No') if 'No' in headers else 0
            entries = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row[no_idx]:
                    continue
                else:
                    no_val = str(row[no_idx])
                    soal_raw = str(row[soal_idx] or '')
                    label = f"{no_val}. {soal_raw[:55]}{('…' if len(soal_raw) > 55 else '')}"
                    if '[INPUTTED]' in no_val:
                        label = '[✓] ' + label
                    entries.append(label)
            wb.close()
            self._qlist_entries = entries
            self.spn_jump.delete(0, tk.END)
            self.spn_jump.insert(0, '1')
            self.cmb_qlist.configure(values=entries, state='disabled')
        except Exception:
            return
    def resume_worker(self, choice):
        self.user_action_choice = choice
        self.user_action_event.set()
    def _do_jump(self):
        try:
            target = int(self.spn_jump.get()) - 1
            self.jump_target = target
            self.user_action_choice = 'jump'
            self.user_action_event.set()
        except ValueError:
            return None
    def _cmb_jump_selected(self, choice):
        if not hasattr(self, '_qlist_entries'):
            return
        else:
            try:
                idx = self._qlist_entries.index(choice)
                self.jump_target = idx
                self.spn_jump.delete(0, tk.END)
                self.spn_jump.insert(0, str(idx + 1))
                self.user_action_choice = 'jump'
                self.user_action_event.set()
            except ValueError:
                return None
    def set_button_states(self, state_type):
        self.btn_action_fill.configure(state='disabled')
        self.btn_action_submit.configure(state='disabled')
        self.btn_action_skip.configure(state='disabled')
        self.btn_action_stop.configure(state='disabled')
        if state_type == 'ready_to_fill':
            self.btn_action_fill.configure(state='normal')
            self.btn_action_skip.configure(state='normal')
            self.btn_action_stop.configure(state='normal')
            self.btn_jump.configure(state='normal')
            self.cmb_qlist.configure(state='normal')
        else:
            if state_type == 'ready_to_submit':
                self.btn_action_submit.configure(state='normal')
                self.btn_action_skip.configure(state='normal')
                self.btn_action_stop.configure(state='normal')
                self.btn_jump.configure(state='normal')
                self.cmb_qlist.configure(state='normal')
            else:
                if state_type == 'stopped':
                    self.btn_start_fill.configure(state='normal')
                    self.btn_jump.configure(state='disabled')
                    self.cmb_qlist.configure(state='disabled')
    def update_preview_ui(self, q, inputted_notice=''):
        self.text_preview.configure(state='normal')
        self.text_preview.delete('1.0', tk.END)
        if inputted_notice:
            self.text_preview.insert(tk.END, '*** THIS QUESTION HAS ALREADY BEEN INPUTTED ***\n\n')
        preview = f"SOAL:\n{q.get('Soal', '')}\n\n"
        preview += f"A: {q.get('A', '')}\nB: {q.get('B', '')}\nC: {q.get('C', '')}\n"
        preview += f"D: {q.get('D', '')}\nE: {q.get('E', '')}\n\n"
        preview += f"JAWABAN: {q.get('Jawaban', '')}\n\nSOLUSI:\n{q.get('Solusi', '')}"
        self.text_preview.insert(tk.END, preview)
        self.text_preview.configure(state='disabled')
    def start_filler_loop(self):
        if not hasattr(self, 'xlsx_path') or not self.xlsx_path:
            return None
        else:
            self.btn_start_fill.configure(state='disabled')
            self.progress_bar.set(0)
            threading.Thread(target=self.run_filler_backend, daemon=True).start()
    def run_filler_backend(self):
        wb = openpyxl.load_workbook(self.xlsx_path)
        cfg_sheet = wb['Config']
        config = {str(r[0]).strip(): str(r[1]).strip() for r in cfg_sheet.iter_rows(min_row=2, values_only=True) if r[0] and r[1]}
        soal_sheet = wb['Soal']
        self.image_lookup = {}
        if 'Images' in wb.sheetnames:
            wsi = wb['Images']
            listed = sum((1 for r in wsi.iter_rows(min_row=2, max_col=1, values_only=True) if r[0]))
            for img in getattr(wsi, '_images', []):
                try:
                    img_row = img.anchor._from.row + 1
                    img_key = wsi.cell(row=img_row, column=1).value
                    if img_key:
                        ref = img.ref
                        self.image_lookup[str(img_key).strip()] = ref.getvalue() if hasattr(ref, 'getvalue') else img._data()
                except Exception as e:
                    self.log(f'  WARNING: Could not read an image from the Images sheet ({e}).')
            if listed and len(self.image_lookup) < listed:
                self.log(f'ERROR: The Images sheet lists {listed} image(s) but only {len(self.image_lookup)} could be loaded. Is Pillow installed? Stopping so the images are not lost when the file is saved.')
                self.after(0, lambda: self.lbl_status.configure(text='Status: Error - could not load images from the Excel file (is Pillow installed?)'))
                self.after(0, self.set_button_states, 'stopped')
                return
            self.log(f'Loaded {len(self.image_lookup)} image(s) from the Images sheet.')
        headers = [cell.value for cell in soal_sheet[1]]
        questions = []
        excel_rows = []
        for row_idx, row in enumerate(soal_sheet.iter_rows(min_row=2, values_only=True), start=2):
            if not row[0]:
                continue
            else:
                q = dict(zip(headers, row))
                q['_lk'] = str(q.get('Level_Kognitif') or '').strip() or config.get('LEVEL_KOGNITIF', '')
                q['_tk'] = str(q.get('Tingkat_Kesulitan') or '').strip() or config.get('TINGKAT_KESULITAN', '')
                q['_excel_row'] = row_idx
                questions.append(q)
                excel_rows.append(row_idx)
        total_q = len(questions)
        self.log(f'Loaded {total_q} question(s) from {os.path.basename(self.xlsx_path)}')
        self.log(f"Config: TIPE={config.get('TIPE_SOAL', '?')} | SEKOLAH={config.get('ASAL_SEKOLAH', '?')} | KELAS={config.get('TINGKAT_KELAS', '?')}")
        no_col_idx = headers.index('No') if 'No' in headers else 0
        self.inputted_rows = set((i for i, q in enumerate(questions) if str(q.get('No') or '').startswith('[INPUTTED]')))
        def _refresh_cmb_labels():
            if not hasattr(self, '_qlist_entries'):
                return
            else:
                updated = []
                for i, q in enumerate(questions):
                    no_val = str(q.get('No') or str(i + 1))
                    soal_raw = str(q.get('Soal') or '')
                    label = f"{no_val}. {soal_raw[:55]}{('…' if len(soal_raw) > 55 else '')}"
                    if i in self.inputted_rows:
                        label = '[✓] ' + label
                    updated.append(label)
                self._qlist_entries = updated
                self.cmb_qlist.configure(values=updated)
        self.after(0, _refresh_cmb_labels)
        self.after(0, self.progress_bar.set, len(self.inputted_rows) / total_q if total_q else 0)
        try:
            with sync_playwright() as p:
                self.log('Connecting to browser via CDP (port 9222)...')
                browser = p.chromium.connect_over_cdp('http://127.0.0.1:9222')
                context = browser.contexts[0]
                page = context.pages[0]
                page.set_default_timeout(10000)
                self.log('Browser connected.')
                idx = 0
                stopped = False
                while idx < total_q:
                    q = questions[idx]
                    def update_spn(val):
                        self.spn_jump.delete(0, tk.END)
                        self.spn_jump.insert(0, str(val))
                    def update_cmb(i):
                        if hasattr(self, '_qlist_entries') and i < len(self._qlist_entries):
                                self.cmb_qlist.set(self._qlist_entries[i])
                    self.after(0, lambda i=idx: update_cmb(i))
                    self.after(0, lambda i=idx: update_spn(i + 1))
                    inputted_notice = ' [INPUTTED]' if idx in self.inputted_rows else ''
                    self.after(0, self.update_preview_ui, q, inputted_notice)
                    self.after(0, lambda msg=f'Status: [{idx + 1}/{total_q}]{inputted_notice} Navigate browser -> Click \'Fill Current\'': self.lbl_status.configure(text=msg))
                    self.after(0, self.set_button_states, 'ready_to_fill')
                    self.user_action_event.clear()
                    self.user_action_event.wait()
                    choice = self.user_action_choice
                    if choice == 'stop':
                        self.log('User stopped automation.')
                        stopped = True
                        break
                    if choice == 'skip':
                        self.log(f'Q{idx + 1} skipped.')
                        idx += 1
                        continue
                    if choice == 'jump':
                        if self.jump_target is not None and 0 <= self.jump_target < total_q:
                            self.log(f'Jumping to Q{self.jump_target + 1}.')
                            idx = self.jump_target
                        self.jump_target = None
                        continue
                    try:
                        if choice == 'fill':
                            self.log(f'--- Filling Q{idx + 1}/{total_q} ---')
                            self.log(f"  Tipe Soal: {config.get('TIPE_SOAL', 'PGB')}")
                            self.select_mantine(page, 'Tipe Soal', config.get('TIPE_SOAL', 'PGB'))
                            self.log(f"  Level Kognitif: {q['_lk']}")
                            self.select_mantine(page, 'Level Kognitif', q['_lk'])
                            self.log(f"  Tingkat Kesulitan: {q['_tk']}")
                            self.select_mantine(page, 'Tingkat Kesulitan', q['_tk'])
                            self.log(f"  Metode Pengambilan: {config.get('METODE_PENGAMBILAN', '')}")
                            self.select_mantine(page, 'Metode Pengambilan', config.get('METODE_PENGAMBILAN', ''))
                            self.log(f"  Tingkat Kelas: {config.get('TINGKAT_KELAS', '')}")
                            self.select_mantine(page, 'Tingkat Kelas', config.get('TINGKAT_KELAS', ''))
                            self.log(f"  Semester: {config.get('SEMESTER', '')}")
                            self.select_mantine(page, 'Semester', config.get('SEMESTER', ''))
                            self.log(f"  Kota: {config.get('KOTA', '')}")
                            self.select_mantine(page, 'Kota', config.get('KOTA', ''))
                            self.log(f"  Asal Sekolah: {config.get('ASAL_SEKOLAH', '')}")
                            self.select_asal_sekolah(page, config.get('ASAL_SEKOLAH', ''))
                            self.log(f"  Waktu Pengerjaan: {config.get('WAKTU_PENGERJAAN', '')}")
                            self.select_mantine(page, 'Waktu Pengerjaan', config.get('WAKTU_PENGERJAAN', ''))
                            self.log('  Filling Soal (Froala)...')
                            self.fill_froala(page, page.locator('.fr-element.fr-view').first, str(q.get('Soal') or ''))
                            solusi = str(q.get('Solusi') or '').strip()
                            if solusi:
                                self.log('  Filling Solusi (Froala)...')
                                self.fill_froala(page, page.locator('.fr-element.fr-view').nth(1), solusi)
                            else:
                                self.log('  Solusi is empty, skipping.')
                            tipe = config.get('TIPE_SOAL', 'PGB').upper()
                            if tipe == 'PGB':
                                self.log('  Filling PGB answer choices...')
                                self.fill_pgb_options(page, q)
                            self.after(0, lambda msg=f'Status: [{idx + 1}/{total_q}] Fields populated! Validate -> Click \'Submit & Next\'': self.lbl_status.configure(text=msg))
                            self.after(0, self.set_button_states, 'ready_to_submit')
                            self.user_action_event.clear()
                            self.user_action_event.wait()
                            choice = self.user_action_choice
                            if choice == 'stop':
                                self.log('User stopped automation.')
                                stopped = True
                                break
                            if choice == 'skip':
                                self.log(f'Q{idx + 1} skipped.')
                                idx += 1
                                continue
                            if choice == 'jump':
                                if self.jump_target is not None and 0 <= self.jump_target < total_q:
                                    self.log(f'Jumping to Q{self.jump_target + 1}.')
                                    idx = self.jump_target
                                self.jump_target = None
                                continue
                            if choice == 'submit':
                                self.log(f'Submitting Q{idx + 1}...')
                                self.submit_form(page)
                                excel_row_num = q['_excel_row']
                                no_col_letter = openpyxl.utils.get_column_letter(no_col_idx + 1)
                                cell = soal_sheet[f'{no_col_letter}{excel_row_num}']
                                original_no = str(cell.value or '')
                                if not original_no.startswith('[INPUTTED]'):
                                    cell.value = f'[INPUTTED] {original_no}'.strip()
                                wb.save(self.xlsx_path)
                                self.log(f'Q{idx + 1} submitted and marked [INPUTTED].')
                                self.inputted_rows.add(idx)
                                self.after(0, _refresh_cmb_labels)
                                self.after(0, self.progress_bar.set, len(self.inputted_rows) / total_q)
                                idx += 1
                                continue
                    except PWTimeout as e:
                        error_msg = str(e).splitlines()[0] if str(e) else 'Timeout executing element.'
                        self.log(f'TIMEOUT ERROR: {error_msg}')
                        self.after(0, lambda msg=f'Status: Error - Timeout: {error_msg}': self.lbl_status.configure(text=msg[:150]))
                    except Exception as e:
                        error_msg = str(e).splitlines()[0] if str(e) else 'Unknown error.'
                        self.log(f'ERROR: {error_msg}')
                        self.after(0, lambda msg=f'Status: Error - {error_msg}': self.lbl_status.configure(text=msg[:150]))
                if stopped:
                    self.after(0, lambda: self.lbl_status.configure(text='Status: Stopped.'))
                else:
                    self.after(0, self.progress_bar.set, 1)
                    self.log('Automation complete.')
                    self.after(0, lambda: self.lbl_status.configure(text='Status: Automation Complete.'))
                    self.after(0, lambda: self.text_preview.configure(state='normal') or self.text_preview.delete('1.0', tk.END) or self.text_preview.configure(state='disabled'))
                self.after(0, self.set_button_states, 'stopped')
        except Exception as e:
            error_msg = str(e).splitlines()[0] if str(e) else 'Unknown error.'
            self.log(f'ERROR: {error_msg}')
            self.after(0, lambda msg=f'Status: Error - {error_msg}': self.lbl_status.configure(text=msg[:150]))
            self.after(0, self.set_button_states, 'stopped')
    def paste_text(self, page, text):
        pyperclip.copy(text)
        page.keyboard.press('Control+a')
        page.keyboard.press('Control+v')
        time.sleep(0.05)
    def paste_rich(self, page, text):
        text = str(text or '')
        pieces = IMG_PATTERN.split(text)
        if len(pieces) == 1:
            self.paste_text(page, text)
            return
        lookup = getattr(self, 'image_lookup', None) or {}
        cleared = False
        for n, piece in enumerate(pieces):
            if n % 2 == 0:
                if not piece.strip():
                    continue
                pyperclip.copy(piece)
                if not cleared:
                    page.keyboard.press('Control+a')
                    cleared = True
                page.keyboard.press('Control+v')
                time.sleep(0.05)
            else:
                key = piece.strip()
                blob = lookup.get(key)
                if blob is None:
                    self.log(f'  WARNING: Image not found in the Images sheet: {key}')
                    continue
                self.paste_image(page, blob, select_all=not cleared)
                cleared = True
    def copy_image_to_clipboard(self, blob):
        from PIL import Image
        import win32clipboard
        im = Image.open(io.BytesIO(blob))
        if im.mode in ('RGBA', 'LA') or (im.mode == 'P' and 'transparency' in im.info):
            im = im.convert('RGBA')
            bg = Image.new('RGB', im.size, (255, 255, 255))
            bg.paste(im, mask=im.split()[3])
            im = bg
        else:
            im = im.convert('RGB')
        out = io.BytesIO()
        im.save(out, 'BMP')
        data = out.getvalue()[14:]
        last_error = None
        for _ in range(10):
            try:
                win32clipboard.OpenClipboard()
                try:
                    win32clipboard.EmptyClipboard()
                    win32clipboard.SetClipboardData(win32clipboard.CF_DIB, data)
                finally:
                    win32clipboard.CloseClipboard()
                return
            except Exception as e:
                last_error = e
                time.sleep(0.1)
        raise RuntimeError(f'Could not put the image on the clipboard: {last_error}')
    def paste_image(self, page, blob, select_all=False):
        self.copy_image_to_clipboard(blob)
        img_locator = page.locator('.fr-element.fr-view img')
        before = img_locator.count()
        if select_all:
            page.keyboard.press('Control+a')
        page.keyboard.press('Control+v')
        deadline = time.time() + 8
        while time.time() < deadline:
            if img_locator.count() > before:
                break
            time.sleep(0.1)
        else:
            self.log('  WARNING: The pasted image did not show up in the editor (timeout).')
        deadline = time.time() + 8
        while time.time() < deadline and page.locator('.fr-element.fr-view img.fr-uploading').count() > 0:
            time.sleep(0.1)
        time.sleep(0.2)
    def select_mantine(self, page, label_text, value):
        if not str(value).strip():
            return
        else:
            try:
                combo = page.locator(f'text={label_text}').locator('..').locator('[role=combobox]')
                combo.click()
                time.sleep(0.05)
                page.locator(f'[role=option]:has-text(\"{value}\")').first.click()
                time.sleep(0.05)
            except PWTimeout:
                self.log(f'  TIMEOUT: Could not find combobox for \'{label_text}\' (value=\'{value}\'). Skipping field.')
    def select_asal_sekolah(self, page, school_name):
        try:
            input_el = page.get_by_role('searchbox', name='Asal Sekolah')
            input_el.click()
            input_el.fill(school_name[:6])
            time.sleep(0.05)
            page.locator(f'[role=option]:has-text(\"{school_name}\")').first.click()
            time.sleep(0.05)
        except PWTimeout:
            self.log(f'  TIMEOUT: Could not fill Asal Sekolah (\'{school_name}\'). Skipping field.')
    def fill_froala(self, page, editor_locator, text):
        editor_locator.click()
        self.paste_rich(page, text)
    def fill_pgb_options(self, page, q):
        choices = [str(q.get('A') or '').strip(), str(q.get('B') or '').strip(), str(q.get('C') or '').strip(), str(q.get('D') or '').strip(), str(q.get('E') or '').strip()]
        jawaban = str(q.get('Jawaban') or 'A').strip().upper()
        correct_index = 'ABCDE'.index(jawaban) if jawaban in 'ABCDE' else 0
        page.get_by_role('tab', name='PGB', exact=True).click()
        time.sleep(0.05)
        pgb_panel = page.get_by_role('tabpanel', name='PGB')
        for choice_text in choices:
            pgb_panel.get_by_role('button', name='Tambah Opsi').click()
            time.sleep(0.05)
            last_editor = page.locator('.fr-element.fr-view').last
            last_editor.click()
            self.paste_rich(page, choice_text)
        radios = pgb_panel.locator('input[type=radio]')
        radios.nth(correct_index).click()
        time.sleep(0.05)
        pgb_panel.locator('text=Full Credit').locator('..').locator('input').fill('1')
        time.sleep(0.05)
    def submit_form(self, page):
        page.locator('text=Preview Soal').click()
        time.sleep(0.3)
        save_btn = page.locator('button:has-text(\'Simpan\'), button:has-text(\'Submit\')').first
        if save_btn.is_visible():
            save_btn.click()
            time.sleep(0.3)
    def init_extractor_tab(self):
        ctk.CTkLabel(self.tab_ext, text='Filter & Metadata Setup', font=('Arial', 14, 'bold')).pack(pady=10)
        fields = [('EXT_NAMA', 'Nama:'), ('EXT_NIK', 'NIK:'), ('EXT_MP', 'Mata Pelajaran:'), ('EXT_KS', 'Kelas/Sekolah:'), ('EXT_MAT', 'Materi:'), ('EXT_START', 'ID Pertama:'), ('EXT_END', 'ID Terakhir:')]
        for key, label in fields:
            frame = ctk.CTkFrame(self.tab_ext, fg_color='transparent')
            frame.pack(fill='x', padx=10, pady=2)
            ctk.CTkLabel(frame, text=label, width=120, anchor='w').pack(side='left')
            entry = ctk.CTkEntry(frame)
            entry.pack(side='left', expand=True, fill='x', padx=5)
            self.config_entries[key] = entry
        ctk.CTkButton(self.tab_ext, text='Save Extractor Defaults', command=self.save_config_to_file).pack(pady=10)
        ctk.CTkButton(self.tab_ext, text='Scan Page & Copy IDs to Clipboard', command=self.start_id_extraction).pack(pady=10, fill='x', padx=20)
    def start_id_extraction(self):
        try:
            imin = min(int(self.config_entries['EXT_START'].get().strip()), int(self.config_entries['EXT_END'].get().strip()))
            imax = max(int(self.config_entries['EXT_START'].get().strip()), int(self.config_entries['EXT_END'].get().strip()))
        except ValueError:
            return None
        def run():
            try:
                with sync_playwright() as p:
                    browser = p.chromium.connect_over_cdp('http://127.0.0.1:9222')
                    context = browser.contexts[0]
                    page = context.pages[0]
                    full_text = page.locator('body').inner_text()
                    candidates = re.findall('\\b(\\d{7})\\b', full_text)
                    all_ids = list(dict.fromkeys((int(x) for x in candidates)))
                    if not all_ids:
                        return
                    filtered = sorted((i for i in all_ids if imin <= i <= imax))
                    if not filtered:
                        return
                    header = '\n'.join([f"Mata Pelajaran: {self.config_entries['EXT_MP'].get().strip()}", f"Nama: {self.config_entries['EXT_NAMA'].get().strip()}", f"NIK : {self.config_entries['EXT_NIK'].get().strip()}", f"Kelas/Sekolah: {self.config_entries['EXT_KS'].get().strip()}", f"Materi: {self.config_entries['EXT_MAT'].get().strip()}"])
                    result = header + '\n' + '\n'.join((str(i) for i in filtered))
                    pyperclip.copy(result)
            except Exception:
                return None
        threading.Thread(target=run, daemon=True).start()
if __name__ == '__main__':
    app = AutomationApp()
    app.mainloop()