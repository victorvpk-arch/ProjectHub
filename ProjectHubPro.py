import os
import re
import sys
import ssl
import json
import time
import shutil
import zipfile
import traceback
import urllib.request
import threading
import subprocess
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, filedialog
import customtkinter as ctk
from pypdf import PdfReader, PdfWriter

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

try:
    import pystray
    from PIL import Image
    HAS_TRAY = True
except ImportError:
    HAS_TRAY = False

APP_VERSION = '5.2.5'
GITHUB_API_URL = 'https://github.com'
SECTION_TAGS = ('АР', 'КР', 'КЖ', 'КМД', 'КМ', 'ОВ', 'ВК', 'ОБМ', 'ГП', 'ТХ', 'ЭОМ', 'СС', 'ВЫНОС')
TRASH_EXTS = ('.bak', '.sv$', '.ac$', '.skb', '.dwl', '.dwl2')
ARCHIVE_PREFIX = '(АРХИВ) '
CODEX_FILE = r'C:\PH_Bridge\codex_ext\codex.js'


import os
import re
import sys
import ssl
import json
import time
import shutil
import zipfile
import traceback
import urllib.request
import threading
import subprocess
from datetime import datetime
import tkinter as tk
from tkinter import messagebox, filedialog
import customtkinter as ctk
from pypdf import PdfReader, PdfWriter

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False

try:
    import pystray
    from PIL import Image
    HAS_TRAY = True
except ImportError:
    HAS_TRAY = False

APP_VERSION = '5.2.5'
GITHUB_API_URL = 'https://github.com'
SECTION_TAGS = ('АР', 'КР', 'КЖ', 'КМД', 'КМ', 'ОВ', 'ВК', 'ОБМ', 'ГП', 'ТХ', 'ЭОМ', 'СС', 'ВЫНОС')
TRASH_EXTS = ('.bak', '.sv$', '.ac$', '.skb', '.dwl', '.dwl2')
ARCHIVE_PREFIX = '(АРХИВ) '
CODEX_FILE = r'C:\PH_Bridge\codex_ext\codex.js'


def safe_name(val):
    res = str(val)
    for ch in ('\\', '/', ':', '*', '?', '"', '<', '>', '|'):
        res = res.replace(ch, '-')
    return res


def detect_yandex():
    user_home = os.path.expanduser('~')
    for folder in ('Яндекс.Диск', 'Yandex.Disk', 'YandexDisk'):
        p_home = os.path.join(user_home, folder)
        if os.path.exists(p_home):
            return p_home
        for drive in ('C:', 'D:', 'E:', 'F:'):
            p_root = os.path.join(drive + '\\', folder)
            if os.path.exists(p_root):
                return p_root
    return user_home


def detect_autodesk_versions():
    revit_ver = 'R27'
    cad_ver = 'CAD27'
    base_adsk = r'C:\Program Files\Autodesk'
    if os.path.exists(base_adsk):
        for d in sorted(os.listdir(base_adsk)):
            if d.startswith('Revit 20') and len(d) >= 10:
                revit_ver = 'R' + d.__getitem__(slice(-2, None))
            elif d.startswith('AutoCAD 20') and len(d) >= 12:
                cad_ver = 'CAD' + d.__getitem__(slice(-2, None))
    return revit_ver, cad_ver


def safe_name(val):
    res = str(val)
    for ch in ('\\', '/', ':', '*', '?', '"', '<', '>', '|'):
        res = res.replace(ch, '-')
    return res


def detect_yandex():
    user_home = os.path.expanduser('~')
    for folder in ('Яндекс.Диск', 'Yandex.Disk', 'YandexDisk'):
        p_home = os.path.join(user_home, folder)
        if os.path.exists(p_home):
            return p_home
        for drive in ('C:', 'D:', 'E:', 'F:'):
            p_root = os.path.join(drive + '\\', folder)
            if os.path.exists(p_root):
                return p_root
    return user_home


def detect_autodesk_versions():
    revit_ver = 'R27'
    cad_ver = 'CAD27'
    base_adsk = r'C:\Program Files\Autodesk'
    if os.path.exists(base_adsk):
        for d in sorted(os.listdir(base_adsk)):
            if d.startswith('Revit 20') and len(d) >= 10:
                revit_ver = 'R' + d.__getitem__(slice(-2, None))
            elif d.startswith('AutoCAD 20') and len(d) >= 12:
                cad_ver = 'CAD' + d.__getitem__(slice(-2, None))
    return revit_ver, cad_ver


APP_DATA = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'ProjectHubPro')
os.makedirs(APP_DATA, exist_ok=True)
CFG_FILE = os.path.join(APP_DATA, 'config.json')

DEF_CFG = {
    'root_dir': detect_yandex(),
    'local_drive': 'D:',
    'base_folder': '00_БАЗА_И_ШАБЛОНЫ',
    'starter_folder': '03_Стартовые_файлы_проекта',
    'projects_folder': '02_ПРОЕКТЫ',
    'archive_folder': '99_АРХИВ_ЗАВЕРШЕННЫХ',
    'incoming_folder': '07_Входящие_ПДФ_проверка',
    'quarantine_folder': '09_Неопределенный_проект',
    'target_pdf_subfolder': '00_Входящие_PDF_и_ТЗ',
    'theme': 'Dark',
    'autopilot': False,
    'update_url': GITHUB_API_URL,
    'stop_words': 'СХПК, СОВХОЗ, ООО, ЗАО, ОАО, ПРОЕКТ, МОИ',
    'aliases': {}
}


def load_cfg():
    c = DEF_CFG.copy()
    dirty = False
    if os.path.exists(CFG_FILE):
        try:
            with open(CFG_FILE, 'r', encoding='utf-8-sig') as f:
                data = json.load(f)
                if isinstance(data, dict):
                    c.update(data)
        except Exception:
            dirty = True
    for k in ('base_folder', 'starter_folder', 'projects_folder', 'archive_folder', 'incoming_folder', 'quarantine_folder', 'target_pdf_subfolder'):
        val = str(c.get(k, ''))
        if 'Р‘' in val or 'Рџ' in val or 'Рђ' in val or 'Рќ' in val or 'Р’' in val or 'РЎ' in val:
            c[k] = DEF_CFG.get(k)
            dirty = True
    if not c.get('root_dir') or not os.path.exists(str(c.get('root_dir'))):
        c['root_dir'] = detect_yandex()
        dirty = True
    if not c.get('update_url') or 'version.json' in str(c.get('update_url', '')):
        c['update_url'] = GITHUB_API_URL
        dirty = True
    if dirty:
        save_cfg(c)
    return c


def save_cfg(c):
    with open(CFG_FILE, 'w', encoding='utf-8') as f:
        json.dump(c, f, ensure_ascii=False, indent=4)


APP_DATA = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'ProjectHubPro')
os.makedirs(APP_DATA, exist_ok=True)
CFG_FILE = os.path.join(APP_DATA, 'config.json')

DEF_CFG = {
    'root_dir': detect_yandex(),
    'local_drive': 'D:',
    'base_folder': '00_БАЗА_И_ШАБЛОНЫ',
    'starter_folder': '03_Стартовые_файлы_проекта',
    'projects_folder': '02_ПРОЕКТЫ',
    'archive_folder': '99_АРХИВ_ЗАВЕРШЕННЫХ',
    'incoming_folder': '07_Входящие_ПДФ_проверка',
    'quarantine_folder': '09_Неопределенный_проект',
    'target_pdf_subfolder': '00_Входящие_PDF_и_ТЗ',
    'theme': 'Dark',
    'autopilot': False,
    'update_url': GITHUB_API_URL,
    'stop_words': 'СХПК, СОВХОЗ, ООО, ЗАО, ОАО, ПРОЕКТ, МОИ',
    'aliases': {}
}


def load_cfg():
    c = DEF_CFG.copy()
    dirty = False
    if os.path.exists(CFG_FILE):
        try:
            with open(CFG_FILE, 'r', encoding='utf-8-sig') as f:
                data = json.load(f)
                if isinstance(data, dict):
                    c.update(data)
        except Exception:
            dirty = True
    for k in ('base_folder', 'starter_folder', 'projects_folder', 'archive_folder', 'incoming_folder', 'quarantine_folder', 'target_pdf_subfolder'):
        val = str(c.get(k, ''))
        if 'Р‘' in val or 'Рџ' in val or 'Рђ' in val or 'Рќ' in val or 'Р’' in val or 'РЎ' in val:
            c[k] = DEF_CFG.get(k)
            dirty = True
    if not c.get('root_dir') or not os.path.exists(str(c.get('root_dir'))):
        c['root_dir'] = detect_yandex()
        dirty = True
    if not c.get('update_url') or 'version.json' in str(c.get('update_url', '')):
        c['update_url'] = GITHUB_API_URL
        dirty = True
    if dirty:
        save_cfg(c)
    return c


def save_cfg(c):
    with open(CFG_FILE, 'w', encoding='utf-8') as f:
        json.dump(c, f, ensure_ascii=False, indent=4)


def fmt_size(num_bytes):
    if num_bytes < 1024:
        return f'{num_bytes} Б'
    elif num_bytes < 1024 * 1024:
        return f'{num_bytes / 1024:.1f} КБ'
    return f'{num_bytes / (1024 * 1024):.2f} МБ'


def parse_ver(v_str):
    nums = re.findall(r'\d+', str(v_str))
    return tuple(int(n) for n in nums)


def read_codex_rules():
    if os.path.exists(CODEX_FILE):
        try:
            raw = open(CODEX_FILE, 'r', encoding='utf-8').read()
            lines = re.findall(r'^\s*"(.*?)",?\s*$', raw, re.M)
            if lines:
                return '\n'.join(l.replace('\\\\', '\\') for l in lines)
        except Exception:
            pass
    return (
        'При выдаче любого кода соблюдай правила:\n'
        '1. Метка файла в 1-й строке: # FILE: Имя_версия.py\n'
        '2. Весь код целиком за один ответ короткими блоками по 40-55 строк.\n'
        '3. Без квадратных скобок для индексов и списков.\n\nЗадача: '
    )


def fmt_size(num_bytes):
    if num_bytes < 1024:
        return f'{num_bytes} Б'
    elif num_bytes < 1024 * 1024:
        return f'{num_bytes / 1024:.1f} КБ'
    return f'{num_bytes / (1024 * 1024):.2f} МБ'


def parse_ver(v_str):
    nums = re.findall(r'\d+', str(v_str))
    return tuple(int(n) for n in nums)


def read_codex_rules():
    if os.path.exists(CODEX_FILE):
        try:
            raw = open(CODEX_FILE, 'r', encoding='utf-8').read()
            lines = re.findall(r'^\s*"(.*?)",?\s*$', raw, re.M)
            if lines:
                return '\n'.join(l.replace('\\\\', '\\') for l in lines)
        except Exception:
            pass
    return (
        'При выдаче любого кода соблюдай правила:\n'
        '1. Метка файла в 1-й строке: # FILE: Имя_версия.py\n'
        '2. Весь код целиком за один ответ короткими блоками по 40-55 строк.\n'
        '3. Без квадратных скобок для индексов и списков.\n\nЗадача: '
    )


class ProjectHubPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.cfg = load_cfg()
        self.revit_ver, self.cad_ver = detect_autodesk_versions()
        self.title(f'Пульт управления проектами v{APP_VERSION} ({self.revit_ver} / {self.cad_ver})')
        self.geometry('1260x780')
        try:
            ctk.set_appearance_mode(self.cfg.get('theme', 'Dark'))
        except Exception:
            pass

        self.pdf_items = list()
        self.project_list = list()
        self.active_projects = list()
        self.selected_project = ''
        self.tpl_map = dict()
        self.zip_file_vars = list()
        self.merge_pdf_paths = list()
        self.remote_exe = None
        self.tray = None
        self.auto_var = tk.BooleanVar(value=bool(self.cfg.get('autopilot', False)))
        self.show_arch_var = tk.BooleanVar(value=False)

        self._bind_clipboard_fix()
        self._ensure_base_dirs()
        self._build_ui()
        self.refresh_projects()
        self.scan_pdfs_async()
        self.check_upd_async(manual=False)
        self.protocol('WM_DELETE_WINDOW', self._on_close)
        if self.auto_var.get():
            threading.Thread(target=self._auto_loop, daemon=True).start()

    def _bind_clipboard_fix(self):
        def _keypress(event):
            if (event.state & 0x4) != 0:
                if event.keycode == 86:
                    event.widget.event_generate('<<Paste>>')
                    return 'break'
                elif event.keycode == 67:
                    event.widget.event_generate('<<Copy>>')
                    return 'break'
                elif event.keycode == 88:
                    event.widget.event_generate('<<Cut>>')
                    return 'break'
                elif event.keycode == 65:
                    if hasattr(event.widget, 'select_range'):
                        event.widget.select_range(0, 'end')
                    return 'break'
        self.bind_all('<KeyPress>', _keypress)


class ProjectHubPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.cfg = load_cfg()
        self.revit_ver, self.cad_ver = detect_autodesk_versions()
        self.title(f'Пульт управления проектами v{APP_VERSION} ({self.revit_ver} / {self.cad_ver})')
        self.geometry('1260x780')
        try:
            ctk.set_appearance_mode(self.cfg.get('theme', 'Dark'))
        except Exception:
            pass

        self.pdf_items = list()
        self.project_list = list()
        self.active_projects = list()
        self.selected_project = ''
        self.tpl_map = dict()
        self.zip_file_vars = list()
        self.merge_pdf_paths = list()
        self.remote_exe = None
        self.tray = None
        self.auto_var = tk.BooleanVar(value=bool(self.cfg.get('autopilot', False)))
        self.show_arch_var = tk.BooleanVar(value=False)

        self._bind_clipboard_fix()
        self._ensure_base_dirs()
        self._build_ui()
        self.refresh_projects()
        self.scan_pdfs_async()
        self.check_upd_async(manual=False)
        self.protocol('WM_DELETE_WINDOW', self._on_close)
        if self.auto_var.get():
            threading.Thread(target=self._auto_loop, daemon=True).start()

    def _bind_clipboard_fix(self):
        def _keypress(event):
            if (event.state & 0x4) != 0:
                if event.keycode == 86:
                    event.widget.event_generate('<<Paste>>')
                    return 'break'
                elif event.keycode == 67:
                    event.widget.event_generate('<<Copy>>')
                    return 'break'
                elif event.keycode == 88:
                    event.widget.event_generate('<<Cut>>')
                    return 'break'
                elif event.keycode == 65:
                    if hasattr(event.widget, 'select_range'):
                        event.widget.select_range(0, 'end')
                    return 'break'
        self.bind_all('<KeyPress>', _keypress)


    def _paths(self):
        r = self.cfg.get('root_dir') or detect_yandex()
        b = os.path.join(r, self.cfg.get('base_folder', '00_БАЗА_И_ШАБЛОНЫ'))
        p = os.path.join(r, self.cfg.get('projects_folder', '02_ПРОЕКТЫ'))
        arch = os.path.join(r, self.cfg.get('archive_folder', '99_АРХИВ_ЗАВЕРШЕННЫХ'))
        i = os.path.join(b, self.cfg.get('incoming_folder', '07_Входящие_ПДФ_проверка'))
        q = os.path.join(b, self.cfg.get('quarantine_folder', '09_Неопределенный_проект'))
        st = os.path.join(b, self.cfg.get('starter_folder', '03_Стартовые_файлы_проекта'))
        ld = self.cfg.get('local_drive', 'D:').rstrip('\\/')
        scan_root = os.path.join(ld + '\\', '01_ЗАМЕРЫ_И_СКАНИРОВАНИЕ')
        return {
            'root': r, 'base': b, 'projs': p, 'arch': arch, 'inc': i,
            'quar': q, 'log': os.path.join(i, '_История_перемещений.txt'),
            'starter': st, 'scan_root': scan_root
        }

    def _get_proj_dir(self, key=None):
        sel = self.selected_project if key is None else key
        if not sel:
            return ''
        paths = self._paths()
        if sel.startswith(ARCHIVE_PREFIX):
            real_name = sel.__getitem__(slice(len(ARCHIVE_PREFIX), None))
            return os.path.join(paths.get('arch'), real_name)
        return os.path.join(paths.get('projs'), sel)

    def _ensure_base_dirs(self):
        p = self._paths()
        b = p.get('base')
        subs = (
            os.path.join(b, '01_Revit_Семейства', 'АР'),
            os.path.join(b, '01_Revit_Семейства', 'КР_КЖ'),
            os.path.join(b, '01_Revit_Семейства', 'ОВ_ВК'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'Revit_и_ФОП'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'AutoCAD_и_Civil'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'Tekla_и_Advance'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'SketchUp'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'Офис_XLS_DOC_HTML'),
            os.path.join(b, '04_Плагины_и_Скрипты'),
            p.get('projs'), p.get('arch'), p.get('inc'), p.get('quar'), p.get('starter')
        )
        for d in subs:
            try:
                os.makedirs(d, exist_ok=True)
            except Exception:
                pass


    def _paths(self):
        r = self.cfg.get('root_dir') or detect_yandex()
        b = os.path.join(r, self.cfg.get('base_folder', '00_БАЗА_И_ШАБЛОНЫ'))
        p = os.path.join(r, self.cfg.get('projects_folder', '02_ПРОЕКТЫ'))
        arch = os.path.join(r, self.cfg.get('archive_folder', '99_АРХИВ_ЗАВЕРШЕННЫХ'))
        i = os.path.join(b, self.cfg.get('incoming_folder', '07_Входящие_ПДФ_проверка'))
        q = os.path.join(b, self.cfg.get('quarantine_folder', '09_Неопределенный_проект'))
        st = os.path.join(b, self.cfg.get('starter_folder', '03_Стартовые_файлы_проекта'))
        ld = self.cfg.get('local_drive', 'D:').rstrip('\\/')
        scan_root = os.path.join(ld + '\\', '01_ЗАМЕРЫ_И_СКАНИРОВАНИЕ')
        return {
            'root': r, 'base': b, 'projs': p, 'arch': arch, 'inc': i,
            'quar': q, 'log': os.path.join(i, '_История_перемещений.txt'),
            'starter': st, 'scan_root': scan_root
        }

    def _get_proj_dir(self, key=None):
        sel = self.selected_project if key is None else key
        if not sel:
            return ''
        paths = self._paths()
        if sel.startswith(ARCHIVE_PREFIX):
            real_name = sel.__getitem__(slice(len(ARCHIVE_PREFIX), None))
            return os.path.join(paths.get('arch'), real_name)
        return os.path.join(paths.get('projs'), sel)

    def _ensure_base_dirs(self):
        p = self._paths()
        b = p.get('base')
        subs = (
            os.path.join(b, '01_Revit_Семейства', 'АР'),
            os.path.join(b, '01_Revit_Семейства', 'КР_КЖ'),
            os.path.join(b, '01_Revit_Семейства', 'ОВ_ВК'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'Revit_и_ФОП'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'AutoCAD_и_Civil'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'Tekla_и_Advance'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'SketchUp'),
            os.path.join(b, '02_Шаблоны_и_Стандарты', 'Офис_XLS_DOC_HTML'),
            os.path.join(b, '04_Плагины_и_Скрипты'),
            p.get('projs'), p.get('arch'), p.get('inc'), p.get('quar'), p.get('starter')
        )
        for d in subs:
            try:
                os.makedirs(d, exist_ok=True)
            except Exception:
                pass


    def _copy_codex_clip(self):
        txt = read_codex_rules()
        self.clipboard_clear()
        self.clipboard_append(txt)
        self.update()
        self.btn_codex.configure(text='Скопировано!')
        self.after(2000, lambda: self.btn_codex.configure(text='Кодекс ИИ'))

    def _open_codex_file(self, event=None):
        if os.path.exists(CODEX_FILE):
            subprocess.Popen(('notepad.exe', CODEX_FILE))
        else:
            messagebox.showinfo('Инфо', f'Файл Кодекса не найден:\n{CODEX_FILE}')

    def _build_ui(self):
        top = ctk.CTkFrame(self, height=52, corner_radius=0)
        top.pack(fill='x')
        ym_now = datetime.now().strftime('%Y_%m')
        td_now = datetime.now().strftime('%Y-%m-%d')
        ctk.CTkLabel(
            top,
            text=f'  ПУЛЬТ УПРАВЛЕНИЯ ПРОЕКТАМИ ({self.revit_ver} / {self.cad_ver})  |  Месяц: {ym_now}  |  Дата: {td_now}',
            font=ctk.CTkFont(size=14, weight='bold')
        ).pack(side='left', padx=12, pady=10)
        ctk.CTkSwitch(top, text='Автопилот', variable=self.auto_var, command=self._toggle_auto).pack(side='left', padx=10)
        self.btn_codex = ctk.CTkButton(top, text='Кодекс ИИ', command=self._copy_codex_clip, fg_color='#1f6aa5', width=110)
        self.btn_codex.pack(side='left', padx=6)
        self.btn_codex.bind('<Button-3>', self._open_codex_file)
        self.btn_upd = ctk.CTkButton(top, text='Обновить', command=self._do_upd_async, fg_color='#d35400', width=155)
        self.status = ctk.CTkLabel(top, text='Готов', text_color='gray')
        self.status.pack(side='right', padx=15)

        main = ctk.CTkFrame(self, fg_color='transparent')
        main.pack(fill='both', expand=True, padx=10, pady=8)

        left = ctk.CTkFrame(main, width=285)
        left.pack(side='left', fill='y', padx=(0, 8))
        left.pack_propagate(False)
        ctk.CTkLabel(left, text='ПРОЕКТЫ (клик — выбрать)', font=ctk.CTkFont(weight='bold')).pack(pady=(8, 2))
        self.lbl_sel_proj = ctk.CTkLabel(left, text='Не выбран', text_color='#3498db', font=ctk.CTkFont(size=12, weight='bold'))
        self.lbl_sel_proj.pack(pady=(0, 4))
        self.p_search = ctk.CTkEntry(left, placeholder_text='Поиск проекта...')
        self.p_search.pack(fill='x', padx=8, pady=4)
        self.p_search.bind('<KeyRelease>', lambda e: self._render_projs())
        ctk.CTkCheckBox(left, text='Показать архив завершённых', variable=self.show_arch_var, command=self.refresh_projects, font=ctk.CTkFont(size=12)).pack(anchor='w', padx=10, pady=(2, 4))
        self.p_scroll = ctk.CTkScrollableFrame(left)
        self.p_scroll.pack(fill='both', expand=True, padx=4, pady=4)
        ctk.CTkButton(left, text='Открыть папку выбранного', command=self._open_sel_proj, fg_color='gray30').pack(fill='x', padx=8, pady=(4, 3))
        self.btn_arch = ctk.CTkButton(left, text='В архив (Завершён)', command=self._toggle_archive_proj, fg_color='#5d6d7e')
        self.btn_arch.pack(fill='x', padx=8, pady=(0, 6))


    def _copy_codex_clip(self):
        txt = read_codex_rules()
        self.clipboard_clear()
        self.clipboard_append(txt)
        self.update()
        self.btn_codex.configure(text='Скопировано!')
        self.after(2000, lambda: self.btn_codex.configure(text='Кодекс ИИ'))

    def _open_codex_file(self, event=None):
        if os.path.exists(CODEX_FILE):
            subprocess.Popen(('notepad.exe', CODEX_FILE))
        else:
            messagebox.showinfo('Инфо', f'Файл Кодекса не найден:\n{CODEX_FILE}')

    def _build_ui(self):
        top = ctk.CTkFrame(self, height=52, corner_radius=0)
        top.pack(fill='x')
        ym_now = datetime.now().strftime('%Y_%m')
        td_now = datetime.now().strftime('%Y-%m-%d')
        ctk.CTkLabel(
            top,
            text=f'  ПУЛЬТ УПРАВЛЕНИЯ ПРОЕКТАМИ ({self.revit_ver} / {self.cad_ver})  |  Месяц: {ym_now}  |  Дата: {td_now}',
            font=ctk.CTkFont(size=14, weight='bold')
        ).pack(side='left', padx=12, pady=10)
        ctk.CTkSwitch(top, text='Автопилот', variable=self.auto_var, command=self._toggle_auto).pack(side='left', padx=10)
        self.btn_codex = ctk.CTkButton(top, text='Кодекс ИИ', command=self._copy_codex_clip, fg_color='#1f6aa5', width=110)
        self.btn_codex.pack(side='left', padx=6)
        self.btn_codex.bind('<Button-3>', self._open_codex_file)
        self.btn_upd = ctk.CTkButton(top, text='Обновить', command=self._do_upd_async, fg_color='#d35400', width=155)
        self.status = ctk.CTkLabel(top, text='Готов', text_color='gray')
        self.status.pack(side='right', padx=15)

        main = ctk.CTkFrame(self, fg_color='transparent')
        main.pack(fill='both', expand=True, padx=10, pady=8)

        left = ctk.CTkFrame(main, width=285)
        left.pack(side='left', fill='y', padx=(0, 8))
        left.pack_propagate(False)
        ctk.CTkLabel(left, text='ПРОЕКТЫ (клик — выбрать)', font=ctk.CTkFont(weight='bold')).pack(pady=(8, 2))
        self.lbl_sel_proj = ctk.CTkLabel(left, text='Не выбран', text_color='#3498db', font=ctk.CTkFont(size=12, weight='bold'))
        self.lbl_sel_proj.pack(pady=(0, 4))
        self.p_search = ctk.CTkEntry(left, placeholder_text='Поиск проекта...')
        self.p_search.pack(fill='x', padx=8, pady=4)
        self.p_search.bind('<KeyRelease>', lambda e: self._render_projs())
        ctk.CTkCheckBox(left, text='Показать архив завершённых', variable=self.show_arch_var, command=self.refresh_projects, font=ctk.CTkFont(size=12)).pack(anchor='w', padx=10, pady=(2, 4))
        self.p_scroll = ctk.CTkScrollableFrame(left)
        self.p_scroll.pack(fill='both', expand=True, padx=4, pady=4)
        ctk.CTkButton(left, text='Открыть папку выбранного', command=self._open_sel_proj, fg_color='gray30').pack(fill='x', padx=8, pady=(4, 3))
        self.btn_arch = ctk.CTkButton(left, text='В архив (Завершён)', command=self._toggle_archive_proj, fg_color='#5d6d7e')
        self.btn_arch.pack(fill='x', padx=8, pady=(0, 6))
