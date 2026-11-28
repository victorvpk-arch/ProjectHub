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

APP_VERSION = '5.2.4'
GITHUB_API_URL = 'https://github.com'
SECTION_TAGS = ('АР', 'КР', 'КЖ', 'КМД', 'КМ', 'ОВ', 'ВК', 'ОБМ', 'ГП', 'ТХ', 'ЭОМ', 'СС', 'ВЫНОС')
TRASH_EXTS = ('.bak', '.sv$', '.ac$', '.skb', '.dwl', '.dwl2')
ARCHIVE_PREFIX = '(АРХИВ) '


def safe_name(val):
    res = str(val)
    for ch in ('\\', '/', ':', '*', '?', '"', '<', '>', '|'):
        res = res.replace(ch, '-')
    return res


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

APP_VERSION = '5.2.4'
GITHUB_API_URL = 'https://github.com'
SECTION_TAGS = ('АР', 'КР', 'КЖ', 'КМД', 'КМ', 'ОВ', 'ВК', 'ОБМ', 'ГП', 'ТХ', 'ЭОМ', 'СС', 'ВЫНОС')
TRASH_EXTS = ('.bak', '.sv$', '.ac$', '.skb', '.dwl', '.dwl2')
ARCHIVE_PREFIX = '(АРХИВ) '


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


def fmt_size(num_bytes):
    if num_bytes < 1024:
        return f'{num_bytes} Б'
    elif num_bytes < 1024 * 1024:
        return f'{num_bytes / 1024:.1f} КБ'
    return f'{num_bytes / (1024 * 1024):.2f} МБ'


def parse_ver(v_str):
    nums = re.findall(r'\d+', str(v_str))
    return tuple(int(n) for n in nums)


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

        self.tabs = ctk.CTkTabview(main)
        self.tabs.pack(side='left', fill='both', expand=True)
        t1 = self.tabs.add('1. Новый объект')
        t2 = self.tabs.add('2. Добавить файл / ПО')
        t3 = self.tabs.add('3. Выдача / Склейка PDF / ZIP')
        t4 = self.tabs.add('4. Выноски и Backup')
        t5 = self.tabs.add('5. Входящие PDF')
        t6 = self.tabs.add('Настройки')

        self._build_tab_new(t1)
        self._build_tab_add(t2)
        self._build_tab_pub_zip(t3)
        self._build_tab_ops(t4)
        self._build_tab_pdf(t5)
        self._build_tab_sett(t6)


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

        self.tabs = ctk.CTkTabview(main)
        self.tabs.pack(side='left', fill='both', expand=True)
        t1 = self.tabs.add('1. Новый объект')
        t2 = self.tabs.add('2. Добавить файл / ПО')
        t3 = self.tabs.add('3. Выдача / Склейка PDF / ZIP')
        t4 = self.tabs.add('4. Выноски и Backup')
        t5 = self.tabs.add('5. Входящие PDF')
        t6 = self.tabs.add('Настройки')

        self._build_tab_new(t1)
        self._build_tab_add(t2)
        self._build_tab_pub_zip(t3)
        self._build_tab_ops(t4)
        self._build_tab_pdf(t5)
        self._build_tab_sett(t6)


    def _build_tab_new(self, tab):
        ym = datetime.now().strftime('%Y_%m')
        ctk.CTkLabel(tab, text=f'1. Создание НОВОГО ОБЪЕКТА (Авто-префикс: {ym}_)', font=ctk.CTkFont(size=15, weight='bold')).pack(anchor='w', padx=16, pady=(14, 6))
        ctk.CTkLabel(tab, text='Введите название объекта без пробелов (например: ЖК_Рассвет):').pack(anchor='w', padx=16, pady=(4, 2))
        self.ent_new_obj = ctk.CTkEntry(tab, width=460, height=36, placeholder_text='ЖК_Рассвет')
        self.ent_new_obj.pack(anchor='w', padx=16, pady=6)

        info_txt = (
            f'Будет создана точная структура папок:\n'
            f'  • 00_Входящие_PDF_и_ТЗ\n'
            f'  • 01_({self.revit_ver})_Revit (+ Backup)\n'
            f'  • 02_({self.cad_ver})_AutoCAD (+ Xref, Эскизы)\n'
            f'  • 03_(DOC)_Офис_и_Расчеты\n'
            f'  • 04_(PDF)_Выдача_Заказчику\n'
            f'  • 05_(ГЕО)_Выноски_и_Геодезия (01_Подготовка_в_CAD, 02_Файлы_для_приборов, 03_Исполнительная)\n'
            f'  • На диске {self.cfg.get("local_drive", "D:")}\\01_ЗАМЕРЫ_И_СКАНИРОВАНИЕ + ярлык в папке проекта'
        )
        ctk.CTkLabel(tab, text=info_txt, justify='left', text_color='gray75').pack(anchor='w', padx=16, pady=10)
        ctk.CTkButton(tab, text='Создать структуру нового объекта', command=self._create_new_obj, fg_color='#1f8b4c', height=42, width=320).pack(anchor='w', padx=16, pady=10)

    def _build_tab_add(self, tab):
        ctk.CTkLabel(tab, text='2. Добавить ФАЙЛ / ПРОГРАММУ в выбранный слева проект', font=ctk.CTkFont(size=15, weight='bold')).pack(anchor='w', padx=16, pady=(12, 4))
        ctk.CTkLabel(tab, text='Уникальное имя для нового файла/папки (без пробелов):').pack(anchor='w', padx=16, pady=(4, 2))
        self.ent_sub_name = ctk.CTkEntry(tab, width=440, height=34, placeholder_text='Например: КЖ_Фундамент или Схема')
        self.ent_sub_name.pack(anchor='w', padx=16, pady=4)

        ctk.CTkLabel(tab, text='Куда добавить (программа / раздел):').pack(anchor='w', padx=16, pady=(8, 2))
        self.soft_var = tk.StringVar(value='1')
        opts = (
            ('1', f'1 - В Revit (в 01_({self.revit_ver})_Revit)'),
            ('2', f'2 - В AutoCAD (в 02_({self.cad_ver})_AutoCAD)'),
            ('3', '3 - В Advance Steel (папка (AS) или новая NN_(AS)_Advance_Steel)'),
            ('4', '4 - В Civil 3D (папка (C3D) или новая NN_(C3D)_Civil_3D)'),
            ('5', '5 - В Tekla (папка (TEKLA) или новая NN_(TEKLA)_Tekla)'),
            ('6', '6 - В SketchUp (папка (SKP) или новая NN_(SKP)_SketchUp)'),
            ('7', '7 - В Выноски (в 05_(ГЕО)_Выноски_и_Геодезия\\01_Подготовка_в_CAD)'),
            ('8', '8 - Создать отдельную новую папку с тегом программы')
        )
        for val, lbl in opts:
            ctk.CTkRadioButton(tab, text=lbl, variable=self.soft_var, value=val, command=self._on_soft_change).pack(anchor='w', padx=20, pady=2)

        row_extra = ctk.CTkFrame(tab, fg_color='transparent')
        row_extra.pack(anchor='w', padx=16, pady=(10, 4))
        ctk.CTkLabel(row_extra, text='Стартовый шаблон (из 03_Стартовые_файлы_проекта):').pack(side='left', padx=(0, 8))
        self.opt_tpl = ctk.CTkOptionMenu(row_extra, values=list(('0 - Не создавать файл (оставить папку пустой)',)), width=320)
        self.opt_tpl.pack(side='left', padx=(0, 8))
        ctk.CTkButton(row_extra, text='Обновить список', command=self._reload_templates, width=130, fg_color='gray30').pack(side='left')

        row_tag = ctk.CTkFrame(tab, fg_color='transparent')
        row_tag.pack(anchor='w', padx=16, pady=4)
        ctk.CTkLabel(row_tag, text='Тег программы (для п.8, например NWD или ЛИРА):').pack(side='left', padx=(0, 8))
        self.ent_custom_tag = ctk.CTkEntry(row_tag, width=180, placeholder_text='NWD')
        self.ent_custom_tag.pack(side='left')

        ctk.CTkButton(tab, text='Добавить в выбранный проект', command=self._add_item_to_proj, fg_color='#1f8b4c', height=40, width=320).pack(anchor='w', padx=16, pady=12)
        self._reload_templates()


    def _build_tab_new(self, tab):
        ym = datetime.now().strftime('%Y_%m')
        ctk.CTkLabel(tab, text=f'1. Создание НОВОГО ОБЪЕКТА (Авто-префикс: {ym}_)', font=ctk.CTkFont(size=15, weight='bold')).pack(anchor='w', padx=16, pady=(14, 6))
        ctk.CTkLabel(tab, text='Введите название объекта без пробелов (например: ЖК_Рассвет):').pack(anchor='w', padx=16, pady=(4, 2))
        self.ent_new_obj = ctk.CTkEntry(tab, width=460, height=36, placeholder_text='ЖК_Рассвет')
        self.ent_new_obj.pack(anchor='w', padx=16, pady=6)

        info_txt = (
            f'Будет создана точная структура папок:\n'
            f'  • 00_Входящие_PDF_и_ТЗ\n'
            f'  • 01_({self.revit_ver})_Revit (+ Backup)\n'
            f'  • 02_({self.cad_ver})_AutoCAD (+ Xref, Эскизы)\n'
            f'  • 03_(DOC)_Офис_и_Расчеты\n'
            f'  • 04_(PDF)_Выдача_Заказчику\n'
            f'  • 05_(ГЕО)_Выноски_и_Геодезия (01_Подготовка_в_CAD, 02_Файлы_для_приборов, 03_Исполнительная)\n'
            f'  • На диске {self.cfg.get("local_drive", "D:")}\\01_ЗАМЕРЫ_И_СКАНИРОВАНИЕ + ярлык в папке проекта'
        )
        ctk.CTkLabel(tab, text=info_txt, justify='left', text_color='gray75').pack(anchor='w', padx=16, pady=10)
        ctk.CTkButton(tab, text='Создать структуру нового объекта', command=self._create_new_obj, fg_color='#1f8b4c', height=42, width=320).pack(anchor='w', padx=16, pady=10)

    def _build_tab_add(self, tab):
        ctk.CTkLabel(tab, text='2. Добавить ФАЙЛ / ПРОГРАММУ в выбранный слева проект', font=ctk.CTkFont(size=15, weight='bold')).pack(anchor='w', padx=16, pady=(12, 4))
        ctk.CTkLabel(tab, text='Уникальное имя для нового файла/папки (без пробелов):').pack(anchor='w', padx=16, pady=(4, 2))
        self.ent_sub_name = ctk.CTkEntry(tab, width=440, height=34, placeholder_text='Например: КЖ_Фундамент или Схема')
        self.ent_sub_name.pack(anchor='w', padx=16, pady=4)

        ctk.CTkLabel(tab, text='Куда добавить (программа / раздел):').pack(anchor='w', padx=16, pady=(8, 2))
        self.soft_var = tk.StringVar(value='1')
        opts = (
            ('1', f'1 - В Revit (в 01_({self.revit_ver})_Revit)'),
            ('2', f'2 - В AutoCAD (в 02_({self.cad_ver})_AutoCAD)'),
            ('3', '3 - В Advance Steel (папка (AS) или новая NN_(AS)_Advance_Steel)'),
            ('4', '4 - В Civil 3D (папка (C3D) или новая NN_(C3D)_Civil_3D)'),
            ('5', '5 - В Tekla (папка (TEKLA) или новая NN_(TEKLA)_Tekla)'),
            ('6', '6 - В SketchUp (папка (SKP) или новая NN_(SKP)_SketchUp)'),
            ('7', '7 - В Выноски (в 05_(ГЕО)_Выноски_и_Геодезия\\01_Подготовка_в_CAD)'),
            ('8', '8 - Создать отдельную новую папку с тегом программы')
        )
        for val, lbl in opts:
            ctk.CTkRadioButton(tab, text=lbl, variable=self.soft_var, value=val, command=self._on_soft_change).pack(anchor='w', padx=20, pady=2)

        row_extra = ctk.CTkFrame(tab, fg_color='transparent')
        row_extra.pack(anchor='w', padx=16, pady=(10, 4))
        ctk.CTkLabel(row_extra, text='Стартовый шаблон (из 03_Стартовые_файлы_проекта):').pack(side='left', padx=(0, 8))
        self.opt_tpl = ctk.CTkOptionMenu(row_extra, values=list(('0 - Не создавать файл (оставить папку пустой)',)), width=320)
        self.opt_tpl.pack(side='left', padx=(0, 8))
        ctk.CTkButton(row_extra, text='Обновить список', command=self._reload_templates, width=130, fg_color='gray30').pack(side='left')

        row_tag = ctk.CTkFrame(tab, fg_color='transparent')
        row_tag.pack(anchor='w', padx=16, pady=4)
        ctk.CTkLabel(row_tag, text='Тег программы (для п.8, например NWD или ЛИРА):').pack(side='left', padx=(0, 8))
        self.ent_custom_tag = ctk.CTkEntry(row_tag, width=180, placeholder_text='NWD')
        self.ent_custom_tag.pack(side='left')

        ctk.CTkButton(tab, text='Добавить в выбранный проект', command=self._add_item_to_proj, fg_color='#1f8b4c', height=40, width=320).pack(anchor='w', padx=16, pady=12)
        self._reload_templates()


    def _build_tab_pub_zip(self, tab):
        td = datetime.now().strftime('%Y-%m-%d')
        split = ctk.CTkFrame(tab, fg_color='transparent')
        split.pack(fill='both', expand=True, padx=4, pady=4)

        left_box = ctk.CTkFrame(split)
        left_box.pack(side='left', fill='both', expand=True, padx=(0, 6))
        ctk.CTkLabel(left_box, text='Сборка ZIP-архива с описью (выберите файлы проекта галочками)', font=ctk.CTkFont(size=13, weight='bold')).pack(anchor='w', padx=10, pady=(8, 4))

        f_bar = ctk.CTkFrame(left_box, fg_color='transparent')
        f_bar.pack(fill='x', padx=8, pady=2)
        self.ent_zip_filter = ctk.CTkEntry(f_bar, placeholder_text='Фильтр (например .pdf или КЖ)...')
        self.ent_zip_filter.pack(side='left', fill='x', expand=True, padx=(0, 4))
        self.ent_zip_filter.bind('<KeyRelease>', lambda e: self._render_proj_files())
        ctk.CTkButton(f_bar, text='Обновить', command=self._load_proj_files, width=85, fg_color='gray30').pack(side='left', padx=2)
        ctk.CTkButton(f_bar, text='Снять все', command=self._uncheck_all_zip, width=85, fg_color='gray30').pack(side='left', padx=2)

        self.zip_scroll = ctk.CTkScrollableFrame(left_box)
        self.zip_scroll.pack(fill='both', expand=True, padx=8, pady=4)

        z_act = ctk.CTkFrame(left_box, fg_color='transparent')
        z_act.pack(fill='x', padx=8, pady=(4, 8))
        self.ent_zip_name = ctk.CTkEntry(z_act, placeholder_text=f'Имя пакета (после {td}_)...')
        self.ent_zip_name.pack(side='left', fill='x', expand=True, padx=(0, 6))
        ctk.CTkButton(z_act, text='Собрать ZIP + Опись', command=self._create_zip_archive, fg_color='#1f8b4c', width=165).pack(side='left')

        right_box = ctk.CTkFrame(split, width=370)
        right_box.pack(side='left', fill='y')
        right_box.pack_propagate(False)
        ctk.CTkLabel(right_box, text='Склейка PDF-альбома', font=ctk.CTkFont(size=13, weight='bold')).pack(anchor='w', padx=10, pady=(8, 4))

        m_bar = ctk.CTkFrame(right_box, fg_color='transparent')
        m_bar.pack(fill='x', padx=8, pady=2)
        ctk.CTkButton(m_bar, text='+ Добавить PDF', command=self._add_pdfs_to_merge, width=120).pack(side='left', padx=(0, 4))
        ctk.CTkButton(m_bar, text='Из отмеченных PDF', command=self._import_checked_pdfs_to_merge, width=140, fg_color='#2980b9').pack(side='left', padx=(0, 4))
        ctk.CTkButton(m_bar, text='Очистить', command=self._clear_merge_list, width=70, fg_color='gray30').pack(side='left')

        self.merge_scroll = ctk.CTkScrollableFrame(right_box)
        self.merge_scroll.pack(fill='both', expand=True, padx=8, pady=4)

        m_act = ctk.CTkFrame(right_box, fg_color='transparent')
        m_act.pack(fill='x', padx=8, pady=(4, 8))
        self.ent_album_name = ctk.CTkEntry(m_act, placeholder_text='Имя альбома (КЖ_Альбом)...')
        self.ent_album_name.pack(side='left', fill='x', expand=True, padx=(0, 6))
        ctk.CTkButton(m_act, text='Склеить PDF', command=self._merge_pdfs_now, fg_color='#d35400', width=115).pack(side='left')


    def _build_tab_pub_zip(self, tab):
        td = datetime.now().strftime('%Y-%m-%d')
        split = ctk.CTkFrame(tab, fg_color='transparent')
        split.pack(fill='both', expand=True, padx=4, pady=4)

        left_box = ctk.CTkFrame(split)
        left_box.pack(side='left', fill='both', expand=True, padx=(0, 6))
        ctk.CTkLabel(left_box, text='Сборка ZIP-архива с описью (выберите файлы проекта галочками)', font=ctk.CTkFont(size=13, weight='bold')).pack(anchor='w', padx=10, pady=(8, 4))

        f_bar = ctk.CTkFrame(left_box, fg_color='transparent')
        f_bar.pack(fill='x', padx=8, pady=2)
        self.ent_zip_filter = ctk.CTkEntry(f_bar, placeholder_text='Фильтр (например .pdf или КЖ)...')
        self.ent_zip_filter.pack(side='left', fill='x', expand=True, padx=(0, 4))
        self.ent_zip_filter.bind('<KeyRelease>', lambda e: self._render_proj_files())
        ctk.CTkButton(f_bar, text='Обновить', command=self._load_proj_files, width=85, fg_color='gray30').pack(side='left', padx=2)
        ctk.CTkButton(f_bar, text='Снять все', command=self._uncheck_all_zip, width=85, fg_color='gray30').pack(side='left', padx=2)

        self.zip_scroll = ctk.CTkScrollableFrame(left_box)
        self.zip_scroll.pack(fill='both', expand=True, padx=8, pady=4)

        z_act = ctk.CTkFrame(left_box, fg_color='transparent')
        z_act.pack(fill='x', padx=8, pady=(4, 8))
        self.ent_zip_name = ctk.CTkEntry(z_act, placeholder_text=f'Имя пакета (после {td}_)...')
        self.ent_zip_name.pack(side='left', fill='x', expand=True, padx=(0, 6))
        ctk.CTkButton(z_act, text='Собрать ZIP + Опись', command=self._create_zip_archive, fg_color='#1f8b4c', width=165).pack(side='left')

        right_box = ctk.CTkFrame(split, width=370)
        right_box.pack(side='left', fill='y')
        right_box.pack_propagate(False)
        ctk.CTkLabel(right_box, text='Склейка PDF-альбома', font=ctk.CTkFont(size=13, weight='bold')).pack(anchor='w', padx=10, pady=(8, 4))

        m_bar = ctk.CTkFrame(right_box, fg_color='transparent')
        m_bar.pack(fill='x', padx=8, pady=2)
        ctk.CTkButton(m_bar, text='+ Добавить PDF', command=self._add_pdfs_to_merge, width=120).pack(side='left', padx=(0, 4))
        ctk.CTkButton(m_bar, text='Из отмеченных PDF', command=self._import_checked_pdfs_to_merge, width=140, fg_color='#2980b9').pack(side='left', padx=(0, 4))
        ctk.CTkButton(m_bar, text='Очистить', command=self._clear_merge_list, width=70, fg_color='gray30').pack(side='left')

        self.merge_scroll = ctk.CTkScrollableFrame(right_box)
        self.merge_scroll.pack(fill='both', expand=True, padx=8, pady=4)

        m_act = ctk.CTkFrame(right_box, fg_color='transparent')
        m_act.pack(fill='x', padx=8, pady=(4, 8))
        self.ent_album_name = ctk.CTkEntry(m_act, placeholder_text='Имя альбома (КЖ_Альбом)...')
        self.ent_album_name.pack(side='left', fill='x', expand=True, padx=(0, 6))
        ctk.CTkButton(m_act, text='Склеить PDF', command=self._merge_pdfs_now, fg_color='#d35400', width=115).pack(side='left')


    def _build_tab_ops(self, tab):
        td = datetime.now().strftime('%Y-%m-%d')
        ctk.CTkLabel(tab, text='4. Папки выдачи, выноски и очистка Backup', font=ctk.CTkFont(size=15, weight='bold')).pack(anchor='w', padx=16, pady=(12, 8))

        f1 = ctk.CTkFrame(tab)
        f1.pack(fill='x', padx=16, pady=6)
        ctk.CTkLabel(f1, text=f'Создать пустую папку ВЫДАЧИ ЗАКАЗЧИКУ (04_(PDF)_Выдача_Заказчику\\{td}_...):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', padx=12, pady=(8, 4))
        r1 = ctk.CTkFrame(f1, fg_color='transparent')
        r1.pack(fill='x', padx=12, pady=(0, 10))
        self.ent_pub = ctk.CTkEntry(r1, width=340, placeholder_text='Что выдаем (например: КЖ_Альбом или Ведомость)')
        self.ent_pub.pack(side='left', padx=(0, 10))
        ctk.CTkButton(r1, text='Создать папку выдачи', command=self._create_pub_dir, fg_color='#2980b9', width=200).pack(side='left')

        f2 = ctk.CTkFrame(tab)
        f2.pack(fill='x', padx=16, pady=6)
        ctk.CTkLabel(f2, text=f'Создать папку ВЫЕЗДА / ВЫНОСКИ (05_(ГЕО)...\\02_Файлы_для_приборов\\{td}_...):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', padx=12, pady=(8, 4))
        r2 = ctk.CTkFrame(f2, fg_color='transparent')
        r2.pack(fill='x', padx=12, pady=(0, 10))
        self.ent_surv = ctk.CTkEntry(r2, width=340, placeholder_text='Что выносим (например: Анкеры_Ось_А)')
        self.ent_surv.pack(side='left', padx=(0, 10))
        ctk.CTkButton(r2, text='Создать папку выноски', command=self._create_surv_dir, fg_color='#2980b9', width=200).pack(side='left')

        f3 = ctk.CTkFrame(tab)
        f3.pack(fill='x', padx=16, pady=6)
        ctk.CTkLabel(f3, text='Сортировка резервных копий и очистка мусора (.00*.rvt / .bak / .skb / .sv$ / .ac$ / .dwl):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', padx=12, pady=(8, 4))
        r3 = ctk.CTkFrame(f3, fg_color='transparent')
        r3.pack(fill='x', padx=12, pady=(0, 10))
        ctk.CTkButton(r3, text='Перенести копии в Backup (по всем проектам)', command=self._sort_backups_all, fg_color='#1f8b4c', width=310).pack(side='left', padx=(0, 10))
        ctk.CTkButton(r3, text='Удалить мусор в выбранном проекте', command=self._clean_selected_proj, fg_color='#c0392b', width=260).pack(side='left')

    def _build_tab_pdf(self, tab):
        bar = ctk.CTkFrame(tab, fg_color='transparent')
        bar.pack(fill='x', pady=4)
        ctk.CTkButton(bar, text='Сканировать входящие', command=self.scan_pdfs_async, width=160).pack(side='left', padx=4)
        ctk.CTkButton(bar, text='Открыть папку входящих', command=lambda: os.startfile(self._paths().get('inc')), fg_color='gray30', width=170).pack(side='left', padx=4)
        ctk.CTkButton(bar, text='Разложить выбранные', command=self._run_pdfs, fg_color='#1f8b4c', width=200).pack(side='right', padx=4)
        self.pdf_scroll = ctk.CTkScrollableFrame(tab)
        self.pdf_scroll.pack(fill='both', expand=True)

    def _build_tab_sett(self, tab):
        sc = ctk.CTkScrollableFrame(tab)
        sc.pack(fill='both', expand=True, padx=6, pady=6)
        ctk.CTkLabel(sc, text='Папка Яндекс.Диска:', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(4, 2))
        self.ent_root = ctk.CTkEntry(sc, width=500)
        self.ent_root.insert(0, self.cfg.get('root_dir', ''))
        self.ent_root.pack(anchor='w')

        ctk.CTkLabel(sc, text='Локальный диск для замеров (например D:):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.ent_ldrive = ctk.CTkEntry(sc, width=200)
        self.ent_ldrive.insert(0, self.cfg.get('local_drive', 'D:'))
        self.ent_ldrive.pack(anchor='w')

        ctk.CTkLabel(sc, text='GitHub API для обновлений:', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.ent_url = ctk.CTkEntry(sc, width=500)
        self.ent_url.insert(0, self.cfg.get('update_url', GITHUB_API_URL))
        self.ent_url.pack(anchor='w')

        ctk.CTkLabel(sc, text='Шифры для PDF (ШИФР = Папка проекта):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.txt_al = ctk.CTkTextbox(sc, height=90, width=500)
        self.txt_al.pack(anchor='w')
        for k, v in self.cfg.get('aliases', {}).items():
            self.txt_al.insert('end', f'{k} = {v}\n')

        btn_row = ctk.CTkFrame(sc, fg_color='transparent')
        btn_row.pack(anchor='w', pady=12)
        ctk.CTkButton(btn_row, text='Сохранить настройки', command=self._save_sett, fg_color='#1f8b4c').pack(side='left', padx=(0, 10))
        ctk.CTkButton(btn_row, text='Проверить обновления сейчас', command=lambda: self.check_upd_async(manual=True), fg_color='#2980b9').pack(side='left')


    def _build_tab_ops(self, tab):
        td = datetime.now().strftime('%Y-%m-%d')
        ctk.CTkLabel(tab, text='4. Папки выдачи, выноски и очистка Backup', font=ctk.CTkFont(size=15, weight='bold')).pack(anchor='w', padx=16, pady=(12, 8))

        f1 = ctk.CTkFrame(tab)
        f1.pack(fill='x', padx=16, pady=6)
        ctk.CTkLabel(f1, text=f'Создать пустую папку ВЫДАЧИ ЗАКАЗЧИКУ (04_(PDF)_Выдача_Заказчику\\{td}_...):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', padx=12, pady=(8, 4))
        r1 = ctk.CTkFrame(f1, fg_color='transparent')
        r1.pack(fill='x', padx=12, pady=(0, 10))
        self.ent_pub = ctk.CTkEntry(r1, width=340, placeholder_text='Что выдаем (например: КЖ_Альбом или Ведомость)')
        self.ent_pub.pack(side='left', padx=(0, 10))
        ctk.CTkButton(r1, text='Создать папку выдачи', command=self._create_pub_dir, fg_color='#2980b9', width=200).pack(side='left')

        f2 = ctk.CTkFrame(tab)
        f2.pack(fill='x', padx=16, pady=6)
        ctk.CTkLabel(f2, text=f'Создать папку ВЫЕЗДА / ВЫНОСКИ (05_(ГЕО)...\\02_Файлы_для_приборов\\{td}_...):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', padx=12, pady=(8, 4))
        r2 = ctk.CTkFrame(f2, fg_color='transparent')
        r2.pack(fill='x', padx=12, pady=(0, 10))
        self.ent_surv = ctk.CTkEntry(r2, width=340, placeholder_text='Что выносим (например: Анкеры_Ось_А)')
        self.ent_surv.pack(side='left', padx=(0, 10))
        ctk.CTkButton(r2, text='Создать папку выноски', command=self._create_surv_dir, fg_color='#2980b9', width=200).pack(side='left')

        f3 = ctk.CTkFrame(tab)
        f3.pack(fill='x', padx=16, pady=6)
        ctk.CTkLabel(f3, text='Сортировка резервных копий и очистка мусора (.00*.rvt / .bak / .skb / .sv$ / .ac$ / .dwl):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', padx=12, pady=(8, 4))
        r3 = ctk.CTkFrame(f3, fg_color='transparent')
        r3.pack(fill='x', padx=12, pady=(0, 10))
        ctk.CTkButton(r3, text='Перенести копии в Backup (по всем проектам)', command=self._sort_backups_all, fg_color='#1f8b4c', width=310).pack(side='left', padx=(0, 10))
        ctk.CTkButton(r3, text='Удалить мусор в выбранном проекте', command=self._clean_selected_proj, fg_color='#c0392b', width=260).pack(side='left')

    def _build_tab_pdf(self, tab):
        bar = ctk.CTkFrame(tab, fg_color='transparent')
        bar.pack(fill='x', pady=4)
        ctk.CTkButton(bar, text='Сканировать входящие', command=self.scan_pdfs_async, width=160).pack(side='left', padx=4)
        ctk.CTkButton(bar, text='Открыть папку входящих', command=lambda: os.startfile(self._paths().get('inc')), fg_color='gray30', width=170).pack(side='left', padx=4)
        ctk.CTkButton(bar, text='Разложить выбранные', command=self._run_pdfs, fg_color='#1f8b4c', width=200).pack(side='right', padx=4)
        self.pdf_scroll = ctk.CTkScrollableFrame(tab)
        self.pdf_scroll.pack(fill='both', expand=True)

    def _build_tab_sett(self, tab):
        sc = ctk.CTkScrollableFrame(tab)
        sc.pack(fill='both', expand=True, padx=6, pady=6)
        ctk.CTkLabel(sc, text='Папка Яндекс.Диска:', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(4, 2))
        self.ent_root = ctk.CTkEntry(sc, width=500)
        self.ent_root.insert(0, self.cfg.get('root_dir', ''))
        self.ent_root.pack(anchor='w')

        ctk.CTkLabel(sc, text='Локальный диск для замеров (например D:):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.ent_ldrive = ctk.CTkEntry(sc, width=200)
        self.ent_ldrive.insert(0, self.cfg.get('local_drive', 'D:'))
        self.ent_ldrive.pack(anchor='w')

        ctk.CTkLabel(sc, text='GitHub API для обновлений:', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.ent_url = ctk.CTkEntry(sc, width=500)
        self.ent_url.insert(0, self.cfg.get('update_url', GITHUB_API_URL))
        self.ent_url.pack(anchor='w')

        ctk.CTkLabel(sc, text='Шифры для PDF (ШИФР = Папка проекта):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.txt_al = ctk.CTkTextbox(sc, height=90, width=500)
        self.txt_al.pack(anchor='w')
        for k, v in self.cfg.get('aliases', {}).items():
            self.txt_al.insert('end', f'{k} = {v}\n')

        btn_row = ctk.CTkFrame(sc, fg_color='transparent')
        btn_row.pack(anchor='w', pady=12)
        ctk.CTkButton(btn_row, text='Сохранить настройки', command=self._save_sett, fg_color='#1f8b4c').pack(side='left', padx=(0, 10))
        ctk.CTkButton(btn_row, text='Проверить обновления сейчас', command=lambda: self.check_upd_async(manual=True), fg_color='#2980b9').pack(side='left')


    def refresh_projects(self):
        paths = self._paths()
        pdir = paths.get('projs')
        adir = paths.get('arch')
        if os.path.exists(pdir):
            self.active_projects = sorted(d for d in os.listdir(pdir) if os.path.isdir(os.path.join(pdir, d)))
        else:
            self.active_projects = list()
        items = list(self.active_projects)
        if self.show_arch_var.get() and os.path.exists(adir):
            arch_items = sorted(f'{ARCHIVE_PREFIX}{d}' for d in os.listdir(adir) if os.path.isdir(os.path.join(adir, d)))
            items.extend(arch_items)
        self.project_list = items
        if self.selected_project not in self.project_list:
            self.selected_project = self.project_list.__getitem__(0) if len(self.project_list) > 0 else ''
        self._update_sel_label()
        self._render_projs()
        self._load_proj_files()

    def _update_sel_label(self):
        if not self.selected_project:
            self.lbl_sel_proj.configure(text='Не выбран', text_color='#3498db')
            self.btn_arch.configure(text='В архив (Завершён)', fg_color='#5d6d7e')
        elif self.selected_project.startswith(ARCHIVE_PREFIX):
            self.lbl_sel_proj.configure(text=self.selected_project, text_color='#f39c12')
            self.btn_arch.configure(text='Вернуть из архива в работу', fg_color='#2980b9')
        else:
            self.lbl_sel_proj.configure(text=self.selected_project, text_color='#3498db')
            self.btn_arch.configure(text='В архив (Завершён)', fg_color='#5d6d7e')

    def _select_proj(self, name):
        self.selected_project = name
        self._update_sel_label()
        self._render_projs()
        self._load_proj_files()

    def _open_sel_proj(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        os.startfile(self._get_proj_dir())

    def _toggle_archive_proj(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        paths = self._paths()
        if self.selected_project.startswith(ARCHIVE_PREFIX):
            real_name = self.selected_project.__getitem__(slice(len(ARCHIVE_PREFIX), None))
            src = os.path.join(paths.get('arch'), real_name)
            dst = os.path.join(paths.get('projs'), real_name)
            if os.path.exists(dst):
                messagebox.showerror('Ошибка', f'В папке 02_ПРОЕКТЫ уже есть папка {real_name}!')
                return
            try:
                shutil.move(src, dst)
                self.selected_project = real_name
                self.refresh_projects()
                messagebox.showinfo('Готово', f'Проект {real_name} возвращён в активную работу!')
            except Exception as e:
                messagebox.showerror('Ошибка переноса', f'Не удалось вернуть проект:\n{e}')
        else:
            real_name = self.selected_project
            if not messagebox.askyesno('Архивация объекта', f'Очистить временный мусор (.bak, .0001.rvt, .dwl) и перенести объект\n«{real_name}»\nв папку 99_АРХИВ_ЗАВЕРШЕННЫХ?'):
                return
            src = os.path.join(paths.get('projs'), real_name)
            os.makedirs(paths.get('arch'), exist_ok=True)
            dst = os.path.join(paths.get('arch'), real_name)
            if os.path.exists(dst):
                messagebox.showerror('Ошибка', f'В архиве уже существует папка {real_name}!')
                return
            cleaned = self._purge_trash_in_dir(src)
            try:
                shutil.move(src, dst)
                self.selected_project = f'{ARCHIVE_PREFIX}{real_name}' if self.show_arch_var.get() else ''
                self.refresh_projects()
                messagebox.showinfo('Готово', f'Проект {real_name} отправлен в архив!\nУдалено временных файлов перед архивацией: {cleaned}')
            except Exception as e:
                messagebox.showerror('Ошибка архивации', f'Закройте открытые файлы проекта и повторите:\n{e}')

    def _render_projs(self):
        for w in self.p_scroll.winfo_children():
            w.destroy()
        q = self.p_search.get().strip().lower()
        for p in self.project_list:
            if not q or q in p.lower():
                is_sel = (p == self.selected_project)
                is_arch = p.startswith(ARCHIVE_PREFIX)
                fg = '#7e5109' if (is_sel and is_arch) else ('#1f6aa5' if is_sel else 'transparent')
                tc = '#ffffff' if is_sel else ('#f5b041' if is_arch else ('gray10', 'gray90'))
                ctk.CTkButton(
                    self.p_scroll,
                    text=p,
                    anchor='w',
                    fg_color=fg,
                    text_color=tc,
                    height=28,
                    command=lambda f=p: self._select_proj(f)
                ).pack(fill='x', pady=1)


    def refresh_projects(self):
        paths = self._paths()
        pdir = paths.get('projs')
        adir = paths.get('arch')
        if os.path.exists(pdir):
            self.active_projects = sorted(d for d in os.listdir(pdir) if os.path.isdir(os.path.join(pdir, d)))
        else:
            self.active_projects = list()
        items = list(self.active_projects)
        if self.show_arch_var.get() and os.path.exists(adir):
            arch_items = sorted(f'{ARCHIVE_PREFIX}{d}' for d in os.listdir(adir) if os.path.isdir(os.path.join(adir, d)))
            items.extend(arch_items)
        self.project_list = items
        if self.selected_project not in self.project_list:
            self.selected_project = self.project_list.__getitem__(0) if len(self.project_list) > 0 else ''
        self._update_sel_label()
        self._render_projs()
        self._load_proj_files()

    def _update_sel_label(self):
        if not self.selected_project:
            self.lbl_sel_proj.configure(text='Не выбран', text_color='#3498db')
            self.btn_arch.configure(text='В архив (Завершён)', fg_color='#5d6d7e')
        elif self.selected_project.startswith(ARCHIVE_PREFIX):
            self.lbl_sel_proj.configure(text=self.selected_project, text_color='#f39c12')
            self.btn_arch.configure(text='Вернуть из архива в работу', fg_color='#2980b9')
        else:
            self.lbl_sel_proj.configure(text=self.selected_project, text_color='#3498db')
            self.btn_arch.configure(text='В архив (Завершён)', fg_color='#5d6d7e')

    def _select_proj(self, name):
        self.selected_project = name
        self._update_sel_label()
        self._render_projs()
        self._load_proj_files()

    def _open_sel_proj(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        os.startfile(self._get_proj_dir())

    def _toggle_archive_proj(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        paths = self._paths()
        if self.selected_project.startswith(ARCHIVE_PREFIX):
            real_name = self.selected_project.__getitem__(slice(len(ARCHIVE_PREFIX), None))
            src = os.path.join(paths.get('arch'), real_name)
            dst = os.path.join(paths.get('projs'), real_name)
            if os.path.exists(dst):
                messagebox.showerror('Ошибка', f'В папке 02_ПРОЕКТЫ уже есть папка {real_name}!')
                return
            try:
                shutil.move(src, dst)
                self.selected_project = real_name
                self.refresh_projects()
                messagebox.showinfo('Готово', f'Проект {real_name} возвращён в активную работу!')
            except Exception as e:
                messagebox.showerror('Ошибка переноса', f'Не удалось вернуть проект:\n{e}')
        else:
            real_name = self.selected_project
            if not messagebox.askyesno('Архивация объекта', f'Очистить временный мусор (.bak, .0001.rvt, .dwl) и перенести объект\n«{real_name}»\nв папку 99_АРХИВ_ЗАВЕРШЕННЫХ?'):
                return
            src = os.path.join(paths.get('projs'), real_name)
            os.makedirs(paths.get('arch'), exist_ok=True)
            dst = os.path.join(paths.get('arch'), real_name)
            if os.path.exists(dst):
                messagebox.showerror('Ошибка', f'В архиве уже существует папка {real_name}!')
                return
            cleaned = self._purge_trash_in_dir(src)
            try:
                shutil.move(src, dst)
                self.selected_project = f'{ARCHIVE_PREFIX}{real_name}' if self.show_arch_var.get() else ''
                self.refresh_projects()
                messagebox.showinfo('Готово', f'Проект {real_name} отправлен в архив!\nУдалено временных файлов перед архивацией: {cleaned}')
            except Exception as e:
                messagebox.showerror('Ошибка архивации', f'Закройте открытые файлы проекта и повторите:\n{e}')

    def _render_projs(self):
        for w in self.p_scroll.winfo_children():
            w.destroy()
        q = self.p_search.get().strip().lower()
        for p in self.project_list:
            if not q or q in p.lower():
                is_sel = (p == self.selected_project)
                is_arch = p.startswith(ARCHIVE_PREFIX)
                fg = '#7e5109' if (is_sel and is_arch) else ('#1f6aa5' if is_sel else 'transparent')
                tc = '#ffffff' if is_sel else ('#f5b041' if is_arch else ('gray10', 'gray90'))
                ctk.CTkButton(
                    self.p_scroll,
                    text=p,
                    anchor='w',
                    fg_color=fg,
                    text_color=tc,
                    height=28,
                    command=lambda f=p: self._select_proj(f)
                ).pack(fill='x', pady=1)


    def _load_proj_files(self):
        self.zip_file_vars.clear()
        if self.selected_project:
            proj_dir = self._get_proj_dir()
            if os.path.exists(proj_dir):
                for root, dirs, files in os.walk(proj_dir):
                    if 'backup' in root.lower().split(os.sep):
                        continue
                    for f in sorted(files):
                        fl = f.lower()
                        if re.search(r'\.00\d+\.(rvt|rfa)$', fl) or fl.endswith(TRASH_EXTS) or fl.endswith('.lnk'):
                            continue
                        fp = os.path.join(root, f)
                        rel = os.path.relpath(fp, proj_dir)
                        try:
                            sz = os.path.getsize(fp)
                        except Exception:
                            sz = 0
                        self.zip_file_vars.append({'var': tk.BooleanVar(value=False), 'path': fp, 'rel': rel, 'name': f, 'size': sz})
        self._render_proj_files()

    def _render_proj_files(self):
        for w in self.zip_scroll.winfo_children():
            w.destroy()
        q = self.ent_zip_filter.get().strip().lower()
        for item in self.zip_file_vars:
            rel = item.get('rel')
            if not q or q in rel.lower():
                row = ctk.CTkFrame(self.zip_scroll, fg_color='transparent')
                row.pack(fill='x', pady=1)
                ctk.CTkCheckBox(row, text=f"{rel}  ({fmt_size(item.get('size'))})", variable=item.get('var'), font=ctk.CTkFont(size=12)).pack(anchor='w', padx=4)

    def _uncheck_all_zip(self):
        for item in self.zip_file_vars:
            item.get('var').set(False)

    def _create_zip_archive(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        picked = list(it for it in self.zip_file_vars if it.get('var').get() and os.path.exists(it.get('path')))
        if not picked:
            messagebox.showwarning('Внимание', 'Отметьте галочками хотя бы один файл для упаковки в ZIP!')
            return
        raw_name = safe_name(re.sub(r'\s+', '_', self.ent_zip_name.get().strip())) or 'Выдача_Заказчику'
        td = datetime.now().strftime('%Y-%m-%d')
        pub_dir = os.path.join(self._get_proj_dir(), '04_(PDF)_Выдача_Заказчику')
        os.makedirs(pub_dir, exist_ok=True)
        zip_name = f'{td}_{raw_name}.zip'
        zip_path = os.path.join(pub_dir, zip_name)

        used_names = set()
        lines = list((
            '====================================================',
            'ОПИСЬ ПЕРЕДАВАЕМОЙ ДОКУМЕНТАЦИИ',
            f'Объект: {self.selected_project}',
            f'Дата и время сборки: {datetime.now().strftime("%Y-%m-%d %H:%M")}',
            f'Количество файлов: {len(picked)}',
            '====================================================',
            ''
        ))
        total_bytes = 0
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            idx = 1
            for it in picked:
                fp = it.get('path')
                arc_name = it.get('name')
                if arc_name.lower() in used_names:
                    parent_tag = safe_name(os.path.basename(os.path.dirname(fp))).replace('-', '_')
                    arc_name = f'{parent_tag}_{arc_name}'
                used_names.add(arc_name.lower())
                zf.write(fp, arc_name)
                sz = it.get('size')
                total_bytes += sz
                extra_info = ''
                if arc_name.lower().endswith('.pdf'):
                    try:
                        pages_cnt = len(PdfReader(fp).pages)
                        extra_info = f' | Листов: {pages_cnt}'
                    except Exception:
                        pass
                lines.append(f'{idx}. {arc_name}  ({fmt_size(sz)}{extra_info})')
                idx += 1
            lines.append('')
            lines.append(f'Итоговый размер файлов без сжатия: {fmt_size(total_bytes)}')
            zf.writestr('_Состав_передачи.txt', '\n'.join(lines).encode('utf-8'))

        os.startfile(pub_dir)
        messagebox.showinfo('Готово', f'Архив {zip_name} собран!\nВключено файлов: {len(picked)} (+ _Состав_передачи.txt)')


    def _load_proj_files(self):
        self.zip_file_vars.clear()
        if self.selected_project:
            proj_dir = self._get_proj_dir()
            if os.path.exists(proj_dir):
                for root, dirs, files in os.walk(proj_dir):
                    if 'backup' in root.lower().split(os.sep):
                        continue
                    for f in sorted(files):
                        fl = f.lower()
                        if re.search(r'\.00\d+\.(rvt|rfa)$', fl) or fl.endswith(TRASH_EXTS) or fl.endswith('.lnk'):
                            continue
                        fp = os.path.join(root, f)
                        rel = os.path.relpath(fp, proj_dir)
                        try:
                            sz = os.path.getsize(fp)
                        except Exception:
                            sz = 0
                        self.zip_file_vars.append({'var': tk.BooleanVar(value=False), 'path': fp, 'rel': rel, 'name': f, 'size': sz})
        self._render_proj_files()

    def _render_proj_files(self):
        for w in self.zip_scroll.winfo_children():
            w.destroy()
        q = self.ent_zip_filter.get().strip().lower()
        for item in self.zip_file_vars:
            rel = item.get('rel')
            if not q or q in rel.lower():
                row = ctk.CTkFrame(self.zip_scroll, fg_color='transparent')
                row.pack(fill='x', pady=1)
                ctk.CTkCheckBox(row, text=f"{rel}  ({fmt_size(item.get('size'))})", variable=item.get('var'), font=ctk.CTkFont(size=12)).pack(anchor='w', padx=4)

    def _uncheck_all_zip(self):
        for item in self.zip_file_vars:
            item.get('var').set(False)

    def _create_zip_archive(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        picked = list(it for it in self.zip_file_vars if it.get('var').get() and os.path.exists(it.get('path')))
        if not picked:
            messagebox.showwarning('Внимание', 'Отметьте галочками хотя бы один файл для упаковки в ZIP!')
            return
        raw_name = safe_name(re.sub(r'\s+', '_', self.ent_zip_name.get().strip())) or 'Выдача_Заказчику'
        td = datetime.now().strftime('%Y-%m-%d')
        pub_dir = os.path.join(self._get_proj_dir(), '04_(PDF)_Выдача_Заказчику')
        os.makedirs(pub_dir, exist_ok=True)
        zip_name = f'{td}_{raw_name}.zip'
        zip_path = os.path.join(pub_dir, zip_name)

        used_names = set()
        lines = list((
            '====================================================',
            'ОПИСЬ ПЕРЕДАВАЕМОЙ ДОКУМЕНТАЦИИ',
            f'Объект: {self.selected_project}',
            f'Дата и время сборки: {datetime.now().strftime("%Y-%m-%d %H:%M")}',
            f'Количество файлов: {len(picked)}',
            '====================================================',
            ''
        ))
        total_bytes = 0
        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zf:
            idx = 1
            for it in picked:
                fp = it.get('path')
                arc_name = it.get('name')
                if arc_name.lower() in used_names:
                    parent_tag = safe_name(os.path.basename(os.path.dirname(fp))).replace('-', '_')
                    arc_name = f'{parent_tag}_{arc_name}'
                used_names.add(arc_name.lower())
                zf.write(fp, arc_name)
                sz = it.get('size')
                total_bytes += sz
                extra_info = ''
                if arc_name.lower().endswith('.pdf'):
                    try:
                        pages_cnt = len(PdfReader(fp).pages)
                        extra_info = f' | Листов: {pages_cnt}'
                    except Exception:
                        pass
                lines.append(f'{idx}. {arc_name}  ({fmt_size(sz)}{extra_info})')
                idx += 1
            lines.append('')
            lines.append(f'Итоговый размер файлов без сжатия: {fmt_size(total_bytes)}')
            zf.writestr('_Состав_передачи.txt', '\n'.join(lines).encode('utf-8'))

        os.startfile(pub_dir)
        messagebox.showinfo('Готово', f'Архив {zip_name} собран!\nВключено файлов: {len(picked)} (+ _Состав_передачи.txt)')


    def _add_pdfs_to_merge(self):
        init_dir = self._get_proj_dir() if self.selected_project else self._paths().get('projs')
        files = filedialog.askopenfilenames(title='Выберите PDF файлы для склейки', initialdir=init_dir, filetypes=(('PDF файлы', '*.pdf'),))
        for f in files:
            if f not in self.merge_pdf_paths:
                self.merge_pdf_paths.append(f)
        self._render_merge_list()

    def _import_checked_pdfs_to_merge(self):
        added = 0
        for it in self.zip_file_vars:
            if it.get('var').get() and it.get('name').lower().endswith('.pdf'):
                fp = it.get('path')
                if fp not in self.merge_pdf_paths:
                    self.merge_pdf_paths.append(fp)
                    added += 1
        self._render_merge_list()
        if added == 0:
            messagebox.showinfo('Подсказка', 'Отметьте галочками нужные PDF-файлы в списке слева или нажмите «+ Добавить PDF».')

    def _clear_merge_list(self):
        self.merge_pdf_paths.clear()
        self._render_merge_list()

    def _move_merge_item(self, idx, delta):
        new_idx = idx + delta
        if 0 <= new_idx < len(self.merge_pdf_paths):
            item = self.merge_pdf_paths.pop(idx)
            self.merge_pdf_paths.insert(new_idx, item)
            self._render_merge_list()

    def _remove_merge_item(self, idx):
        if 0 <= idx < len(self.merge_pdf_paths):
            self.merge_pdf_paths.pop(idx)
            self._render_merge_list()

    def _render_merge_list(self):
        for w in self.merge_scroll.winfo_children():
            w.destroy()
        for idx, fp in enumerate(self.merge_pdf_paths):
            row = ctk.CTkFrame(self.merge_scroll)
            row.pack(fill='x', pady=2)
            ctk.CTkLabel(row, text=f'{idx + 1}. {os.path.basename(fp)}', anchor='w', width=215).pack(side='left', padx=4)
            ctk.CTkButton(row, text='▲', width=26, height=24, fg_color='gray30', command=lambda i=idx: self._move_merge_item(i, -1)).pack(side='left', padx=1)
            ctk.CTkButton(row, text='▼', width=26, height=24, fg_color='gray30', command=lambda i=idx: self._move_merge_item(i, 1)).pack(side='left', padx=1)
            ctk.CTkButton(row, text='✖', width=26, height=24, fg_color='#922b21', command=lambda i=idx: self._remove_merge_item(i)).pack(side='left', padx=1)

    def _merge_pdfs_now(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        if len(self.merge_pdf_paths) < 2:
            messagebox.showwarning('Внимание', 'Добавьте минимум 2 PDF-файла для склейки в альбом!')
            return
        raw_name = safe_name(re.sub(r'\s+', '_', self.ent_album_name.get().strip())) or 'Альбом'
        td = datetime.now().strftime('%Y-%m-%d')
        pub_dir = os.path.join(self._get_proj_dir(), '04_(PDF)_Выдача_Заказчику', f'{td}_{raw_name}')
        os.makedirs(pub_dir, exist_ok=True)
        out_pdf = os.path.join(pub_dir, f'{td}_{raw_name}.pdf')

        writer = PdfWriter()
        total_pages = 0
        for fp in self.merge_pdf_paths:
            if os.path.exists(fp):
                reader = PdfReader(fp)
                for page in reader.pages:
                    writer.add_page(page)
                    total_pages += 1
        with open(out_pdf, 'wb') as f_out:
            writer.write(f_out)

        self._load_proj_files()
        os.startfile(pub_dir)
        messagebox.showinfo('Готово', f'Альбом {td}_{raw_name}.pdf успешно склеен!\nИтого страниц: {total_pages}')


    def _add_pdfs_to_merge(self):
        init_dir = self._get_proj_dir() if self.selected_project else self._paths().get('projs')
        files = filedialog.askopenfilenames(title='Выберите PDF файлы для склейки', initialdir=init_dir, filetypes=(('PDF файлы', '*.pdf'),))
        for f in files:
            if f not in self.merge_pdf_paths:
                self.merge_pdf_paths.append(f)
        self._render_merge_list()

    def _import_checked_pdfs_to_merge(self):
        added = 0
        for it in self.zip_file_vars:
            if it.get('var').get() and it.get('name').lower().endswith('.pdf'):
                fp = it.get('path')
                if fp not in self.merge_pdf_paths:
                    self.merge_pdf_paths.append(fp)
                    added += 1
        self._render_merge_list()
        if added == 0:
            messagebox.showinfo('Подсказка', 'Отметьте галочками нужные PDF-файлы в списке слева или нажмите «+ Добавить PDF».')

    def _clear_merge_list(self):
        self.merge_pdf_paths.clear()
        self._render_merge_list()

    def _move_merge_item(self, idx, delta):
        new_idx = idx + delta
        if 0 <= new_idx < len(self.merge_pdf_paths):
            item = self.merge_pdf_paths.pop(idx)
            self.merge_pdf_paths.insert(new_idx, item)
            self._render_merge_list()

    def _remove_merge_item(self, idx):
        if 0 <= idx < len(self.merge_pdf_paths):
            self.merge_pdf_paths.pop(idx)
            self._render_merge_list()

    def _render_merge_list(self):
        for w in self.merge_scroll.winfo_children():
            w.destroy()
        for idx, fp in enumerate(self.merge_pdf_paths):
            row = ctk.CTkFrame(self.merge_scroll)
            row.pack(fill='x', pady=2)
            ctk.CTkLabel(row, text=f'{idx + 1}. {os.path.basename(fp)}', anchor='w', width=215).pack(side='left', padx=4)
            ctk.CTkButton(row, text='▲', width=26, height=24, fg_color='gray30', command=lambda i=idx: self._move_merge_item(i, -1)).pack(side='left', padx=1)
            ctk.CTkButton(row, text='▼', width=26, height=24, fg_color='gray30', command=lambda i=idx: self._move_merge_item(i, 1)).pack(side='left', padx=1)
            ctk.CTkButton(row, text='✖', width=26, height=24, fg_color='#922b21', command=lambda i=idx: self._remove_merge_item(i)).pack(side='left', padx=1)

    def _merge_pdfs_now(self):
        if not self.selected_project:
            messagebox.showwarning('Внимание', 'Сначала выберите проект в списке слева!')
            return
        if len(self.merge_pdf_paths) < 2:
            messagebox.showwarning('Внимание', 'Добавьте минимум 2 PDF-файла для склейки в альбом!')
            return
        raw_name = safe_name(re.sub(r'\s+', '_', self.ent_album_name.get().strip())) or 'Альбом'
        td = datetime.now().strftime('%Y-%m-%d')
        pub_dir = os.path.join(self._get_proj_dir(), '04_(PDF)_Выдача_Заказчику', f'{td}_{raw_name}')
        os.makedirs(pub_dir, exist_ok=True)
        out_pdf = os.path.join(pub_dir, f'{td}_{raw_name}.pdf')

        writer = PdfWriter()
        total_pages = 0
        for fp in self.merge_pdf_paths:
            if os.path.exists(fp):
                reader = PdfReader(fp)
                for page in reader.pages:
                    writer.add_page(page)
                    total_pages += 1
        with open(out_pdf, 'wb') as f_out:
            writer.write(f_out)

        self._load_proj_files()
        os.startfile(pub_dir)
        messagebox.showinfo('Готово', f'Альбом {td}_{raw_name}.pdf успешно склеен!\nИтого страниц: {total_pages}')


    def _on_soft_change(self):
        self._reload_templates()

    def _reload_templates(self):
        st_dir = self._paths().get('starter')
        ch = self.soft_var.get()
        exts = {
            '1': ('.rvt', '.rte'),
            '2': ('.dwg',),
            '3': ('.dwg',),
            '4': ('.dwg',),
            '6': ('.skp',),
            '7': ('.dwg',)
        }.get(ch, tuple())
        self.tpl_map.clear()
        items = list(('0 - Не создавать файл (оставить папку пустой)',))
        if exts and os.path.exists(st_dir):
            idx = 1
            for f in sorted(os.listdir(st_dir)):
                if f.lower().endswith(exts):
                    label = f'{idx} - {f}'
                    self.tpl_map[label] = os.path.join(st_dir, f)
                    items.append(label)
                    idx += 1
        self.opt_tpl.configure(values=items)
        self.opt_tpl.set(items.__getitem__(0))

    def _extract_tpl_tags(self, tpl_path):
        base_name = os.path.splitext(os.path.basename(tpl_path)).__getitem__(0)
        res = ''
        for t in SECTION_TAGS:
            if re.search(re.escape(t), base_name, re.I) and not re.search(re.escape(t), res, re.I):
                res += '_' + t
        return res

    def _create_new_obj(self):
        raw = self.ent_new_obj.get().strip()
        if not raw:
            messagebox.showwarning('Внимание', 'Введите название объекта!')
            return
        clean = safe_name(re.sub(r'\s+', '_', raw))
        ym = datetime.now().strftime('%Y_%m')
        full_name = clean if re.match(r'^20\d{2}_\d{2}_', clean) else f'{ym}_{clean}'
        paths = self._paths()
        dir_proj = os.path.join(paths.get('projs'), full_name)
        dir_scan = os.path.join(paths.get('scan_root'), full_name)

        for sub in ('01_Сырые_сканы', '02_Облака_ReCap', '03_Фото_и_Абрисы'):
            os.makedirs(os.path.join(dir_scan, sub), exist_ok=True)


    def _on_soft_change(self):
        self._reload_templates()

    def _reload_templates(self):
        st_dir = self._paths().get('starter')
        ch = self.soft_var.get()
        exts = {
            '1': ('.rvt', '.rte'),
            '2': ('.dwg',),
            '3': ('.dwg',),
            '4': ('.dwg',),
            '6': ('.skp',),
            '7': ('.dwg',)
        }.get(ch, tuple())
        self.tpl_map.clear()
        items = list(('0 - Не создавать файл (оставить папку пустой)',))
        if exts and os.path.exists(st_dir):
            idx = 1
            for f in sorted(os.listdir(st_dir)):
                if f.lower().endswith(exts):
                    label = f'{idx} - {f}'
                    self.tpl_map[label] = os.path.join(st_dir, f)
                    items.append(label)
                    idx += 1
        self.opt_tpl.configure(values=items)
        self.opt_tpl.set(items.__getitem__(0))

    def _extract_tpl_tags(self, tpl_path):
        base_name = os.path.splitext(os.path.basename(tpl_path)).__getitem__(0)
        res = ''
        for t in SECTION_TAGS:
            if re.search(re.escape(t), base_name, re.I) and not re.search(re.escape(t), res, re.I):
                res += '_' + t
        return res

    def _create_new_obj(self):
        raw = self.ent_new_obj.get().strip()
        if not raw:
            messagebox.showwarning('Внимание', 'Введите название объекта!')
            return
        clean = safe_name(re.sub(r'\s+', '_', raw))
        ym = datetime.now().strftime('%Y_%m')
        full_name = clean if re.match(r'^20\d{2}_\d{2}_', clean) else f'{ym}_{clean}'
        paths = self._paths()
        dir_proj = os.path.join(paths.get('projs'), full_name)
        dir_scan = os.path.join(paths.get('scan_root'), full_name)

        for sub in ('01_Сырые_сканы', '02_Облака_ReCap', '03_Фото_и_Абрисы'):
            os.makedirs(os.path.join(dir_scan, sub), exist_ok=True)
