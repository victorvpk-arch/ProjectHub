# PART1
import os
import re
import sys
import json
import time
import shutil
import traceback
import urllib.request
import threading
import subprocess
from datetime import datetime
import tkinter as tk
from tkinter import messagebox
import customtkinter as ctk
from pypdf import PdfReader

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

APP_VERSION = '4.1.3'


def detect_yandex():
    user_home = os.path.expanduser('~')
    for folder in ('Yandex.Disk', 'YandexDisk', 'Яндекс.Диск'):
        p_home = os.path.join(user_home, folder)
        if os.path.exists(p_home):
            return p_home
        for drive in ('C:', 'D:', 'E:', 'F:'):
            p_root = os.path.join(drive + '\\', folder)
            if os.path.exists(p_root):
                return p_root
    return user_home


APP_DATA = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'ProjectHubPro')
os.makedirs(APP_DATA, exist_ok=True)
CFG_FILE = os.path.join(APP_DATA, 'config.json')

DEF_CFG = {
    'root_dir': detect_yandex(),
    'base_folder': '00_БАЗА_И_ШАБЛОНЫ',
    'starter_folder': '01_Стартовые_файлы_проекта',
    'projects_folder': '02_ПРОЕКТЫ',
    'incoming_folder': '07_Входящие_ПДФ_проверка',
    'quarantine_folder': '09_Неопределенный_проект',
    'target_pdf_subfolder': '00_Входящие_PDF_и_ТЗ',
    'disk_d_measurements': 'D:\\02_ПРОЕКТЫ_ЗАМЕРЫ',
    'theme': 'Dark',
    'autopilot': False,
    'update_url': 'https://github.com',
    'stop_words': 'СХПК, СОВХОЗ, ООО, ЗАО, ОАО, ПРОЕКТ, МОИ',
    'subfolders': (
        '00_Входящие_PDF_и_ТЗ\n'
        '01_Исходные_данные\n'
        '02_Геодезия_и_Замеры\n'
        '03_Revit_R27\n'
        '04_AutoCAD_Чертежи\n'
        '05_Расчеты_и_Сметы\n'
        '06_Выдача_Заказчику'
    ),
    'aliases': {}
}


def load_cfg():
    c = DEF_CFG.copy()
    if os.path.exists(CFG_FILE):
        try:
            with open(CFG_FILE, 'r', encoding='utf-8-sig') as f:
                data = json.load(f)
                if isinstance(data, dict):
                    c.update(data)
        except Exception:
            pass
    if not c.get('root_dir'):
        c['root_dir'] = detect_yandex()
    return c


def save_cfg(c):
    with open(CFG_FILE, 'w', encoding='utf-8') as f:
        json.dump(c, f, ensure_ascii=False, indent=4)


# PART2
class ProjectHubPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.cfg = load_cfg()
        self.title(f'ProjectHub Pro v{APP_VERSION}')
        self.geometry('1200x740')
        ctk.set_appearance_mode(self.cfg.get('theme', 'Dark'))
        self.pdf_items = list()
        self.project_list = list()
        self.remote_exe = None
        self.tray = None
        self.auto_var = tk.BooleanVar(value=bool(self.cfg.get('autopilot', False)))

        self._bind_clipboard_fix()
        self._ensure_dirs()
        self._build_ui()
        self.refresh_projects()
        self.scan_pdfs_async()
        self.check_upd_async()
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
        i = os.path.join(b, self.cfg.get('incoming_folder', '07_Входящие_ПДФ_проверка'))
        q = os.path.join(b, self.cfg.get('quarantine_folder', '09_Неопределенный_проект'))
        st = os.path.join(b, self.cfg.get('starter_folder', '01_Стартовые_файлы_проекта'))
        return {
            'root': r, 'base': b, 'projs': p, 'inc': i,
            'quar': q, 'log': os.path.join(i, '_История_перемещений.txt'),
            'starter': st
        }

    def _ensure_dirs(self):
        p = self._paths()
        for key in ('projs', 'inc', 'quar', 'starter'):
            try:
                os.makedirs(p.get(key), exist_ok=True)
            except Exception:
                pass

    def _build_ui(self):
        top = ctk.CTkFrame(self, height=50, corner_radius=0)
        top.pack(fill='x')
        ctk.CTkLabel(top, text=f'  PROJECT HUB PRO v{APP_VERSION}', font=ctk.CTkFont(size=16, weight='bold')).pack(side='left', padx=15, pady=10)
        ctk.CTkSwitch(top, text='Автопилот (в трей)', variable=self.auto_var, command=self._toggle_auto).pack(side='left', padx=15)
        self.btn_upd = ctk.CTkButton(top, text='Обновить', command=self._do_upd, fg_color='#d35400', width=150)
        self.status = ctk.CTkLabel(top, text='Готов', text_color='gray')
        self.status.pack(side='right', padx=15)

        main = ctk.CTkFrame(self, fg_color='transparent')
        main.pack(fill='both', expand=True, padx=10, pady=8)
        left = ctk.CTkFrame(main, width=265)
        left.pack(side='left', fill='y', padx=(0, 8))
        left.pack_propagate(False)
        ctk.CTkLabel(left, text='ПРОЕКТЫ', font=ctk.CTkFont(weight='bold')).pack(pady=8)
        self.p_search = ctk.CTkEntry(left, placeholder_text='Поиск...')
        self.p_search.pack(fill='x', padx=8, pady=4)
        self.p_search.bind('<KeyRelease>', lambda e: self._render_projs())
        self.p_scroll = ctk.CTkScrollableFrame(left)
        self.p_scroll.pack(fill='both', expand=True, padx=4, pady=4)

        self.tabs = ctk.CTkTabview(main)
        self.tabs.pack(side='left', fill='both', expand=True)
        t1 = self.tabs.add('Входящие PDF')
        t2 = self.tabs.add('Проект и Структура')
        t3 = self.tabs.add('Настройки')

        bar = ctk.CTkFrame(t1, fg_color='transparent')
        bar.pack(fill='x', pady=4)
        ctk.CTkButton(bar, text='Сканировать', command=self.scan_pdfs_async, width=140).pack(side='left', padx=4)
        ctk.CTkButton(bar, text='Папка входящих', command=lambda: os.startfile(self._paths().get('inc')), fg_color='gray30', width=140).pack(side='left', padx=4)
        ctk.CTkButton(bar, text='Разложить выбранные', command=self._run_pdfs, fg_color='#1f8b4c', width=200).pack(side='right', padx=4)
        self.pdf_scroll = ctk.CTkScrollableFrame(t1)
        self.pdf_scroll.pack(fill='both', expand=True)

        ctk.CTkLabel(t2, text='Название нового объекта или выбор существующего:', font=ctk.CTkFont(size=14, weight='bold')).pack(anchor='w', padx=15, pady=(12, 4))
        self.ent_pname = ctk.CTkEntry(t2, width=440, height=34, placeholder_text='Например: СХПК_Коровник')
        self.ent_pname.pack(anchor='w', padx=15, pady=4)
        self.opt_exist = ctk.CTkOptionMenu(t2, values=list(('--- Выбрать существующий проект ---',)), command=self._pick_exist, width=440)
        self.opt_exist.pack(anchor='w', padx=15, pady=4)

        self.chk_tpl = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(t2, text='Скопировать недостающие файлы из «01_Стартовые_файлы_проекта»', variable=self.chk_tpl).pack(anchor='w', padx=15, pady=(10, 3))
        self.chk_d = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(t2, text='Создать / проверить папку замеров на диске D:\\', variable=self.chk_d).pack(anchor='w', padx=15, pady=3)
        self.chk_lnk = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(t2, text='Создать ярлык проекта на Рабочем столе', variable=self.chk_lnk).pack(anchor='w', padx=15, pady=3)
        self.chk_quar = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(t2, text='Забрать подходящие файлы из карантина (09_Неопределенный_проект)', variable=self.chk_quar).pack(anchor='w', padx=15, pady=3)

        btn_row = ctk.CTkFrame(t2, fg_color='transparent')
        btn_row.pack(anchor='w', padx=15, pady=14)
        ctk.CTkButton(btn_row, text='Создать / Достроить папки и шаблоны', command=self._build_proj, fg_color='#1f8b4c', height=40, width=280).pack(side='left', padx=(0, 10))
        ctk.CTkButton(btn_row, text='Открыть папку шаблонов', command=lambda: os.startfile(self._paths().get('starter')), fg_color='gray30', height=40, width=180).pack(side='left')

        sc3 = ctk.CTkScrollableFrame(t3)
        sc3.pack(fill='both', expand=True, padx=6, pady=6)
        ctk.CTkLabel(sc3, text='Корневая папка (Яндекс.Диск):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(4, 2))
        self.ent_root = ctk.CTkEntry(sc3, width=500)
        self.ent_root.insert(0, self.cfg.get('root_dir', ''))
        self.ent_root.pack(anchor='w')
        ctk.CTkLabel(sc3, text='Папка стартовых шаблонов (внутри 00_БАЗА_И_ШАБЛОНЫ):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.ent_tpl = ctk.CTkEntry(sc3, width=500)
        self.ent_tpl.insert(0, self.cfg.get('starter_folder', '01_Стартовые_файлы_проекта'))
        self.ent_tpl.pack(anchor='w')
        ctk.CTkLabel(sc3, text='Ссылка обновлений GitHub (version.json):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.ent_url = ctk.CTkEntry(sc3, width=500)
        self.ent_url.insert(0, self.cfg.get('update_url', ''))
        self.ent_url.pack(anchor='w')
        ctk.CTkLabel(sc3, text='Типовые подпапки проекта:', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.txt_subs = ctk.CTkTextbox(sc3, height=95, width=500)
        self.txt_subs.pack(anchor='w')
        self.txt_subs.insert('1.0', self.cfg.get('subfolders', ''))
        ctk.CTkLabel(sc3, text='Шифры (ШИФР = Папка проекта):', font=ctk.CTkFont(weight='bold')).pack(anchor='w', pady=(8, 2))
        self.txt_al = ctk.CTkTextbox(sc3, height=75, width=500)
        self.txt_al.pack(anchor='w')
        for k, v in self.cfg.get('aliases', {}).items():
            self.txt_al.insert('end', f'{k} = {v}\n')
        ctk.CTkButton(sc3, text='Сохранить настройки', command=self._save_sett, fg_color='#1f8b4c').pack(anchor='w', pady=12)

    def _pick_exist(self, v):
        if not v.startswith('---'):
            self.ent_pname.delete(0, 'end')
            self.ent_pname.insert(0, v)

    def refresh_projects(self):
        pdir = self._paths().get('projs')
        if os.path.exists(pdir):
            self.project_list = sorted(d for d in os.listdir(pdir) if os.path.isdir(os.path.join(pdir, d)))
        else:
            self.project_list = list()
        self.opt_exist.configure(values=list(('--- Выбрать существующий проект ---',)) + self.project_list)
        self._render_projs()

    def _render_projs(self):
        for w in self.p_scroll.winfo_children():
            w.destroy()
        q = self.p_search.get().strip().lower()
        pdir = self._paths().get('projs')
        for p in self.project_list:
            if not q or q in p.lower():
                ctk.CTkButton(self.p_scroll, text=p, anchor='w', fg_color='transparent', text_color=('gray10', 'gray90'), height=28, command=lambda f=p: os.startfile(os.path.join(pdir, f))).pack(fill='x')
