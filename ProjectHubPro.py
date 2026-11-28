import os
import re
import sys
import json
import time
import shutil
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

APP_VERSION = '4.0.0'


def detect_yandex():
    for d in ('C:', 'D:', 'E:'):
        for f in ('Yandex.Disk', 'YandexDisk', 'Яндекс.Диск'):
            p1 = os.path.join(d + '\\', 'Users', os.getlogin(), f)
            if os.path.exists(p1):
                return p1
            p2 = os.path.join(d + '\\', f)
            if os.path.exists(p2):
                return p2
    return os.path.expanduser('~')


APP_DATA = os.path.join(os.environ.get('LOCALAPPDATA', os.path.expanduser('~')), 'ProjectHubPro')
os.makedirs(APP_DATA, exist_ok=True)
CFG_FILE = os.path.join(APP_DATA, 'config.json')

DEF_CFG = {
    'root_dir': detect_yandex(),
    'base_folder': '00_БАЗА_И_ШАБЛОНЫ',
    'projects_folder': '02_ПРОЕКТЫ',
    'incoming_folder': '07_Входящие_ПДФ_проверка',
    'quarantine_folder': '09_Неопределенный_проект',
    'target_pdf_subfolder': '00_Входящие_PDF_и_ТЗ',
    'disk_d_measurements': 'D:\\02_ПРОЕКТЫ_ЗАМЕРЫ',
    'theme': 'Dark',
    'autopilot': False,
    'update_url': 'https://github.com',
    'stop_words': 'СХПК, СОВХОЗ, ООО, ЗАО, ОАО, ПРОЕКТ, МОИ',
    'subfolders': '00_Входящие_PDF_и_ТЗ\n01_Исходные_данные\n02_Геодезия_и_Замеры\n03_Revit_R27\n04_AutoCAD_Чертежи\n05_Расчеты_и_Сметы\n06_Выдача_Заказчику',
    'aliases': {}
}


def load_cfg():
    if os.path.exists(CFG_FILE):
        try:
            c = DEF_CFG.copy()
            with open(CFG_FILE, 'r', encoding='utf-8') as f:
                c.update(json.load(f))
            return c
        except Exception:
            pass
    return DEF_CFG.copy()


def save_cfg(c):
    with open(CFG_FILE, 'w', encoding='utf-8') as f:
        json.dump(c, f, ensure_ascii=False, indent=4)


class ProjectHubPro(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.cfg = load_cfg()
        self.title(f'ProjectHub Pro v{APP_VERSION}')
        self.geometry('1180x720')
        ctk.set_appearance_mode(self.cfg.get('theme', 'Dark'))
        self.pdf_items = []
        self.project_list = []
        self.remote_exe = None
        self.tray = None
        self.auto_var = tk.BooleanVar(value=self.cfg.get('autopilot', False))
        self._ensure_dirs()
        self._build_ui()
        self.refresh_projects()
        self.scan_pdfs_async()
        self.check_upd_async()
        self.protocol('WM_DELETE_WINDOW', self._on_close)
        if self.auto_var.get():
            threading.Thread(target=self._auto_loop, daemon=True).start()

    def _paths(self):
        r = self.cfg.get('root_dir', '')
        b = os.path.join(r, self.cfg.get('base_folder', '00_БАЗА_И_ШАБЛОНЫ'))
        p = os.path.join(r, self.cfg.get('projects_folder', '02_ПРОЕКТЫ'))
        i = os.path.join(b, self.cfg.get('incoming_folder', '07_Входящие_ПДФ_проверка'))
        q = os.path.join(b, self.cfg.get('quarantine_folder', '09_Неопределенный_проект'))
        return r, b, p, i, q, os.path.join(i, '_История_перемещений.txt')

    def _ensure_dirs(self):
        for d in self._paths()[2:5]:
            try:
                os.makedirs(d, exist_ok=True)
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
        left = ctk.CTkFrame(main, width=260)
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
        ctk.CTkButton(bar, text='Папка входящих', command=lambda: os.startfile(self._paths()[3]), fg_color='gray30', width=140).pack(side='left', padx=4)
        ctk.CTkButton(bar, text='Разложить выбранные', command=self._run_pdfs, fg_color='#1f8b4c', width=200).pack(side='right', padx=4)
        self.pdf_scroll = ctk.CTkScrollableFrame(t1)
        self.pdf_scroll.pack(fill='both', expand=True)

        ctk.CTkLabel(t2, text='Название нового объекта или выбор существующего:', font=ctk.CTkFont(weight='bold')).pack(anchor='w', padx=15, pady=(15, 5))
        self.ent_pname = ctk.CTkEntry(t2, width=400, placeholder_text='Например: СХПК_Коровник')
        self.ent_pname.pack(anchor='w', padx=15, pady=5)
        self.opt_exist = ctk.CTkOptionMenu(t2, values=['--- Выбрать существующий ---'], command=self._pick_exist, width=400)
        self.opt_exist.pack(anchor='w', padx=15, pady=5)
        ctk.CTkButton(t2, text='Создать / Достроить папки', command=self._build_proj, fg_color='#1f8b4c', height=40, width=400).pack(anchor='w', padx=15, pady=15)

        ctk.CTkLabel(t3, text='Корневая папка (Яндекс.Диск):').pack(anchor='w', padx=15, pady=(10, 2))
        self.ent_root = ctk.CTkEntry(t3, width=500)
        self.ent_root.insert(0, self.cfg.get('root_dir', ''))
        self.ent_root.pack(anchor='w', padx=15)
        ctk.CTkLabel(t3, text='Ссылка обновлений GitHub (version.json):').pack(anchor='w', padx=15, pady=(10, 2))
        self.ent_url = ctk.CTkEntry(t3, width=500)
        self.ent_url.insert(0, self.cfg.get('update_url', ''))
        self.ent_url.pack(anchor='w', padx=15)
        ctk.CTkLabel(t3, text='Шифры (ШИФР = Папка проекта):').pack(anchor='w', padx=15, pady=(10, 2))
        self.txt_al = ctk.CTkTextbox(t3, height=90, width=500)
        self.txt_al.pack(anchor='w', padx=15)
        for k, v in self.cfg.get('aliases', {}).items():
            self.txt_al.insert('end', f'{k} = {v}\n')
        ctk.CTkButton(t3, text='Сохранить настройки', command=self._save_sett, fg_color='#1f8b4c').pack(anchor='w', padx=15, pady=15)

    def _pick_exist(self, v):
        if not v.startswith('---'):
            self.ent_pname.delete(0, 'end')
            self.ent_pname.insert(0, v)

    def refresh_projects(self):
        pdir = self._paths()[2]
        if os.path.exists(pdir):
            self.project_list = sorted(d for d in os.listdir(pdir) if os.path.isdir(os.path.join(pdir, d)))
        else:
            self.project_list = []
        self.opt_exist.configure(values=['--- Выбрать существующий ---'] + self.project_list)
        self._render_projs()

    def _render_projs(self):
        for w in self.p_scroll.winfo_children():
            w.destroy()
        q = self.p_search.get().strip().lower()
        pdir = self._paths()[2]
        for p in self.project_list:
            if not q or q in p.lower():
                ctk.CTkButton(self.p_scroll, text=p, anchor='w', fg_color='transparent', text_color=('gray10', 'gray90'), height=28, command=lambda f=p: os.startfile(os.path.join(pdir, f))).pack(fill='x')

    def scan_pdfs_async(self):
        threading.Thread(target=self._scan_work, daemon=True).start()

    def _scan_work(self):
        inc = self._paths()[3]
        stop = {w.strip().upper() for w in self.cfg.get('stop_words', '').split(',') if w.strip()}
        files = [f for f in os.listdir(inc) if f.lower().endswith('.pdf') and not re.match(r'^20\d{2}-\d{2}_', f)] if os.path.exists(inc) else []
        res = []
        for fn in files:
            fp = os.path.join(inc, fn)
            ym = datetime.fromtimestamp(os.path.getctime(fp)).strftime('%Y-%m')
            txt = ''
            try:
                rd = PdfReader(fp)
                if len(rd.pages) > 0:
                    txt = (rd.pages[0].extract_text() or '').replace('\n', ' ')
            except Exception:
                pass
            base = os.path.splitext(fn)[0]
            blob = f'{base} {txt}'
            bproj = '09_Неопределенный_проект (Карантин)'
            bsc = 0
            for k, v in self.cfg.get('aliases', {}).items():
                if k and re.search(re.escape(k), blob, re.I) and v in self.project_list:
                    bproj = v
                    bsc = 999
                    break
            if bsc < 999:
                for pr in self.project_list:
                    sc = sum(1 for w in re.split(r'[\s_\-\.]+', pr) if len(w) >= 4 and not w.isdigit() and w.upper() not in stop and re.search(re.escape(w[:6]), blob, re.I))
                    if sc > bsc:
                        bsc = sc
                        bproj = pr
            sec = 'ПДФ'


<FollowUp>
Нажмите **«Копировать»** в правом верхнем углу рамки с кодом, вставьте в **`ProjectHubPro.py`** на GitHub и напишите, когда загорится зелёная галочка.
</FollowUp>

powershell -NoProfile -Command "$j='const b=document.createElement(\"div\");b.style.cssText=\"position:fixed;bottom:18px;right:18px;z-index:999999;background:#1e1e1e;padding:10px;border-radius:10px;\";b.innerHTML=\"<button id=bs style=background:#2980b9;color:#fff;border:none;padding:10px 14px;border-radius:6px;cursor:pointer;font-weight:bold>Скачать ProjectHubPro.py</button>\";document.body.appendChild(b);document.getElementById(\"bs\").onclick=()=>{const m=document.querySelectorAll(\"[data-message-author-role=model], .model-response-text, main\");const root=m.length?m[m.length-1]:document.body;const ls=root.querySelectorAll(\"pre code\");let c=\"\";ls.forEach(el=>{if(el.textContent.includes(\"import \")||el.textContent.includes(\"def \")||el.textContent.includes(\"__main__\"))c+=el.textContent+\"\n\";});if(!c)return alert(\"Код не найден!\");const a=document.createElement(\"a\");a.href=URL.createObjectURL(new Blob([c],{type:\"text/plain;charset=utf-8\"}));a.download=\"ProjectHubPro.py\";a.click();};';[IO.File]::WriteAllText('C:\PH_Bridge\ext\content.js',$j,[Text.UTF8Encoding]::new($false))"
