# PART1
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

# PART2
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

# PART3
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
            if re.search(r'(^|[\s_\-\.])АР([\s_\-\.\d]|$)|архитектур|фасад', blob, re.I):
                sec = 'АР'
            elif re.search(r'(^|[\s_\-\.])КР([\s_\-\.\d]|$)|конструктив|кровл|панел', blob, re.I):
                sec = 'КР'
            elif re.search(r'(^|[\s_\-\.])КЖ([\s_\-\.\d]|$)|фундамент|плита|армир', blob, re.I):
                sec = 'КЖ'
            desc = re.sub(r'\s+', '_', re.sub(r'\s*\(\d+\)', '', base)).strip('_')
            res.append({'fn': fn, 'fp': fp, 'ym': ym, 'proj': bproj, 'sec': sec, 'desc': desc})
        self.after(0, lambda: self._render_pdfs(res))

    def _render_pdfs(self, res):
        for w in self.pdf_scroll.winfo_children():
            w.destroy()
        self.pdf_items.clear()
        opts = ['09_Неопределенный_проект (Карантин)'] + self.project_list
        for it in res:
            r = ctk.CTkFrame(self.pdf_scroll)
            r.pack(fill='x', pady=3)
            v = tk.BooleanVar(value=True)
            ctk.CTkCheckBox(r, text='', variable=v, width=24).pack(side='left', padx=6)
            ctk.CTkLabel(r, text=it['fn'], width=220, anchor='w').pack(side='left', padx=4)
            pm = ctk.CTkOptionMenu(r, values=opts, width=240)
            pm.set(it['proj'])
            pm.pack(side='left', padx=4)
            se = ctk.CTkEntry(r, width=55)
            se.insert(0, it['sec'])
            se.pack(side='left', padx=4)
            de = ctk.CTkEntry(r, width=200)
            de.insert(0, it['desc'])
            de.pack(side='left', fill='x', expand=True, padx=4)
            self.pdf_items.append({'sel': v, 'd': it, 'pm': pm, 'se': se, 'de': de})
        self.status.configure(text=f'Файлов: {len(res)}')

    def _run_pdfs(self):
        _, _, pdir, _, qdir, log = self._paths()
        cnt = 0
        for x in self.pdf_items:
            if not x['sel'].get():
                continue
            d = x['d']
            pc = x['pm'].get()
            tdir = qdir if pc.startswith('09_Неопределенный') else os.path.join(pdir, pc, self.cfg.get('target_pdf_subfolder', '00_Входящие_PDF_и_ТЗ'))
            os.makedirs(tdir, exist_ok=True)
            obj = 'Неопределен' if pc.startswith('09_Неопределенный') else re.sub(r'^20\d{2}[_\-\s]*\d{2}[_\-\s]*', '', pc).replace(' ', '-')
            nn = re.sub(r'[\\/:*?"<>|]', '-', f"{d['ym']}_{obj}_{x['se'].get()}_{x['de'].get()}.pdf")
            shutil.move(d['fp'], os.path.join(tdir, nn))
            with open(log, 'a', encoding='utf-8') as lf:
                lf.write(f"{datetime.now()} | {d['fn']} -> {nn}\n")
            cnt += 1
        self.scan_pdfs_async()
        messagebox.showinfo('Готово', f'Разложено: {cnt}')

    def _build_proj(self):
        raw = self.ent_pname.get().strip()
        if not raw:
            return
        _, _, pdir, _, _, _ = self._paths()
        clean = re.sub(r'[\\/:*?"<>|]', '-', re.sub(r'\s+', '_', raw))
        fn = clean if re.match(r'^20\d{2}_\d{2}_', clean) else f"{datetime.now().strftime('%Y_%m')}_{clean}"
        pp = os.path.join(pdir, fn)
        for s in self.cfg.get('subfolders', '').splitlines():
            if s.strip():
                os.makedirs(os.path.join(pp, s.strip()), exist_ok=True)
        self.refresh_projects()
        messagebox.showinfo('Готово', f'Папка {fn} создана/обновлена!')

    def _save_sett(self):
        self.cfg['root_dir'] = self.ent_root.get().strip()
        self.cfg['update_url'] = self.ent_url.get().strip()
        al = {}
        for l in self.txt_al.get('1.0', 'end').splitlines():
            if '=' in l:
                p = l.split('=', 1)
                al[p[0].strip()] = p[1].strip()
        self.cfg['aliases'] = al
        save_cfg(self.cfg)
        self._ensure_dirs()
        self.refresh_projects()

    def _toggle_auto(self):
        self.cfg['autopilot'] = self.auto_var.get()
        save_cfg(self.cfg)
        if self.auto_var.get():
            threading.Thread(target=self._auto_loop, daemon=True).start()

    def _auto_loop(self):
        while self.auto_var.get():
            time.sleep(6)
            self.after(0, self.scan_pdfs_async)

    def _on_close(self):
        if self.auto_var.get() and HAS_TRAY:
            self.withdraw()
            if not self.tray:
                img = Image.new('RGB', (64, 64), (31, 139, 76))
                menu = pystray.Menu(
                    pystray.MenuItem('Открыть', lambda: self.after(0, self.deiconify), default=True),
                    pystray.MenuItem('Выход', lambda: os._exit(0))
                )
                self.tray = pystray.Icon('PH', img, 'ProjectHub', menu)
                threading.Thread(target=self.tray.run, daemon=True).start()
        else:
            self.destroy()

    def check_upd_async(self):
        threading.Thread(target=self._chk_upd, daemon=True).start()

    def _chk_upd(self):
        u = self.cfg.get('update_url', '').strip()
        if u.startswith('http'):
            try:
                inf = json.loads(urllib.request.urlopen(u, timeout=5).read().decode('utf-8'))
                if inf.get('version', APP_VERSION) > APP_VERSION:
                    self.remote_exe = inf.get('exe_url')
                    self.after(0, lambda v=inf.get('version'): (self.btn_upd.configure(text=f'Обновить v{v}'), self.btn_upd.pack(side='right', padx=10)))
            except Exception:
                pass

    def _do_upd(self):
        if not self.remote_exe or not getattr(sys, 'frozen', False):
            return
        ne = sys.executable + '.new'
        urllib.request.urlretrieve(self.remote_exe, ne)
        ub = os.path.join(APP_DATA, 'u.bat')
        with open(ub, 'w') as f:
            f.write(f'@echo off\ntimeout /t 2 >nul\nmove /y "{ne}" "{sys.executable}"\nstart "" "{sys.executable}"\n')
        subprocess.Popen(ub, shell=True)
        os._exit(0)


if __name__ == '__main__':
    ProjectHubPro().mainloop()
