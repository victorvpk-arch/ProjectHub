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

APP_VERSION = '5.3.0'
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

APP_VERSION = '5.3.0'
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
