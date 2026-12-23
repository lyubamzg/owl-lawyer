"""Запуск СОВА из автономного Windows-пакета с понятным журналом ошибок."""
from datetime import datetime
import os
from pathlib import Path
import runpy
import sys
import traceback

BASE = Path(__file__).resolve().parent
os.chdir(BASE)
sys.path.insert(0, str(BASE))

try:
    runpy.run_path(str(BASE / 'desktop_app.py'), run_name='__main__')
except BaseException:
    text = (
        'СОВА — ошибка запуска\n'
        f'Дата: {datetime.now().isoformat(timespec="seconds")}\n'
        f'Python: {sys.version}\n'
        f'Папка: {BASE}\n\n'
        + traceback.format_exc()
    )
    log = BASE / 'startup-error.log'
    try:
        log.write_text(text, encoding='utf-8')
    except OSError:
        pass
    message = (
        'СОВА не запустилась.\n\n'
        f'Подробности сохранены в файле:\n{log}\n\n'
        'Пришлите этот файл для диагностики.'
    )
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror('СОВА — ошибка запуска', message)
        root.destroy()
    except BaseException:
        if sys.platform.startswith('win'):
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, message, 'СОВА — ошибка запуска', 0x10)
    raise SystemExit(1)
