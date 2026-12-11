import io
import os
import sys
import json
import shutil
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import win32print                    # pip install pywin32
import win32ui
import win32con
import pypdfium2 as pdfium           # pip install pypdfium2
from PIL import ImageWin
from pypdf import PdfReader, PdfWriter  # pip install pypdf


# ---------- печать ----------

def list_printers():
    """Список принтеров + принтер по умолчанию."""
    try:
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        names = [p[2] for p in win32print.EnumPrinters(flags)]
    except Exception:
        names = []
    try:
        default = win32print.GetDefaultPrinter()
    except Exception:
        default = None
    if default and default in names:
        names.remove(default)
        names.insert(0, default)
    return names, default


def print_with_gdi(path, page_indices, copies, printer_name):
    """Рендерит страницы и печатает их напрямую через драйвер принтера.
    Копии идут подряд: 1 1 2 2 3 3..., а не 1 2 3... 1 2 3..."""
    doc = pdfium.PdfDocument(path)
    try:
        hdc = win32ui.CreateDC()
        hdc.CreatePrinterDC(printer_name)
        hdc.StartDoc(os.path.basename(path))
        try:
            for idx in page_indices:
                page = doc[idx]
                dpi = max(hdc.GetDeviceCaps(win32con.LOGPIXELSX), 72)
                bitmap = page.render(scale=dpi / 72)
                img = bitmap.to_pil().convert("RGB")
                dib = ImageWin.Dib(img)

                avail_w = hdc.GetDeviceCaps(win32con.HORZRES)
                avail_h = hdc.GetDeviceCaps(win32con.VERTRES)
                ratio = min(avail_w / img.width, avail_h / img.height)
                w = int(img.width * ratio)
                h = int(img.height * ratio)
                x = (avail_w - w) // 2
                y = (avail_h - h) // 2

                # Все копии этой страницы подряд
                for _ in range(copies):
                    hdc.StartPage()
                    dib.draw(hdc.GetHandleAttrib(), (x, y, x + w, y + h))
                    hdc.EndPage()
        finally:
            hdc.EndDoc()
            hdc.DeleteDC()
    finally:
        doc.close()


def send_to_printer(path, page_indices, copies, printer_name):
    """Печать выбранных страниц на выбранный принтер."""
    if not printer_name or printer_name == "Нет принтеров":
        raise RuntimeError("Принтер не выбран. Подключите принтер и нажмите «Обновить».")
    print_with_gdi(path, page_indices, copies, printer_name)


# ---------- настройки слотов ----------

def config_path():
    """Файл настроек рядом с программой (или в домашней папке, если туда нельзя писать)."""
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    p = os.path.join(base, "pdf_print_tool_config.json")
    try:
        with open(p, "a", encoding="utf-8"):
            pass
        return p
    except OSError:
        return os.path.join(os.path.expanduser("~"), "pdf_print_tool_config.json")


def load_config():
    try:
        with open(config_path(), "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            return data
    except Exception:
        pass
    return {}


def save_config(data):
    try:
        with open(config_path(), "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Не удалось сохранить настройки: {e}")


def default_dir():
    """Начальная папка диалогов, если у слота папка ещё не задана."""
    home = os.path.expanduser("~")
    desktop = os.path.join(home, "Desktop")
    return desktop if os.path.isdir(desktop) else home


class App:
    def __init__(self, root):
        self.root = root
        self.path = None
        self.pending_backup = None
