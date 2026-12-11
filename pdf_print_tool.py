import io
import os
import shutil
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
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


def default_dir():
    """Начальная папка диалога выбора файла."""
    home = os.path.expanduser("~")
    desktop = os.path.join(home, "Desktop")
    return desktop if os.path.isdir(desktop) else home


class App:
    def __init__(self, root):
        self.root = root
        self.path = None
        self.pending_backup = None  # исходник последней печати
        self.printer_var = tk.StringVar()
        root.title("Печать PDF с автоудалением страниц")
        root.geometry("680x520")

        top = tk.Frame(root)
        top.pack(pady=10)

        tk.Button(top, text="Выбрать PDF-файл", font=("Arial", 13),
                  command=self.choose_file).pack(side="left", padx=5)

        tk.Button(top, text="Автопечать всего",
                  font=("Arial", 13),
                  command=self.auto_print).pack(side="left", padx=5)

        self.info = tk.Label(root, text="Файл не выбран", font=("Arial", 11))
        self.info.pack(pady=3)

        # Выбор принтера
        printer_frame = tk.Frame(root)
        printer_frame.pack(pady=2)

        tk.Label(printer_frame, text="Принтер:",
                 font=("Arial", 11)).pack(side="left", padx=5)
        self.printer_box = ttk.Combobox(printer_frame, textvariable=self.printer_var,
                                        state="readonly", width=45)
        self.printer_box.pack(side="left", padx=5)
        tk.Button(printer_frame, text="Обновить",
                  command=self.refresh_printers).pack(side="left", padx=5)
        self.refresh_printers()

        range_frame = tk.Frame(root)
        range_frame.pack(pady=5)

        tk.Label(range_frame, text="Сколько страниц печатать:",
                 font=("Arial", 11)).pack(side="left", padx=5)
        self.count_entry = tk.Entry(range_frame, font=("Arial", 12), width=8)
        self.count_entry.insert(0, "10")
        self.count_entry.pack(side="left", padx=5)
        self.count_entry.bind("<Return>", lambda e: self.manual_print())

        tk.Label(range_frame, text="Копий:",
                 font=("Arial", 11)).pack(side="left", padx=5)
        self.copies_entry = tk.Entry(range_frame, font=("Arial", 12), width=5)
        self.copies_entry.insert(0, "1")
        self.copies_entry.pack(side="left", padx=5)

        tk.Button(range_frame, text="Напечатать", font=("Arial", 12),
                  command=self.manual_print).pack(side="left", padx=5)

        self.log = tk.Text(root, height=14, state="disabled", font=("Courier", 10))
        self.log.pack(fill="both", expand=True, padx=10, pady=10)

    # ---------- служебное ----------

    def refresh_printers(self):
        names, default = list_printers()
        if names:
            self.printer_box.configure(values=names)
            self.printer_var.set(default or names[0])
        else:
            self.printer_box.configure(values=["Нет принтеров"])
            self.printer_var.set("Нет принтеров")

    def log_write(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def page_count(self, path):
        reader = PdfReader(path)
        return len(reader.pages)

    def get_int(self, entry, minimum=1):
        """Читает число из поля; ошибка или меньше минимума -> None."""
        s = entry.get().strip()
        if not s:
            return None
        try:
            n = int(s)
        except ValueError:
            return None
        if n < minimum:
            return None
        return n

    # ---------- действия ----------

    def choose_file(self):
        path = filedialog.askopenfilename(
            title="Выберите PDF-файл",
            initialdir=default_dir(),
            filetypes=[("PDF файлы", "*.pdf")]
        )
        if not path:
            return
        self.path = path
        total = self.page_count(path)
        self.log_write(f"Выбран файл: {path}")
        self.log_write(f"Страниц в файле: {total}")
        self.info.configure(text=f"{os.path.basename(path)} — страниц: {total}")

    def rewrite_file(self, keep_from, total):
        """Перезаписывает существующий файл: оставляет страницы с keep_from и дальше."""
        with open(self.path, "rb") as f:
            data = f.read()
        reader = PdfReader(io.BytesIO(data))
        writer = PdfWriter()
        for i in range(keep_from, total):
            writer.add_page(reader.pages[i])

        buffer = io.BytesIO()
        writer.write(buffer)
        buffer.seek(0)

        # Резервная копия исходника перед заменой
        backup = os.path.splitext(self.path)[0] + ".backup.pdf"
        shutil.copy2(self.path, backup)
        self.pending_backup = backup

        # Замена существующего файла новым
        with open(self.path, "wb") as f:
            f.write(buffer.read())

    def print_and_delete(self, count, copies):
        """Печатает первые count страниц нужным числом копий и удаляет их из файла."""
        total = self.page_count(self.path)
        count = min(count, total)
        page_indices = list(range(count))
        printer = self.printer_var.get()
        send_to_printer(self.path, page_indices, copies, printer)
        cop_word = "копия" if copies == 1 else ("копии" if 2 <= copies <= 4 else "копий")
        self.log_write(f"Отправлено на печать: страницы 1-{count} ({copies} {cop_word}) -> {printer}")

        self.rewrite_file(count, total)

        remaining = self.page_count(self.path)
        self.log_write(f"Напечатано {count} стр. Осталось страниц: {remaining}")
        self.info.configure(text=f"{os.path.basename(self.path)} — страниц: {remaining}")
        return remaining

    def ask_delete_original(self):
        """Спрашивает, удалить ли исходный файл последней печати."""
        backup = self.pending_backup
        self.pending_backup = None
        if not backup or not os.path.exists(backup):
            return
        answer = messagebox.askyesno(
            "Удалить исходный файл?",
            "Удалить исходный файл, из которого печатали?\n\n"
            + os.path.basename(backup)
            + "\n\n(файл с оставшимися страницами останется на месте)"
        )
        if answer:
            try:
                os.remove(backup)
                self.log_write("Исходный файл удалён.")
            except Exception as e:
                self.log_write(f"Не удалось удалить исходник: {e}")
        else:
            self.log_write(f"Исходный файл сохранён: {os.path.basename(backup)}")

    def read_settings(self):
        """Проверяет оба поля. Возвращает (страниц, копий) или None при ошибке."""
        count = self.get_int(self.count_entry)
        copies = self.get_int(self.copies_entry)
        if count is None:
            messagebox.showwarning("Страницы", "Введите количество страниц — целое число от 1 и больше")
            return None
        if copies is None:
            messagebox.showwarning("Копии", "Количество копий — целое число от 1 и больше")
            return None
        return count, copies

    def manual_print(self):
        if not self.path:
            messagebox.showwarning("Нет файла", "Сначала выберите PDF-файл")
            return
        settings = self.read_settings()
        if settings is None:
            return
        count, copies = settings
        threading.Thread(target=self.run_batch, args=(count, copies), daemon=True).start()

    def auto_print(self):
        if not self.path:
            messagebox.showwarning("Нет файла", "Сначала выберите PDF-файл")
            return
        settings = self.read_settings()
        if settings is None:
            return
        count, copies = settings
        threading.Thread(target=self.run_auto, args=(count, copies), daemon=True).start()

    def run_batch(self, count, copies):
        try:
            self.print_and_delete(count, copies)
            if self.page_count(self.path) == 0:
                self.log_write("Файл пуст — все страницы напечатаны. Готово!")
                messagebox.showinfo("Готово", "Все страницы напечатаны!")
        except Exception as e:
            self.log_write(f"ОШИБКА: {e}")
            messagebox.showerror("Ошибка", str(e))
            return
        # Вопрос про удаление исходника — в главном потоке интерфейса
        self.root.after(0, self.ask_delete_original)

    def run_auto(self, count, copies):
        """Печатает всё порциями по count страниц, пока файл не опустеет."""
        self.pending_backup = None
        printed_any = False
        try:
            while True:
                total = self.page_count(self.path)
                if total == 0:
                    if printed_any:
                        self.log_write("Файл пуст — все страницы напечатаны. Готово!")
                        messagebox.showinfo("Готово", "Все страницы напечатаны!")
                    return
                portion = min(count, total)
                self.log_write(f"Автопечать: в файле {total} страниц, печатаю {portion} ({copies} копий)...")
                self.print_and_delete(portion, copies)
                printed_any = True
        except Exception as e:
            self.log_write(f"ОШИБКА: {e}")
            messagebox.showerror("Ошибка", str(e))
            return
        # Один вопрос в конце всей автопечати
        self.root.after(0, self.ask_delete_original)

if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
