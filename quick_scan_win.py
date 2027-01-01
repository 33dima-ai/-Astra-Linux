import io
import os
import sys
import stat
import time
import glob
import shutil
import tempfile
import subprocess
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from PIL import Image
import win32com.client

try:
    from pypdf import PdfReader, PdfWriter
except ImportError:
    from PyPDF2 import PdfReader, PdfWriter

try:
    import twain
    HAS_TWAIN = True
except Exception:
    HAS_TWAIN = False

try:
    import pypdfium2 as pdfium
    HAS_PDFIUM = True
except Exception:
    HAS_PDFIUM = False

APP_NAME = "УФЕИ.Скан-Сейф"
APP_SYS_NAME = "ufei-scansafe"
APP_VERSION = "1.8.0"
APP_SITE = "https://ufei.ru"
COPYRIGHT_OWNER = "© 2027 Овчинников В.Е. (https://ufei.ru). Все права защищены."

if len(sys.argv) > 1 and sys.argv[1] in ("--version", "-v"):
    print(f"{APP_NAME} ({APP_SYS_NAME}) версия {APP_VERSION}\nСайт: {APP_SITE}\n{COPYRIGHT_OWNER}")
    sys.exit(0)

SCAN_DIR = os.path.join(os.path.expanduser("~"), "QuickScan")
os.makedirs(SCAN_DIR, exist_ok=True)

def _force_remove_readonly(func, path, exc_info):
    """Снимает атрибут 'Только для чтения' при удалении вложенных файлов и папок."""
    try:
        os.chmod(path, stat.S_IWRITE | stat.S_IREAD)
        func(path)
    except Exception:
        pass

def cleanup_scan_dir():
    """Рекурсивно удаляет ВСЕ файлы и вложенные подпапки внутри ~/QuickScan."""
    if not os.path.exists(SCAN_DIR):
        os.makedirs(SCAN_DIR, exist_ok=True)
        return

    for _ in range(3):
        has_leftovers = False
        try:
            entries = os.listdir(SCAN_DIR)
        except Exception:
            break

        for entry in entries:
            full_path = os.path.join(SCAN_DIR, entry)
            try:
                if os.path.isdir(full_path) and not os.path.islink(full_path):
                    shutil.rmtree(full_path, onerror=_force_remove_readonly)
                else:
                    os.chmod(full_path, stat.S_IWRITE | stat.S_IREAD)
                    os.remove(full_path)
            except Exception:
                has_leftovers = True

        if not has_leftovers:
            break
        time.sleep(0.25)

class UfeiScanSafeWinApp:
    def __init__(self, root):
        cleanup_scan_dir()

        self.root = root
        self.root.title(f"{APP_NAME} — {APP_SITE}")
        self.root.geometry("465x605")
        self.root.resizable(False, False)
        self.counter = 1
        self.page_seq = 1
        self.pdf_pages = []
        self.devices_map = {}

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        self.label = tk.Label(root, text="Готов к сканированию", font=("Arial", 11, "bold"))
        self.label.pack(pady=8)

        dev_frame = tk.LabelFrame(root, text="Сканер / Драйвер (WIA и TWAIN)", padx=8, pady=5)
        dev_frame.pack(fill=tk.X, padx=15, pady=4)

        self.device_var = tk.StringVar()
        self.device_combo = ttk.Combobox(dev_frame, textvariable=self.device_var, state="readonly", width=48)
        self.device_combo.pack(side=tk.LEFT, padx=(0, 5))

        self.btn_refresh = tk.Button(dev_frame, text="↻", width=3, command=self.refresh_devices)
        self.btn_refresh.pack(side=tk.LEFT)

        settings_frame = tk.Frame(root)
        settings_frame.pack(pady=5)

        self.mode_var = tk.StringVar(value="Color")
        tk.Radiobutton(settings_frame, text="Цветной", variable=self.mode_var, value="Color").grid(row=0, column=0, padx=8)
        tk.Radiobutton(settings_frame, text="Ч/Б (Текст)", variable=self.mode_var, value="Gray").grid(row=0, column=1, padx=8)

        self.dpi_var = tk.StringVar(value="300")
        tk.Radiobutton(settings_frame, text="150 DPI", variable=self.dpi_var, value="150").grid(row=1, column=0, padx=8)
        tk.Radiobutton(settings_frame, text="300 DPI", variable=self.dpi_var, value="300").grid(row=1, column=1, padx=8)

        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=6)

        self.btn_jpg = tk.Button(
            btn_frame, text="Скан в JPEG", width=17, height=2,
            bg="#e1f5fe", command=self.scan_jpg
        )
        self.btn_jpg.grid(row=0, column=0, padx=6)

        self.btn_pdf_page = tk.Button(
            btn_frame, text="+ Страница PDF", width=17, height=2,
            bg="#fff9c4", command=self.add_pdf_page
        )
        self.btn_pdf_page.grid(row=0, column=1, padx=6)

        pdf_tools_frame = tk.Frame(root)
        pdf_tools_frame.pack(pady=4)

        tk.Button(
            pdf_tools_frame, text="📂 + Загрузить PDF", width=21,
            bg="#ede7f6", command=self.load_pdf_file
        ).grid(row=0, column=0, padx=4)

        tk.Button(
            pdf_tools_frame, text="🖼 PDF → в JPEG", width=21,
            bg="#fce4ec", command=self.convert_pdf_to_jpeg
        ).grid(row=0, column=1, padx=4)

        pdf_list_frame = tk.LabelFrame(root, text="Порядок страниц (двойной клик — просмотр)", padx=8, pady=5)
        pdf_list_frame.pack(fill=tk.X, padx=15, pady=4)

        self.pages_listbox = tk.Listbox(pdf_list_frame, height=7, width=35, selectmode=tk.SINGLE)
        self.pages_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))
        self.pages_listbox.bind("<Double-Button-1>", lambda e: self.preview_page())

        order_btn_frame = tk.Frame(pdf_list_frame)
        order_btn_frame.pack(side=tk.RIGHT, fill=tk.Y)

        tk.Button(order_btn_frame, text="👁 Просмотр", width=13, command=self.preview_page).pack(pady=1)
        tk.Button(order_btn_frame, text="↻ Поворот 90°", width=13, command=self.rotate_page).pack(pady=1)
        tk.Button(order_btn_frame, text="▲ Вверх", width=13, command=self.move_page_up).pack(pady=1)
        tk.Button(order_btn_frame, text="▼ Вниз", width=13, command=self.move_page_down).pack(pady=1)
        tk.Button(order_btn_frame, text="✕ Удалить", width=13, fg="red", command=self.remove_page).pack(pady=1)

        self.btn_save_pdf = tk.Button(
            root, text="Сохранить PDF (0 стр.)", width=44,
            bg="#c8e6c9", state=tk.DISABLED, command=self.save_pdf
        )
        self.btn_save_pdf.pack(pady=6)

        bottom_frame = tk.Frame(root)
        bottom_frame.pack(pady=4)

        tk.Button(bottom_frame, text="Открыть QuickScan", command=self.open_folder).grid(row=0, column=0, padx=4)
        tk.Button(bottom_frame, text="🗑 Очистить всё", command=self.manual_cleanup).grid(row=0, column=1, padx=4)
        tk.Button(bottom_frame, text="О программе", command=self.show_about).grid(row=0, column=2, padx=4)

        tk.Label(root, text=COPYRIGHT_OWNER, font=("Arial", 8), fg="gray").pack(side=tk.BOTTOM, pady=4)

        self.root.after(100, self.refresh_devices)
    def refresh_devices(self):
        self.label.config(text="Поиск драйверов WIA и TWAIN...", fg="blue")
        self.root.update()
        self.devices_map.clear()

        try:
            manager = win32com.client.Dispatch("WIA.DeviceManager")
            for info in manager.DeviceInfos:
                if info.Type == 1:
                    name = info.Properties("Name").Value
                    dev_id = info.DeviceID
                    display_name = f"[WIA] {name}"
                    if display_name in self.devices_map:
                        display_name = f"[WIA] {name} ({dev_id[-6:]})"
                    self.devices_map[display_name] = ("WIA", dev_id)
        except Exception:
            pass

        if HAS_TWAIN:
            sm = None
            try:
                sm = twain.SourceManager(self.root.winfo_id())
                for ds_name in sm.GetSourceList():
                    display_name = f"[TWAIN] {ds_name}"
                    if display_name not in self.devices_map:
                        self.devices_map[display_name] = ("TWAIN", ds_name)
            except Exception:
                pass
            finally:
                if sm:
                    try:
                        sm.destroy()
                    except Exception:
                        pass

        if self.devices_map:
            items = list(self.devices_map.keys())
            self.device_combo["values"] = items
            self.device_combo.current(0)
            self.label.config(text=f"Найдено драйверов: {len(items)}", fg="green")
        else:
            self.device_combo["values"] = ["Сканеры не найдены"]
            self.device_combo.current(0)
            self.label.config(text="Сканеры не обнаружены", fg="red")

    def show_about(self):
        messagebox.showinfo(
            "О программе",
            f"{APP_NAME} ({APP_SYS_NAME})\n"
            f"Версия: {APP_VERSION}\n"
            f"Официальный сайт: {APP_SITE}\n"
            f"Рабочий каталог: {SCAN_DIR}\n\n"
            f"Правообладатель:\nОвчинников В.Е.\n{COPYRIGHT_OWNER}"
        )

    def _update_pages_ui(self, select_idx=None):
        self.pages_listbox.delete(0, tk.END)
        for idx, page_item in enumerate(self.pdf_pages, start=1):
            angle = page_item.get("angle", 0)
            suffix = f" [↻ {angle}°]" if angle else ""
            self.pages_listbox.insert(tk.END, f"{idx}. {page_item['title']}{suffix}")

        count = len(self.pdf_pages)
        if count > 0:
            self.btn_save_pdf.config(text=f"Сохранить PDF ({count} стр.)", state=tk.NORMAL)
            if select_idx is not None and 0 <= select_idx < count:
                self.pages_listbox.selection_set(select_idx)
                self.pages_listbox.see(select_idx)
        else:
            self.btn_save_pdf.config(text="Сохранить PDF (0 стр.)", state=tk.DISABLED)

    def convert_pdf_to_jpeg(self):
        file_path = filedialog.askopenfilename(
            title="Выберите PDF для преобразования в JPEG",
            filetypes=[("PDF документы", "*.pdf"), ("Все файлы", "*.*")]
        )
        if not file_path:
            return

        if not HAS_PDFIUM:
            messagebox.showerror("Ошибка", "Модуль рендеринга PDF (pypdfium2) не встроен в сборку.")
            return

        self.label.config(text="Преобразование PDF в JPEG...", fg="blue")
        self.root.update()

        try:
            pdf = pdfium.PdfDocument(os.path.normpath(file_path))
            saved_count = 0

            for page in pdf:
                bitmap = page.render(scale=2.0)
                pil_image = bitmap.to_pil().convert("RGB")
                out_jpg = os.path.join(SCAN_DIR, f"{self.counter}.jpg")
                pil_image.save(out_jpg, "JPEG", quality=92)
                pil_image.close()
                bitmap.close()
                page.close()
                self.counter += 1
                saved_count += 1

            pdf.close()
            self.label.config(text=f"PDF → JPEG: сохранено {saved_count} файл(ов)", fg="green")
        except Exception as e:
            self.label.config(text="Ошибка конвертации!", fg="red")
            messagebox.showerror("Ошибка PDF → JPEG", f"Не удалось преобразовать PDF в JPEG:\n{e}")

    def rotate_page(self):
        sel = self.pages_listbox.curselection()
        if not sel:
            messagebox.showinfo("Поворот страницы", "Выберите страницу в списке для поворота.")
            return
        idx = sel[0]
        try:
            reader = PdfReader(io.BytesIO(self.pdf_pages[idx]["pdf_bytes"]))
            page = reader.pages[0]
            if hasattr(page, "rotate"):
                page.rotate(90)
            else:
                page.rotateClockwise(90)

            writer = PdfWriter()
            writer.add_page(page)
            buf = io.BytesIO()
            writer.write(buf)

            self.pdf_pages[idx]["pdf_bytes"] = buf.getvalue()
            new_angle = (self.pdf_pages[idx].get("angle", 0) + 90) % 360
            self.pdf_pages[idx]["angle"] = new_angle

            self._update_pages_ui(select_idx=idx)
            self.label.config(text=f"Страница {idx + 1} повёрнута ({new_angle}°)", fg="blue")
        except Exception as e:
            messagebox.showerror("Ошибка поворота", f"Не удалось повернуть страницу:\n{e}")

    def preview_page(self):
        sel = self.pages_listbox.curselection()
        if not sel:
            messagebox.showinfo("Предпросмотр", "Выберите страницу в списке для просмотра.")
            return
        idx = sel[0]
        try:
            preview_path = os.path.join(tempfile.gettempdir(), "ufei_scansafe_preview.pdf")
            with open(preview_path, "wb") as f:
                f.write(self.pdf_pages[idx]["pdf_bytes"])
            os.startfile(preview_path)
        except Exception as e:
            messagebox.showerror("Ошибка предпросмотра", f"Не удалось открыть страницу:\n{e}")

    def move_page_up(self):
        sel = self.pages_listbox.curselection()
        if not sel or sel[0] == 0:
            return
        idx = sel[0]
        self.pdf_pages[idx - 1], self.pdf_pages[idx] = self.pdf_pages[idx], self.pdf_pages[idx - 1]
        self._update_pages_ui(select_idx=idx - 1)

    def move_page_down(self):
        sel = self.pages_listbox.curselection()
        if not sel or sel[0] >= len(self.pdf_pages) - 1:
            return
        idx = sel[0]
        self.pdf_pages[idx + 1], self.pdf_pages[idx] = self.pdf_pages[idx], self.pdf_pages[idx + 1]
        self._update_pages_ui(select_idx=idx + 1)

    def remove_page(self):
        sel = self.pages_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        del self.pdf_pages[idx]
        new_idx = min(idx, len(self.pdf_pages) - 1)
        self._update_pages_ui(select_idx=new_idx)
        self.label.config(text="Страница удалена из буфера", fg="darkorange")

    def load_pdf_file(self):
        file_path = filedialog.askopenfilename(
            title="Выберите PDF-файл для загрузки страниц",
            filetypes=[("PDF документы", "*.pdf"), ("Все файлы", "*.*")]
        )
        if not file_path:
            return
        try:
            reader = PdfReader(file_path)
            short_name = os.path.basename(file_path)
            if len(short_name) > 18:
                short_name = short_name[:15] + "..."

            added = 0
            for i, page in enumerate(reader.pages, start=1):
                writer = PdfWriter()
                writer.add_page(page)
                buf = io.BytesIO()
                writer.write(buf)
                self.pdf_pages.append({
                    "title": f"[{short_name}] стр. {i}",
                    "pdf_bytes": buf.getvalue(),
                    "angle": 0
                })
                added += 1

            self._update_pages_ui(select_idx=len(self.pdf_pages) - 1)
            self.label.config(text=f"Загружено страниц из PDF: {added}", fg="green")
        except Exception as e:
            messagebox.showerror("Ошибка чтения PDF", f"Не удалось загрузить файл:\n{e}")
    def _capture_wia(self, dev_id, dpi, is_color, temp_bmp):
        intent = 1 if is_color else 2
        manager = win32com.client.Dispatch("WIA.DeviceManager")
        device = None
        for info in manager.DeviceInfos:
            if info.DeviceID == dev_id:
                device = info.Connect()
                break

        if not device:
            raise RuntimeError("Выбранный WIA-сканер недоступен или отключен.")

        item = device.Items[1]
        try:
            item.Properties("Current Intent").Value = intent
            item.Properties("Horizontal Resolution").Value = dpi
            item.Properties("Vertical Resolution").Value = dpi
        except Exception:
            pass

        image_file = item.Transfer("{B96B3CAB-0728-11D3-9D7B-0000F81EF32E}")
        image_file.SaveFile(temp_bmp)

    def _capture_twain(self, ds_name, dpi, is_color, temp_bmp):
        if not HAS_TWAIN:
            raise RuntimeError("Модуль TWAIN не встроен в сборку.")

        sm = twain.SourceManager(self.root.winfo_id())
        ss = None
        try:
            ss = sm.OpenSource(ds_name)
            if not ss:
                raise RuntimeError(f"Не удалось открыть TWAIN-драйвер: {ds_name}")

            try:
                ss.SetCapability(twain.ICAP_XRESOLUTION, twain.TWTY_FIX32, float(dpi))
                ss.SetCapability(twain.ICAP_YRESOLUTION, twain.TWTY_FIX32, float(dpi))
                pixel_type = 2 if is_color else 1
                ss.SetCapability(twain.ICAP_PIXELTYPE, twain.TWTY_UINT16, pixel_type)
            except Exception:
                pass

            ss.RequestAcquire(0, 0)
            info = ss.GetImageInfo()
            if info:
                handle, _ = ss.XferImageNatively()
                twain.DIBToBMFile(handle, temp_bmp)
                twain.GlobalFree(handle)
            else:
                raise RuntimeError("Сканер не передал изображение.")
        finally:
            if ss:
                try:
                    ss.destroy()
                except Exception:
                    pass
            try:
                sm.destroy()
            except Exception:
                pass

    def _capture_image(self):
        selected = self.device_var.get()
        target = self.devices_map.get(selected)
        if not target:
            raise RuntimeError("Не выбран сканер. Нажмите «↻» для обновления списка.")

        driver_type, target_id = target
        self.label.config(text="Идет сканирование...", fg="blue")
        self.root.update()

        temp_bmp = os.path.join(SCAN_DIR, "temp_raw.bmp")
        if os.path.exists(temp_bmp):
            os.remove(temp_bmp)

        dpi = int(self.dpi_var.get())
        is_color = self.mode_var.get() == "Color"

        if driver_type == "WIA":
            self._capture_wia(target_id, dpi, is_color, temp_bmp)
        else:
            self._capture_twain(target_id, dpi, is_color, temp_bmp)

        if not os.path.exists(temp_bmp):
            raise RuntimeError("Файл изображения не был сформирован драйвером.")

        img = Image.open(temp_bmp).convert("RGB")
        img.load()
        os.remove(temp_bmp)
        return img

    def scan_jpg(self):
        try:
            img = self._capture_image()
            out_file = os.path.join(SCAN_DIR, f"{self.counter}.jpg")
            img.save(out_file, "JPEG", quality=90)
            img.close()
            self.label.config(text=f"Сохранено: {self.counter}.jpg", fg="green")
            self.counter += 1
        except Exception as e:
            self._handle_error(e)

    def add_pdf_page(self):
        try:
            img = self._capture_image()
            dpi = float(self.dpi_var.get())
            mode_label = "Цвет" if self.mode_var.get() == "Color" else "Ч/Б"
            title = f"Скан #{self.page_seq} ({self.dpi_var.get()} DPI, {mode_label})"
            self.page_seq += 1

            buf = io.BytesIO()
            img.save(buf, "PDF", resolution=dpi)
            img.close()

            self.pdf_pages.append({"title": title, "pdf_bytes": buf.getvalue(), "angle": 0})
            self._update_pages_ui(select_idx=len(self.pdf_pages) - 1)
            self.label.config(text=f"Добавлено в PDF: {title}", fg="darkorange")
        except Exception as e:
            self._handle_error(e)

    def save_pdf(self):
        if not self.pdf_pages:
            return
        try:
            out_file = os.path.join(SCAN_DIR, f"{self.counter}.pdf")
            writer = PdfWriter()
            for item in self.pdf_pages:
                reader = PdfReader(io.BytesIO(item["pdf_bytes"]))
                writer.add_page(reader.pages[0])

            with open(out_file, "wb") as f:
                writer.write(f)

            self.label.config(text=f"PDF сохранен: {self.counter}.pdf", fg="green")
            self.counter += 1
            self.pdf_pages.clear()
            self.page_seq = 1
            self._update_pages_ui()
        except Exception as e:
            self._handle_error(e)

    def _handle_error(self, e):
        self.label.config(text="Ошибка!", fg="red")
        messagebox.showerror("Ошибка сканера", f"Не удалось выполнить операцию:\n{e}")

    def open_folder(self):
        os.makedirs(SCAN_DIR, exist_ok=True)
        subprocess.Popen(["explorer", os.path.normpath(SCAN_DIR)])

    def manual_cleanup(self):
        cleanup_scan_dir()
        self.counter = 1
        self.label.config(text="Папка QuickScan полностью очищена", fg="green")

    def on_close(self):
        cleanup_scan_dir()
        target_dir = os.path.normpath(SCAN_DIR)
        cmd = (
            f'ping 127.0.0.1 -n 3 > nul & '
            f'rmdir /s /q "{target_dir}" > nul 2>&1 & '
            f'mkdir "{target_dir}" > nul 2>&1'
        )
        subprocess.Popen(cmd, shell=True)
        self.root.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = UfeiScanSafeWinApp(root)
    root.mainloop()
