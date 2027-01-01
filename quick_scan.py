import io
import os
import re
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

try:
    from pypdf import PdfReader, PdfWriter
except ImportError:
    from PyPDF2 import PdfReader, PdfWriter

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

SCAN_DIR = os.path.expanduser("~/QuickScan")
os.makedirs(SCAN_DIR, exist_ok=True)

def _force_remove_readonly(func, path, exc_info):
    try:
        os.chmod(path, stat.S_IWRITE | stat.S_IREAD | stat.S_IEXEC)
        func(path)
    except Exception:
        pass

def cleanup_scan_dir():
    """Рекурсивно удаляет ВСЕ файлы и вложенные подпапки внутри ~/QuickScan."""
    if not os.path.exists(SCAN_DIR):
        os.makedirs(SCAN_DIR, exist_ok=True)
        return

    for entry in os.listdir(SCAN_DIR):
        full_path = os.path.join(SCAN_DIR, entry)
        try:
            if os.path.isdir(full_path) and not os.path.islink(full_path):
                shutil.rmtree(full_path, onerror=_force_remove_readonly)
            else:
                os.chmod(full_path, stat.S_IWRITE | stat.S_IREAD)
                os.remove(full_path)
        except Exception:
            pass

class UfeiScanSafeApp:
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

        dev_frame = tk.LabelFrame(root, text="Сканер / Драйвер (SANE)", padx=8, pady=5)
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
        self.label.config(text="Поиск сканеров...", fg="blue")
        self.root.update()
        self.devices_map.clear()

        try:
            res = subprocess.run(["scanimage", "-L"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
            pattern = re.compile(r"device `([^']+)' is a (.+)")
            for line in res.stdout.splitlines():
                match = pattern.search(line)
                if match:
                    dev_id, dev_desc = match.group(1), match.group(2)
                    backend = dev_id.split(":")[0]
                    display_name = f"[{backend}] {dev_desc}"
                    if display_name in self.devices_map:
                        display_name = f"{display_name} ({dev_id})"
                    self.devices_map[display_name] = dev_id

            if self.devices_map:
                items = list(self.devices_map.keys())
                self.device_combo["values"] = items
                self.device_combo.current(0)
                self.label.config(text=f"Найдено устройств: {len(items)}", fg="green")
            else:
                self.device_combo["values"] = ["Сканеры не найдены"]
                self.device_combo.current(0)
                self.label.config(text="Сканеры не обнаружены", fg="red")
        except Exception:
            self.device_combo["values"] = ["Ошибка SANE"]
            self.device_combo.current(0)
            self.label.config(text="Ошибка поиска SANE", fg="red")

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

        self.label.config(text="Преобразование PDF в JPEG...", fg="blue")
        self.root.update()

        temp_out = tempfile.mkdtemp(prefix="ufei_pdf2jpg_")
        prefix = os.path.join(temp_out, "page")

        try:
            # 1. Если вшит pypdfium2 (автономный бинарник) — рендерим напрямую без внешних утилит
            if HAS_PDFIUM:
                pdf = pdfium.PdfDocument(file_path)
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
                return

            # 2. Резервный вариант через системную утилиту pdftoppm (для .deb-пакета)
            res = subprocess.run(
                ["pdftoppm", "-jpeg", "-jpegopt", "quality=92", "-r", "150", file_path, prefix],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True
            )
            if res.returncode != 0:
                raise RuntimeError(res.stderr.strip() or "Ошибка выполнения pdftoppm (проверьте пакет poppler-utils).")

            jpg_files = sorted(glob.glob(os.path.join(temp_out, "page-*.jpg")))
            if not jpg_files:
                raise RuntimeError("Не удалось извлечь страницы из PDF.")

            saved_count = 0
            for jpg in jpg_files:
                out_jpg = os.path.join(SCAN_DIR, f"{self.counter}.jpg")
                with open(jpg, "rb") as src, open(out_jpg, "wb") as dst:
                    dst.write(src.read())
                self.counter += 1
                saved_count += 1

            self.label.config(text=f"PDF → JPEG: сохранено {saved_count} файл(ов)", fg="green")
        except Exception as e:
            self.label.config(text="Ошибка конвертации!", fg="red")
            messagebox.showerror("Ошибка PDF → JPEG", f"Не удалось преобразовать PDF в JPEG:\n{e}")
        finally:
            shutil.rmtree(temp_out, ignore_errors=True)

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
            subprocess.Popen(["xdg-open", preview_path])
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
    def _capture_image(self):
        selected = self.device_var.get()
        dev_id = self.devices_map.get(selected)
        if not dev_id:
            raise RuntimeError("Не выбран рабочий сканер. Нажмите «↻» для поиска.")

        self.label.config(text="Идет сканирование...", fg="blue")
        self.root.update()

        temp_pnm = os.path.join(SCAN_DIR, "temp_raw.pnm")
        dpi = self.dpi_var.get()
        mode = self.mode_var.get()

        cmd = ["scanimage", "-d", dev_id, "--format=pnm", f"--resolution={dpi}", f"--mode={mode}"]
        with open(temp_pnm, "wb") as f:
            subprocess.run(cmd, stdout=f, stderr=subprocess.PIPE, check=True)

        img = Image.open(temp_pnm).convert("RGB")
        img.load()
        if os.path.exists(temp_pnm):
            os.remove(temp_pnm)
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
        msg = e.stderr.decode("utf-8", errors="ignore") if hasattr(e, "stderr") and e.stderr else str(e)
        messagebox.showerror("Ошибка сканера", msg)

    def open_folder(self):
        os.makedirs(SCAN_DIR, exist_ok=True)
        subprocess.Popen(["xdg-open", SCAN_DIR])

    def manual_cleanup(self):
        cleanup_scan_dir()
        self.counter = 1
        self.label.config(text="Папка QuickScan полностью очищена", fg="green")

    def on_close(self):
        cleanup_scan_dir()
        self.root.destroy()

if __name__ == "__main__":
    root = tk.Tk()
    app = UfeiScanSafeApp(root)
    root.mainloop()
