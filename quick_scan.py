import os
import re
import sys
import glob
import subprocess
import tkinter as tk
from tkinter import ttk, messagebox
from PIL import Image

APP_NAME = "Быстрый сканер"
APP_VERSION = "1.1.0"
COPYRIGHT_OWNER = "© 2026 Овчинников В.Е. Все права защищены."

if len(sys.argv) > 1 and sys.argv[1] in ("--version", "-v"):
    print(f"{APP_NAME} (quick-scan) версия {APP_VERSION}\n{COPYRIGHT_OWNER}")
    sys.exit(0)

SCAN_DIR = os.path.expanduser("~/Временные_сканы")
os.makedirs(SCAN_DIR, exist_ok=True)


class QuickScannerApp:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_NAME)
        self.root.geometry("400x360")
        self.root.resizable(False, False)
        self.counter = 1
        self.pdf_pages = []
        self.devices_map = {}  # Отображаемое имя -> системный ID драйвера SANE

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        # Статус
        self.label = tk.Label(root, text="Готов к сканированию", font=("Arial", 11, "bold"))
        self.label.pack(pady=8)

        # Блок выбора сканера / драйвера
        dev_frame = tk.LabelFrame(root, text="Сканер / Драйвер (SANE)", padx=8, pady=5)
        dev_frame.pack(fill=tk.X, padx=15, pady=4)

        self.device_var = tk.StringVar()
        self.device_combo = ttk.Combobox(dev_frame, textvariable=self.device_var, state="readonly", width=38)
        self.device_combo.pack(side=tk.LEFT, padx=(0, 5))

        self.btn_refresh = tk.Button(dev_frame, text="↻", width=3, command=self.refresh_devices)
        self.btn_refresh.pack(side=tk.LEFT)

        # Настройки (Режим и DPI)
        settings_frame = tk.Frame(root)
        settings_frame.pack(pady=6)

        self.mode_var = tk.StringVar(value="Color")
        tk.Radiobutton(settings_frame, text="Цветной", variable=self.mode_var, value="Color").grid(row=0, column=0, padx=8)
        tk.Radiobutton(settings_frame, text="Ч/Б (Текст)", variable=self.mode_var, value="Gray").grid(row=0, column=1, padx=8)

        self.dpi_var = tk.StringVar(value="300")
        tk.Radiobutton(settings_frame, text="150 DPI", variable=self.dpi_var, value="150").grid(row=1, column=0, padx=8)
        tk.Radiobutton(settings_frame, text="300 DPI", variable=self.dpi_var, value="300").grid(row=1, column=1, padx=8)

        # Основные кнопки сканирования
        btn_frame = tk.Frame(root)
        btn_frame.pack(pady=8)

        self.btn_jpg = tk.Button(
            btn_frame, text="Скан в JPEG", width=15, height=2,
            bg="#e1f5fe", command=self.scan_jpg
        )
        self.btn_jpg.grid(row=0, column=0, padx=6)

        self.btn_pdf_page = tk.Button(
            btn_frame, text="+ Страница PDF", width=15, height=2,
            bg="#fff9c4", command=self.add_pdf_page
        )
        self.btn_pdf_page.grid(row=0, column=1, padx=6)

        # Кнопка сохранения многостраничного PDF
        self.btn_save_pdf = tk.Button(
            root, text="Сохранить PDF (0 стр.)", width=33,
            bg="#c8e6c9", state=tk.DISABLED, command=self.save_pdf
        )
        self.btn_save_pdf.pack(pady=4)

        # Нижняя панель кнопок
        bottom_frame = tk.Frame(root)
        bottom_frame.pack(pady=5)

        tk.Button(bottom_frame, text="Открыть папку со сканами", command=self.open_folder).grid(row=0, column=0, padx=5)
        tk.Button(bottom_frame, text="О программе", command=self.show_about).grid(row=0, column=1, padx=5)

        tk.Label(root, text=COPYRIGHT_OWNER, font=("Arial", 8), fg="gray").pack(side=tk.BOTTOM, pady=4)

        # Поиск сканеров при запуске
        self.root.after(100, self.refresh_devices)

    def refresh_devices(self):
        self.label.config(text="Поиск сканеров...", fg="blue")
        self.root.update()
        self.devices_map.clear()

        try:
            res = subprocess.run(["scanimage", "-L"], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
            # Пример вывода: device `epson2:libusb:001:004' is a Epson Perfection flatbed scanner
            pattern = re.compile(r"device `([^']+)' is a (.+)")
            for line in res.stdout.splitlines():
                match = pattern.search(line)
                if match:
                    dev_id, dev_desc = match.group(1), match.group(2)
                    backend = dev_id.split(":")[0]
                    display_name = f"[{backend}] {dev_desc}"
                    # На случай двух одинаковых устройств с разными драйверами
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
        except Exception as e:
            self.device_combo["values"] = ["Ошибка SANE"]
            self.device_combo.current(0)
            self.label.config(text="Ошибка поиска SANE", fg="red")

    def show_about(self):
        messagebox.showinfo(
            "О программе",
            f"{APP_NAME} (quick-scan)\nВерсия: {APP_VERSION}\n\n"
            f"Правообладатель:\nОвчинников В.Е.\n{COPYRIGHT_OWNER}"
        )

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
        if os.path.exists(temp_pnm):
            os.remove(temp_pnm)
        return img

    def scan_jpg(self):
        try:
            img = self._capture_image()
            out_file = os.path.join(SCAN_DIR, f"{self.counter}.jpg")
            img.save(out_file, "JPEG", quality=90)
            self.label.config(text=f"Сохранено: {self.counter}.jpg", fg="green")
            self.counter += 1
        except Exception as e:
            self._handle_error(e)

    def add_pdf_page(self):
        try:
            img = self._capture_image()
            self.pdf_pages.append(img)
            count = len(self.pdf_pages)
            self.btn_save_pdf.config(text=f"Сохранить PDF ({count} стр.)", state=tk.NORMAL)
            self.label.config(text=f"Страница {count} добавлена в буфер", fg="darkorange")
        except Exception as e:
            self._handle_error(e)

    def save_pdf(self):
        if not self.pdf_pages:
            return
        try:
            out_file = os.path.join(SCAN_DIR, f"{self.counter}.pdf")
            dpi = float(self.dpi_var.get())
            self.pdf_pages[0].save(
                out_file, "PDF", resolution=dpi,
                save_all=True, append_images=self.pdf_pages[1:]
            )
            self.label.config(text=f"PDF сохранен: {self.counter}.pdf", fg="green")
            self.counter += 1
            self.pdf_pages.clear()
            self.btn_save_pdf.config(text="Сохранить PDF (0 стр.)", state=tk.DISABLED)
        except Exception as e:
            self._handle_error(e)

    def _handle_error(self, e):
        self.label.config(text="Ошибка!", fg="red")
        msg = e.stderr.decode("utf-8", errors="ignore") if hasattr(e, "stderr") and e.stderr else str(e)
        messagebox.showerror("Ошибка сканера", msg)

    def open_folder(self):
        subprocess.Popen(["xdg-open", SCAN_DIR])

    def on_close(self):
        for f in glob.glob(os.path.join(SCAN_DIR, "*")):
            try:
                os.remove(f)
            except Exception:
                pass
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = QuickScannerApp(root)
    root.mainloop()
