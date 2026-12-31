import io
import os
import re
import sys
import glob
import subprocess
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from PIL import Image

try:
    from pypdf import PdfReader, PdfWriter
except ImportError:
    from PyPDF2 import PdfReader, PdfWriter

APP_NAME = "Быстрый сканер"
APP_VERSION = "1.4.0"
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
        self.root.geometry("430x530")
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
        self.device_combo = ttk.Combobox(dev_frame, textvariable=self.device_var, state="readonly", width=42)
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
            btn_frame, text="Скан в JPEG", width=16, height=2,
            bg="#e1f5fe", command=self.scan_jpg
        )
        self.btn_jpg.grid(row=0, column=0, padx=6)

        self.btn_pdf_page = tk.Button(
            btn_frame, text="+ Страница PDF", width=16, height=2,
            bg="#fff9c4", command=self.add_pdf_page
        )
        self.btn_pdf_page.grid(row=0, column=1, padx=6)

        self.btn_load_pdf = tk.Button(
            root, text="📂 + Загрузить страницы из PDF-файла", width=38,
            bg="#ede7f6", command=self.load_pdf_file
        )
        self.btn_load_pdf.pack(pady=4)

        pdf_list_frame = tk.LabelFrame(root, text="Порядок страниц в будущем PDF", padx=8, pady=5)
        pdf_list_frame.pack(fill=tk.X, padx=15, pady=4)

        self.pages_listbox = tk.Listbox(pdf_list_frame, height=6, width=34, selectmode=tk.SINGLE)
        self.pages_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))

        order_btn_frame = tk.Frame(pdf_list_frame)
        order_btn_frame.pack(side=tk.RIGHT, fill=tk.Y)

        tk.Button(order_btn_frame, text="▲ Вверх", width=11, command=self.move_page_up).pack(pady=2)
        tk.Button(order_btn_frame, text="▼ Вниз", width=11, command=self.move_page_down).pack(pady=2)
        tk.Button(order_btn_frame, text="✕ Удалить", width=11, fg="red", command=self.remove_page).pack(pady=2)

        self.btn_save_pdf = tk.Button(
            root, text="Сохранить PDF (0 стр.)", width=38,
            bg="#c8e6c9", state=tk.DISABLED, command=self.save_pdf
        )
        self.btn_save_pdf.pack(pady=6)

        bottom_frame = tk.Frame(root)
        bottom_frame.pack(pady=4)

        tk.Button(bottom_frame, text="Открыть папку со сканами", command=self.open_folder).grid(row=0, column=0, padx=5)
        tk.Button(bottom_frame, text="О программе", command=self.show_about).grid(row=0, column=1, padx=5)

        tk.Label(root, text=COPYRIGHT_OWNER, font=("Arial", 8), fg="gray").pack(side=tk.BOTTOM, pady=4)

        self.root.after(100, self.refresh_devices)
name: Build DEB for Astra Linux

on:
  push:
    branches: [ main, master ]
    tags: [ 'v*' ]
  workflow_dispatch:

permissions:
  contents: write

jobs:
  build-deb:
    runs-on: ubuntu-latest
    steps:
      - name: Получение кода из репозитория
        uses: actions/checkout@v4

      - name: Сборка .deb-пакета для Astra Linux
        run: |
          VERSION="1.4.0"
          PKG_DIR="quick-scan_${VERSION}_all"

          mkdir -p "${PKG_DIR}/DEBIAN"
          mkdir -p "${PKG_DIR}/usr/bin"
          mkdir -p "${PKG_DIR}/usr/share/applications"

          # Формируем исполняемый файл
          echo "#!/usr/bin/env python3" > "${PKG_DIR}/usr/bin/quick-scan"
          cat quick_scan.py >> "${PKG_DIR}/usr/bin/quick-scan"
          chmod 755 "${PKG_DIR}/usr/bin/quick-scan"

          # Создаем ярлык для рабочего стола Fly в Astra Linux
          cat << 'EOF' > "${PKG_DIR}/usr/share/applications/quick-scan.desktop"
          [Desktop Entry]
          Name=Быстрый сканер
          Name[ru]=Быстрый сканер
          Comment=Сканирование в PDF и JPEG с автоочисткой
          Exec=/usr/bin/quick-scan
          Icon=scanner
          Terminal=false
          Type=Application
          Categories=Graphics;Scanning;
          EOF

          # Генерируем манифест DEBIAN/control (совместимо с Astra Linux 1.7 и 1.8)
          cat << 'EOF' > "${PKG_DIR}/DEBIAN/control"
          Package: quick-scan
          Version: 1.4.0
          Section: graphics
          Priority: optional
          Architecture: all
          Depends: python3 (>= 3.7), python3-tk, python3-pil, python3-pypdf | python3-pypdf2, sane-utils, xdg-utils
          Maintainer: Ovchinnikov V.E. <email@example.com>
          Description: Утилита для быстрого сканирования с автоочисткой
           Программа для быстрого сканирования документов в JPEG и многостраничный PDF
           с поддержкой загрузки PDF, сортировки страниц и удалением всех временных
           сканов при закрытии окна приложения.
          EOF
          echo "" >> "${PKG_DIR}/DEBIAN/control"

          # Собираем .deb с классическим сжатием xz (совместимо со старым dpkg в Astra 1.7)
          dpkg-deb -Zxz --build --root-owner-group "${PKG_DIR}"

      - name: Загрузка .deb в артефакты сборки
        uses: actions/upload-artifact@v4
        with:
          name: quick-scan-astra-deb
          path: "*.deb"

      - name: Публикация в GitHub Releases
        if: startsWith(github.ref, 'refs/tags/')
        uses: softprops/action-gh-release@v3
        with:
          files: "*.deb"
