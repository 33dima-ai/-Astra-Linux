name: Build UFEI-ScanSafe Windows EXE

on:
  push:
    branches: [ main, master ]
    tags: [ 'v*' ]
  workflow_dispatch:

permissions:
  contents: write

jobs:
  build-exe:
    runs-on: windows-latest
    steps:
      - name: Получение кода из репозитория
        uses: actions/checkout@v4

      - name: Настройка Python 3.9 x86
        uses: actions/setup-python@v5
        with:
          python-version: '3.9.13'
          architecture: 'x86'

      - name: Установка зависимостей и PyInstaller
        run: |
          python -m pip install --upgrade pip
          pip install pillow==10.4.0 pywin32==306 pytwain==2.3.0 pypdf==4.3.1 pypdfium2==4.30.0 pyinstaller==6.10.0

      - name: Генерация файла метаданных авторских прав
        shell: pwsh
        run: |
          $versionInfo = @"
          VSVersionInfo(
            ffi=FixedFileInfo(
              filevers=(1, 8, 0, 0),
              prodvers=(1, 8, 0, 0),
              mask=0x3f,
              flags=0x0,
              OS=0x40004,
              fileType=0x1,
              subtype=0x0,
              date=(0, 0)
            ),
            kids=[
              StringFileInfo([
                StringTable(
                  '041904B0',
                  [
                    StringStruct('CompanyName', 'Овчинников В.Е. (https://ufei.ru)'),
                    StringStruct('FileDescription', 'УФЕИ.Скан-Сейф (UFEI-ScanSafe)'),
                    StringStruct('FileVersion', '1.8.0.0'),
                    StringStruct('InternalName', 'UFEI-ScanSafe'),
                    StringStruct('LegalCopyright', '© 2027 Овчинников В.Е. (https://ufei.ru). Все права защищены.'),
                    StringStruct('OriginalFilename', 'UFEI-ScanSafe.exe'),
                    StringStruct('ProductName', 'УФЕИ.Скан-Сейф'),
                    StringStruct('ProductVersion', '1.8.0')
                  ]
                )
              ]),
              VarFileInfo([VarStruct('Translation', [1049, 1200])])
            ]
          )
          "@
          Set-Content -Path "version_info.txt" -Value $versionInfo -Encoding UTF8
      - name: Сборка автономного EXE-файла
        run: |
          pyinstaller --noconsole --onefile --version-file version_info.txt --name "UFEI-ScanSafe" quick_scan_win.py

      - name: Загрузка EXE в артефакты сборки
        uses: actions/upload-artifact@v4
        with:
          name: ufei-scansafe-windows-exe
          path: dist/UFEI-ScanSafe.exe

      - name: Публикация в GitHub Releases
        if: startsWith(github.ref, 'refs/tags/')
        uses: softprops/action-gh-release@v3
        with:
          files: dist/UFEI-ScanSafe.exe
