#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Точка входа для готовых сборок (exe / Linux-бинарник из GitHub Releases).

Режимы запуска:
  1. Двойной клик (без аргументов)      → открывается графическое окно.
  2. С путём к файлу или папке          → открывается окно и сразу идёт проверка:
         pptx-checker-windows.exe презентация.pptx
  3. Консольные флаги (--cli / --fix / --test / --help) → работа в терминале без окна:
         ./pptx-checker-linux --cli презентация.pptx
         ./pptx-checker-linux презентация.pptx --fix

Сборка (выполняется в GitHub Actions, с явным включением app_ui и tkinter):
    pyinstaller --onefile --windowed --hidden-import app_ui --name pptx-checker launcher.py
"""

import sys

import check_presentation

CLI_FLAGS = {"--cli", "--fix", "--test", "-h", "--help"}


def main() -> int:
    args = sys.argv[1:]
    if any(arg in CLI_FLAGS for arg in args):
        filtered = [a for a in args if a != "--cli"]
        return check_presentation.main(filtered)

    initial = args[0] if args else None
    try:
        import app_ui
        return app_ui.run_app(initial_path=initial)
    except Exception:
        # Если на Linux нет графического дисплея (SSH / консоль) — переключаемся в CLI
        if initial:
            return check_presentation.main(args)
        print("Графическая среда недоступна. Используйте: pptx-checker --cli файл.pptx")
        return 2


if __name__ == "__main__":
    sys.exit(main())
