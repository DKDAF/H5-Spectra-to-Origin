# -*- coding: utf-8 -*-
"""H5 Spectra to Origin 2024.

Сохранена исходная схема COM-взаимодействия из первой рабочей программы:
Dispatch("Origin.ApplicationSI"), CreatePage, LT_execute и PutWorksheet
с отдельной передачей каждого одномерного столбца.
"""
from __future__ import annotations

import os
import re
import sys
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import h5py
import numpy as np

APP_TITLE = "H5 Spectra → Origin 2024"


def clean_name(s: str, maxlen: int = 24) -> str:
    s = re.sub(r"[^A-Za-z0-9_]+", "_", s).strip("_") or "H5"
    if not s[0].isalpha() and s[0] != "_":
        s = "F_" + s
    return s[:maxlen]


def clean_sheet_name(s: str, maxlen: int = 32) -> str:
    """Origin worksheet names: simple ASCII, unique, up to 32 chars."""
    s = re.sub(r"[^A-Za-z0-9_]+", "_", s).strip("_") or "H5"
    if not s[0].isalpha() and s[0] != "_":
        s = "F_" + s
    return s[:maxlen]


def read_h5(path: Path):
    # Пути к данным оставлены без изменений относительно исходной рабочей версии.
    with h5py.File(path, "r") as f:
        base_tey = "entry/tey_sample_data"
        base_tfy = "entry/tfy_sample_data"
        required = [
            f"{base_tey}/energy",
            f"{base_tey}/Current",
            f"{base_tfy}/energy",
            f"{base_tfy}/Total counts",
        ]
        missing = [k for k in required if k not in f]
        if missing:
            raise ValueError("Не найдены узлы: " + ", ".join(missing))

        ex = np.asarray(f[f"{base_tey}/energy"], dtype=float).reshape(-1)
        tey = np.asarray(f[f"{base_tey}/Current"], dtype=float).reshape(-1)
        fx = np.asarray(f[f"{base_tfy}/energy"], dtype=float).reshape(-1)
        tfy = np.asarray(f[f"{base_tfy}/Total counts"], dtype=float).reshape(-1)

        if not (len(ex) == len(tey) == len(fx) == len(tfy)):
            raise ValueError(
                "Размеры массивов не совпадают: "
                f"Energy TEY={len(ex)}, Current={len(tey)}, "
                f"Energy TFY={len(fx)}, Total counts={len(tfy)}"
            )
        if not np.allclose(ex, fx, rtol=1e-10, atol=1e-12, equal_nan=True):
            raise ValueError(
                "Energy в TEY и TFY различается. Файл пропущен, "
                "чтобы не смешивать разные X."
            )
        if len(ex) == 0:
            raise ValueError("Массивы данных пустые")
        return ex, tey, tfy


def make_origin_app():
    try:
        import win32com.client
        # Тот же ProgID, что и в исходной рабочей программе.
        return win32com.client.Dispatch("Origin.ApplicationSI")
    except Exception as e:
        raise RuntimeError(
            "Не удалось подключиться к Origin через COM. Убедитесь, что Origin 2024 "
            "установлен и зарегистрирован в Windows, а разрядность Python совпадает "
            "с разрядностью Origin. Подробности: " + str(e)
        )


def put_column(origin, book_name, values, col):
    # Исходный рабочий вызов: по одному вектору в указанный столбец.
    origin.PutWorksheet(book_name, [float(v) for v in values], 0, col)


def activate_sheet(origin, book_name: str, sheet_name: str):
    # Переключаем активный лист, но сохраняем исходный PutWorksheet(book_name,...).
    origin.LT_execute(f'win -a {book_name}; page.active$={sheet_name};')


def set_column_labels(origin, book_name, sheet_name):
    # Подписи и X/Y-типы задаются отдельно для каждого активного листа.
    try:
        activate_sheet(origin, book_name, sheet_name)
        labels = ["Energy (eV)", "TEY Current (A)", "TFY Total counts"]
        for i, label in enumerate(labels, start=1):
            safe = label.replace('"', "'")
            origin.LT_execute(f'col({i})[L]$="{safe}";')
        origin.LT_execute('wks.col1.type=4; wks.col2.type=1; wks.col3.type=1;')
    except Exception:
        # Не прерываем импорт из-за необязательной настройки подписей.
        pass


def create_sheet(origin, book_name: str, sheet_name: str, first: bool):
    safe = clean_sheet_name(sheet_name)
    origin.LT_execute(f'win -a {book_name};')
    if first:
        # Первый лист уже создан вместе с книгой — переименовываем его.
        origin.LT_execute(f'wks.name$="{safe}"; wks.ncols=3;')
    else:
        # Создаём новый лист строго с тремя колонками.
        origin.LT_execute(f'newsheet name:={safe} cols:=3;')
    activate_sheet(origin, book_name, safe)
    return safe


def write_file_to_active_sheet(origin, book_name: str, sheet_name: str,
                               energy, tey, tfy):
    # Важно: не меняем проверенную схему передачи — три отдельных PutWorksheet.
    activate_sheet(origin, book_name, sheet_name)
    put_column(origin, book_name, energy, 0)
    put_column(origin, book_name, tey, 1)
    put_column(origin, book_name, tfy, 2)
    set_column_labels(origin, book_name, sheet_name)


def transfer_many_sheets(origin, files_data, book_title):
    """Режим 1: одна книга, каждый H5 в отдельном листе, A/B/C."""
    book_name = origin.CreatePage(2, clean_name(book_title), "origin")
    used = set()
    imported = 0

    for idx, (path, energy, tey, tfy) in enumerate(files_data):
        base = clean_sheet_name(path.stem)
        sheet = base
        n = 2
        while sheet.lower() in used:
            suffix = f"_{n}"
            sheet = base[:32 - len(suffix)] + suffix
            n += 1
        used.add(sheet.lower())

        create_sheet(origin, book_name, sheet, first=(idx == 0))
        write_file_to_active_sheet(origin, book_name, sheet, energy, tey, tfy)
        imported += 1

    return book_name, imported


def save_workbook_window(origin, book_name: str, output_file: Path):
    """Сохранить отдельную книгу как самостоятельный файл Origin Workbook."""
    # Сначала пишем во временный файл: существующий результат не будет потерян,
    # если Origin не сможет сохранить новый файл.
    temp_file = output_file.with_name(output_file.stem + ".__tmp__" + output_file.suffix)
    if temp_file.exists():
        temp_file.unlink()

    origin.LT_execute(f'win -a {book_name}; save -i "{temp_file}";')

    if not temp_file.exists():
        # Некоторые установки Origin могут убрать Unicode-суффикс формата.
        alternate = temp_file.with_suffix(".ogw")
        if alternate.exists():
            temp_file = alternate
        else:
            raise RuntimeError(
                "Origin не создал файл после команды сохранения. "
                f"Ожидался файл: {temp_file}"
            )

    os.replace(temp_file, output_file)


def transfer_separate_files(origin, files_data, output_folder: Path, log):
    """Режим 2: отдельная книга на каждый H5 и сохранение каждой в выбранную папку."""
    imported = 0
    errors = []

    for path, energy, tey, tfy in files_data:
        book_name = None
        try:
            # Каждый H5 получает новую книгу Origin; в ней только один лист и 3 столбца.
            book_name = origin.CreatePage(2, clean_name(path.stem), "origin")
            sheet_name = "Sheet1"
            write_file_to_active_sheet(origin, book_name, sheet_name, energy, tey, tfy)

            # Имя выходного файла совпадает с исходным именем H5.
            output_file = output_folder / (path.stem + ".ogwu")
            save_workbook_window(origin, book_name, output_file)
            imported += 1
            log(f"СОХРАНЕНО: {output_file}")
        except Exception as e:
            errors.append(f"{path.name}: {e}")
            log(f"ОШИБКА {path.name}: {e}")

    return imported, errors


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("800x610")
        self.minsize(740, 560)
        self.folder = tk.StringVar()
        self.output_folder = tk.StringVar()
        self.mode = tk.StringVar(value="one")
        self.status = tk.StringVar(value="Выберите папку с H5-файлами.")
        self._build()

    def _build(self):
        root = ttk.Frame(self, padding=18)
        root.pack(fill="both", expand=True)

        ttk.Label(root, text=APP_TITLE, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(
            root,
            text="Импорт TEY / TFY без автоматического построения графиков",
            foreground="#555",
        ).pack(anchor="w", pady=(2, 14))

        ttk.Label(root, text="Папка с файлами .h5 / .hdf5:").pack(anchor="w")
        line = ttk.Frame(root)
        line.pack(fill="x", pady=(5, 12))
        ttk.Entry(line, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Обзор…", command=self.choose_folder).pack(side="left", padx=(8, 0))

        ttk.Label(root, text="Размещение данных в Origin:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Radiobutton(
            root,
            text="Одна книга Origin: каждый H5 на новом Sheet, ровно 3 столбца (A/B/C)",
            variable=self.mode,
            value="one",
        ).pack(anchor="w", pady=4)
        ttk.Radiobutton(
            root,
            text="Отдельная книга Origin для каждого H5 и сохранение в выбранную папку",
            variable=self.mode,
            value="separate",
        ).pack(anchor="w", pady=4)

        ttk.Label(root, text="Папка для сохранения отдельных книг (.ogwu):").pack(anchor="w", pady=(10, 0))
        out_line = ttk.Frame(root)
        out_line.pack(fill="x", pady=(5, 12))
        ttk.Entry(out_line, textvariable=self.output_folder).pack(side="left", fill="x", expand=True)
        ttk.Button(out_line, text="Обзор…", command=self.choose_output_folder).pack(side="left", padx=(8, 0))

        ttk.Separator(root).pack(fill="x", pady=8)
        ttk.Label(root, text="Структура каждого листа:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(
            root,
            text="A — Energy (X)\nB — TEY Current (Y)\nC — TFY Total counts (Y)\n"
                 "Графики автоматически не создаются.",
            justify="left",
        ).pack(anchor="w", pady=(5, 12))

        self.run_btn = ttk.Button(root, text="Импортировать в Origin 2024", command=self.run)
        self.run_btn.pack(anchor="w", ipadx=12, ipady=5)

        self.log = tk.Text(root, height=12, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, pady=(14, 8))
        ttk.Label(root, textvariable=self.status, foreground="#444").pack(anchor="w")

    def choose_folder(self):
        p = filedialog.askdirectory(title="Выберите папку с H5-файлами")
        if p:
            self.folder.set(p)

    def choose_output_folder(self):
        p = filedialog.askdirectory(title="Выберите папку для сохранения Origin-книг")
        if p:
            self.output_folder.set(p)

    def write_log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.update_idletasks()

    def run(self):
        folder = Path(self.folder.get().strip().strip('"'))
        if not folder.is_dir():
            messagebox.showwarning(APP_TITLE, "Сначала выберите существующую папку с H5-файлами.")
            return

        output_folder = None
        if self.mode.get() == "separate":
            output_folder = Path(self.output_folder.get().strip().strip('"'))
            if not output_folder.is_dir():
                messagebox.showwarning(
                    APP_TITLE,
                    "Для второго режима выберите существующую папку для сохранения файлов Origin.",
                )
                return

        files = sorted([*folder.glob("*.h5"), *folder.glob("*.hdf5")])
        files = list(dict.fromkeys(files))
        if not files:
            messagebox.showinfo(APP_TITLE, "В выбранной папке не найдены файлы .h5 или .hdf5.")
            return

        self.run_btn.configure(state="disabled")
        self.status.set("Чтение H5-файлов…")
        self.write_log(f"Найдено файлов: {len(files)}")

        good = []
        for p in files:
            try:
                x, y1, y2 = read_h5(p)
                good.append((p, x, y1, y2))
                self.write_log(f"OK  {p.name}: {len(x)} точек")
            except Exception as e:
                self.write_log(f"ПРОПУСК  {p.name}: {e}")

        if not good:
            self.run_btn.configure(state="normal")
            self.status.set("Нет файлов, пригодных для импорта.")
            messagebox.showerror(APP_TITLE, "Не удалось прочитать ни одного подходящего H5. Подробности в журнале.")
            return

        try:
            origin = make_origin_app()
            try:
                origin.Visible = 1
            except Exception:
                pass
            try:
                origin.NewProject()
            except Exception:
                pass

            if self.mode.get() == "one":
                self.status.set("Передача данных в одну книгу Origin…")
                book, imported = transfer_many_sheets(origin, good, "H5_Spectra_All")
                self.write_log(f"Создана книга Origin: {book}")
                self.status.set(f"Готово. Создано листов: {imported}")
                messagebox.showinfo(
                    APP_TITLE,
                    f"Импорт завершён. Файлов: {imported}\n"
                    "Каждый файл находится на отдельном Sheet с тремя колонками.\n"
                    "Графики не создавались.",
                )
            else:
                self.status.set("Создание и сохранение отдельных книг Origin…")
                imported, errors = transfer_separate_files(
                    origin, good, output_folder, self.write_log
                )
                self.status.set(f"Готово. Сохранено отдельных книг: {imported}")
                if errors:
                    self.write_log("Не удалось сохранить некоторые файлы:")
                    for err in errors:
                        self.write_log("  " + err)
                    messagebox.showwarning(
                        APP_TITLE,
                        f"Успешно сохранено: {imported} из {len(good)}.\n"
                        "Ошибки отдельных файлов смотри в журнале.",
                    )
                else:
                    messagebox.showinfo(
                        APP_TITLE,
                        f"Импорт завершён. Сохранено файлов: {imported}\n"
                        f"Папка: {output_folder}\nФормат: .ogwu",
                    )

        except Exception as e:
            self.status.set("Ошибка импорта в Origin.")
            self.write_log("ОШИБКА ORIGIN: " + str(e))
            self.write_log(traceback.format_exc())
            messagebox.showerror(APP_TITLE, str(e))
        finally:
            self.run_btn.configure(state="normal")


if __name__ == "__main__":
    try:
        App().mainloop()
    except Exception as exc:
        try:
            messagebox.showerror(APP_TITLE, str(exc))
        except Exception:
            print(exc, file=sys.stderr)
