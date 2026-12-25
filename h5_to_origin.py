# -*- coding: utf-8 -*-
"""H5 Spectra -> Origin 2024.

Сохранён базовый способ первой версии: Dispatch("Origin.ApplicationSI"),
CreatePage, PutWorksheet. Для добавления/переименования листов используется
документированный COM-метод Execute (не LT_execute).
"""
from __future__ import annotations

import re
import sys
import traceback
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import h5py
import numpy as np

APP_TITLE = "H5 Spectra -> Origin 2024"


def clean_book_name(value: str, maxlen: int = 24) -> str:
    name = re.sub(r"[^A-Za-z0-9_]+", "_", value).strip("_") or "H5"
    if not name[0].isalpha() and name[0] != "_":
        name = "F_" + name
    return name[:maxlen]


def clean_sheet_name(value: str, maxlen: int = 31) -> str:
    # Preserve the source filename as closely as possible while removing
    # characters that cannot safely be used in a LabTalk command.
    name = re.sub(r'[\\/:*?"<>|;\[\]]+', "_", value).strip()
    name = name or "H5"
    return name[:maxlen]


def lt_quote(value: str) -> str:
    return value.replace("\\", "\\\\").replace('"', '\\"')


def _first_existing(h5file, candidates):
    for key in candidates:
        if key in h5file:
            return key
    raise ValueError("Не найден ни один из узлов: " + " / ".join(candidates))


def read_h5(path: Path):
    """Read both the original and the newer beamline HDF5 layouts."""
    with h5py.File(path, "r") as f:
        # Current files from the user's experiment
        energy_key = _first_existing(f, [
            "entry/instrument/monochromator/actual_excitation_energy",
            "entry/tey_sample_data/energy",
            "entry/tfy_sample_data/energy",
        ])
        tey_key = _first_existing(f, [
            "entry/instrument/tey_sample_picoampermeter/tey_sample",
            "entry/tey_sample_data/Current",
        ])
        tfy_key = _first_existing(f, [
            "entry/instrument/tfy_ketek_detector/tfy_total_counts",
            "entry/tfy_sample_data/Total counts",
        ])
        ex = np.asarray(f[energy_key], dtype=float).reshape(-1)
        tey = np.asarray(f[tey_key], dtype=float).reshape(-1)
        tfy = np.asarray(f[tfy_key], dtype=float).reshape(-1)

        # If both old-style energy arrays are present, retain the original
        # validation that they describe the same X axis.
        old_tfy_energy = "entry/tfy_sample_data/energy"
        if old_tfy_energy in f and energy_key == "entry/tey_sample_data/energy":
            fx = np.asarray(f[old_tfy_energy], dtype=float).reshape(-1)
            if len(fx) != len(ex) or not np.allclose(
                ex, fx, rtol=1e-10, atol=1e-12, equal_nan=True
            ):
                raise ValueError("Energy в TEY и TFY различается.")

        if not (len(ex) == len(tey) == len(tfy)):
            raise ValueError(
                f"Размеры массивов не совпадают: Energy={len(ex)}, "
                f"TEY={len(tey)}, TFY={len(tfy)}"
            )
        if len(ex) == 0:
            raise ValueError("Массивы данных пустые")
        return ex, tey, tfy


def make_origin_app():
    try:
        import win32com.client
        # Оставляем подключение точно через базовый ProgID первой версии.
        return win32com.client.Dispatch("Origin.ApplicationSI")
    except Exception as e:
        raise RuntimeError(
            "Не удалось подключиться к Origin через COM. "
            "Проверьте, что Origin 2024 установлен и COM Automation Server "
            "зарегистрирован. Подробности: " + str(e)
        )


def put_column(origin, worksheet_full_name, values, col):
    """Базовая запись первой версии: отдельный одномерный массив в колонку."""
    result = origin.PutWorksheet(
        worksheet_full_name, [float(v) for v in values], 0, col
    )
    if result is False:
        raise RuntimeError(
            f"Origin вернул False при записи столбца {col + 1} "
            f"в {worksheet_full_name}"
        )


def execute_labtalk(origin, command):
    """Run LabTalk using the documented COM Execute method, never LT_execute."""
    method = getattr(origin, "Execute", None)
    if method is None:
        raise RuntimeError(
            "В Origin COM не найден метод Execute. "
            "LT_execute намеренно не используется."
        )
    result = method(command)
    if result is False:
        raise RuntimeError("Origin не выполнил команду: " + command)


def write_three_columns(origin, worksheet_full_name, energy, tey, tfy):
    put_column(origin, worksheet_full_name, energy, 0)
    put_column(origin, worksheet_full_name, tey, 1)
    put_column(origin, worksheet_full_name, tfy, 2)


def create_spectrum_graphs(origin, book_name, sheet_name, file_stem, log):
    """Create two separate graph pages: one TEY plot and one FY plot.

    Data import is deliberately untouched. Each graph gets its own Origin
    graph page before plotxy is called, so the two curves cannot overlap.
    """
    safe_sheet = lt_quote(sheet_name)
    safe_title = lt_quote(file_stem)
    graph_specs = [
        ("TEY", 2, "TEY Current (A)"),
        ("FY", 3, "TFY Total counts"),
    ]

    for signal_name, y_col, y_title in graph_specs:
        # Create a fresh graph page for this one spectrum.
        graph_page_name = clean_book_name(f"{file_stem}_{signal_name}")
        try:
            graph_page = origin.CreatePage(3, graph_page_name, "line")
            if not graph_page:
                raise RuntimeError(
                    f"Origin не создал отдельное графическое окно {graph_page_name}"
                )

            # The newly created graph page is active. Plot only one Y column
            # against Energy (column A) into this page.
            command = (
                f'win -a {graph_page}; '
                f'plotxy iy:=[{book_name}]"{safe_sheet}"!(1,{y_col}) plot:=200; '
                f'page.label$="{safe_title} - {signal_name}"; '
                f'legend.text$="\\l(1) {signal_name}"; '
                f'xb.text$="Energy (eV)"; '
                f'yl.text$="{lt_quote(y_title)}";'
            )
            execute_labtalk(origin, command)
            log(f"ГРАФИК {signal_name}: {file_stem} — отдельное окно {graph_page}")
        except Exception as exc:
            # Preserve the successfully imported data if graph creation fails.
            log(
                f"ПРЕДУПРЕЖДЕНИЕ: не удалось построить отдельный "
                f"{signal_name}-график для {file_stem}: {exc}"
            )


def transfer_many_sheets(origin, files_data, book_title, log):
    """First mode: one workbook, one new worksheet per H5 file; no graphs."""
    if not files_data:
        return None

    # Create exactly one workbook for the whole batch.
    book_name = origin.CreatePage(2, clean_book_name(book_title), "origin")
    if not book_name:
        raise RuntimeError("Не удалось создать общую книгу Origin.")

    used_sheet_names = set()

    def unique_sheet_name(filename_stem):
        base = clean_sheet_name(filename_stem)
        candidate = base
        number = 2
        while candidate.casefold() in used_sheet_names:
            suffix = f"_{number}"
            candidate = base[:31 - len(suffix)] + suffix
            number += 1
        used_sheet_names.add(candidate.casefold())
        return candidate

    for index, (path, energy, tey, tfy) in enumerate(files_data):
        sheet_name = unique_sheet_name(path.stem)
        quoted_name = lt_quote(sheet_name)

        # The user's working COM connection and PutWorksheet method are kept.
        # Execute is used only for worksheet management; LT_execute is not used.
        if index == 0:
            command = (
                f'win -a {book_name}; page.active=1; '
                f'wks.name$="{quoted_name}";'
            )
        else:
            command = (
                f'win -a {book_name}; '
                f'newsheet name:="{quoted_name}" cols:=3 active:=1 use:=0;'
            )

        execute_labtalk(origin, command)

        # PutWorksheet receives the workbook name, exactly as in the working
        # second mode, and writes into the active worksheet's A/B/C columns.
        put_column(origin, book_name, energy, 0)
        put_column(origin, book_name, tey, 1)
        put_column(origin, book_name, tfy, 2)

        # Charts are added only after the unchanged three-column import.
        create_spectrum_graphs(origin, book_name, sheet_name, path.stem, log)

        log(
            f"OK  {path.name}: записано в [{book_name}]{sheet_name}, "
            f"3 колонки, {len(energy)} точек"
        )

    return book_name

def transfer_separate_projects(origin, files_data, output_folder, log):
    """One fresh Origin project per H5 file, saved as an OPJU project."""
    output_folder = Path(output_folder)
    output_folder.mkdir(parents=True, exist_ok=True)
    saved = []
    for index, (path, energy, tey, tfy) in enumerate(files_data):
        if index > 0 or index == 0:
            result = origin.NewProject()
            if result is False:
                raise RuntimeError("Origin не смог создать новый проект.")
        book_name = origin.CreatePage(2, clean_book_name(path.stem), "origin")
        if not book_name:
            raise RuntimeError(f"Не удалось создать книгу для {path.name}")
        write_three_columns(origin, book_name, energy, tey, tfy)
        create_spectrum_graphs(origin, book_name, "Sheet1", path.stem, log)

        target = output_folder / (path.stem + ".opju")
        if target.exists():
            # Avoid silently overwriting an existing project.
            n = 2
            while (output_folder / f"{path.stem}_{n}.opju").exists():
                n += 1
            target = output_folder / f"{path.stem}_{n}.opju"

        ok = origin.Save(str(target))
        if ok is False or not target.exists():
            raise RuntimeError(
                f"Origin не подтвердил сохранение проекта: {target}"
            )
        saved.append(target)
        log(f"СОХРАНЕНО: {target}")
    return saved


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
            root, text="Импорт TEY / TFY с автоматическим построением двух отдельных графиков",
            foreground="#555"
        ).pack(anchor="w", pady=(2, 14))

        ttk.Label(root, text="Папка с файлами .h5 / .hdf5:").pack(anchor="w")
        line = ttk.Frame(root)
        line.pack(fill="x", pady=(5, 12))
        ttk.Entry(line, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Обзор…", command=self.choose_folder).pack(side="left", padx=(8, 0))

        ttk.Label(root, text="Режим импорта:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Radiobutton(
            root,
            text="Один проект Origin — отдельный Sheet для каждого H5 (3 колонки + 2 графика)",
            variable=self.mode, value="one"
        ).pack(anchor="w", pady=4)
        ttk.Radiobutton(
            root,
            text="Отдельный проект Origin для каждого H5 — сохранять в формате OPJU",
            variable=self.mode, value="separate"
        ).pack(anchor="w", pady=4)

        ttk.Label(root, text="Папка для сохранения отдельных проектов OPJU:").pack(anchor="w", pady=(8, 0))
        out = ttk.Frame(root)
        out.pack(fill="x", pady=(5, 12))
        ttk.Entry(out, textvariable=self.output_folder).pack(side="left", fill="x", expand=True)
        ttk.Button(out, text="Обзор…", command=self.choose_output_folder).pack(side="left", padx=(8, 0))

        ttk.Separator(root).pack(fill="x", pady=10)
        ttk.Label(root, text="Столбцы каждого листа/проекта:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(
            root,
            text="A — Energy (X)    B — TEY Current    C — TFY Total counts\n"
                 "Для каждого файла создаются отдельные графики TEY (A–B) и FY (A–C).",
            justify="left"
        ).pack(anchor="w", pady=(4, 10))

        self.run_btn = ttk.Button(root, text="Импортировать в Origin 2024", command=self.run)
        self.run_btn.pack(anchor="w", ipadx=12, ipady=5)
        self.log = tk.Text(root, height=13, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, pady=(12, 8))
        ttk.Label(root, textvariable=self.status, foreground="#444").pack(anchor="w")

    def choose_folder(self):
        value = filedialog.askdirectory(title="Выберите папку с H5-файлами")
        if value:
            self.folder.set(value)

    def choose_output_folder(self):
        value = filedialog.askdirectory(title="Папка для сохранения OPJU")
        if value:
            self.output_folder.set(value)

    def write_log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.update_idletasks()

    def run(self):
        folder = Path(self.folder.get().strip().strip('"'))
        if not folder.is_dir():
            messagebox.showwarning(APP_TITLE, "Сначала выберите существующую папку с H5.")
            return
        files = sorted([*folder.glob("*.h5"), *folder.glob("*.hdf5")])
        files = list(dict.fromkeys(files))
        if not files:
            messagebox.showinfo(APP_TITLE, "В выбранной папке не найдены .h5/.hdf5 файлы.")
            return
        if self.mode.get() == "separate" and not self.output_folder.get().strip():
            messagebox.showwarning(APP_TITLE, "Для второго режима выберите папку сохранения OPJU.")
            return

        self.run_btn.configure(state="disabled")
        self.status.set("Чтение H5-файлов…")
        self.write_log(f"Найдено файлов: {len(files)}")
        good = []
        for path in files:
            try:
                x, y1, y2 = read_h5(path)
                good.append((path, x, y1, y2))
                self.write_log(f"OK  {path.name}: {len(x)} точек")
            except Exception as e:
                self.write_log(f"ПРОПУСК  {path.name}: {e}")

        if not good:
            self.run_btn.configure(state="normal")
            self.status.set("Нет файлов, пригодных для импорта.")
            messagebox.showerror(APP_TITLE, "Не удалось прочитать подходящие H5. См. журнал.")
            return

        try:
            origin = make_origin_app()
            try:
                origin.Visible = 1
            except Exception:
                pass

            if self.mode.get() == "one":
                if origin.NewProject() is False:
                    raise RuntimeError("Origin не смог создать новый проект.")
                books = transfer_many_sheets(origin, good, "H5_Spectra_All", self.write_log)
                self.status.set(f"Готово. Книг создано: {len(books)}")
                messagebox.showinfo(
                    APP_TITLE,
                    f"Импорт завершён.\nФайлов/книг создано: {len(books)}\n"
                    "В каждой книге первый лист назван именем H5-файла; три столбца.\n"
                    "Графики не создавались."
                )
            else:
                saved = transfer_separate_projects(
                    origin, good, self.output_folder.get().strip(), self.write_log
                )
                self.status.set(f"Готово. Сохранено проектов: {len(saved)}")
                messagebox.showinfo(
                    APP_TITLE,
                    f"Импорт завершён.\nСохранено проектов OPJU: {len(saved)}"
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
