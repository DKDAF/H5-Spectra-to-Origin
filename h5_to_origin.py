# -*- coding: utf-8 -*-
"""H5 Spectra -> OriginPro 2024.

One Origin workbook; one worksheet per H5 file; columns A/B/C = Energy/TEY/TFY.
Creates two independent line graphs per worksheet: A-B and A-C.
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

APP_TITLE = "H5 Spectra → OriginPro 2024"


def safe_origin_name(value: str, maxlen: int = 31) -> str:
    """Make a valid Origin worksheet/page name while retaining the filename."""
    value = re.sub(r'[\[\]:*?/\\\\]', '_', value).strip()
    value = value.strip("'")
    if not value:
        value = "Spectrum"
    return value[:maxlen]


def unique_sheet_name(stem: str, used: set[str]) -> str:
    base = safe_origin_name(stem, 31)
    candidate = base
    n = 2
    while candidate.lower() in used:
        suffix = f"_{n}"
        candidate = base[:31-len(suffix)] + suffix
        n += 1
    used.add(candidate.lower())
    return candidate


def read_h5(path: Path):
    """Read the actual beamline layout first, then legacy layouts."""
    with h5py.File(path, "r") as f:
        candidates = [
            (
                "entry/instrument/monochromator/actual_excitation_energy",
                "entry/instrument/tey_sample_picoampermeter/tey_sample",
                "entry/instrument/tfy_ketek_detector/tfy_total_counts",
            ),
            (
                "entry/instrument/monochromator/set_excitation_energy",
                "entry/instrument/tey_sample_picoampermeter/tey_sample",
                "entry/instrument/tfy_ketek_detector/tfy_total_counts",
            ),
            (
                "entry/tey_sample_data/energy",
                "entry/tey_sample_data/Current",
                "entry/tfy_sample_data/Total counts",
            ),
        ]
        missing_summary = []
        for energy_key, tey_key, tfy_key in candidates:
            missing = [k for k in (energy_key, tey_key, tfy_key) if k not in f]
            if missing:
                missing_summary.extend(missing)
                continue
            energy = np.asarray(f[energy_key], dtype=float).reshape(-1)
            tey = np.asarray(f[tey_key], dtype=float).reshape(-1)
            tfy = np.asarray(f[tfy_key], dtype=float).reshape(-1)
            if not (len(energy) == len(tey) == len(tfy)):
                raise ValueError(
                    f"Размеры массивов не совпадают: Energy={len(energy)}, "
                    f"TEY={len(tey)}, TFY={len(tfy)}"
                )
            if len(energy) == 0:
                raise ValueError("Массивы данных пустые")
            return energy, tey, tfy
        raise ValueError(
            "Не найдены необходимые наборы данных HDF5. Проверены основные пути "
            "монохроматора, TEY и TFY."
        )


def make_origin_app():
    try:
        import win32com.client
        return win32com.client.Dispatch("Origin.ApplicationSI")
    except Exception as e:
        raise RuntimeError(
            "Не удалось подключиться к Origin через COM. Проверьте, что OriginPro "
            "2024 установлен и зарегистрирован в Windows. Подробности: " + str(e)
        )


def execute(origin, command: str):
    """Execute LabTalk through the Origin Automation Execute method."""
    result = origin.Execute(command)
    return result


def create_workbook(origin, book_name: str):
    # Create one workbook for the complete batch. Do not clear the current project.
    return origin.CreatePage(2, book_name, "origin")


def prepare_sheet(origin, book_name: str, sheet_name: str, first: bool):
    if first:
        # A newly created workbook contains Sheet1; rename it for the first H5.
        execute(origin, f'win -a {book_name}; wks.name$="{sheet_name}";')
    else:
        execute(origin, f'win -a {book_name}; newsheet name:={sheet_name} cols:=3;')
    worksheet_path = f"[{book_name}]{sheet_name}"
    wks = origin.FindWorksheet(worksheet_path)
    if wks is None:
        raise RuntimeError(f"Origin создал лист, но не вернул его объект: {worksheet_path}")
    try:
        wks.Activate()
        wks.Cols = 3
    except Exception:
        pass
    return worksheet_path


def fill_sheet(origin, book_name: str, worksheet_path: str, energy, tey, tfy, filename: str):
    """Write three 1-D columns using the same COM pattern as the earlier working version."""
    wks = origin.FindWorksheet(worksheet_path)
    if wks is None:
        raise RuntimeError(f"Не найден лист Origin: {worksheet_path}")

    # Make the target sheet active, then use the v1-style PutWorksheet(book, vector, row, col).
    try:
        wks.Activate()
    except Exception:
        execute(origin, f'win -a {book_name};')
        execute(origin, f'page.active = {wks.Index + 1};')

    try:
        wks.Cols = 3
    except Exception:
        pass

    columns = [energy, tey, tfy]
    for col, values in enumerate(columns):
        ok = origin.PutWorksheet(book_name, [float(v) for v in values], 0, col)
        if ok is False:
            raise RuntimeError(
                f"Origin не записал колонку {col + 1} в лист {worksheet_path}. "
                "PutWorksheet вернул False."
            )

    # Reacquire the worksheet in case Origin changed the active sheet during transfer.
    wks = origin.FindWorksheet(worksheet_path)
    if wks is None:
        raise RuntimeError(f"После записи не найден лист Origin: {worksheet_path}")
    try:
        wks.Cols = 3
    except Exception:
        pass

    labels = ["Energy (eV)", "TEY Current (A)", "TFY Total counts"]
    try:
        for i, label in enumerate(labels):
            wks.Columns(i).LongName = label
    except Exception:
        # Keep the data even if column LongName labels are unsupported in this Origin build.
        pass
    try:
        wks.Columns(0).Type = 4  # X
        wks.Columns(1).Type = 1  # Y
        wks.Columns(2).Type = 1  # Y
    except Exception:
        execute(origin, f'win -a {worksheet_path};')
        execute(origin, 'wks.col1.type=4; wks.col2.type=1; wks.col3.type=1;')


def create_line_graph(origin, worksheet_path: str, graph_name: str, y_col: int):
    """Create one independent line graph using column A as X and B or C as Y."""
    graph_page = origin.CreatePage(3, graph_name, "line")
    wks = origin.FindWorksheet(worksheet_path)
    layer = origin.FindGraphLayer(graph_page)
    if wks is None:
        raise RuntimeError(f"Origin не вернул worksheet COM object: {worksheet_path}")
    if layer is None:
        raise RuntimeError(f"Origin не вернул graph layer COM object: {graph_page}")

    # NewDataRange is a COM method, so it must be invoked.
    data_range = wks.NewDataRange()
    data_range.Add("X", wks, 0, 0, -1, 0)          # Column A: Energy
    data_range.Add("Y", wks, 0, y_col, -1, y_col)  # B or C: intensity
    layer.DataPlots.Add(data_range, 200)  # 200 = line plot
    return graph_page


def transfer_files(origin, files_data, log):
    book_name = origin.CreatePage(2, "H5_Spectra", "origin")
    used_sheets = set()
    warnings = []
    for index, (path, energy, tey, tfy) in enumerate(files_data):
        sheet_name = unique_sheet_name(path.stem, used_sheets)
        worksheet_path = prepare_sheet(origin, book_name, sheet_name, index == 0)
        fill_sheet(origin, book_name, worksheet_path, energy, tey, tfy, path.name)
        log(f"  Лист создан: {sheet_name} (3 колонки, {len(energy)} точек)")

        graph_tey = safe_origin_name("TEY_" + path.stem, 24)
        graph_tfy = safe_origin_name("TFY_" + path.stem, 24)
        try:
            g1 = create_line_graph(origin, worksheet_path, graph_tey, 1)
            log(f"  График TEY создан: {g1} (A–B)")
        except Exception as e:
            warnings.append(f"{path.name}, TEY: {e}")
            log(f"  ОШИБКА графика TEY: {e}")
        try:
            g2 = create_line_graph(origin, worksheet_path, graph_tfy, 2)
            log(f"  График TFY создан: {g2} (A–C)")
        except Exception as e:
            warnings.append(f"{path.name}, TFY: {e}")
            log(f"  ОШИБКА графика TFY: {e}")
    return book_name, warnings


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x530")
        self.minsize(700, 480)
        self.folder = tk.StringVar()
        self.status = tk.StringVar(value="Выберите папку с H5-файлами.")
        self._build()

    def _build(self):
        root = ttk.Frame(self, padding=18)
        root.pack(fill="both", expand=True)
        ttk.Label(root, text=APP_TITLE, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(
            root,
            text="Каждый H5-файл → отдельный Sheet в одной книге Origin",
            foreground="#555",
        ).pack(anchor="w", pady=(2, 14))
        ttk.Label(root, text="Папка с файлами .h5 / .hdf5:").pack(anchor="w")
        line = ttk.Frame(root)
        line.pack(fill="x", pady=(5, 14))
        ttk.Entry(line, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Обзор…", command=self.choose_folder).pack(side="left", padx=(8, 0))

        ttk.Label(root, text="Структура каждого листа:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(
            root,
            text="A — Energy (X)    B — TEY Current (Y)    C — TFY Total counts (Y)\n"
                 "Для каждого листа автоматически создаются два отдельных графика: A–B и A–C.",
            justify="left",
        ).pack(anchor="w", pady=(5, 12))

        self.run_btn = ttk.Button(root, text="Импортировать в OriginPro 2024", command=self.run)
        self.run_btn.pack(anchor="w", ipadx=12, ipady=5)
        self.log = tk.Text(root, height=13, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, pady=(14, 8))
        ttk.Label(root, textvariable=self.status, foreground="#444").pack(anchor="w")

    def choose_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку с H5-файлами")
        if folder:
            self.folder.set(folder)

    def write_log(self, message):
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.update_idletasks()

    def run(self):
        folder = Path(self.folder.get().strip().strip('"'))
        if not folder.is_dir():
            messagebox.showwarning(APP_TITLE, "Сначала выберите существующую папку.")
            return
        files = sorted([*folder.glob("*.h5"), *folder.glob("*.hdf5")])
        files = list(dict.fromkeys(files))
        if not files:
            messagebox.showinfo(APP_TITLE, "В выбранной папке не найдены файлы .h5 или .hdf5.")
            return

        self.run_btn.configure(state="disabled")
        self.write_log(f"Найдено файлов: {len(files)}")
        self.status.set("Чтение H5-файлов…")
        good = []
        for path in files:
            try:
                energy, tey, tfy = read_h5(path)
                good.append((path, energy, tey, tfy))
                self.write_log(f"OK  {path.name}: {len(energy)} точек")
            except Exception as e:
                self.write_log(f"ПРОПУСК  {path.name}: {e}")

        if not good:
            self.run_btn.configure(state="normal")
            self.status.set("Нет файлов, пригодных для импорта.")
            messagebox.showerror(APP_TITLE, "Не удалось прочитать подходящие H5-файлы. Подробности в журнале.")
            return

        try:
            self.status.set("Передача данных в OriginPro…")
            origin = make_origin_app()
            try:
                origin.Visible = 1
            except Exception:
                pass
            book_name, warnings = transfer_files(origin, good, self.write_log)
            self.status.set(f"Готово. Импортировано файлов: {len(good)}")
            self.write_log(f"Создана одна книга Origin: {book_name}")
            if warnings:
                self.write_log("Некоторые графики не удалось создать:")
                for warning in warnings:
                    self.write_log("  " + warning)
                messagebox.showwarning(
                    APP_TITLE,
                    "Данные импортированы. Для некоторых листов не удалось создать графики; "
                    "подробности находятся в журнале.",
                )
            else:
                messagebox.showinfo(
                    APP_TITLE,
                    f"Импорт завершён.\nФайлов: {len(good)}\n"
                    f"Листов: {len(good)}\nГрафиков: {2 * len(good)}",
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
