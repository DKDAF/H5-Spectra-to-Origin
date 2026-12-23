# -*- coding: utf-8 -*-
"""H5 Spectra to Origin 2024.

Reads the instrument HDF5 layout used by the supplied experiment:
  entry/instrument/monochromator/actual_excitation_energy -> X
  entry/instrument/tey_sample_picoampermeter/tey_sample -> TEY Y
  entry/instrument/tfy_ketek_detector/tfy_total_counts -> TFY Y

Also accepts the alternative layout:
  entry/tey_sample_data/energy, Current
  entry/tfy_sample_data/Total counts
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

APP_TITLE = "H5 Spectra → Origin 2024"


def clean_name(value: str, maxlen: int = 26) -> str:
    value = re.sub(r"[^A-Za-z0-9_]+", "_", value).strip("_") or "H5"
    if not value[0].isalpha() and value[0] != "_":
        value = "F_" + value
    return value[:maxlen]


def first_existing(h5, candidates):
    for path in candidates:
        if path in h5:
            return path
    raise KeyError("Не найден ни один из путей:\n" + "\n".join(candidates))


def read_h5(path: Path):
    """Return common X, TEY Current, TFY total counts and source paths."""
    with h5py.File(path, "r") as f:
        # Prefer measured/actual monochromator energy for the supplied file.
        x_path = first_existing(f, [
            "entry/instrument/monochromator/actual_excitation_energy",
            "entry/tey_sample_data/energy",
            "entry/instrument/monochromator/set_excitation_energy",
        ])
        tey_path = first_existing(f, [
            "entry/instrument/tey_sample_picoampermeter/tey_sample",
            "entry/tey_sample_data/Current",
        ])
        tfy_path = first_existing(f, [
            "entry/instrument/tfy_ketek_detector/tfy_total_counts",
            "entry/tfy_sample_data/Total counts",
        ])

        x = np.asarray(f[x_path], dtype=np.float64).reshape(-1)
        tey = np.asarray(f[tey_path], dtype=np.float64).reshape(-1)
        tfy = np.asarray(f[tfy_path], dtype=np.float64).reshape(-1)

        if not (len(x) == len(tey) == len(tfy)):
            raise ValueError(
                f"Число точек не совпадает: Energy={len(x)}, "
                f"TEY Current={len(tey)}, TFY Total counts={len(tfy)}"
            )
        if len(x) == 0:
            raise ValueError("В файле нет точек спектра.")
        if not (np.all(np.isfinite(x)) and np.all(np.isfinite(tey)) and np.all(np.isfinite(tfy))):
            raise ValueError("В данных есть NaN или бесконечные значения.")

        return x, tey, tfy, (x_path, tey_path, tfy_path)


def connect_origin():
    try:
        import win32com.client
        app = win32com.client.Dispatch("Origin.ApplicationSI")
        app.Visible = 1
        return app
    except Exception as exc:
        raise RuntimeError(
            "Не удалось подключиться к Origin 2024 через COM.\n"
            "Проверьте, что Origin установлен и его Automation Server зарегистрирован.\n\n"
            f"Системная ошибка: {exc}"
        )


def labtalk(app, script):
    # Origin's COM automation exposes LT_execute in supported versions.
    if hasattr(app, "LT_execute"):
        result = app.LT_execute(script)
    else:
        result = app.Execute(script)
    return result


def create_workbook(app, name):
    return app.CreatePage(2, clean_name(name), "origin")


def add_sheet(app, book_name, sheet_name):
    """Add a worksheet layer to the workbook using Origin COM."""
    try:
        page = app.WorksheetPages.Item(book_name)
        layer = page.Layers.Add(clean_name(sheet_name))
        return str(layer.Name)
    except Exception:
        # Fallback to LabTalk's workbook sheet-add command.
        labtalk(app, f'win -a {book_name}; newsheet name:={clean_name(sheet_name)};')
        return clean_name(sheet_name)


def put_data(app, book_name, sheet_name, x, tey, tfy, source_stem):
    # One shared Energy column; TEY and TFY occupy separate Y columns.
    matrix = [[float(xi), float(yi), float(zi)] for xi, yi, zi in zip(x, tey, tfy)]
    full_name = f"[{book_name}]{sheet_name}"
    ok = app.PutWorksheet(full_name, matrix, 0, 0)
    if ok is False:
        raise RuntimeError(f"Origin не принял данные в {full_name}")

    safe_stem = source_stem.replace('"', "'")
    script = (
        f'win -a {book_name}; '
        f'page.active = 1; '
        f'col(1)[L]$="Energy (eV)"; '
        f'col(2)[L]$="TEY Current (A)"; '
        f'col(3)[L]$="TFY Total counts"; '
        f'wks.col1.type=4; wks.col2.type=1; wks.col3.type=1;'
    )
    labtalk(app, script)


def make_double_y_graph(app, book_name, sheet_name, graph_name):
    """Create double-Y plot using Origin's documented plotxy LabTalk syntax."""
    graph = clean_name("G_" + graph_name)
    data_range = f"[{book_name}]{sheet_name}!"
    script1 = (
        f'plotxy iy:={data_range}(1,2) plot:=200 '
        f'ogl:=[<new template:=doubleY name:={graph}>];'
    )
    labtalk(app, script1)
    # Add TFY into layer 2 of the graph; layer 1 remains TEY.
    labtalk(app, f'win -a {graph}; plotxy iy:={data_range}(1,3) plot:=200 ogl:=2;')
    return graph


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("780x590")
        self.minsize(720, 540)
        self.folder = tk.StringVar()
        self.mode = tk.StringVar(value="one")
        self.status = tk.StringVar(value="Выберите папку с H5-файлами.")
        self._build()

    def _build(self):
        frame = ttk.Frame(self, padding=18)
        frame.pack(fill="both", expand=True)

        ttk.Label(frame, text=APP_TITLE, font=("Segoe UI", 19, "bold")).pack(anchor="w")
        ttk.Label(
            frame, text="Импорт экспериментальных TEY / TFY спектров в Origin 2024",
            foreground="#555"
        ).pack(anchor="w", pady=(3, 16))

        ttk.Label(frame, text="Папка с файлами .h5 / .hdf5:").pack(anchor="w")
        row = ttk.Frame(frame)
        row.pack(fill="x", pady=(5, 14))
        ttk.Entry(row, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="Обзор…", command=self.choose_folder).pack(side="left", padx=(8, 0))

        ttk.Label(frame, text="Размещение данных:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Radiobutton(
            frame, text="Все файлы в одной таблице (по три столбца на каждый H5)",
            variable=self.mode, value="one"
        ).pack(anchor="w", pady=3)
        ttk.Radiobutton(
            frame, text="Каждый H5 в отдельный лист одного workbook Origin",
            variable=self.mode, value="separate"
        ).pack(anchor="w", pady=3)

        ttk.Separator(frame).pack(fill="x", pady=13)
        ttk.Label(frame, text="Извлечение и построение:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(
            frame,
            text=(
                "X: фактическая энергия монохроматора (actual_excitation_energy)\n"
                "TEY, левая Y: ток образца (tey_sample)\n"
                "TFY, правая Y: суммарные counts детектора (tfy_total_counts)\n"
                "Энергия одна и та же для обоих спектров; второй X-столбец не создаётся."
            ),
            justify="left"
        ).pack(anchor="w", pady=(5, 12))

        self.run_btn = ttk.Button(frame, text="Импортировать и построить в Origin 2024", command=self.run)
        self.run_btn.pack(anchor="w", ipadx=12, ipady=5)

        self.log = tk.Text(frame, height=13, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, pady=(13, 8))
        ttk.Label(frame, textvariable=self.status, foreground="#444").pack(anchor="w")

    def choose_folder(self):
        folder = filedialog.askdirectory(title="Выберите папку с H5-файлами")
        if folder:
            self.folder.set(folder)

    def write_log(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.update_idletasks()

    def run(self):
        folder = Path(self.folder.get().strip().strip('"'))
        if not folder.is_dir():
            messagebox.showwarning(APP_TITLE, "Сначала выберите существующую папку.")
            return

        files = sorted(
            p for p in folder.iterdir()
            if p.is_file() and p.suffix.lower() in (".h5", ".hdf5")
        )
        if not files:
            messagebox.showinfo(APP_TITLE, "В выбранной папке не найдены .h5/.hdf5 файлы.")
            return

        self.run_btn.configure(state="disabled")
        good = []
        self.write_log(f"Найдено H5-файлов: {len(files)}")

        for path in files:
            try:
                x, tey, tfy, paths = read_h5(path)
                good.append((path, x, tey, tfy))
                self.write_log(f"OK: {path.name} — {len(x)} точек")
                self.write_log(f"    X: {paths[0]}")
                self.write_log(f"    TEY: {paths[1]}")
                self.write_log(f"    TFY: {paths[2]}")
            except Exception as exc:
                self.write_log(f"ПРОПУСК: {path.name}: {exc}")

        if not good:
            self.run_btn.configure(state="normal")
            self.status.set("Не найдено подходящих H5-файлов.")
            messagebox.showerror(APP_TITLE, "Ни один файл не удалось прочитать. Смотрите журнал.")
            return

        try:
            origin = connect_origin()
            book_name = create_workbook(origin, "H5_Spectra")
            graph_names = []

            if self.mode.get() == "one":
                sheet_name = "All_Spectra"
                # One triplet per file: Energy, TEY, TFY.
                # First file is placed into columns A-C, subsequent triplets appended.
                for idx, (path, x, tey, tfy) in enumerate(good):
                    if idx == 0:
                        matrix = [[float(a), float(b), float(c)] for a, b, c in zip(x, tey, tfy)]
                        ok = origin.PutWorksheet(f"[{book_name}]Sheet1", matrix, 0, 0)
                        sheet_name = "Sheet1"
                    else:
                        # Append triplet at the next three columns.
                        matrix = [[float(a), float(b), float(c)] for a, b, c in zip(x, tey, tfy)]
                        ok = origin.PutWorksheet(f"[{book_name}]Sheet1", matrix, 0, idx * 3)
                    if ok is False:
                        raise RuntimeError(f"Origin не принял данные файла {path.name}")
                    first_col = idx * 3 + 1
                    labtalk(origin,
                        f'win -a {book_name}; '
                        f'col({first_col})[L]$="Energy: {path.stem}"; '
                        f'col({first_col+1})[L]$="TEY Current: {path.stem}"; '
                        f'col({first_col+2})[L]$="TFY Total counts: {path.stem}"; '
                        f'wks.col{first_col}.type=4; wks.col{first_col+1}.type=1; wks.col{first_col+2}.type=1;'
                    )
                    graph_names.append(make_double_y_graph(origin, book_name, sheet_name, path.stem))
                    self.write_log(f"Импортирован {path.name}")
            else:
                # A single workbook, with one worksheet per source H5.
                page = origin.WorksheetPages.Item(book_name)
                for idx, (path, x, tey, tfy) in enumerate(good):
                    if idx == 0:
                        sheet_name = "Sheet1"
                    else:
                        layer = page.Layers.Add(clean_name(path.stem))
                        sheet_name = str(layer.Name)
                    put_data(origin, book_name, sheet_name, x, tey, tfy, path.stem)
                    graph_names.append(make_double_y_graph(origin, book_name, sheet_name, path.stem))
                    self.write_log(f"{path.name} → лист {sheet_name}")

            self.status.set(f"Готово: импортировано файлов — {len(good)}")
            messagebox.showinfo(
                APP_TITLE,
                f"Импорт завершён.\nФайлов: {len(good)}\nКнига Origin: {book_name}\n"
                f"Создано графиков: {len(graph_names)}"
            )
        except Exception as exc:
            self.status.set("Ошибка при передаче в Origin.")
            self.write_log("ОШИБКА: " + str(exc))
            self.write_log(traceback.format_exc())
            messagebox.showerror(APP_TITLE, str(exc))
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
