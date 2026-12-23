# -*- coding: utf-8 -*-
"""H5 Spectra to Origin 2024
Reads entry/tey_sample_data/{energy,Current} and
entry/tfy_sample_data/{energy,Total counts} from HDF5 files.
"""
from __future__ import annotations
import os, re, sys, traceback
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


def read_h5(path: Path):
    with h5py.File(path, "r") as f:
        base_tey = "entry/tey_sample_data"
        base_tfy = "entry/tfy_sample_data"
        required = [f"{base_tey}/energy", f"{base_tey}/Current",
                    f"{base_tfy}/energy", f"{base_tfy}/Total counts"]
        missing = [k for k in required if k not in f]
        if missing:
            raise ValueError("Не найдены узлы: " + ", ".join(missing))
        ex = np.asarray(f[f"{base_tey}/energy"], dtype=float).reshape(-1)
        tey = np.asarray(f[f"{base_tey}/Current"], dtype=float).reshape(-1)
        fx = np.asarray(f[f"{base_tfy}/energy"], dtype=float).reshape(-1)
        tfy = np.asarray(f[f"{base_tfy}/Total counts"], dtype=float).reshape(-1)
        if not (len(ex) == len(tey) == len(fx) == len(tfy)):
            raise ValueError(f"Размеры массивов не совпадают: Energy TEY={len(ex)}, Current={len(tey)}, Energy TFY={len(fx)}, Total counts={len(tfy)}")
        if not np.allclose(ex, fx, rtol=1e-10, atol=1e-12, equal_nan=True):
            raise ValueError("Energy в TEY и TFY различается. Файл пропущен, чтобы не смешивать разные X.")
        if len(ex) == 0:
            raise ValueError("Массивы данных пустые")
        return ex, tey, tfy


def make_origin_app():
    try:
        import win32com.client
        # Origin's Automation Server ProgID
        return win32com.client.Dispatch("Origin.ApplicationSI")
    except Exception as e:
        raise RuntimeError(
            "Не удалось подключиться к Origin через COM. Убедитесь, что Origin 2024 "
            "установлен и зарегистрирован в Windows, а разрядность Python совпадает "
            "с разрядностью Origin. Подробности: " + str(e)
        )


def put_column(origin, book_name, values, col):
    # Origin COM API: PutWorksheet(pageName, vector, startRow, startCol)
    origin.PutWorksheet(book_name, [float(v) for v in values], 0, col)


def set_column_labels(origin, book_name, labels):
    # LabTalk label rows; data remain in columns A, B, C, etc.
    # Ignore label-row failure on older Origin configurations.
    try:
        origin.Execute("win -a " + book_name + ";")
        for i, label in enumerate(labels, start=1):
            safe = label.replace('"', "'")
            origin.Execute(f'col({i})[L]$="{safe}";')
        origin.Execute('wks.col1.type=4; wks.col2.type=1; wks.col3.type=1;')
    except Exception:
        pass


def try_make_double_y_graph(origin, book_name, graph_name, xcols, teycols, tfycols):
    """Best-effort creation of a two-layer double-Y graph through Origin COM."""
    try:
        # Origin graph template 'doubleY' contains left and right Y layers.
        gp_name = origin.CreatePage(3, graph_name, "doubleY")
        wks = origin.FindWorksheet(book_name)
        gp = origin.FindGraphPage(gp_name)
        if wks is None or gp is None:
            return False, "Origin создал страницу, но не вернул worksheet/graph COM object."
        for xcol, ycol, target_layer in [(xcols, teycols, 0), (xcols, tfycols, 1)]:
            layer = gp.Layers(target_layer)
            dr = wks.NewDataRange
            dr.Add("X", wks, 0, xcol, -1, xcol)
            dr.Add("Y", wks, 0, ycol, -1, ycol)
            layer.DataPlots.Add(dr, 200)  # 200 = Line
        try:
            origin.Execute(f'win -a {gp_name}; layer -s 1;')
        except Exception:
            pass
        return True, ""
    except Exception as e:
        return False, str(e)


def transfer_single_book(origin, files_data, book_title):
    book_name = origin.CreatePage(2, clean_name(book_title), "origin")
    labels = []
    col = 0
    graph_cols = []
    for path, energy, tey, tfy in files_data:
        xcol, yteycol, ytfycol = col, col + 1, col + 2
        put_column(origin, book_name, energy, xcol)
        put_column(origin, book_name, tey, yteycol)
        put_column(origin, book_name, tfy, ytfycol)
        stem = path.stem
        labels.extend([f"{stem} Energy (eV)", f"{stem} TEY Current (A)", f"{stem} TFY Total counts"])
        graph_cols.append((xcol, yteycol, ytfycol, stem))
        col += 3
    set_column_labels(origin, book_name, labels)
    # Create one double-Y graph per H5 file, even when all data share one worksheet.
    graph_warnings = []
    for xcol, yteycol, ytfycol, stem in graph_cols:
        ok, err = try_make_double_y_graph(
            origin, book_name, clean_name("G_" + stem), xcol, yteycol, ytfycol
        )
        if not ok:
            graph_warnings.append(f"{stem}: {err}")
    return book_name, graph_warnings


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("760x540")
        self.minsize(700, 500)
        self.folder = tk.StringVar()
        self.mode = tk.StringVar(value="one")
        self.status = tk.StringVar(value="Выберите папку с H5-файлами.")
        self._build()

    def _build(self):
        root = ttk.Frame(self, padding=18)
        root.pack(fill="both", expand=True)
        ttk.Label(root, text=APP_TITLE, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(root, text="Импорт TEY / TFY и построение спектров", foreground="#555").pack(anchor="w", pady=(2, 16))
        ttk.Label(root, text="Папка с файлами .h5 / .hdf5:").pack(anchor="w")
        line = ttk.Frame(root); line.pack(fill="x", pady=(5, 14))
        ttk.Entry(line, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Обзор…", command=self.choose_folder).pack(side="left", padx=(8, 0))
        ttk.Label(root, text="Размещение данных в Origin:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Radiobutton(root, text="Все H5 в одной таблице (по три столбца на файл: Energy, TEY, TFY)", variable=self.mode, value="one").pack(anchor="w", pady=4)
        ttk.Radiobutton(root, text="Каждый H5 в отдельной книге/таблице Origin", variable=self.mode, value="separate").pack(anchor="w", pady=4)
        ttk.Separator(root).pack(fill="x", pady=14)
        ttk.Label(root, text="Извлекаемые данные", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(root, text="TEY: entry/tey_sample_data → energy (X), Current (Y)\nTFY: entry/tfy_sample_data → Total counts (правая ось Y)\nEnergy берётся один раз; проверяется совпадение энергетических массивов.", justify="left").pack(anchor="w", pady=(5, 12))
        self.run_btn = ttk.Button(root, text="Импортировать в Origin 2024", command=self.run)
        self.run_btn.pack(anchor="w", ipadx=12, ipady=5)
        self.log = tk.Text(root, height=12, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, pady=(14, 8))
        ttk.Label(root, textvariable=self.status, foreground="#444").pack(anchor="w")

    def choose_folder(self):
        p = filedialog.askdirectory(title="Выберите папку с H5-файлами")
        if p: self.folder.set(p)

    def write_log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")
        self.update_idletasks()

    def run(self):
        folder = Path(self.folder.get().strip().strip('"'))
        if not folder.is_dir():
            messagebox.showwarning(APP_TITLE, "Сначала выберите существующую папку.")
            return
        files = sorted([*folder.glob("*.h5"), *folder.glob("*.hdf5")])
        # de-duplicate if case variants are present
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
                self.write_log(f"OK  {p.name}: {len(x)} точек; Energy TEY = Energy TFY")
            except Exception as e:
                self.write_log(f"ПРОПУСК  {p.name}: {e}")
        if not good:
            self.run_btn.configure(state="normal")
            self.status.set("Нет файлов, пригодных для импорта.")
            messagebox.showerror(APP_TITLE, "Не удалось прочитать ни одного подходящего H5. Подробности в журнале.")
            return
        try:
            origin = make_origin_app()
            try: origin.Visible = 1
            except Exception: pass
            try: origin.NewProject()
            except Exception: pass
            warnings = []
            if self.mode.get() == "one":
                book, warns = transfer_single_book(origin, good, "H5_Spectra_All")
                self.write_log(f"Создана книга Origin: {book}")
                warnings.extend(warns)
            else:
                for p, x, tey, tfy in good:
                    book, warns = transfer_single_book(origin, [(p, x, tey, tfy)], p.stem)
                    self.write_log(f"Создана книга Origin: {book}")
                    warnings.extend(warns)
            self.status.set(f"Готово. Успешно импортировано файлов: {len(good)}")
            if warnings:
                self.write_log("ВНИМАНИЕ: данные импортированы, но график не удалось создать для некоторых файлов:")
                for w in warnings: self.write_log("  " + w)
                messagebox.showwarning(APP_TITLE, "Данные переданы в Origin. Для части файлов не удалось автоматически создать двойную ось Y. Подробности в журнале.")
            else:
                messagebox.showinfo(APP_TITLE, f"Импорт завершён. Файлов: {len(good)}\nКниги Origin созданы успешно.")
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
        try: messagebox.showerror(APP_TITLE, str(exc))
        except Exception: print(exc, file=sys.stderr)
