# -*- coding: utf-8 -*-
"""H5 Spectra -> OriginPro 2024.
One H5 file = one worksheet with exactly three columns and two separate graphs.
"""
from __future__ import annotations
import re, sys, traceback
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import h5py
import numpy as np

APP_TITLE = "H5 Spectra -> OriginPro 2024"


def clean_name(s: str, maxlen: int = 24) -> str:
    s = re.sub(r"[^A-Za-z0-9_]+", "_", s).strip("_") or "H5"
    if not s[0].isalpha() and s[0] != "_":
        s = "F_" + s
    return s[:maxlen]


def get_first_dataset(h5, candidates, label):
    for key in candidates:
        if key in h5:
            return np.asarray(h5[key], dtype=float).reshape(-1), key
    raise ValueError(f"Не найден массив {label}. Проверены: {', '.join(candidates)}")


def read_h5(path: Path):
    # First paths are the real paths found in the user's sample file.
    with h5py.File(path, "r") as f:
        energy, ep = get_first_dataset(f, [
            "entry/instrument/monochromator/actual_excitation_energy",
            "entry/instrument/monochromator/set_excitation_energy",
            "entry/tey_sample_data/energy",
            "entry/tfy_sample_data/energy",
        ], "Energy")
        tey, tp = get_first_dataset(f, [
            "entry/instrument/tey_sample_picoampermeter/tey_sample",
            "entry/tey_sample_data/Current",
        ], "TEY Current")
        tfy, fp = get_first_dataset(f, [
            "entry/instrument/tfy_ketek_detector/tfy_total_counts",
            "entry/tfy_sample_data/Total counts",
        ], "TFY Total counts")
        if not (len(energy) == len(tey) == len(tfy)):
            raise ValueError(f"Размеры массивов не совпадают: Energy={len(energy)}, TEY={len(tey)}, TFY={len(tfy)}")
        if not len(energy):
            raise ValueError("Массивы данных пустые")
        return energy, tey, tfy, (ep, tp, fp)


def make_origin_app():
    try:
        import win32com.client
        return win32com.client.Dispatch("Origin.ApplicationSI")
    except Exception as e:
        raise RuntimeError("Не удалось подключиться к OriginPro 2024 через COM. Проверьте, что Origin установлен и зарегистрирован в Windows. Подробности: " + str(e))


def put_triplet(origin, book, sheet, energy, tey, tfy):
    # COM PutWorksheet expects the full worksheet name and a 2D array.
    full_name = f"[{book}]{sheet}"
    data = np.column_stack((energy, tey, tfy)).tolist()
    ok = origin.PutWorksheet(full_name, data, 0, 0)
    if ok is False:
        raise RuntimeError(f"Origin не смог записать данные в {full_name}")
    # Set column Long Names and designate X/Y/Y roles.
    safe_labels = ["Energy (eV)", "TEY Current (A)", "TFY Total counts"]
    origin.LT_execute(f'win -a {book}; layer -s {sheet.replace("Sheet", "") if sheet.startswith("Sheet") and sheet[5:].isdigit() else 1};')
    for i, label in enumerate(safe_labels, 1):
        origin.LT_execute(f'col({i})[L]$="{label}";')
    origin.LT_execute('wks.col1.type=4; wks.col2.type=1; wks.col3.type=1;')
    return full_name


def create_line_graph(origin, worksheet_full_name, graph_title, y_col):
    """Create one ordinary XY line graph: col 1 is X, y_col is Y."""
    graph_name = clean_name(graph_title)
    gp_name = origin.CreatePage(3, graph_name, "line")
    wks = origin.FindWorksheet(worksheet_full_name)
    gp = origin.FindGraphPage(gp_name)
    if wks is None or gp is None:
        raise RuntimeError(f"Не удалось получить COM-объекты для графика {graph_name}")
    layer = gp.Layers(0)
    dr = wks.NewDataRange
    dr.Add("X", wks, 0, 0, -1, 0)
    dr.Add("Y", wks, 0, y_col, -1, y_col)
    layer.DataPlots.Add(dr, 200)  # 200 = line plot
    return gp_name


def create_workbook(origin, book_name, items):
    """Create one workbook; each input file is put on its own worksheet."""
    book = origin.CreatePage(2, clean_name(book_name), "origin")
    graph_errors = []
    for idx, (path, energy, tey, tfy, _paths) in enumerate(items):
        if idx == 0:
            sheet = "Sheet1"
            # Ensure exactly three columns in the first sheet.
            origin.LT_execute(f'win -a {book}; wks.ncols=3;')
        else:
            sheet = f"Sheet{idx + 1}"
            origin.LT_execute(f'win -a {book}; newsheet name:={sheet} cols:=3;')
        full = put_triplet(origin, book, sheet, energy, tey, tfy)
        stem = path.stem
        try:
            g1 = create_line_graph(origin, full, "TEY_" + stem, 1)
            origin.LT_execute(f'win -a {g1};')
        except Exception as e:
            graph_errors.append(f"{stem} / TEY: {e}")
        try:
            g2 = create_line_graph(origin, full, "TFY_" + stem, 2)
            origin.LT_execute(f'win -a {g2};')
        except Exception as e:
            graph_errors.append(f"{stem} / TFY: {e}")
    return book, graph_errors


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("790x560")
        self.minsize(720, 520)
        self.folder = tk.StringVar()
        self.mode = tk.StringVar(value="one")
        self.status = tk.StringVar(value="Выберите папку с H5-файлами.")
        self._build()

    def _build(self):
        root = ttk.Frame(self, padding=18); root.pack(fill="both", expand=True)
        ttk.Label(root, text=APP_TITLE, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(root, text="Импорт TEY / TFY и построение отдельных спектров", foreground="#555").pack(anchor="w", pady=(2, 16))
        ttk.Label(root, text="Папка с файлами .h5 / .hdf5:").pack(anchor="w")
        line = ttk.Frame(root); line.pack(fill="x", pady=(5, 14))
        ttk.Entry(line, textvariable=self.folder).pack(side="left", fill="x", expand=True)
        ttk.Button(line, text="Обзор…", command=self.choose_folder).pack(side="left", padx=(8, 0))
        ttk.Label(root, text="Размещение данных в Origin:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Radiobutton(root, text="Одна книга Origin: каждый H5 на отдельном Sheet (3 колонки)", variable=self.mode, value="one").pack(anchor="w", pady=4)
        ttk.Radiobutton(root, text="Отдельная книга Origin для каждого H5 (по одному Sheet)", variable=self.mode, value="separate").pack(anchor="w", pady=4)
        ttk.Separator(root).pack(fill="x", pady=14)
        ttk.Label(root, text="Для каждого H5 создаются:", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(root, text="Sheet: Energy (X), TEY Current (Y), TFY Total counts (Y).\nГрафик 1: Energy vs TEY Current.\nГрафик 2: Energy vs TFY Total counts.", justify="left").pack(anchor="w", pady=(5, 12))
        self.run_btn = ttk.Button(root, text="Импортировать в OriginPro 2024", command=self.run)
        self.run_btn.pack(anchor="w", ipadx=12, ipady=5)
        self.log = tk.Text(root, height=12, wrap="word", state="disabled", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, pady=(14, 8))
        ttk.Label(root, textvariable=self.status, foreground="#444").pack(anchor="w")

    def choose_folder(self):
        p = filedialog.askdirectory(title="Выберите папку с H5-файлами")
        if p: self.folder.set(p)

    def write_log(self, msg):
        self.log.configure(state="normal"); self.log.insert("end", msg + "\n"); self.log.see("end"); self.log.configure(state="disabled"); self.update_idletasks()

    def run(self):
        folder = Path(self.folder.get().strip().strip('"'))
        if not folder.is_dir():
            messagebox.showwarning(APP_TITLE, "Сначала выберите существующую папку."); return
        files = sorted(set([*folder.glob("*.h5"), *folder.glob("*.hdf5"), *folder.glob("*.H5"), *folder.glob("*.HDF5")]))
        if not files:
            messagebox.showinfo(APP_TITLE, "В выбранной папке не найдены файлы .h5 или .hdf5."); return
        self.run_btn.configure(state="disabled"); self.status.set("Чтение H5-файлов…")
        self.write_log(f"Найдено файлов: {len(files)}")
        good = []
        for p in files:
            try:
                x, y1, y2, paths = read_h5(p); good.append((p, x, y1, y2, paths))
                self.write_log(f"OK  {p.name}: {len(x)} точек")
            except Exception as e:
                self.write_log(f"ПРОПУСК  {p.name}: {e}")
        if not good:
            self.run_btn.configure(state="normal"); self.status.set("Нет файлов, пригодных для импорта.")
            messagebox.showerror(APP_TITLE, "Не удалось прочитать подходящие H5. Подробности в журнале."); return
        try:
            origin = make_origin_app(); origin.Visible = 1
            # Do not clear the user's current Origin project automatically.
            warnings = []
            if self.mode.get() == "one":
                book, warns = create_workbook(origin, "H5_Spectra_All", good)
                self.write_log(f"Создана одна книга: {book}; листов: {len(good)}")
                warnings.extend(warns)
            else:
                for item in good:
                    p = item[0]
                    book, warns = create_workbook(origin, p.stem, [item])
                    self.write_log(f"Создана отдельная книга: {book}")
                    warnings.extend(warns)
            self.status.set(f"Импортировано файлов: {len(good)}")
            if warnings:
                for w in warnings: self.write_log("ОШИБКА ГРАФИКА: " + w)
                messagebox.showwarning(APP_TITLE, "Данные импортированы. Для некоторых графиков Origin вернул ошибку; подробности в журнале.")
            else:
                messagebox.showinfo(APP_TITLE, f"Импорт завершён. Файлов: {len(good)}. Для каждого файла созданы отдельные графики TEY и FY.")
        except Exception as e:
            self.status.set("Ошибка импорта в Origin."); self.write_log("ОШИБКА ORIGIN: " + str(e)); self.write_log(traceback.format_exc())
            messagebox.showerror(APP_TITLE, str(e))
        finally:
            self.run_btn.configure(state="normal")


if __name__ == "__main__":
    try: App().mainloop()
    except Exception as exc:
        try: messagebox.showerror(APP_TITLE, str(exc))
        except Exception: print(exc, file=sys.stderr)
