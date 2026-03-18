from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd

YEAR_RE = re.compile(r"^(19|20)\d{2}$")


@dataclass
class TableConfig:
    file_path: Path
    sheet_name: str
    header_row: int
    score: int
    df: pd.DataFrame
    use_table: bool = True
    selected_columns: set[str] = field(default_factory=set)
    row_key: str | None = None
    selected_rows: set[str] = field(default_factory=set)

    @property
    def table_id(self) -> str:
        return f"{self.file_path.name}::{self.sheet_name}::h{self.header_row}"

    @property
    def determinant(self) -> str:
        base = self.file_path.stem.strip().replace(" ", "_")
        sheet = self.sheet_name.strip().replace(" ", "_")
        return f"{base}__{sheet}".lower()


def is_year_col(col: object) -> bool:
    return bool(YEAR_RE.match(str(col).strip()))


def norm_col(col: object) -> str:
    return str(col).strip().lower()


def find_col(columns: list[object], aliases: list[str]) -> str | None:
    lookup = {norm_col(c): str(c) for c in columns}
    for a in aliases:
        if a.lower() in lookup:
            return lookup[a.lower()]
    return None


def detect_table_candidates(file_path: Path, max_rows: int = 80) -> list[tuple[str, int, int]]:
    candidates: list[tuple[str, int, int]] = []
    try:
        xls = pd.ExcelFile(file_path)
    except Exception:
        return candidates

    for sheet in xls.sheet_names:
        try:
            raw = pd.read_excel(file_path, sheet_name=sheet, header=None, nrows=max_rows)
        except Exception:
            continue

        for i in range(len(raw)):
            row = [str(v).strip() for v in raw.iloc[i].tolist() if pd.notna(v)]
            if not row:
                continue
            row_low = [v.lower() for v in row]

            has_nuts = any(x in row_low for x in ["nuts", "geo (codes)", "region code"])
            has_name = any(x in row_low for x in ["name", "geo (labels)", "region name"])
            year_count = sum(1 for x in row if is_year_col(x))

            score = int(has_nuts) * 5 + int(has_name) * 5 + min(year_count, 8)
            if score >= 7:
                candidates.append((sheet, i, score))

    best_per_sheet: dict[str, tuple[str, int, int]] = {}
    for c in candidates:
        sheet = c[0]
        prev = best_per_sheet.get(sheet)
        if prev is None or c[2] > prev[2]:
            best_per_sheet[sheet] = c

    return sorted(best_per_sheet.values(), key=lambda x: (-x[2], x[0], x[1]))


def load_table(file_path: Path, sheet_name: str, header_row: int) -> pd.DataFrame:
    df = pd.read_excel(file_path, sheet_name=sheet_name, header=header_row)
    df = df.dropna(axis=1, how="all").dropna(axis=0, how="all")
    df.columns = [str(c).strip() for c in df.columns]
    return df.reset_index(drop=True)


def to_numeric(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series.astype(str).str.replace(",", ".", regex=False), errors="coerce")


def build_long_from_table(cfg: TableConfig) -> tuple[pd.DataFrame, str | None]:
    if not cfg.use_table:
        return pd.DataFrame(), None

    if not cfg.selected_columns:
        return pd.DataFrame(), f"SKIP {cfg.file_path.name}/{cfg.sheet_name}: no selected columns"

    df = cfg.df.copy()
    all_cols = [c for c in df.columns if c in cfg.selected_columns]
    if not all_cols:
        return pd.DataFrame(), f"SKIP {cfg.file_path.name}/{cfg.sheet_name}: selected columns are unavailable"

    df = df[all_cols].copy()

    if cfg.row_key and cfg.row_key in df.columns and cfg.selected_rows:
        keep = {x.strip() for x in cfg.selected_rows}
        df = df[df[cfg.row_key].astype(str).str.strip().isin(keep)]

    year_cols = [c for c in df.columns if is_year_col(c)]
    nuts_col = find_col(list(df.columns), ["NUTS", "Geo (Codes)", "region code"])
    region_col = find_col(list(df.columns), ["Name", "Geo (Labels)", "region name"])

    if year_cols and nuts_col and region_col:
        melted = df.melt(
            id_vars=[nuts_col, region_col],
            value_vars=year_cols,
            var_name="year",
            value_name="value",
        ).rename(columns={nuts_col: "nuts", region_col: "region_name"})
        melted["year"] = pd.to_numeric(melted["year"], errors="coerce").astype("Int64")
        melted["value"] = to_numeric(melted["value"])
        melted = melted.dropna(subset=["year", "value"])
        melted["nuts"] = melted["nuts"].astype(str).str.strip().str.upper()
        melted["region_name"] = melted["region_name"].astype(str).str.strip()
        melted["determinant"] = cfg.determinant
        melted["source_file"] = cfg.file_path.name
        melted["source_sheet"] = cfg.sheet_name
        return melted[[
            "nuts",
            "region_name",
            "determinant",
            "year",
            "value",
            "source_file",
            "source_sheet",
        ]], None

    raw = df.copy()
    raw.columns = [f"col_{i+1}_{c}" for i, c in enumerate(raw.columns)]
    raw["source_file"] = cfg.file_path.name
    raw["source_sheet"] = cfg.sheet_name
    raw["determinant"] = cfg.determinant
    return raw, f"WARN {cfg.file_path.name}/{cfg.sheet_name}: exported as raw rows (no NUTS/Name/year structure)"


def to_layout(long_df: pd.DataFrame, layout: str) -> pd.DataFrame:
    if long_df.empty:
        return long_df

    if layout == "tidy":
        return long_df

    required = {"nuts", "region_name", "determinant", "year", "value"}
    if not required.issubset(long_df.columns):
        return long_df

    if layout == "panel":
        return (
            long_df.pivot_table(
                index=["nuts", "region_name", "year"],
                columns="determinant",
                values="value",
                aggfunc="first",
            )
            .reset_index()
            .sort_values(["nuts", "year"], kind="stable")
        )

    wide = (
        long_df.pivot_table(
            index=["nuts", "region_name", "determinant"],
            columns="year",
            values="value",
            aggfunc="first",
        )
        .reset_index()
        .sort_values(["nuts", "determinant"], kind="stable")
    )
    year_cols = sorted([c for c in wide.columns if isinstance(c, int)])
    return wide[["nuts", "region_name", "determinant"] + year_cols]


class MergeUI(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Excel Merge Studio")
        self.geometry("1480x900")
        self.minsize(1220, 760)

        self.table_map: dict[str, TableConfig] = {}
        self.current_table_id: str | None = None

        self._style()
        self._build_layout()
        self._autoload_input_files()

    def _style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        bg = "#f5f7fb"
        card = "#ffffff"
        accent = "#1262b3"
        text = "#11243a"
        muted = "#53657d"

        self.configure(bg=bg)
        style.configure("App.TFrame", background=bg)
        style.configure("Card.TLabelframe", background=card, foreground=text)
        style.configure("Card.TLabelframe.Label", background=card, foreground=text, font=("Segoe UI", 10, "bold"))
        style.configure("App.TLabel", background=bg, foreground=text, font=("Segoe UI", 10))
        style.configure("Hint.TLabel", background=bg, foreground=muted, font=("Segoe UI", 9))
        style.configure("Accent.TButton", font=("Segoe UI", 10, "bold"))
        style.map("Accent.TButton", background=[("!disabled", accent)], foreground=[("!disabled", "white")])

    def _build_layout(self) -> None:
        root = ttk.Frame(self, style="App.TFrame", padding=12)
        root.pack(fill=tk.BOTH, expand=True)

        top = ttk.Frame(root, style="App.TFrame")
        top.pack(fill=tk.X, pady=(0, 8))
        ttk.Label(top, text="Excel Merge Studio", style="App.TLabel", font=("Segoe UI", 16, "bold")).pack(anchor="w")
        ttk.Label(
            top,
            text="1) Načítaj Excel súbory  2) Skontroluj detegované tabuľky  3) Vyber stĺpce/riadky  4) Spusti merge",
            style="Hint.TLabel",
        ).pack(anchor="w")

        content = ttk.PanedWindow(root, orient=tk.HORIZONTAL)
        content.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(content, style="App.TFrame")
        right = ttk.Frame(content, style="App.TFrame")
        content.add(left, weight=1)
        content.add(right, weight=3)

        self._build_left(left)
        self._build_right(right)

        bottom = ttk.LabelFrame(root, text="Výstup", style="Card.TLabelframe", padding=8)
        bottom.pack(fill=tk.X, pady=(8, 0))

        self.output_var = tk.StringVar(value=str(Path("output") / "merged_ui.xlsx"))
        self.layout_var = tk.StringVar(value="panel")

        ttk.Label(bottom, text="Súbor:", style="App.TLabel").grid(row=0, column=0, sticky="w", padx=(2, 6))
        ttk.Entry(bottom, textvariable=self.output_var, width=60).grid(row=0, column=1, sticky="w")
        ttk.Button(bottom, text="Vybrať", command=self._choose_output).grid(row=0, column=2, padx=8)

        ttk.Label(bottom, text="Layout:", style="App.TLabel").grid(row=0, column=3, sticky="w", padx=(12, 6))
        ttk.Combobox(bottom, textvariable=self.layout_var, values=["panel", "wide_det_year", "tidy"], state="readonly", width=16).grid(row=0, column=4, sticky="w")
        ttk.Button(bottom, text="Spustiť Merge", style="Accent.TButton", command=self._run_merge).grid(row=0, column=5, padx=(14, 0))

    def _build_left(self, parent: ttk.Frame) -> None:
        files_box = ttk.LabelFrame(parent, text="Excel súbory", style="Card.TLabelframe", padding=8)
        files_box.pack(fill=tk.BOTH, expand=False, pady=(0, 8))

        tools = ttk.Frame(files_box)
        tools.pack(fill=tk.X)
        ttk.Button(tools, text="Pridať súbory", command=self._add_files).pack(side=tk.LEFT)
        ttk.Button(tools, text="Vyčistiť", command=self._clear_all).pack(side=tk.LEFT, padx=6)
        ttk.Button(tools, text="Detegovať tabuľky", command=self._scan_tables).pack(side=tk.LEFT)

        self.files_list = tk.Listbox(files_box, height=8)
        self.files_list.pack(fill=tk.BOTH, expand=True, pady=(8, 0))

        tables_box = ttk.LabelFrame(parent, text="Detegované tabuľky", style="Card.TLabelframe", padding=8)
        tables_box.pack(fill=tk.BOTH, expand=True)

        self.tables_tree = ttk.Treeview(
            tables_box,
            columns=("use", "file", "sheet", "header", "size", "score"),
            show="headings",
            height=18,
        )
        for col, txt, w in [
            ("use", "Use", 50),
            ("file", "Súbor", 210),
            ("sheet", "Sheet", 110),
            ("header", "Header", 70),
            ("size", "Riadky x Stĺpce", 130),
            ("score", "Score", 60),
        ]:
            self.tables_tree.heading(col, text=txt)
            self.tables_tree.column(col, width=w, anchor="center" if col in {"use", "header", "score"} else "w")
        self.tables_tree.pack(fill=tk.BOTH, expand=True)
        self.tables_tree.bind("<<TreeviewSelect>>", self._on_table_select)
        self.tables_tree.bind("<Double-1>", self._toggle_selected_table)

        ttk.Label(
            tables_box,
            text="Dvojklik na riadok prepne Use [x]/[ ]",
            style="Hint.TLabel",
        ).pack(anchor="w", pady=(6, 0))

    def _build_right(self, parent: ttk.Frame) -> None:
        notebook = ttk.Notebook(parent)
        notebook.pack(fill=tk.BOTH, expand=True)

        preview_tab = ttk.Frame(notebook)
        columns_tab = ttk.Frame(notebook)
        rows_tab = ttk.Frame(notebook)
        log_tab = ttk.Frame(notebook)

        notebook.add(preview_tab, text="Náhľad tabuľky")
        notebook.add(columns_tab, text="Výber stĺpcov")
        notebook.add(rows_tab, text="Výber riadkov")
        notebook.add(log_tab, text="Log")

        self.preview_tree = ttk.Treeview(preview_tab, show="headings")
        self.preview_tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        c_top = ttk.Frame(columns_tab)
        c_top.pack(fill=tk.X, padx=8, pady=(8, 4))
        ttk.Button(c_top, text="Vybrať všetko", command=self._select_all_columns).pack(side=tk.LEFT)
        ttk.Button(c_top, text="Len roky", command=self._select_year_columns).pack(side=tk.LEFT, padx=6)
        ttk.Button(c_top, text="Zrušiť výber", command=self._clear_column_selection).pack(side=tk.LEFT)
        ttk.Label(c_top, text="Tip: Ctrl/Shift pre multivýber", style="Hint.TLabel").pack(side=tk.LEFT, padx=10)

        self.columns_list = tk.Listbox(columns_tab, selectmode=tk.EXTENDED)
        self.columns_list.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))
        self.columns_list.bind("<<ListboxSelect>>", self._on_columns_change)

        r_top = ttk.Frame(rows_tab)
        r_top.pack(fill=tk.X, padx=8, pady=(8, 6))
        ttk.Label(r_top, text="Filter podľa stĺpca:", style="App.TLabel").pack(side=tk.LEFT)
        self.row_key_var = tk.StringVar()
        self.row_key_combo = ttk.Combobox(r_top, textvariable=self.row_key_var, state="readonly", width=30)
        self.row_key_combo.pack(side=tk.LEFT, padx=8)
        self.row_key_combo.bind("<<ComboboxSelected>>", self._reload_row_values)
        ttk.Button(r_top, text="Vybrať všetky riadky", command=self._select_all_rows).pack(side=tk.LEFT, padx=6)
        ttk.Button(r_top, text="Vyčistiť filter", command=self._clear_row_filter).pack(side=tk.LEFT)

        self.rows_list = tk.Listbox(rows_tab, selectmode=tk.EXTENDED)
        self.rows_list.pack(fill=tk.BOTH, expand=True, padx=8, pady=(0, 8))
        self.rows_list.bind("<<ListboxSelect>>", self._on_rows_change)

        self.log_text = tk.Text(log_tab, wrap="word")
        self.log_text.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

    def _log(self, text: str) -> None:
        self.log_text.insert(tk.END, text + "\n")
        self.log_text.see(tk.END)

    def _add_files(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Vyber Excel súbory",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls")],
        )
        for p in paths:
            pth = Path(p)
            if str(pth) not in self.files_list.get(0, tk.END):
                self.files_list.insert(tk.END, str(pth))

    def _autoload_input_files(self) -> None:
        for p in sorted(Path("input").glob("*.xlsx")):
            self.files_list.insert(tk.END, str(p.resolve()))

    def _clear_all(self) -> None:
        self.files_list.delete(0, tk.END)
        self.tables_tree.delete(*self.tables_tree.get_children())
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.columns_list.delete(0, tk.END)
        self.rows_list.delete(0, tk.END)
        self.row_key_combo["values"] = []
        self.table_map.clear()
        self.current_table_id = None

    def _scan_tables(self) -> None:
        files = [Path(p) for p in self.files_list.get(0, tk.END)]
        if not files:
            messagebox.showwarning("Info", "Pridaj aspoň jeden Excel súbor.")
            return

        self.tables_tree.delete(*self.tables_tree.get_children())
        self.table_map.clear()

        for file_path in files:
            candidates = detect_table_candidates(file_path)
            if not candidates:
                candidates = [("0", 0, 1)]
                self._log(f"WARN {file_path.name}: fallback to sheet=0/header=0")

            for sheet, header, score in candidates:
                try:
                    actual_sheet: str | int = 0 if sheet == "0" else sheet
                    df = load_table(file_path, actual_sheet, header)
                except Exception as exc:
                    self._log(f"ERR  {file_path.name}/{actual_sheet}: {exc}")
                    continue

                cfg = TableConfig(
                    file_path=file_path,
                    sheet_name=sheet,
                    header_row=header,
                    score=score,
                    df=df,
                )
                cfg.selected_columns = set(df.columns)
                cfg.row_key = find_col(list(df.columns), ["NUTS", "Geo (Codes)", "Name", "Geo (Labels)"])

                self.table_map[cfg.table_id] = cfg
                self.tables_tree.insert(
                    "",
                    tk.END,
                    iid=cfg.table_id,
                    values=(
                        "[x]",
                        file_path.name,
                        str(actual_sheet),
                        header,
                        f"{len(df)} x {len(df.columns)}",
                        score,
                    ),
                )

        self._log(f"INFO Detegovaných tabuliek: {len(self.table_map)}")

    def _toggle_selected_table(self, _event=None) -> None:
        sel = self.tables_tree.selection()
        if not sel:
            return
        table_id = sel[0]
        cfg = self.table_map.get(table_id)
        if not cfg:
            return
        cfg.use_table = not cfg.use_table
        current = list(self.tables_tree.item(table_id, "values"))
        current[0] = "[x]" if cfg.use_table else "[ ]"
        self.tables_tree.item(table_id, values=current)

    def _on_table_select(self, _event=None) -> None:
        sel = self.tables_tree.selection()
        if not sel:
            return
        self.current_table_id = sel[0]
        cfg = self.table_map[self.current_table_id]
        self._load_preview(cfg)
        self._load_columns(cfg)
        self._load_row_controls(cfg)

    def _load_preview(self, cfg: TableConfig) -> None:
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.preview_tree["columns"] = list(cfg.df.columns)

        for col in cfg.df.columns:
            self.preview_tree.heading(col, text=col)
            self.preview_tree.column(col, width=140, anchor="w")

        for _, row in cfg.df.head(120).iterrows():
            values = ["" if pd.isna(v) else str(v) for v in row.tolist()]
            self.preview_tree.insert("", tk.END, values=values)

    def _load_columns(self, cfg: TableConfig) -> None:
        self.columns_list.delete(0, tk.END)
        for col in cfg.df.columns:
            self.columns_list.insert(tk.END, col)

        for i, col in enumerate(cfg.df.columns):
            if col in cfg.selected_columns:
                self.columns_list.selection_set(i)

    def _load_row_controls(self, cfg: TableConfig) -> None:
        values = [str(c) for c in cfg.df.columns]
        self.row_key_combo["values"] = values
        if cfg.row_key in values:
            self.row_key_var.set(cfg.row_key)
        else:
            self.row_key_var.set(values[0] if values else "")
            cfg.row_key = self.row_key_var.get() if values else None

        self._reload_row_values()

    def _reload_row_values(self, _event=None) -> None:
        if not self.current_table_id:
            return
        cfg = self.table_map[self.current_table_id]
        key = self.row_key_var.get().strip()
        cfg.row_key = key if key else None

        self.rows_list.delete(0, tk.END)
        if not key or key not in cfg.df.columns:
            return

        uniques = sorted({str(v).strip() for v in cfg.df[key].dropna().astype(str) if str(v).strip()})
        for v in uniques:
            self.rows_list.insert(tk.END, v)

        if cfg.selected_rows:
            for i, v in enumerate(uniques):
                if v in cfg.selected_rows:
                    self.rows_list.selection_set(i)
        else:
            for i in range(len(uniques)):
                self.rows_list.selection_set(i)

    def _on_columns_change(self, _event=None) -> None:
        if not self.current_table_id:
            return
        cfg = self.table_map[self.current_table_id]
        selected = {self.columns_list.get(i) for i in self.columns_list.curselection()}
        cfg.selected_columns = selected

    def _on_rows_change(self, _event=None) -> None:
        if not self.current_table_id:
            return
        cfg = self.table_map[self.current_table_id]
        selected = {self.rows_list.get(i) for i in self.rows_list.curselection()}
        cfg.selected_rows = selected

    def _select_all_columns(self) -> None:
        if not self.current_table_id:
            return
        self.columns_list.selection_set(0, tk.END)
        self._on_columns_change()

    def _select_year_columns(self) -> None:
        if not self.current_table_id:
            return
        cfg = self.table_map[self.current_table_id]
        self.columns_list.selection_clear(0, tk.END)
        for i, col in enumerate(cfg.df.columns):
            if is_year_col(col) or norm_col(col) in {"nuts", "geo (codes)", "name", "geo (labels)"}:
                self.columns_list.selection_set(i)
        self._on_columns_change()

    def _clear_column_selection(self) -> None:
        if not self.current_table_id:
            return
        self.columns_list.selection_clear(0, tk.END)
        self._on_columns_change()

    def _select_all_rows(self) -> None:
        if not self.current_table_id:
            return
        self.rows_list.selection_set(0, tk.END)
        self._on_rows_change()

    def _clear_row_filter(self) -> None:
        if not self.current_table_id:
            return
        self.rows_list.selection_clear(0, tk.END)
        self._on_rows_change()

    def _choose_output(self) -> None:
        out = filedialog.asksaveasfilename(
            title="Výstupný súbor",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=Path(self.output_var.get()).name,
        )
        if out:
            self.output_var.set(out)

    def _run_merge(self) -> None:
        if not self.table_map:
            messagebox.showwarning("Info", "Najprv deteguj tabuľky.")
            return

        frames: list[pd.DataFrame] = []
        logs: list[str] = []

        for cfg in self.table_map.values():
            if not cfg.use_table:
                continue
            df, warn = build_long_from_table(cfg)
            if warn:
                logs.append(warn)
            if not df.empty:
                frames.append(df)
                logs.append(f"OK   {cfg.file_path.name}/{cfg.sheet_name}: {len(df)} rows")

        if not frames:
            messagebox.showerror("Chyba", "Po filtrovaní nevznikli žiadne dáta na merge.")
            return

        long_df = pd.concat(frames, ignore_index=True)
        layout = self.layout_var.get().strip()
        out_df = to_layout(long_df, layout)

        out_path = Path(self.output_var.get()).resolve()
        out_path.parent.mkdir(parents=True, exist_ok=True)

        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            out_df.to_excel(writer, sheet_name="output", index=False)
            long_df.to_excel(writer, sheet_name="long_base", index=False)
            pd.DataFrame({"log": logs}).to_excel(writer, sheet_name="log", index=False)

        for line in logs:
            self._log(line)
        self._log(f"HOTOVO: {out_path}")
        self._log(f"Rows output: {len(out_df)}, rows long_base: {len(long_df)}")
        messagebox.showinfo("Hotovo", f"Merge súbor bol uložený:\n{out_path}")


if __name__ == "__main__":
    app = MergeUI()
    app.mainloop()
