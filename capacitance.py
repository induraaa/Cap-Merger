import os
import json
from pathlib import Path
from typing import List, Tuple
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import re


def natural_key(s: str):
    """Split string into list of text and ints for natural sort:
       'file10' > 'file2' is avoided."""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r'(\d+)', s)]


def path_name(p: str) -> str:
    return os.path.basename(p)


def path_folder(p: str) -> str:
    return os.path.dirname(p)


def path_mtime(p: str) -> float:
    try:
        return os.path.getmtime(p)
    except Exception:
        # Missing or inaccessible path → push to end
        return float("-inf")


DND_AVAILABLE = False
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES

    DND_AVAILABLE = True
except Exception:
    DND_AVAILABLE = False

import pandas as pd


def clean_column_name(filename: str, max_length: int = 35) -> str:
    """
    Extract a clean, readable column name from the filename.
    Removes common prefixes and file extensions.
    """
    # Remove path and get just the filename
    name = os.path.basename(filename)

    # Remove file extension
    name = os.path.splitext(name)[0]

    # Remove common prefixes
    prefixes_to_remove = ['cv-capacitor_', 'cv_capacitor_', 'capacitor_', 'cv-']
    for prefix in prefixes_to_remove:
        if name.lower().startswith(prefix.lower()):
            name = name[len(prefix):]
            break

    # If still too long, try to shorten intelligently
    if len(name) > max_length:
        # Try removing common suffixes like _DUT1, _DUT2, etc.
        name = re.sub(r'_DUT\d+$', '', name)

        # If still too long, truncate but keep beginning and end
        if len(name) > max_length:
            keep_start = max_length // 2
            keep_end = max_length - keep_start - 3  # 3 for "..."
            name = name[:keep_start] + "..." + name[-keep_end:]

    return name


# Data processing logic
def load_first_valid_table(xls_path: str) -> Tuple[pd.DataFrame, str]:
    engine = "xlrd" if xls_path.lower().endswith(".xls") else "openpyxl"
    xls = pd.ExcelFile(xls_path, engine=engine)

    for sheet_name in xls.sheet_names:
        try:
            df = xls.parse(sheet_name=sheet_name, header=0)
            df = df.loc[:, ~df.columns.astype(str).str.contains("^Unnamed", na=False)]
            if df.shape[1] >= 3:
                df2 = df.dropna(how="all").reset_index(drop=True)
                # Ensure first 3 columns have at least some data
                if not df2.iloc[:, : 3].dropna(how="all").empty:
                    return df2, sheet_name
        except Exception:
            continue

    raise ValueError("No suitable sheet with at least 3 non-empty columns found.")


def extract_A_and_C(df: pd.DataFrame, label: str) -> pd.DataFrame:
    A_series = df.iloc[:, 0].copy()
    C_series = df.iloc[:, 2].copy()
    out = pd.DataFrame({
        "Voltage_key": C_series,
        label: A_series
    })
    return out.dropna(subset=["Voltage_key"])


def merge_on_voltage(extracted: List[pd.DataFrame]) -> pd.DataFrame:
    merged = None
    for df in extracted:
        merged = df.copy() if merged is None else pd.merge(merged, df, on="Voltage_key", how="outer")
    try:
        merged = merged.sort_values(by="Voltage_key")
    except Exception:
        pass
    return merged


def apply_requested_names(merged: pd.DataFrame, original_filenames: List[str]) -> pd.DataFrame:
    """
    Rename columns using cleaned-up versions of the original filenames.
    """
    cols = merged.columns.tolist()
    new_names = {"Voltage_key": "Voltage (V)"}

    # Create mapping from old labels to new names
    file_index = 0
    for col in cols:
        if col == "Voltage_key":
            continue

        # Use the original filename for this column
        if file_index < len(original_filenames):
            clean_name = clean_column_name(original_filenames[file_index])
            new_names[col] = f"{clean_name} (F)"
            file_index += 1
        else:
            # Fallback if we run out of filenames
            new_names[col] = f"C{file_index + 1} (F)"
            file_index += 1

    return merged.rename(columns=new_names)


APP_TITLE = "CapMerger"
SETTINGS_FILE = "merge_voltage_gui_settings.json"


class MergeApp(tk.Tk if not DND_AVAILABLE else TkinterDnD.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)

        # Try to set icon, but don't crash if it's missing
        try:
            self.iconbitmap("merge.ico")
        except Exception:
            pass  # Icon file not found, continue without it

        self.geometry("1000x600")
        self.minsize(800, 500)
        # State
        self.file_paths: List[str] = []
        self.export_path: tk.StringVar = tk.StringVar(value=str(Path.cwd() / "merged_voltage_Cn. xlsx"))

        # Sorting state
        self.sort_by = tk.StringVar(value="Name (A→Z)")
        self.sort_order = tk.StringVar(value="Ascending")
        self._build_ui()
        # Load last settings (export path)
        self._load_settings()

    # UI Build
    def _build_ui(self):
        root = self

        # Top controls frame
        top = ttk.Frame(root)
        top.pack(fill="x", padx=12, pady=8)

        # Add Files & Clear
        add_btn = ttk.Button(top, text="Add Files…", command=self.on_add_files)
        add_btn.pack(side="left")

        remove_btn = ttk.Button(top, text="Remove Selected", command=self.on_remove_selected)
        remove_btn.pack(side="left", padx=(8, 0))

        clear_btn = ttk.Button(top, text="Clear List", command=self.on_clear_list)
        clear_btn.pack(side="left", padx=(8, 0))

        # Export path controls
        export_lbl = ttk.Label(top, text="Export to:")
        export_lbl.pack(side="left", padx=(20, 4))

        export_entry = ttk.Entry(top, textvariable=self.export_path, width=50)
        export_entry.pack(side="left", fill="x", expand=True)

        export_browse = ttk.Button(top, text="Browse…", command=self.on_browse_export)
        export_browse.pack(side="left", padx=(8, 0))

        # Sorting controls
        sort_lbl = ttk.Label(top, text="Sort by:")
        sort_lbl.pack(side="left", padx=(16, 4))

        sort_choices = [
            "Name (A→Z)",
            "Name (Z→A)",
            "Natural Name (A→Z)",
            "Natural Name (Z→A)",
            "Date Modified (Newest)",
            "Date Modified (Oldest)",
            "Folder + Name (A→Z)",
            "Folder + Name (Z→A)",
        ]
        self.sort_by_cb = ttk.Combobox(top, values=sort_choices,
                                       textvariable=self.sort_by, width=22, state="readonly")
        self.sort_by_cb.pack(side="left", padx=(0, 6))
        self.sort_by_cb.bind("<<ComboboxSelected>>", lambda e: self.on_sort_now())

        sort_btn = ttk.Button(top, text="Sort", command=self.on_sort_now)
        sort_btn.pack(side="left", padx=(4, 0))

        # Drop zone + File list
        mid = ttk.Frame(root)
        mid.pack(fill="both", expand=True, padx=12, pady=(4, 8))

        # Drop zone
        drop_frame = ttk.LabelFrame(mid, text="Drop zone")
        drop_frame.pack(side="left", fill="both", expand=True, padx=(0, 8))

        drop_text = (
            "Drag & Drop files here (Excel . xls / .xlsx)\n"
            "or use the 'Add Files…' button."
        )
        self.drop_label = ttk.Label(drop_frame, text=drop_text, anchor="center")
        self.drop_label.pack(fill="both", expand=True, padx=8, pady=8)

        if DND_AVAILABLE:
            self.drop_label.drop_target_register(DND_FILES)
            self.drop_label.dnd_bind("<<Drop>>", self.on_drop_files)
        else:
            # Indicate DnD not available
            self.drop_label.configure(text=drop_text + "\n\n(Drag & drop requires 'tkinterdnd2' package. )")

        # File list
        list_frame = ttk.LabelFrame(mid, text="Files to merge (order = column order)")
        list_frame.pack(side="right", fill="both", expand=True)

        self.listbox = tk.Listbox(list_frame, selectmode=tk.EXTENDED)
        self.listbox.pack(fill="both", expand=True, padx=8, pady=(8, 4))

        # Move Up/Down (optional reordering)
        move_frame = ttk.Frame(list_frame)
        move_frame.pack(fill="x", padx=8, pady=(0, 8))
        up_btn = ttk.Button(move_frame, text="Move Up", command=self.on_move_up)
        down_btn = ttk.Button(move_frame, text="Move Down", command=self.on_move_down)
        up_btn.pack(side="left")
        down_btn.pack(side="left", padx=(8, 0))

        # Status / Log
        log_frame = ttk.LabelFrame(root, text="Status")
        log_frame.pack(fill="both", expand=False, padx=12, pady=(0, 8))
        self.log_text = tk.Text(log_frame, height=10)
        self.log_text.pack(fill="both", expand=True, padx=8, pady=8)
        self._log("Ready.")

        # Bottom bar:  Merge button
        bottom = ttk.Frame(root)
        bottom.pack(fill="x", padx=12, pady=(0, 12))
        merge_btn = ttk.Button(bottom, text="Merge and Export", command=self.on_merge_and_export)
        merge_btn.pack(side="right")

    def _resync_listbox(self):
        """Replace listbox content with current self.file_paths."""
        try:
            self.listbox.delete(0, "end")
            for p in self.file_paths:
                self.listbox.insert("end", p)
        except Exception:
            # non-fatal UI refresh issues shouldn't break the app
            pass

    def on_sort_now(self):
        """
        Sort self.file_paths based on the current combobox selection (self.sort_by/self.sort_by_cb)
        and refresh the listbox.
        """
        if not getattr(self, "file_paths", None):
            return

        # Try both sources for the selected mode
        mode = None
        try:
            mode = self.sort_by.get()
        except Exception:
            pass
        if not mode:
            try:
                mode = self.sort_by_cb.get()
            except Exception:
                mode = "Name (A→Z)"  # default

        # Apply sort
        if mode == "Name (A→Z)":
            self.file_paths.sort(key=lambda p: path_name(p).lower())
        elif mode == "Name (Z→A)":
            self.file_paths.sort(key=lambda p: path_name(p).lower(), reverse=True)
        elif mode == "Natural Name (A→Z)":
            self.file_paths.sort(key=lambda p: natural_key(path_name(p)))
        elif mode == "Natural Name (Z→A)":
            self.file_paths.sort(key=lambda p: natural_key(path_name(p)), reverse=True)
        elif mode == "Date Modified (Newest)":
            self.file_paths.sort(key=lambda p: path_mtime(p), reverse=True)
        elif mode == "Date Modified (Oldest)":
            self.file_paths.sort(key=lambda p: path_mtime(p))
        elif mode == "Folder + Name (A→Z)":
            self.file_paths.sort(key=lambda p: (path_folder(p).lower(), path_name(p).lower()))
        elif mode == "Folder + Name (Z→A)":
            self.file_paths.sort(key=lambda p: (path_folder(p).lower(), path_name(p).lower()), reverse=True)
        else:
            # Fallback:  by name
            self.file_paths.sort(key=lambda p: path_name(p).lower())

        # Refresh UI
        self._resync_listbox()
        try:
            self._log(f"Sorted by:  {mode}")
        except Exception:
            pass

    # Event Handler
    def _log(self, msg: str):
        self.log_text.insert("end", msg + "\n")
        self.log_text.see("end")
        self.update_idletasks()

    def _save_settings(self):
        try:
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump({"export_path": self.export_path.get()}, f, indent=2)
        except Exception:
            pass

    def _load_settings(self):
        try:
            if Path(SETTINGS_FILE).exists():
                data = json.loads(Path(SETTINGS_FILE).read_text(encoding="utf-8"))
                if "export_path" in data:
                    self.export_path.set(data["export_path"])
        except Exception:
            pass

    def on_add_files(self):
        paths = filedialog.askopenfilenames(
            title="Select Excel files",
            filetypes=[("Excel files", "*.xls *.xlsx"), ("All files", "*.*")]
        )
        self._add_paths(paths)

    def on_drop_files(self, event):
        raw = event.data
        paths = self._split_dnd_paths(raw)
        self._add_paths(paths)

    @staticmethod
    def _split_dnd_paths(raw: str) -> List[str]:
        parts = []
        current = []
        in_brace = False
        for ch in raw:
            if ch == "{":
                in_brace = True
                current = []
            elif ch == "}":
                in_brace = False
                parts.append("".join(current))
            elif ch == " " and not in_brace:
                # delimiter
                pass
            else:
                current.append(ch)
        if not parts and raw:
            parts = raw.split()
        return parts

    def _add_paths(self, paths):
        added = 0
        for p in paths:
            p = p.strip()
            if not p:
                continue
            if not p.lower().endswith((".xls", ".xlsx")):
                self._log(f"[Skip] Not an Excel file: {p}")
                continue
            if p not in self.file_paths:
                self.file_paths.append(p)
                self.listbox.insert("end", p)
                added += 1
        if added:
            self._log(f"Added {added} file(s).")
        else:
            self._log("No new files added.")

        # Auto-apply current sort after adding files
        try:
            self.on_sort_now()
        except Exception:
            pass

    def on_remove_selected(self):
        selection = list(self.listbox.curselection())
        selection.sort(reverse=True)
        for idx in selection:
            path = self.listbox.get(idx)
            self.listbox.delete(idx)
            if path in self.file_paths:
                self.file_paths.remove(path)
        self._log(f"Removed {len(selection)} file(s).")

    def on_clear_list(self):
        self.listbox.delete(0, "end")
        self.file_paths.clear()
        self._log("Cleared file list.")

    def on_move_up(self):
        sel = list(self.listbox.curselection())
        if not sel:
            return
        for idx in sel:
            if idx == 0:
                continue
            text = self.listbox.get(idx)
            self.listbox.delete(idx)
            self.listbox.insert(idx - 1, text)
            self.file_paths.insert(idx - 1, self.file_paths.pop(idx))

        for idx in [i - 1 if i > 0 else 0 for i in sel]:
            self.listbox.selection_set(idx)
        self._log("Moved selection up.")

    def on_move_down(self):
        sel = list(self.listbox.curselection())
        if not sel:
            return

        for idx in reversed(sel):
            if idx >= self.listbox.size() - 1:
                continue
            text = self.listbox.get(idx)
            self.listbox.delete(idx)
            self.listbox.insert(idx + 1, text)
            self.file_paths.insert(idx + 1, self.file_paths.pop(idx))

        for idx in [i + 1 if i < self.listbox.size() else i for i in sel]:
            self.listbox.selection_set(idx)
        self._log("Moved selection down.")

    def on_browse_export(self):
        initial = self.export_path.get().strip() or str(Path.cwd() / "merged_voltage_Cn.xlsx")
        folder = filedialog.askdirectory(title="Choose export folder", mustexist=True)
        if folder:
            current_name = Path(initial).name if initial else "merged_voltage_Cn.xlsx"
            out_path = str(Path(folder) / current_name)
            self.export_path.set(out_path)
            self._log(f"Export path set to: {out_path}")

    def on_merge_and_export(self):
        try:
            out_path = self.export_path.get().strip()
            if not out_path:
                messagebox.showerror("Export path missing", "Please set an export file path.")
                return
            out_dir = Path(out_path).parent
            out_dir.mkdir(parents=True, exist_ok=True)

            if not self.file_paths:
                messagebox.showwarning("No files", "Please add Excel files to merge.")
                return

            extracted_tables: List[pd.DataFrame] = []
            log_rows: List[Tuple[str, str, str, str]] = []

            for p in self.file_paths:
                self._log(f"Reading: {p}")
                try:
                    df, sheet = load_first_valid_table(p)
                    colA_name, colC_name = str(df.columns[0]), str(df.columns[2])
                    label = os.path.basename(p) + ":: A"
                    out = extract_A_and_C(df, label)
                    extracted_tables.append(out)
                    log_rows.append((p, sheet, colA_name, colC_name))

    ._log(f"  ✓ Using sheet='{sheet}', A='{colA_name}', C='{colC_name}'")
                except Exception as e:
                    self._log(f"  ✗ Error:  {e}")

            if not extracted_tables:
                messagebox.showerror("Merge failed", "No valid tables extracted.  Check your files.")
                return

            merged = merge_on_voltage(extracted_tables)
            # Pass the original filenames to get better column names
            final_df = apply_requested_names(merged, self.file_paths)

            final_df.to_excel(out_path, sheet_name="merged", index=False, engine="openpyxl")

            self._save_settings()
            self._log(f"\nSaved:  {out_path}")
            self._log(f"Rows: {final_df.shape[0]}, Columns: {final_df.shape[1]}")
            self._log("Column names in output:")
            for col in final_df.columns:
                self._log(f"  - {col}")
            messagebox.showinfo("Done", f"Exported to:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Error", str(e))
            self._log(f"[ERROR] {e}")


def main():
    app = MergeApp()
    app.mainloop()


if __name__ == "__main__":
    main()