import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import csv
import math
import os

# WGS-84 ellipsoid parameters
SEMI_MAJOR = 6378137.0
FIRST_ECC_SQ = 6.6943799901414e-3

def ecef_to_lla(x, y, z):
    try:
        x, y, z = float(x), float(y), float(z)
    except (ValueError, TypeError):
        return 0.0, 0.0, 0.0

    p = math.sqrt(x**2 + y**2)
    if p == 0:  
        return (90.0 if z > 0 else -90.0), 0.0, abs(z) - SEMI_MAJOR * math.sqrt(1 - FIRST_ECC_SQ)

    longitude = math.degrees(math.atan2(y, x))
    latitude = math.degrees(math.atan2(z, p * (1 - FIRST_ECC_SQ)))

    for _ in range(10):
        lat_rad = math.radians(latitude)
        N = SEMI_MAJOR / math.sqrt(1 - FIRST_ECC_SQ * math.sin(lat_rad)**2)
        latitude = math.degrees(math.atan2(z + FIRST_ECC_SQ * N * math.sin(lat_rad), p))

    lat_rad = math.radians(latitude)
    N = SEMI_MAJOR / math.sqrt(1 - FIRST_ECC_SQ * math.sin(lat_rad)**2)

    if abs(latitude) < 89:
        altitude = p / math.cos(lat_rad) - N
    else:
        altitude = z / math.sin(lat_rad) - N * (1 - FIRST_ECC_SQ)

    return round(latitude, 7), round(longitude, 7), round(altitude, 3)


def lla_to_ecef(lat, lon, alt):
    try:
        lat, lon, alt = float(lat), float(lon), float(alt)
    except (ValueError, TypeError):
        return 0.0, 0.0, 0.0

    lat_rad = math.radians(lat)
    lon_rad = math.radians(lon)
    N = SEMI_MAJOR / math.sqrt(1 - FIRST_ECC_SQ * math.sin(lat_rad)**2)

    x = (N + alt) * math.cos(lat_rad) * math.cos(lon_rad)
    y = (N + alt) * math.cos(lat_rad) * math.sin(lon_rad)
    z = (N * (1 - FIRST_ECC_SQ) + alt) * math.sin(lat_rad)

    return round(x, 3), round(y, 3), round(z, 3)


def load_file(filepath):
    """Load CSV or Excel file and return (rows_as_list_of_dicts, fieldnames_list)."""
    ext = os.path.splitext(filepath)[1].lower()

    if ext in (".xlsx", ".xls"):
        try:
            import openpyxl
        except ImportError:
            raise ImportError(
                "openpyxl is required to read Excel files.\n"
                "Install it with:  pip install openpyxl"
            )
        wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
        ws = wb.active
        rows_iter = ws.iter_rows(values_only=True)

        try:
            header_row = next(rows_iter)
            header = [str(c).strip() if c is not None else f"Col{i}" for i, c in enumerate(header_row)]
        except StopIteration:
            header = []

        rows = []
        for raw in rows_iter:
            rows.append({header[i]: (str(v) if v is not None else "") for i, v in enumerate(raw) if i < len(header)})
        wb.close()
        return rows, header

    else:  # default: CSV
        with open(filepath, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            rows = list(reader)
            fields = [f.strip() for f in reader.fieldnames] if reader.fieldnames else []
        return rows, fields


# Color palette
BG      = "#0A0F1E"
PANEL   = "#111827"
BORDER  = "#1E2D45"
CTRL_BG = "#0F172A"
BLUE    = "#3B82F6"
CYAN    = "#06B6D4"
GREEN   = "#10B981"
AMBER   = "#F59E0B"
TEXT    = "#F1F5F9"
MUTED   = "#64748B"
TBL_BG  = "#0D1526"
TBL_ALT = "#111E35"
TBL_HDR = "#162033"
SEL_CLR = "#1D4ED8"


class ConverterApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("ECEF ↔ LLA Converter")
        self.geometry("1180x750")
        self.minsize(900, 600)
        self.configure(bg=BG)

        self.filepath = None
        self.data_rows = []
        self.x_col = self.y_col = self.z_col = None
        self.lat_col = self.lon_col = self.alt_col = None
        self.time_col = None

        self._setup_styles()
        self._build_ui()

    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure("Tbl.Treeview",
                        background=TBL_BG,
                        foreground=TEXT,
                        fieldbackground=TBL_BG,
                        font=("Consolas", 9),
                        rowheight=24,
                        borderwidth=0,
                        relief="flat")
        style.configure("Tbl.Treeview.Heading",
                        background=TBL_HDR,
                        foreground=CYAN,
                        font=("Segoe UI", 9, "bold"),
                        relief="flat",
                        borderwidth=0)
        style.map("Tbl.Treeview",
                  background=[("selected", SEL_CLR)],
                  foreground=[("selected", TEXT)])
        style.configure("TScrollbar",
                        background=BORDER,
                        troughcolor=PANEL,
                        borderwidth=0,
                        arrowsize=12)
        style.configure("TCombobox",
                        fieldbackground=BORDER,
                        background=BORDER,
                        foreground=TEXT,
                        selectbackground=SEL_CLR,
                        font=("Segoe UI", 9))
        style.map("TCombobox", fieldbackground=[("readonly", BORDER)])

    def _build_ui(self):
        # Header
        header = tk.Frame(self, bg=PANEL, height=56)
        header.pack(fill="x")
        header.pack_propagate(False)

        tk.Label(header, text=" ⊕", bg=PANEL, fg=CYAN,
                 font=("Segoe UI", 18, "bold")).pack(side="left", padx=(18, 6))
        tk.Label(header, text="ECEF  ↔  LLA  Converter", bg=PANEL,
                 fg=TEXT, font=("Segoe UI", 15, "bold")).pack(side="left")
        tk.Label(header, text="WGS-84  |  Pure Python", bg=PANEL,
                 fg=MUTED, font=("Segoe UI", 8)).pack(side="right", padx=18)

        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

        # Control strip
        ctrl_area = tk.Frame(self, bg=CTRL_BG)
        ctrl_area.pack(fill="x")

        ctrl_row = tk.Frame(ctrl_area, bg=CTRL_BG)
        ctrl_row.pack(padx=20, pady=16)

        # --- File card ---
        file_card, file_inner = self._make_card(ctrl_row, "📁  FILE SOURCE")
        file_card.pack(side="left", padx=(0, 16), fill="y")

        tk.Label(file_inner, text="Format", bg=PANEL, fg=MUTED,
                 font=("Segoe UI", 8)).grid(row=0, column=0, sticky="w",
                                            padx=(10, 4), pady=(10, 2))
        self.format_box = ttk.Combobox(
            file_inner,
            values=["CSV (.csv)", "Excel (.xlsx / .xls)"],
            width=18,
            state="readonly",
            font=("Segoe UI", 9)
        )
        self.format_box.set("CSV (.csv)")
        self.format_box.grid(row=0, column=1, columnspan=2,
                              padx=(0, 10), pady=(10, 2), sticky="w")

        self._make_button(file_inner, "Browse…", self._on_browse,
                          BLUE, w=10).grid(row=1, column=0, padx=(10, 4),
                                           pady=6, sticky="ew")
        self._make_button(file_inner, "⬆  Load", self._on_load,
                          GREEN, w=10).grid(row=1, column=1, columnspan=2,
                                            padx=(0, 10), pady=6, sticky="ew")

        self.file_label = tk.Label(file_inner, text="No file selected",
                                    bg="#0F1929", fg=MUTED,
                                    font=("Segoe UI", 8), width=30,
                                    anchor="w", padx=8, pady=4)
        self.file_label.grid(row=2, column=0, columnspan=3,
                              padx=10, pady=(0, 10), sticky="ew")

        # --- Direction card ---
        dir_card, dir_inner = self._make_card(ctrl_row, "🔀  DIRECTION")
        dir_card.pack(side="left", padx=(0, 16), fill="y")

        self.direction = tk.StringVar(value="ECEF → LLA")
        for option in ("ECEF → LLA", "LLA → ECEF"):
            tk.Radiobutton(dir_inner, text=option,
                           variable=self.direction, value=option,
                           bg=PANEL, fg=TEXT, selectcolor=BG,
                           activebackground=PANEL, activeforeground=CYAN,
                           font=("Segoe UI", 11), pady=6, padx=10
                           ).pack(anchor="w", padx=10, pady=2)
        tk.Frame(dir_inner, bg=PANEL, height=6).pack()

        # --- Actions card ---
        act_card, act_inner = self._make_card(ctrl_row, "⚡  ACTIONS")
        act_card.pack(side="left", fill="y")

        self._make_button(act_inner, "⚡  Convert", self._on_convert,
                          AMBER, w=14).pack(padx=14, pady=(12, 6), fill="x")
        self._make_button(act_inner, "💾  Save CSV", self._on_save,
                          CYAN, w=14).pack(padx=14, pady=(0, 14), fill="x")

        # Status bar
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")
        self.status_text = tk.StringVar(value="Please Upload Your CSV or EXCEL File.")
        status_bar = tk.Frame(self, bg="#676E7D", height=26)
        status_bar.pack(fill="x")
        status_bar.pack_propagate(False)
        tk.Label(status_bar, textvariable=self.status_text,
                 bg="#1A263D", fg=MUTED, font=("Segoe UI", 8),
                 anchor="w").pack(fill="x", padx=6, pady=4)
        tk.Frame(self, bg=BORDER, height=1).pack(fill="x")

        # Data tables
        table_area = tk.Frame(self, bg=BG)
        table_area.pack(fill="both", expand=True, padx=14, pady=10)
        table_area.columnconfigure(0, weight=1)
        table_area.columnconfigure(1, weight=1)
        table_area.rowconfigure(0, weight=1)

        ecef_cols = ("Time (s)", "X (m)", "Y (m)", "Z (m)")
        lla_cols  = ("Time (s)", "Lat (°)", "Lon (°)", "Alt (m)")

        self.ecef_table = self._make_table(table_area, "ECEF DATA", ecef_cols, 0)
        self.lla_table  = self._make_table(table_area, "LLA DATA",  lla_cols,  1)

    def _make_card(self, parent, title):
        outer = tk.Frame(parent, bg=PANEL, bd=0,
                         highlightbackground=BORDER, highlightthickness=1)
        tk.Label(outer, text=title, bg=PANEL, fg=CYAN,
                 font=("Segoe UI", 9, "bold"),
                 anchor="w", padx=10, pady=6).pack(fill="x")
        tk.Frame(outer, bg=BORDER, height=1).pack(fill="x")
        inner = tk.Frame(outer, bg=PANEL)
        inner.pack(fill="both", expand=True)
        return outer, inner

    def _make_button(self, parent, label, command, color, w=10):
        btn = tk.Button(parent, text=label, command=command,
                        bg=color, fg=BG, font=("Segoe UI", 10, "bold"),
                        relief="flat", cursor="hand2",
                        width=w, pady=7, bd=0,
                        activebackground=PANEL, activeforeground=color)
        btn.bind("<Enter>", lambda e: btn.config(bg=PANEL, fg=color,
                                                 relief="solid", bd=1))
        btn.bind("<Leave>", lambda e: btn.config(bg=color, fg=BG,
                                                 relief="flat", bd=0))
        return btn

    def _make_table(self, parent, title, columns, col_index):
        frame = tk.Frame(parent, bg=BORDER)
        frame.grid(row=0, column=col_index, sticky="nsew",
                   padx=(0, 8) if col_index == 0 else 0)
        frame.rowconfigure(1, weight=1)
        frame.columnconfigure(0, weight=1)

        title_bar = tk.Frame(frame, bg=TBL_HDR)
        title_bar.grid(row=0, column=0, sticky="ew")

        accent_color = CYAN if col_index == 0 else GREEN
        tk.Frame(title_bar, bg=accent_color, width=4).pack(side="left", fill="y")
        tk.Label(title_bar, text=f"  {title}", bg=TBL_HDR,
                 fg=TEXT, font=("Segoe UI", 9, "bold"), pady=7).pack(side="left")

        table_frame = tk.Frame(frame, bg=TBL_BG)
        table_frame.grid(row=1, column=0, sticky="nsew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        v_scroll = ttk.Scrollbar(table_frame, orient="vertical")
        h_scroll = ttk.Scrollbar(table_frame, orient="horizontal")
        tree = ttk.Treeview(table_frame, columns=columns, show="headings",
                             style="Tbl.Treeview",
                             yscrollcommand=v_scroll.set,
                             xscrollcommand=h_scroll.set)
        v_scroll.config(command=tree.yview)
        h_scroll.config(command=tree.xview)

        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=110, anchor="center", minwidth=70)

        tree.tag_configure("even", background=TBL_BG)
        tree.tag_configure("odd",  background=TBL_ALT)

        tree.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")

        return tree

    def _populate_table(self, tree, rows):
        tree.delete(*tree.get_children())
        for i, row in enumerate(rows):
            tag = "even" if i % 2 == 0 else "odd"
            tree.insert("", "end", values=list(row.values()), tags=(tag,))

    def _find_column(self, fields, prefix_target):
        """Advanced parser targeting custom delimiters like underscores or brackets."""
        t_clean = prefix_target.lower()
        for field in fields:
            f_clean = field.strip().lower()
            # Split by common symbols like spaces, underscores, or brackets
            normalized_parts = f_clean.replace('_', ' ').replace('(', ' ').replace(')', ' ').split()
            if normalized_parts and normalized_parts[0] == t_clean:
                return field
        return None

    def _on_browse(self):
        fmt = self.format_box.get()
        if "Excel" in fmt:
            filetypes = [("Excel files", "*.xlsx *.xls"), ("All files", "*.*")]
        else:
            filetypes = [("CSV files", "*.csv"), ("All files", "*.*")]

        path = filedialog.askopenfilename(filetypes=filetypes)
        if path:
            self.filepath = path
            ext = os.path.splitext(path)[1].lower()
            if ext in (".xlsx", ".xls"):
                self.format_box.set("Excel (.xlsx / .xls)")
            else:
                self.format_box.set("CSV (.csv)")
            self.file_label.config(text=" " + os.path.basename(path), fg=TEXT)

    def _on_load(self):
        if not self.filepath:
            messagebox.showwarning("No File", "Please browse for a file first.")
            return
        try:
            rows, fields = load_file(self.filepath)
            self.data_rows = rows

            # Highly specific parsing logic targeted directly at the underscore schema
            time_col = self._find_column(fields, "time") or self._find_column(fields, "timestamp") or self._find_column(fields, "t")
            self.time_col = time_col
            
            blacklisted_keywords = ["#", "sn", "s.no", "sl.no", "sl no", "sno", "id", "serial", "no", "no.", "index", "row"]
            numeric_fields = [
                f for f in fields 
                if f != time_col and not any(k in f.strip().lower() for k in blacklisted_keywords)
            ]

            if self.direction.get() == "ECEF → LLA":
                xc = self._find_column(fields, "x") or (numeric_fields[0] if len(numeric_fields) > 0 else None)
                yc = self._find_column(fields, "y") or (numeric_fields[1] if len(numeric_fields) > 1 else None)
                zc = self._find_column(fields, "z") or (numeric_fields[2] if len(numeric_fields) > 2 else None)
                self.x_col, self.y_col, self.z_col = xc, yc, zc

                display = []
                for i, r in enumerate(rows):
                    t = r.get(time_col, i) if time_col else i
                    display.append({"Time (s)": t,
                                    "X (m)": r.get(xc, ""),
                                    "Y (m)": r.get(yc, ""),
                                    "Z (m)": r.get(zc, "")})
                self._populate_table(self.ecef_table, display)
                self._populate_table(self.lla_table, [])
            else:
                lac = self._find_column(fields, "lat") or self._find_column(fields, "latitude") or (numeric_fields[0] if len(numeric_fields) > 0 else None)
                loc = self._find_column(fields, "lon") or self._find_column(fields, "longitude") or self._find_column(fields, "long") or (numeric_fields[1] if len(numeric_fields) > 1 else None)
                alc = self._find_column(fields, "alt") or self._find_column(fields, "altitude") or self._find_column(fields, "height") or (numeric_fields[2] if len(numeric_fields) > 2 else None)
                self.lat_col, self.lon_col, self.alt_col = lac, loc, alc

                display = []
                for i, r in enumerate(rows):
                    t = r.get(time_col, i) if time_col else i
                    display.append({"Time (s)": t,
                                    "Lat (°)": r.get(lac, ""),
                                    "Lon (°)": r.get(loc, ""),
                                    "Alt (m)": r.get(alc, "")})
                self._populate_table(self.lla_table, display)
                self._populate_table(self.ecef_table, [])

            fmt_label = "Excel" if os.path.splitext(self.filepath)[1].lower() in (".xlsx", ".xls") else "CSV"
            self.status_text.set(f"  ✔  Loaded {len(rows)} rows from {fmt_label}  |  Columns mapped successfully.")
        except Exception as err:
            messagebox.showerror("Load Error", str(err))

    def _on_convert(self):
        if not self.data_rows:
            messagebox.showwarning("No Data", "Load a file before converting.")
            return
        try:
            if self.direction.get() == "ECEF → LLA":
                if not all([self.x_col, self.y_col, self.z_col]):
                    raise ValueError("Could not auto-map ECEF (X, Y, Z) column headers.")
                result = []
                for i, r in enumerate(self.data_rows):
                    t = r.get(self.time_col, i) if self.time_col else i
                    lat, lon, alt = ecef_to_lla(r.get(self.x_col, 0), r.get(self.y_col, 0), r.get(self.z_col, 0))
                    result.append({"Time (s)": t, "Lat (°)": lat, "Lon (°)": lon, "Alt (m)": alt})
                self._populate_table(self.lla_table, result)
                self.converted_rows = result
                self.converted_keys = ["Time (s)", "Lat (°)", "Lon (°)", "Alt (m)"]
                self.status_text.set(f"  ✔  Converted {len(result)} rows  —  ECEF → LLA")
            else:
                if not all([self.lat_col, self.lon_col, self.alt_col]):
                    raise ValueError("Could not auto-map LLA (Lat, Lon, Alt) column headers.")
                result = []
                for i, r in enumerate(self.data_rows):
                    t = r.get(self.time_col, i) if self.time_col else i
                    x, y, z = lla_to_ecef(r.get(self.lat_col, 0), r.get(self.lon_col, 0), r.get(self.alt_col, 0))
                    result.append({"Time (s)": t, "X (m)": x, "Y (m)": y, "Z (m)": z})
                self._populate_table(self.ecef_table, result)
                self.converted_rows = result
                self.converted_keys = ["Time (s)", "X (m)", "Y (m)", "Z (m)"]
                self.status_text.set(f"  ✔  Converted {len(result)} rows  —  LLA → ECEF")
        except Exception as err:
            messagebox.showerror("Conversion Error", str(err))

    def _on_save(self):
        if not hasattr(self, "converted_rows"):
            messagebox.showwarning("Nothing to Save", "Run a conversion first.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".csv",
                                             filetypes=[("CSV files", "*.csv")])
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=self.converted_keys)
            writer.writeheader()
            writer.writerows(self.converted_rows)
        self.status_text.set(f"  💾  Saved → {os.path.basename(path)}")
        messagebox.showinfo("Saved", f"File saved to:\n{path}")


if __name__ == "__main__":
    ConverterApp().mainloop()