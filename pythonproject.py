"""
Airport Data Analyzer - Advanced Tkinter Portfolio Project
Synthetic flight-delay dataset analysis with KPI cards, filters, charts,
statistical tests, report builder, and Excel/CSV/PNG export.

Install:
    pip install pandas numpy matplotlib seaborn scipy openpyxl

Run:
    python airport_data_analyzer.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path
import pandas as pd
import numpy as np

import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure

try:
    from scipy import stats
except ImportError:
    stats = None


APP_TITLE = "Airport Data Analyzer | Advanced Analytics"
BG = "#F3F6FA"
NAVY = "#14243A"
BLUE = "#2563EB"
TEAL = "#0F766E"
CARD = "#FFFFFF"
MUTED = "#64748B"

class AirportAnalyzer:
    def __init__(self, root):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1380x860")
        self.root.minsize(1100, 720)
        self.root.configure(bg=BG)

        self.df = None
        self.filtered = None
        self.file_path = None
        self.chart_canvas = None
        self.report_df = None

        self._style()
        self._build_header()
        self._build_toolbar()
        self._build_tabs()
        self._build_status("Ready — upload the airport flight CSV or Excel dataset.")
    
    def _style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TNotebook", background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", padding=(18, 10), font=("Segoe UI", 10, "bold"))
        style.map("TNotebook.Tab", background=[("selected", CARD)], foreground=[("selected", BLUE)])
        style.configure("Treeview", font=("Segoe UI", 9), rowheight=25,
                        background="white", fieldbackground="white")
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))
        style.configure("TCombobox", padding=5)   
    
    def _build_header(self):
        header = tk.Frame(self.root, bg=NAVY, height=88)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="AIRPORT DATA ANALYZER", bg=NAVY, fg="white",
                 font=("Segoe UI", 21, "bold")).pack(anchor="w", padx=25, pady=(15, 0))
        tk.Label(header, text="Flight performance • Delay intelligence • Operational insights",
                 bg=NAVY, fg="#CBD5E1", font=("Segoe UI", 10)).pack(anchor="w", padx=27)      
        
    def _build_toolbar(self):
        bar = tk.Frame(self.root, bg=BG)
        bar.pack(fill="x", padx=20, pady=12)
        self.file_label = tk.Label(bar, text="No dataset selected", bg=BG, fg=MUTED,
                                   font=("Segoe UI", 9))
        self.file_label.pack(side="left", padx=(0, 12))
        self._button(bar, "Browse CSV / Excel", self.load_file, BLUE).pack(side="left", padx=4)
        self._button(bar, "Load sample dataset", self.load_sample, TEAL).pack(side="left", padx=4)
        self._button(bar, "Refresh analysis", self.refresh_analysis, "#475569").pack(side="left", padx=4)
        self._button(bar, "Export filtered data", self.export_filtered, "#7C3AED").pack(side="right", padx=4)

    def _button(self, parent, text, command, color):
        return tk.Button(parent, text=text, command=command, bg=color, fg="white",
                         activebackground=color, activeforeground="white",
                         relief="flat", padx=13, pady=8,
                         font=("Segoe UI", 9, "bold"), cursor="hand2")
        
    def _build_tabs(self):
        self.tabs = ttk.Notebook(self.root)
        self.tabs.pack(fill="both", expand=True, padx=20, pady=(0, 10))
        self.overview_tab = tk.Frame(self.tabs, bg=BG)
        self.data_tab = tk.Frame(self.tabs, bg=BG)
        self.analysis_tab = tk.Frame(self.tabs, bg=BG)
        self.report_tab = tk.Frame(self.tabs, bg=BG)
        self.tabs.add(self.overview_tab, text="Overview")
        self.tabs.add(self.data_tab, text="Data Explorer")
        self.tabs.add(self.analysis_tab, text="Advanced Analysis")
        self.tabs.add(self.report_tab, text="Report & Charts")
        self._build_overview()
        self._build_data_tab()
        self._build_analysis_tab()
        self._build_report_tab()
        
    def _build_overview(self):
        top = tk.Frame(self.overview_tab, bg=BG)
        top.pack(fill="x", pady=12)
        self.kpi_labels = {}
        kpis = [("Flights", "—"), ("Airlines", "—"), ("Avg arrival delay", "—"),
                ("Cancellation rate", "—"), ("On-time rate", "—")]
        for title, value in kpis:
            card = tk.Frame(top, bg=CARD, highlightbackground="#E2E8F0", highlightthickness=1)
            card.pack(side="left", fill="both", expand=True, padx=5, ipady=12)
            tk.Label(card, text=title, bg=CARD, fg=MUTED,
                     font=("Segoe UI", 9)).pack(anchor="w", padx=13, pady=(8, 2))
            value_label = tk.Label(card, text=value, bg=CARD, fg=NAVY,
                                   font=("Segoe UI", 19, "bold"))
            value_label.pack(anchor="w", padx=13)
            self.kpi_labels[title] = value_label

        filter_frame = tk.LabelFrame(self.overview_tab, text="Quick filters", bg=BG,
                                     fg=NAVY, font=("Segoe UI", 10, "bold"), padx=10, pady=8)
        filter_frame.pack(fill="x", padx=5, pady=6)
        tk.Label(filter_frame, text="Airline", bg=BG).pack(side="left", padx=(2, 5))
        self.airline_filter = ttk.Combobox(filter_frame, state="readonly", width=18)
        self.airline_filter.pack(side="left", padx=5)
        self.airline_filter.bind("<<ComboboxSelected>>", lambda e: self.apply_filters())
        tk.Label(filter_frame, text="Flight status", bg=BG).pack(side="left", padx=(15, 5))
        self.status_filter = ttk.Combobox(filter_frame, state="readonly", width=16)
        self.status_filter.pack(side="left", padx=5)
        self.status_filter.bind("<<ComboboxSelected>>", lambda e: self.apply_filters())
        self._button(filter_frame, "Clear filters", self.clear_filters, "#64748B").pack(side="left", padx=12)

        self.overview_plot = tk.Frame(self.overview_tab, bg=CARD)
        self.overview_plot.pack(fill="both", expand=True, padx=5, pady=8)
        self._placeholder(self.overview_plot, "Upload a dataset to view the flight overview charts.")
        
    def _build_data_tab(self):
        controls = tk.Frame(self.data_tab, bg=BG)
        controls.pack(fill="x", padx=8, pady=10)
        tk.Label(controls, text="Search rows:", bg=BG).pack(side="left")
        self.search_var = tk.StringVar()
        search = ttk.Entry(controls, textvariable=self.search_var, width=35)
        search.pack(side="left", padx=8)
        search.bind("<KeyRelease>", lambda e: self.populate_table())
        self.data_info = tk.Label(controls, text="No data loaded", bg=BG, fg=MUTED)
        self.data_info.pack(side="right")
        table_frame = tk.Frame(self.data_tab, bg=CARD)
        table_frame.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.tree = ttk.Treeview(table_frame, show="headings")
        yscroll = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        xscroll = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)
        self.tree.pack(side="top", fill="both", expand=True)
        yscroll.pack(side="right", fill="y")
        xscroll.pack(side="bottom", fill="x")
        
    def _build_analysis_tab(self):
        wrap = tk.Frame(self.analysis_tab, bg=BG)
        wrap.pack(fill="both", expand=True, padx=12, pady=12)
        self.analysis_text = tk.Text(wrap, wrap="word", font=("Consolas", 10),
                                     bg="white", fg=NAVY, relief="flat", padx=15, pady=15)
        self.analysis_text.pack(fill="both", expand=True)
        self.analysis_text.insert("end", "Advanced analysis will appear here after loading a dataset.\n")
        self.analysis_text.configure(state="disabled")

    def _build_report_tab(self):
        panel = tk.Frame(self.report_tab, bg=BG)
        panel.pack(fill="x", padx=12, pady=12)
        fields = ["airline", "origin_airport", "destination_airport", "weather_condition",
                  "traffic_congestion", "season", "flight_status", "delay_category"]
        self.group_var = tk.StringVar(value="airline")
        self.agg_var = tk.StringVar(value="mean")
        self.value_var = tk.StringVar(value="arrival_delay_min")
        tk.Label(panel, text="Group by", bg=BG).grid(row=0, column=0, sticky="w", padx=5)
        self.group_combo = ttk.Combobox(panel, textvariable=self.group_var, values=fields,
                                        state="readonly", width=24)
        self.group_combo.grid(row=1, column=0, padx=5, pady=5)
        tk.Label(panel, text="Aggregation", bg=BG).grid(row=0, column=1, sticky="w", padx=5)
        ttk.Combobox(panel, textvariable=self.agg_var,
                     values=["mean", "median", "sum", "count", "min", "max"],
                     state="readonly", width=15).grid(row=1, column=1, padx=5, pady=5)
        tk.Label(panel, text="Numeric value", bg=BG).grid(row=0, column=2, sticky="w", padx=5)
        self.value_combo = ttk.Combobox(panel, textvariable=self.value_var, state="readonly", width=25)
        self.value_combo.grid(row=1, column=2, padx=5, pady=5)
        self._button(panel, "Build report", self.build_report, BLUE).grid(row=1, column=3, padx=12)
        self._button(panel, "Export report", self.export_report, TEAL).grid(row=1, column=4, padx=5)

        chart_panel = tk.LabelFrame(self.report_tab, text="Chart builder", bg=BG,
                                    fg=NAVY, padx=10, pady=8)
        chart_panel.pack(fill="x", padx=12, pady=5)
        tk.Label(chart_panel, text="Chart type", bg=BG).pack(side="left", padx=5)
        self.chart_type = ttk.Combobox(chart_panel, state="readonly", width=18,
                                       values=["Bar", "Line", "Pie", "Histogram", "Box plot"])
        self.chart_type.set("Bar")
        self.chart_type.pack(side="left", padx=5)
        self._button(chart_panel, "Preview chart", self.preview_chart, BLUE).pack(side="left", padx=8)
        self._button(chart_panel, "Export chart PNG", self.export_chart, "#7C3AED").pack(side="left", padx=5)

        self.report_preview = tk.Frame(self.report_tab, bg=CARD)
        self.report_preview.pack(fill="both", expand=True, padx=12, pady=8)
        self._placeholder(self.report_preview, "Build a grouped report or preview a chart.")
        
    def _placeholder(self, parent, text):
        tk.Label(parent, text=text, bg=CARD, fg=MUTED,
                 font=("Segoe UI", 11)).pack(expand=True, pady=50)

    def _build_status(self, text):
        if hasattr(self, "status_label"):
            self.status_label.destroy()
        self.status_label = tk.Label(self.root, text=text, bg="#E2E8F0", fg="#334155",
                                     anchor="w", padx=15, pady=6, font=("Segoe UI", 9))
        self.status_label.pack(fill="x", side="bottom")

    def load_sample(self):
        path = filedialog.askopenfilename(
            title="Select the generated airport dataset",
            filetypes=[("CSV files", "*.csv"), ("Excel files", "*.xlsx *.xls")]
        )
        if path:
            self._read_path(path)

    def load_file(self):
        path = filedialog.askopenfilename(
            title="Choose flight dataset",
            filetypes=[("CSV and Excel", "*.csv *.xlsx *.xls"),
                       ("CSV files", "*.csv"), ("Excel files", "*.xlsx *.xls")]
        )
        if path:
            self._read_path(path)
            
    def _read_path(self, path):
        try:
            if path.lower().endswith(".csv"):
                data = pd.read_csv(path)
            else:
                data = pd.read_excel(path, sheet_name=0)
            if data.empty:
                raise ValueError("The selected file has no data rows.")
            self.df = data
            self.file_path = path
            self.filtered = data.copy()
            self.file_label.config(text=Path(path).name)
            self._prepare_columns()
            self.refresh_analysis()
            self._build_status(f"Loaded {len(data):,} rows and {len(data.columns)} columns.")
        except Exception as exc:
            messagebox.showerror("Could not read file", str(exc))

    def _prepare_columns(self):
        # Convert known date/time columns when they exist.
        for col in ["flight_date", "scheduled_departure", "actual_departure",
                    "scheduled_arrival", "actual_arrival"]:
            if col in self.df.columns:
                self.df[col] = pd.to_datetime(self.df[col], errors="coerce")
        self.filtered = self.df.copy()
        if "airline" in self.df:
            airlines = ["All"] + sorted(self.df["airline"].dropna().astype(str).unique().tolist())
            self.airline_filter["values"] = airlines
            self.airline_filter.set("All")
        else:
            self.airline_filter["values"] = ["All"]
            self.airline_filter.set("All")
        if "flight_status" in self.df:
            statuses = ["All"] + sorted(self.df["flight_status"].dropna().astype(str).unique().tolist())
            self.status_filter["values"] = statuses
            self.status_filter.set("All")
        else:
            self.status_filter["values"] = ["All"]
            self.status_filter.set("All")
        numeric = self.df.select_dtypes(include=np.number).columns.tolist()
        self.value_combo["values"] = numeric
        if "arrival_delay_min" in numeric:
            self.value_var.set("arrival_delay_min")
        elif numeric:
            self.value_var.set(numeric[0])
        else:
            self.value_var.set("")
            
    def clear_filters(self):
        if self.df is None:
            return
        self.airline_filter.set("All")
        self.status_filter.set("All")
        self.apply_filters()

    def apply_filters(self):
        if self.df is None:
            return
        data = self.df.copy()
        if "airline" in data and self.airline_filter.get() not in ("", "All"):
            data = data[data["airline"].astype(str) == self.airline_filter.get()]
        if "flight_status" in data and self.status_filter.get() not in ("", "All"):
            data = data[data["flight_status"].astype(str) == self.status_filter.get()]
        self.filtered = data
        self.update_kpis()
        self.populate_table()
        self.draw_overview()
        self._build_status(f"Showing {len(data):,} of {len(self.df):,} flights after filters.")

    def refresh_analysis(self):
        if self.df is None:
            messagebox.showinfo("No dataset", "Please upload a CSV or Excel dataset first.")
            return
        self.filtered = self.df.copy()
        self.update_kpis()
        self.populate_table()
        self.draw_overview()
        self.build_advanced_analysis()
        self._build_status("Analysis refreshed successfully.")
        
    def update_kpis(self):
        d = self.filtered if self.filtered is not None else self.df
        if d is None:
            return
        total = len(d)
        airlines = d["airline"].nunique() if "airline" in d else np.nan
        cancelled = (d["flight_status"].astype(str).str.lower() == "cancelled").sum() if "flight_status" in d else 0
        completed = d[d["flight_status"].astype(str).str.lower() == "completed"] if "flight_status" in d else d
        delay_col = "arrival_delay_min" if "arrival_delay_min" in d else None
        avg_delay = completed[delay_col].mean() if delay_col else np.nan
        ontime = (completed[delay_col].dropna() <= 15).mean() * 100 if delay_col and completed[delay_col].notna().any() else np.nan
        vals = {
            "Flights": f"{total:,}",
            "Airlines": f"{airlines:,}" if pd.notna(airlines) else "N/A",
            "Avg arrival delay": f"{avg_delay:.1f} min" if pd.notna(avg_delay) else "N/A",
            "Cancellation rate": f"{cancelled / total * 100:.1f}%" if total else "N/A",
            "On-time rate": f"{ontime:.1f}%" if pd.notna(ontime) else "N/A"
        }
        for key, value in vals.items():
            self.kpi_labels[key].config(text=value)
        
    def populate_table(self):
        if self.df is None:
            return
        data = self.filtered.copy()
        query = self.search_var.get().strip().lower()
        if query:
            mask = data.astype(str).apply(lambda col: col.str.lower().str.contains(query, na=False)).any(axis=1)
            data = data[mask]
        self.tree.delete(*self.tree.get_children())
        cols = list(data.columns)
        self.tree["columns"] = cols
        for col in cols:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=125, minwidth=80, stretch=False)
        for row in data.head(500).itertuples(index=False, name=None):
            values = ["" if pd.isna(v) else str(v)[:80] for v in row]
            self.tree.insert("", "end", values=values)
        self.data_info.config(text=f"{len(data):,} matching rows (first 500 displayed)")

    def _clear_frame(self, frame):
        for widget in frame.winfo_children():
            widget.destroy()

    def _attach_figure(self, parent, fig):
        self._clear_frame(parent)
        canvas = FigureCanvasTkAgg(fig, master=parent)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)
        return canvas
    
    def draw_overview(self):
        if self.filtered is None or self.filtered.empty:
            return
        d = self.filtered
        fig = Figure(figsize=(10, 4.5), dpi=100, facecolor="white")
        ax1 = fig.add_subplot(121)
        ax2 = fig.add_subplot(122)
        if "airline" in d and "arrival_delay_min" in d:
            completed = d[d["flight_status"].astype(str).str.lower() == "completed"] if "flight_status" in d else d
            means = completed.groupby("airline")["arrival_delay_min"].mean().sort_values()
            means.plot(kind="bar", ax=ax1, color="#2563EB")
            ax1.set_title("Average arrival delay by airline")
            ax1.set_ylabel("Minutes")
            ax1.tick_params(axis="x", rotation=25)
        else:
            ax1.text(.5, .5, "Airline / delay columns not found", ha="center", va="center")
        if "flight_date" in d:
            daily = d.assign(month=d["flight_date"].dt.to_period("M").astype(str)).groupby("month").size()
            daily.plot(kind="line", marker="o", ax=ax2, color="#0F766E")
            ax2.set_title("Monthly flight volume")
            ax2.set_ylabel("Flights")
            ax2.tick_params(axis="x", rotation=45)
        else:
            ax2.text(.5, .5, "flight_date column not found", ha="center", va="center")
        fig.tight_layout()
        self._attach_figure(self.overview_plot, fig)
        
    def build_advanced_analysis(self):
        d = self.df
        lines = ["AIRPORT FLIGHT DATA — ADVANCED ANALYSIS", "=" * 55,
                 f"Records: {len(d):,}", f"Columns: {len(d.columns)}",
                 f"Duplicate rows: {d.duplicated().sum():,}", "",
                 "DATA QUALITY", "-" * 55]
        missing = d.isna().sum()
        missing = missing[missing > 0].sort_values(ascending=False)
        if len(missing):
            lines.extend([f"{k}: {v} missing ({v/len(d)*100:.2f}%)" for k, v in missing.items()])
        else:
            lines.append("No missing values detected.")
        lines.extend(["", "FLIGHT PERFORMANCE", "-" * 55])
        if "flight_status" in d:
            lines.append("Flight status counts:")
            lines.extend([f"  {k}: {v:,}" for k, v in d["flight_status"].value_counts(dropna=False).items()])
        if "arrival_delay_min" in d:
            valid = d["arrival_delay_min"].dropna()
            if len(valid):
                lines += ["", f"Mean arrival delay: {valid.mean():.2f} minutes",
                          f"Median arrival delay: {valid.median():.2f} minutes",
                          f"90th percentile arrival delay: {valid.quantile(.90):.2f} minutes"]
        if "weather_condition" in d and "arrival_delay_min" in d:
            lines.extend(["", "WEATHER VS ARRIVAL DELAY", "-" * 55])
            weather = d.groupby("weather_condition", dropna=False)["arrival_delay_min"].agg(["count", "mean", "median"])
            lines.extend(weather.round(2).to_string().splitlines())
        if "traffic_congestion" in d and "arrival_delay_min" in d:
            lines.extend(["", "CONGESTION VS ARRIVAL DELAY", "-" * 55])
            congestion = d.groupby("traffic_congestion", dropna=False)["arrival_delay_min"].mean().sort_values(ascending=False)
            lines.extend([f"{k}: {v:.2f} min" for k, v in congestion.items()])
        if "airline" in d and "arrival_delay_min" in d:
            lines.extend(["", "AIRLINE RANKING (LOWEST MEAN ARRIVAL DELAY FIRST)", "-" * 55])
            ranking = d.groupby("airline")["arrival_delay_min"].agg(["mean", "median", "count"]).sort_values("mean")
            lines.extend(ranking.round(2).to_string().splitlines())
        if stats is not None and "weather_condition" in d and "arrival_delay_min" in d:
            groups = [g["arrival_delay_min"].dropna().values for _, g in d.groupby("weather_condition") if len(g["arrival_delay_min"].dropna()) > 1]
            if len(groups) >= 2:
                try:
                    test = stats.f_oneway(*groups)
                    lines += ["", "ONE-WAY ANOVA: ARRIVAL DELAY ACROSS WEATHER GROUPS", "-" * 55,
                              f"F-statistic: {test.statistic:.4f}", f"p-value: {test.pvalue:.6g}",
                              "Interpretation: p < 0.05 suggests at least one weather-group mean differs."]
                except Exception as exc:
                    lines.append(f"ANOVA could not be calculated: {exc}")
        lines += ["", "Important: this supplied practice dataset is synthetic. Treat results as coding practice,",
                  "not as factual conclusions about real airlines or airports."]
        self.analysis_text.configure(state="normal")
        self.analysis_text.delete("1.0", "end")
        self.analysis_text.insert("end", "\n".join(lines))
        self.analysis_text.configure(state="disabled")
        
    def build_report(self):
        if self.filtered is None:
            messagebox.showwarning("No data", "Upload a dataset first.")
            return
        group, value, agg = self.group_var.get(), self.value_var.get(), self.agg_var.get()
        if group not in self.filtered.columns:
            messagebox.showerror("Invalid group", f"Column '{group}' is not in the dataset.")
            return
        if agg != "count" and value not in self.filtered.columns:
            messagebox.showerror("Invalid value", "Choose a numeric value column.")
            return
        try:
            if agg == "count":
                report = self.filtered.groupby(group, dropna=False).size().reset_index(name="count")
            else:
                if not pd.api.types.is_numeric_dtype(self.filtered[value]):
                    messagebox.showerror("Invalid value", "Aggregation requires a numeric column.")
                    return
                report = self.filtered.groupby(group, dropna=False)[value].agg(agg).reset_index()
            self.report_df = report.sort_values(report.columns[-1], ascending=False)
            self._show_report_table(self.report_df)
            self._build_status(f"Report built: {len(report)} groups.")
        except Exception as exc:
            messagebox.showerror("Report error", str(exc))
            
    def _show_report_table(self, data):
        self._clear_frame(self.report_preview)
        frame = tk.Frame(self.report_preview, bg=CARD)
        frame.pack(fill="both", expand=True, padx=10, pady=10)
        tree = ttk.Treeview(frame, columns=list(data.columns), show="headings", height=12)
        for c in data.columns:
            tree.heading(c, text=c)
            tree.column(c, width=220)
        for row in data.itertuples(index=False, name=None):
            tree.insert("", "end", values=[str(x) for x in row])
        tree.pack(fill="both", expand=True)
        
    def preview_chart(self):
        if self.filtered is None:
            messagebox.showwarning("No data", "Upload a dataset first.")
            return
        kind = self.chart_type.get()
        d = self.filtered
        fig = Figure(figsize=(9, 4.7), dpi=100, facecolor="white")
        ax = fig.add_subplot(111)
        try:
            if kind in ("Bar", "Line", "Pie"):
                if self.report_df is None:
                    self.build_report()
                if self.report_df is None:
                    return
                x, y = self.report_df.columns[0], self.report_df.columns[1]
                plotdata = self.report_df.dropna()
                if kind == "Bar":
                    ax.bar(plotdata[x].astype(str), plotdata[y], color="#2563EB")
                    ax.set_ylabel(str(y))
                    ax.tick_params(axis="x", rotation=30)
                elif kind == "Line":
                    ax.plot(plotdata[x].astype(str), plotdata[y], marker="o", linewidth=2, color="#0F766E")
                    ax.set_ylabel(str(y))
                    ax.tick_params(axis="x", rotation=30)
                else:
                    pie_data = plotdata.head(8)
                    ax.pie(pie_data[y], labels=pie_data[x].astype(str), autopct="%1.1f%%")
                    ax.axis("equal")
                ax.set_title(f"{kind} chart: {y} by {x}")
            elif kind == "Histogram":
                col = self.value_var.get()
                if col not in d or not pd.api.types.is_numeric_dtype(d[col]):
                    raise ValueError("Choose a numeric column for the histogram.")
                ax.hist(d[col].dropna(), bins=25, edgecolor="white", color="#2563EB")
                ax.set_title(f"Distribution of {col}")
                ax.set_xlabel(col)
                ax.set_ylabel("Frequency")
            elif kind == "Box plot":
                col = self.value_var.get()
                group = self.group_var.get()
                if col not in d or group not in d:
                    raise ValueError("Choose a valid numeric value and group column.")
                top_groups = d[group].value_counts().head(8).index
                values = [d.loc[d[group] == g, col].dropna().values for g in top_groups]
                labels = [str(g) for g in top_groups]
                ax.boxplot(values, labels=labels, showfliers=False)
                ax.set_title(f"{col} distribution by {group}")
                ax.tick_params(axis="x", rotation=25)
            fig.tight_layout()
            self._attach_figure(self.report_preview, fig)
            self.current_figure = fig
        except Exception as exc:
            messagebox.showerror("Chart error", str(exc))
            
    def export_report(self):
        if self.report_df is None:
            messagebox.showinfo("No report", "Build a report before exporting.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                    filetypes=[("Excel workbook", "*.xlsx"), ("CSV file", "*.csv")])
        if not path:
            return
        try:
            if path.lower().endswith(".csv"):
                self.report_df.to_csv(path, index=False)
            else:
                self.report_df.to_excel(path, index=False)
            messagebox.showinfo("Export complete", f"Report saved to:\n{path}")
        except Exception as exc:
            messagebox.showerror("Export error", str(exc))

    def export_filtered(self):
        if self.filtered is None:
            messagebox.showinfo("No data", "Upload a dataset first.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                    filetypes=[("Excel workbook", "*.xlsx"), ("CSV file", "*.csv")])
        if not path:
            return
        try:
            if path.lower().endswith(".csv"):
                self.filtered.to_csv(path, index=False)
            else:
                self.filtered.to_excel(path, index=False)
            messagebox.showinfo("Export complete", f"Filtered data saved to:\n{path}")
        except Exception as exc:
            messagebox.showerror("Export error", str(exc))

    def export_chart(self):
        if not hasattr(self, "current_figure"):
            messagebox.showinfo("No chart", "Preview a chart before exporting.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".png",
                    filetypes=[("PNG image", "*.png")])
        if path:
            try:
                self.current_figure.savefig(path, dpi=200, bbox_inches="tight")
                messagebox.showinfo("Export complete", f"Chart saved to:\n{path}")
            except Exception as exc:
                messagebox.showerror("Export error", str(exc))


if __name__ == "__main__":
    root = tk.Tk()
    app = AirportAnalyzer(root)
    root.mainloop()
