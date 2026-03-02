import pandas as pd
import numpy as np
import os
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from openpyxl import Workbook
import matplotlib
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk
from tkinter.colorchooser import askcolor

matplotlib.use("TkAgg")

def si(value, unit):
    """Return (scaled_value, 'prefix+unit') using the best SI prefix."""
    prefixes = [
        (1e12, 'T'), (1e9, 'G'), (1e6, 'M'), (1e3, 'k'),
        (1,    ''),
        (1e-3, 'm'), (1e-6, 'µ'), (1e-9, 'n'), (1e-12, 'p'),
    ]
    abs_val = abs(value)
    for factor, prefix in prefixes:
        if abs_val >= factor:
            return value / factor, f"{prefix}{unit}"
    return value, unit

def si_factor(unit_str, base_unit):
    """Return the scale factor for a unit string like 'kV', 'ns', 'mV/s'."""
    prefix_map = {
        'T': 1e12, 'G': 1e9, 'M': 1e6, 'k': 1e3, '': 1,
        'm': 1e-3, 'µ': 1e-6, 'n': 1e-9, 'p': 1e-12,
    }
    prefix = unit_str[:-len(base_unit)] if unit_str.endswith(base_unit) else ''
    return prefix_map.get(prefix, 1)

class ScopeAnalyzerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Scope Analyzer")
        self.geometry("1400x800")

        self.loaded_data = [] # List of dicts: {"path", "filename", "time", "voltage", "display_var"}
        self.active_file_idx = tk.IntVar(value=-1)
        
        # State for interactive lines
        self.dragging_line = None
        self.low_pct = tk.DoubleVar(value=30.0)
        self.high_pct = tk.DoubleVar(value=80.0)
        self.t1_str = tk.StringVar(value="0")
        self.t2_str = tk.StringVar(value="0")

        # Matplotlib elements
        self.fig = None
        self.ax = None
        self.canvas = None
        self.canvas_widget = None
        self.toolbar = None
        
        # UI Frames
        self.scrollable_frame = None
        self.plot_frame = None

        self.line_plots = []
        self.hline_low = None
        self.hline_high = None
        self.vline_low = None
        self.vline_high = None
        self.text_readout = None
        self.lbl_hline_low = None
        self.lbl_hline_high = None
        self.lbl_dt_span = None
        
        self.create_widgets()

    def create_widgets(self):
        # ─── Top Control Frame ────────────────────────────────────────────────────────
        ctrl_frame = ttk.Frame(self, padding=10)
        ctrl_frame.pack(side=tk.TOP, fill=tk.X)

        ttk.Button(ctrl_frame, text="Load CSV Files", command=self.load_files).pack(side=tk.LEFT, padx=5)
        self.lbl_status = ttk.Label(ctrl_frame, text="No files loaded.")
        self.lbl_status.pack(side=tk.LEFT, padx=10)

        # Threshold controls
        ttk.Label(ctrl_frame, text="Low %:").pack(side=tk.LEFT, padx=(20, 2))
        self.entry_low = ttk.Entry(ctrl_frame, width=5, textvariable=self.low_pct)
        self.entry_low.pack(side=tk.LEFT)
        self.entry_low.bind("<Return>", self.update_lines_from_entry)
        self.entry_low.bind("<FocusOut>", self.update_lines_from_entry)

        ttk.Label(ctrl_frame, text="High %:").pack(side=tk.LEFT, padx=(10, 2))
        self.entry_high = ttk.Entry(ctrl_frame, width=5, textvariable=self.high_pct)
        self.entry_high.pack(side=tk.LEFT)
        self.entry_high.bind("<Return>", self.update_lines_from_entry)
        self.entry_high.bind("<FocusOut>", self.update_lines_from_entry)

        ttk.Button(ctrl_frame, text="Restore 30-80", command=self.restore_defaults).pack(side=tk.LEFT, padx=(5, 10))

        ttk.Label(ctrl_frame, text="T1 (s):").pack(side=tk.LEFT, padx=(5, 2))
        self.entry_t1 = ttk.Entry(ctrl_frame, width=10, textvariable=self.t1_str)
        self.entry_t1.pack(side=tk.LEFT)
        self.entry_t1.bind("<Return>", self.update_lines_from_time_entry)
        self.entry_t1.bind("<FocusOut>", self.update_lines_from_time_entry)

        ttk.Label(ctrl_frame, text="T2 (s):").pack(side=tk.LEFT, padx=(10, 2))
        self.entry_t2 = ttk.Entry(ctrl_frame, width=10, textvariable=self.t2_str)
        self.entry_t2.pack(side=tk.LEFT)
        self.entry_t2.bind("<Return>", self.update_lines_from_time_entry)
        self.entry_t2.bind("<FocusOut>", self.update_lines_from_time_entry)

        ttk.Button(ctrl_frame, text="Process All & Save", command=self.process_and_save).pack(side=tk.RIGHT, padx=5)

        # ─── Main Content Area (Sidebar + Plot) ───────────────────────────────────────
        main_pane = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main_pane.pack(side=tk.BOTTOM, fill=tk.BOTH, expand=True, padx=5, pady=5)

        # Left Sidebar (File List)
        sidebar_frame = ttk.Frame(main_pane, width=300)
        main_pane.add(sidebar_frame, weight=0)

        # Labels for columns in sidebar
        hdr_frame = ttk.Frame(sidebar_frame)
        hdr_frame.pack(side=tk.TOP, fill=tk.X)
        ttk.Label(hdr_frame, text="Display", width=8).pack(side=tk.LEFT, padx=5)
        ttk.Label(hdr_frame, text="Edit", width=6).pack(side=tk.LEFT)
        ttk.Label(hdr_frame, text="File Name").pack(side=tk.LEFT, padx=5)
        
        # Scrollable area for files
        canvas_bg = tk.Canvas(sidebar_frame, highlightthickness=0)
        scrollbar = ttk.Scrollbar(sidebar_frame, orient="vertical", command=canvas_bg.yview)
        self.scrollable_frame = ttk.Frame(canvas_bg)

        self.scrollable_frame.bind(
            "<Configure>",
            lambda e: canvas_bg.configure(
                scrollregion=canvas_bg.bbox("all")
            )
        )

        canvas_bg.create_window((0, 0), window=self.scrollable_frame, anchor="nw")
        canvas_bg.configure(yscrollcommand=scrollbar.set)

        canvas_bg.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # Right Area (Plot)
        self.plot_frame = ttk.Frame(main_pane)
        main_pane.add(self.plot_frame, weight=1)

        self.fig, self.ax = plt.subplots(figsize=(8, 5))
        self.fig.subplots_adjust(right=0.75) # leave room for text readout if needed, though we will put it inside
        self.canvas = FigureCanvasTkAgg(self.fig, master=self.plot_frame)
        self.canvas_widget = self.canvas.get_tk_widget()
        self.canvas_widget.pack(fill=tk.BOTH, expand=True)

        # Matplotlib Navigation Toolbar (Pan/Zoom)
        toolbar_frame = ttk.Frame(main_pane)
        toolbar_frame.pack(in_=self.plot_frame, side=tk.BOTTOM, fill=tk.X)
        self.toolbar = NavigationToolbar2Tk(self.canvas, toolbar_frame)
        self.toolbar.update()

        # Labels for cursors
        self.lbl_hline_low = self.ax.text(0, 0, "", color="green", verticalalignment='bottom', fontweight='bold')
        self.lbl_hline_high = self.ax.text(0, 0, "", color="red", verticalalignment='bottom', fontweight='bold')
        
        # We will use an annotate bracket or simple text for dt between verticals
        self.lbl_dt_span = self.ax.text(0, 0, "", color="black", horizontalalignment='center', verticalalignment='bottom', bbox=dict(facecolor='white', alpha=0.7, edgecolor='none', pad=1))

        # Bind matplotlib events for dragging
        self.canvas.mpl_connect("button_press_event", self.on_press)
        self.canvas.mpl_connect("motion_notify_event", self.on_motion)
        self.canvas.mpl_connect("button_release_event", self.on_release)

    def load_files(self):
        paths = filedialog.askopenfilenames(title="Select Scope CSV Files", filetypes=[("CSV files", "*.csv")])
        if not paths:
            return
        
        self.loaded_data = []
        for widget in self.scrollable_frame.winfo_children():
            widget.destroy()

        self.ax.clear()

        # Load data
        for i, path in enumerate(paths):
            filename = os.path.basename(path)
            try:
                df = pd.read_csv(path, skiprows=4, header=None)
                time = pd.to_numeric(df.iloc[:, 3], errors='coerce').dropna().values
                voltage = pd.to_numeric(df.iloc[:, 4], errors='coerce').dropna().values

                min_len = min(len(time), len(voltage))
                time = time[:min_len]
                voltage = voltage[:min_len]

                display_var = tk.BooleanVar(value=(i < 10)) # First 10 visible by default
                
                # Standard Matplotlib D3 Category10 color cycle in hex so Tkinter can read it
                hex_colors = [
                    '#1f77b4', '#ff7f0e', '#2ca02c', '#d62728', '#9467bd',
                    '#8c564b', '#e377c2', '#7f7f7f', '#bcbd22', '#17becf'
                ]
                color_var = tk.StringVar(value=hex_colors[i % 10])
                
                self.loaded_data.append({
                    "path": path,
                    "filename": filename,
                    "time": time,
                    "voltage": voltage,
                    "display_var": display_var,
                    "color_var": color_var
                })
            except Exception as e:
                print(f"Error loading {filename}: {e}")

        if not self.loaded_data:
            self.lbl_status.config(text="No files successfully loaded.")
            return

        self.lbl_status.config(text=f"Loaded {len(self.loaded_data)} file(s).")
        self.active_file_idx.set(0) # First file is active by default

        # Populate sidebar
        for i, data in enumerate(self.loaded_data):
            row_frame = ttk.Frame(self.scrollable_frame)
            row_frame.pack(side=tk.TOP, fill=tk.X, pady=2)
            
            # Display tick
            chk = ttk.Checkbutton(row_frame, variable=data["display_var"], command=self.update_plot)
            chk.pack(side=tk.LEFT, padx=5)
            
            # Edit tick (radio button)
            rb = ttk.Radiobutton(row_frame, variable=self.active_file_idx, value=i, command=self.update_plot)
            rb.pack(side=tk.LEFT, padx=5)

            # Color picker button
            btn_color = tk.Button(row_frame, width=2, bg=data["color_var"].get(), relief=tk.FLAT)
            def make_cmd(idx=i, b=btn_color):
                return lambda: self.choose_color(idx, b)
            btn_color.configure(command=make_cmd())
            btn_color.pack(side=tk.LEFT, padx=5)
            
            # Filename
            lbl = ttk.Label(row_frame, text=data["filename"])
            lbl.pack(side=tk.LEFT, padx=5)

        self.update_plot()

    def choose_color(self, idx, btn):
        current_color = self.loaded_data[idx]["color_var"].get()
        # Matplotlib 'tab:' colors sometimes don't parse well in tk colorchooser initially, 
        # but it will return a valid hex.
        _, hex_color = askcolor(title="Choose trace color")
        if hex_color:
            self.loaded_data[idx]["color_var"].set(hex_color)
            btn.configure(bg=hex_color)
            self.update_plot()

    def update_plot(self):
        self.ax.clear()
        self.line_plots = []
        
        active_idx = self.active_file_idx.get()
        if active_idx < 0 or active_idx >= len(self.loaded_data):
            self.canvas.draw()
            return

        # Plot all visible lines
        for i, data in enumerate(self.loaded_data):
            if data["display_var"].get():
                alpha = 1.0 if i == active_idx else 0.5
                lw = 2.0 if i == active_idx else 1.0
                zorder = 5 if i == active_idx else 2
                color = data["color_var"].get()
                
                line, = self.ax.plot(data["time"], data["voltage"], color=color, alpha=alpha, lw=lw, zorder=zorder, label=data["filename"] if i==active_idx else "")
                self.line_plots.append((i, line))

                if i == active_idx:
                    active_color = line.get_color()

        self.ax.set_xlabel("Time (s)")
        self.ax.set_ylabel("Voltage (V)")
        self.ax.grid(True)

        # Draw interactive thresholds based on active file
        active_data = self.loaded_data[active_idx]
        voltages = active_data["voltage"]
        
        v_peak = np.max(voltages)
        v_min = np.min(voltages)
        v_pp = v_peak - v_min

        v_low = v_min + (self.low_pct.get() / 100.0) * v_pp
        v_high = v_min + (self.high_pct.get() / 100.0) * v_pp

        self.hline_low = self.ax.axhline(v_low, color='green', linestyle='--', linewidth=2, picker=5, zorder=10)
        self.hline_high = self.ax.axhline(v_high, color='red', linestyle='--', linewidth=2, picker=5, zorder=10)

        self.vline_low = self.ax.axvline(0, color='green', linestyle=':', zorder=9, alpha=0.8, picker=5)
        self.vline_high = self.ax.axvline(0, color='red', linestyle=':', zorder=9, alpha=0.8, picker=5)

        # Labels for cursors (must be recreated after ax.clear())
        self.lbl_hline_low = self.ax.text(0, 0, "", color="green", verticalalignment='bottom', fontweight='bold')
        self.lbl_hline_high = self.ax.text(0, 0, "", color="red", verticalalignment='bottom', fontweight='bold')
        self.lbl_dt_span = self.ax.text(0, 0, "", color="black", horizontalalignment='center', verticalalignment='bottom', bbox=dict(facecolor='white', alpha=0.7, edgecolor='none', pad=1))

        # Text readout box
        self.text_readout = self.ax.text(0.02, 0.95, "", transform=self.ax.transAxes, 
                                         fontsize=10, verticalalignment='top',
                                         bbox=dict(boxstyle='round', facecolor='white', alpha=0.8))

        self.update_cursors_and_readout()
        self.canvas.draw()

    def restore_defaults(self):
        self.low_pct.set(30.0)
        self.high_pct.set(80.0)
        self.update_lines_from_entry()

    def update_lines_from_entry(self, event=None):
        if not self.hline_low or not self.hline_high:
            return
        
        active_idx = self.active_file_idx.get()
        if active_idx < 0: return

        active_data = self.loaded_data[active_idx]
        voltages = active_data["voltage"]
        
        v_peak = np.max(voltages)
        v_min = np.min(voltages)
        v_pp = v_peak - v_min

        if v_pp == 0: return

        try:
            low_p = float(self.low_pct.get())
            high_p = float(self.high_pct.get())
        except ValueError:
            return

        v_low = v_min + (low_p / 100.0) * v_pp
        v_high = v_min + (high_p / 100.0) * v_pp

        self.hline_low.set_ydata([v_low, v_low])
        self.hline_high.set_ydata([v_high, v_high])
        
        self.update_cursors_and_readout()
        self.canvas.draw_idle()

    def update_lines_from_time_entry(self, event=None):
        try:
            t1 = float(self.t1_str.get())
            t2 = float(self.t2_str.get())
        except ValueError:
            return
            
        active_idx = self.active_file_idx.get()
        if active_idx < 0: return

        active_data = self.loaded_data[active_idx]
        times = active_data["time"]
        voltages = active_data["voltage"]
        
        v_peak = np.max(voltages)
        v_min = np.min(voltages)
        v_pp = v_peak - v_min
        if v_pp == 0: return
        
        # Reverse lookup percentages from entered times
        idx1 = (np.abs(times - t1)).argmin()
        idx2 = (np.abs(times - t2)).argmin()
        
        pct1 = (voltages[idx1] - v_min) / v_pp * 100.0
        pct2 = (voltages[idx2] - v_min) / v_pp * 100.0
        
        self.low_pct.set(round(pct1, 1))
        self.high_pct.set(round(pct2, 1))
        
        self.update_lines_from_entry()

    def update_cursors_and_readout(self):
        active_idx = self.active_file_idx.get()
        if active_idx < 0: return

        active_data = self.loaded_data[active_idx]
        times = active_data["time"]
        voltages = active_data["voltage"]

        v_low = self.hline_low.get_ydata()[0]
        v_high = self.hline_high.get_ydata()[0]

        # Calculate time intersections
        idxs_low = np.where(voltages >= v_low)[0]
        idxs_high = np.where(voltages >= v_high)[0]

        if len(idxs_low) > 0 and len(idxs_high) > 0:
            idx_low = idxs_low[0]
            idx_high = idxs_high[0]

            t_low = times[idx_low]
            t_high = times[idx_high]
            
            # Sync text variables continuously if we aren't mid-drag
            if self.dragging_line not in ("v_low", "v_high", "h_low", "h_high"):
                self.t1_str.set(f"{t_low:.3e}")
                self.t2_str.set(f"{t_high:.3e}")

            # Update vertical lines
            self.vline_low.set_xdata([t_low, t_low])
            self.vline_high.set_xdata([t_high, t_high])
            self.vline_low.set_visible(True)
            self.vline_high.set_visible(True)

            # Update inline cursor labels
            xlim = self.ax.get_xlim()
            left_edge = xlim[0] + (xlim[1] - xlim[0]) * 0.02
            
            self.lbl_hline_low.set_position((left_edge, v_low))
            self.lbl_hline_low.set_text(f"{self.low_pct.get():.1f}%")
            self.lbl_hline_low.set_visible(True)
            
            self.lbl_hline_high.set_position((left_edge, v_high))
            self.lbl_hline_high.set_text(f"{self.high_pct.get():.1f}%")
            self.lbl_hline_high.set_visible(True)

            # Calculate metrics
            dt = t_high - t_low
            dv = v_high - v_low # Use exact threshold diff to match process_and_save
            slew = dv / dt if dt != 0 else float('inf')

            dt_v, dt_u = si(dt, 's')
            dv_v, dv_u = si(dv, 'V')
            slew_v, slew_u = si(slew, 'V/s')

            # Show spanning dt text lower down, near the x-axis ticks
            t_mid = (t_low + t_high) / 2
            ylims = self.ax.get_ylim()
            # Push it significantly lower, anchoring it just above the actual axis bounds natively.
            bottom_y = ylims[0] + (ylims[1] - ylims[0]) * 0.01
            self.lbl_dt_span.set_position((t_mid, bottom_y))
            self.lbl_dt_span.set_text(f"Δt: {dt_v:.3g} {dt_u}")
            self.lbl_dt_span.set_visible(True)

            textstr = '\n'.join((
                f'Active: {active_data["filename"]}',
                f'Δt: {dt_v:.3g} {dt_u}',
                f'ΔV: {dv_v:.3g} {dv_u}',
                f'Slew: {slew_v:.3g} {slew_u}'
            ))
            self.text_readout.set_text(textstr)
            self.text_readout.set_visible(True)
        else:
            self.vline_low.set_visible(False)
            self.vline_high.set_visible(False)
            self.lbl_hline_low.set_visible(False)
            self.lbl_hline_high.set_visible(False)
            self.lbl_dt_span.set_visible(False)
            self.text_readout.set_visible(False)

    # -- Matplotlib Dragging Handlers --
    def on_press(self, event):
        if event.inaxes != self.ax: return
        
        cl_h, _ = self.hline_low.contains(event)
        ch_h, _ = self.hline_high.contains(event)
        cl_v, _ = self.vline_low.contains(event)
        ch_v, _ = self.vline_high.contains(event)
        
        if cl_h: self.dragging_line = "h_low"
        elif ch_h: self.dragging_line = "h_high"
        elif cl_v: self.dragging_line = "v_low"
        elif ch_v: self.dragging_line = "v_high"

    def on_motion(self, event):
        if self.dragging_line is None or event.inaxes != self.ax:
            return

        active_idx = self.active_file_idx.get()
        if active_idx < 0: return

        active_data = self.loaded_data[active_idx]
        times = active_data["time"]
        voltages = active_data["voltage"]
        
        v_peak = np.max(voltages)
        v_min = np.min(voltages)
        v_pp = v_peak - v_min
        if v_pp == 0: return

        if self.dragging_line in ("h_low", "h_high"):
            y = event.ydata
            pct = ((y - v_min) / v_pp) * 100.0
            pct = max(0, min(100, pct))

            if self.dragging_line == "h_low":
                if pct > self.high_pct.get() - 1: pct = self.high_pct.get() - 1
                self.low_pct.set(round(pct, 1))
                self.hline_low.set_ydata([y, y])
            else:
                if pct < self.low_pct.get() + 1: pct = self.low_pct.get() + 1
                self.high_pct.set(round(pct, 1))
                self.hline_high.set_ydata([y, y])

        elif self.dragging_line in ("v_low", "v_high"):
            x = event.xdata
            idx = (np.abs(times - x)).argmin()
            v_new = voltages[idx]
            
            pct = ((v_new - v_min) / v_pp) * 100.0
            pct = max(0, min(100, pct))
            
            if self.dragging_line == "v_low":
                if pct > self.high_pct.get() - 1: pct = self.high_pct.get() - 1
                self.low_pct.set(round(pct, 1))
                v_new_clamped = v_min + (pct / 100.0) * v_pp
                self.hline_low.set_ydata([v_new_clamped, v_new_clamped])
                self.t1_str.set(f"{times[idx]:.3e}")
            else:
                if pct < self.low_pct.get() + 1: pct = self.low_pct.get() + 1
                self.high_pct.set(round(pct, 1))
                v_new_clamped = v_min + (pct / 100.0) * v_pp
                self.hline_high.set_ydata([v_new_clamped, v_new_clamped])
                self.t2_str.set(f"{times[idx]:.3e}")

        self.update_cursors_and_readout()
        self.canvas.draw_idle()

    def on_release(self, event):
        self.dragging_line = None

    def process_and_save(self):
        if not self.loaded_data:
            messagebox.showwarning("Warning", "No files loaded to process.")
            return

        low_p = self.low_pct.get() / 100.0
        high_p = self.high_pct.get() / 100.0

        results = []
        errors = []

        for data in self.loaded_data:
            filename = data["filename"]
            try:
                time = data["time"]
                voltage = data["voltage"]

                v_peak = np.max(voltage)
                v_min  = np.min(voltage)
                v_pp   = v_peak - v_min

                v_curr_low = v_min + low_p * v_pp
                v_curr_high = v_min + high_p * v_pp

                idxs_low = np.where(voltage >= v_curr_low)[0]
                idxs_high = np.where(voltage >= v_curr_high)[0]

                if len(idxs_low) == 0 or len(idxs_high) == 0:
                    raise ValueError("Voltage never reaches the specified thresholds.")

                idx_low = idxs_low[0]
                idx_high = idxs_high[0]

                dt   = time[idx_high] - time[idx_low]
                dv   = v_curr_high - v_curr_low
                slew = dv / dt

                results.append({
                    "filename": filename,
                    "peak":     v_peak,
                    "dt":       dt,
                    "dv":       dv,
                    "slew":     slew,
                })
            except Exception as e:
                errors.append(f"{filename}: {e}")

        if not results:
            msg = "Failed to process all files.\n\n" + "\n".join(errors)
            messagebox.showerror("Error", msg)
            return

        _, peak_u = si(float(max(r["peak"] for r in results)), 'V')
        _, dt_u   = si(float(max(r["dt"]   for r in results)), 's')
        _, dv_u   = si(float(max(r["dv"]   for r in results)), 'V')
        _, slew_u = si(float(max(r["slew"] for r in results)), 'V/s')

        peak_f = si_factor(peak_u, 'V')
        dt_f   = si_factor(dt_u,   's')
        dv_f   = si_factor(dv_u,   'V')
        slew_f = si_factor(slew_u, 'V/s')

        out_dir = os.path.dirname(self.loaded_data[0]["path"])
        n = 1
        while os.path.exists(os.path.join(out_dir, f"results_{n}.xlsx")) or \
              os.path.exists(os.path.join(out_dir, f"results_{n}.csv")):
            n += 1
        output_xlsx = os.path.join(out_dir, f"results_{n}.xlsx")
        output_csv  = os.path.join(out_dir, f"results_{n}.csv")

        wb = Workbook()
        ws = wb.active
        ws.append(["File Name",
                   f"Peak ({peak_u})",
                   f"dt {self.low_pct.get():.0f}-{self.high_pct.get():.0f} ({dt_u})",
                   f"dV {self.low_pct.get():.0f}-{self.high_pct.get():.0f} ({dv_u})",
                   f"dv/dt ({slew_u})"])

        for r in results:
            ws.append([r["filename"],
                       r["peak"] / peak_f,
                       r["dt"]   / dt_f,
                       r["dv"]   / dv_f,
                       r["slew"] / slew_f])

        wb.save(output_xlsx)

        with open(output_csv, "w", encoding="utf-8") as f:
            f.write(f"File Name,Peak ({peak_u}),dt {self.low_pct.get():.0f}-{self.high_pct.get():.0f} ({dt_u}),dV {self.low_pct.get():.0f}-{self.high_pct.get():.0f} ({dv_u}),dv/dt ({slew_u})\n")
            for r in results:
                f.write(f"{r['filename']},{r['peak']/peak_f},{r['dt']/dt_f},{r['dv']/dv_f},{r['slew']/slew_f}\n")

        subprocess.Popen(["notepad.exe", output_csv])

        msg = f"Processed {len(results)} file(s).\nSaved to:\n{output_xlsx}\n{output_csv}"
        if errors:
            msg += "\n\nErrors encountered:\n" + "\n".join(errors)
        messagebox.showinfo("Done", msg)


if __name__ == "__main__":
    app = ScopeAnalyzerApp()
    app.mainloop()