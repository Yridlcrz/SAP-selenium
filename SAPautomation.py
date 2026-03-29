import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from automation_bot import webdriver
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import threading
import time
import json
import os

# ── Theme ──────────────────────────────────────────────────────────────────────
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# Palette
BG      = "#0a0f1e"
CARD    = "#1a2236"
CARD2   = "#1e293b"
INPUT   = "#0f172a"
ACCENT  = "#6366f1"
ACCENT2 = "#818cf8"
SUCCESS = "#10b981"
DANGER  = "#ef4444"
WARN    = "#f59e0b"
TEXT    = "#f8fafc"
SUBTEXT = "#94a3b8"
BORDER  = "#1e3a5f"
DIVIDER = "#1e2d40"

ACTION_COLORS = {
    "Type (Send Keys)":        "#6366f1",
    "Click Element":           "#10b981",
    "Double Click Element":    "#059669",
    "Press Enter":             "#f59e0b",
    "Clear Field":             "#64748b",
    "Switch to Iframe":        "#38bdf8",
    "Switch to Default Frame": "#0ea5e9",
    "Switch Window":           "#8b5cf6",
    "Wait for Element":        "#eab308",
    "Click Dynamic Value":     "#8b5cf6",
}
ACTIONS = list(ACTION_COLORS.keys())


# ── Helpers ────────────────────────────────────────────────────────────────────
def mkfont(size=12, weight="normal"):
    return ctk.CTkFont("Segoe UI", size, weight)


def mkbtn(parent, text, cmd, fg, hover=None, height=36, font_sz=12, bold=False, **kw):
    return ctk.CTkButton(
        parent, text=text, command=cmd,
        fg_color=fg,
        hover_color=hover if hover else (ACCENT2 if fg == ACCENT else "#334155"),
        text_color=TEXT,
        font=mkfont(font_sz, "bold" if bold else "normal"),
        corner_radius=10, height=height, **kw,
    )


def divider(parent, col=0, colspan=1, row=0):
    ctk.CTkFrame(parent, fg_color=DIVIDER, height=1, corner_radius=0).grid(
        row=row, column=col, columnspan=colspan, sticky="ew", padx=12, pady=(0, 4)
    )


def section_hdr(parent, text, row, colspan, right_widget_fn=None):
    """Section header row with optional right-side widget factory."""
    f = ctk.CTkFrame(parent, fg_color="transparent")
    f.grid(row=row, column=0, columnspan=colspan, sticky="ew", padx=14, pady=(12, 2))
    f.grid_columnconfigure(0, weight=1)
    ctk.CTkLabel(f, text=text.upper(), font=mkfont(9, "bold"), text_color=SUBTEXT).grid(
        row=0, column=0, sticky="w"
    )
    if right_widget_fn:
        right_widget_fn(f)
    divider(parent, col=0, colspan=colspan, row=row + 1)


# ── Main App ───────────────────────────────────────────────────────────────────
class AutomationApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("SAP Auto-Pilot  ·  v2.0")
        self.geometry("1200x860")
        self.minsize(800, 560)
        self.configure(fg_color=BG)

        self.driver     = None
        self.is_running = False
        self.excel_path = ""
        self.steps      = []
        self._drag_data = {"index": None, "y": 0, "widget": None}

        # Root: header row fixed, body row expands
        self.grid_rowconfigure(0, weight=0)
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self._build_header()
        self._build_body()
        self.bind("<Configure>", self._on_resize)

    # ────────────────────────────────────────────────────────────────────── #
    #  HEADER                                                                 #
    # ────────────────────────────────────────────────────────────────────── #
    def _build_header(self):
        hdr = ctk.CTkFrame(self, fg_color=CARD, corner_radius=0, height=64)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)
        hdr.grid_columnconfigure(1, weight=1)   # centre stretches

        # Brand (left)
        brand = ctk.CTkFrame(hdr, fg_color="transparent")
        brand.grid(row=0, column=0, sticky="w", padx=(18, 0), pady=12)
        ctk.CTkFrame(brand, fg_color=ACCENT, width=10, height=10,
                     corner_radius=5).pack(side="left", padx=(0, 10))
        self.title_lbl = ctk.CTkLabel(brand, text="SAP Auto-Pilot",
                                      font=mkfont(22, "bold"), text_color=TEXT)
        self.title_lbl.pack(side="left")
        ctk.CTkLabel(brand, text="  Automation Studio  ·  v2.0",
                     font=mkfont(12), text_color=SUBTEXT).pack(side="left", pady=(4, 0))

        # Progress bar (centre – hidden until running)
        pb_wrap = ctk.CTkFrame(hdr, fg_color="transparent")
        pb_wrap.grid(row=0, column=1, sticky="ew", padx=30)
        pb_wrap.grid_columnconfigure(0, weight=1)
        self.progress_bar = ctk.CTkProgressBar(
            pb_wrap, mode="indeterminate", height=4,
            fg_color=CARD2, progress_color=ACCENT, corner_radius=4,
        )
        self.progress_bar.grid(row=0, column=0, sticky="ew")
        self.progress_bar.grid_remove()

        # Right: counters + pill
        right = ctk.CTkFrame(hdr, fg_color="transparent")
        right.grid(row=0, column=2, sticky="e", padx=(0, 18), pady=12)
        self.step_counter = ctk.CTkLabel(right, text="0 steps",
                                         font=mkfont(11), text_color=SUBTEXT)
        self.step_counter.pack(side="left", padx=(0, 12))
        self.status_pill = ctk.CTkLabel(
            right, text="  IDLE  ", font=mkfont(11, "bold"),
            fg_color=CARD2, text_color=SUBTEXT,
            corner_radius=20, padx=10, pady=4,
        )
        self.status_pill.pack(side="left")

    # ────────────────────────────────────────────────────────────────────── #
    #  BODY  (two proportional columns)                                       #
    # ────────────────────────────────────────────────────────────────────── #
    def _build_body(self):
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.grid(row=1, column=0, sticky="nsew", padx=14, pady=(10, 12))
        body.grid_rowconfigure(0, weight=1)
        # Left takes 42 %, right 58 % — both scale with window
        body.grid_columnconfigure(0, weight=42)
        body.grid_columnconfigure(1, weight=58)

        self._build_left_panel(body)
        self._build_right_panel(body)

    # ── Left panel ────────────────────────────────────────────────────────────
    def _build_left_panel(self, parent):
        # Scrollable so cards never get clipped when window is small
        scroll = ctk.CTkScrollableFrame(
            parent, fg_color="transparent",
            scrollbar_button_color=CARD2,
            scrollbar_button_hover_color=ACCENT,
        )
        scroll.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        scroll.grid_columnconfigure(0, weight=1)

        self._build_file_card(scroll, row=0)
        self._build_step_builder_card(scroll, row=1)
        self._build_settings_card(scroll, row=2)
        self._build_execution_card(scroll, row=3)

    # ── Right panel ───────────────────────────────────────────────────────────
    def _build_right_panel(self, parent):
        right = ctk.CTkFrame(parent, fg_color="transparent")
        right.grid(row=0, column=1, sticky="nsew")
        # Sequence takes 65 %, log takes 35 %
        right.grid_rowconfigure(0, weight=65)
        right.grid_rowconfigure(1, weight=35)
        right.grid_columnconfigure(0, weight=1)

        self._build_sequence_card(right, row=0)
        self._build_log_card(right, row=1)

    # ── Card: Data & Profile ──────────────────────────────────────────────────
    def _build_file_card(self, parent, row):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        card.grid(row=row, column=0, sticky="ew", pady=(0, 8))
        card.grid_columnconfigure(1, weight=1)

        section_hdr(card, "Data & Profile", row=0, colspan=3)

        self.import_btn = mkbtn(card, "Import Excel", self.browse_file, ACCENT, height=34)
        self.import_btn.grid(row=2, column=0, padx=(14, 6), pady=(6, 12), sticky="ew")

        self.file_label = ctk.CTkLabel(
            card, text="No file selected",
            font=mkfont(11), text_color=SUBTEXT, anchor="w",
        )
        self.file_label.grid(row=2, column=1, sticky="ew", padx=(0, 6))

        json_row = ctk.CTkFrame(card, fg_color="transparent")
        json_row.grid(row=2, column=2, padx=(0, 14), pady=(6, 12))
        json_row.grid_columnconfigure((0, 1), weight=1)
        mkbtn(json_row, "Load", self.load_json_steps, CARD2, height=34).grid(
            row=0, column=0, padx=(0, 3), sticky="ew")
        mkbtn(json_row, "Save", self.save_json_steps, CARD2, height=34).grid(
            row=0, column=1, padx=(3, 0), sticky="ew")

    # ── Card: Step Builder ────────────────────────────────────────────────────
    def _build_step_builder_card(self, parent, row):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        card.grid(row=row, column=0, sticky="ew", pady=(0, 8))
        card.grid_columnconfigure(0, weight=1)

        section_hdr(card, "Step Builder", row=0, colspan=1)

        # Action dropdown — stretches full width
        self.action_var = ctk.StringVar(value=ACTIONS[0])
        self.action_menu = ctk.CTkOptionMenu(
            card, values=ACTIONS, variable=self.action_var,
            fg_color=CARD2, button_color=ACCENT, button_hover_color=ACCENT2,
            dropdown_fg_color=CARD2, dropdown_hover_color=ACCENT,
            text_color=TEXT, font=mkfont(12), dynamic_resizing=True,
            command=self._on_action_change,
        )
        self.action_menu.grid(row=2, column=0, padx=14, pady=(6, 0), sticky="ew")

        # Dynamic colour strip under the dropdown
        self.action_strip = ctk.CTkFrame(card, fg_color=ACCENT, height=3, corner_radius=2)
        self.action_strip.grid(row=3, column=0, sticky="ew", padx=14, pady=(3, 8))

        # Column picker — stretches
        self.col_picker = ctk.CTkOptionMenu(
            card, values=["— Column —"],
            fg_color=CARD2, button_color=CARD2, button_hover_color=ACCENT,
            dropdown_fg_color=CARD2, dropdown_hover_color=ACCENT,
            text_color=TEXT, font=mkfont(12), dynamic_resizing=True,
        )
        self.col_picker.grid(row=4, column=0, padx=14, pady=(0, 8), sticky="ew")

        # Element entry — stretches
        self.ele_entry = ctk.CTkEntry(
            card, placeholder_text="Element ID / Name / XPath",
            fg_color=INPUT, border_color=BORDER, border_width=1,
            text_color=TEXT, placeholder_text_color=SUBTEXT, font=mkfont(12),
        )
        self.ele_entry.grid(row=5, column=0, padx=14, pady=(0, 6), sticky="ew")
        self.ele_entry.bind("<Return>", lambda e: self.add_step())

        # Pick in Browser button
        self.pick_btn = mkbtn(
            card, "  Pick in Browser", self.pick_element_from_browser,
            WARN, hover="#d97706", height=34, font_sz=12,
        )
        self.pick_btn.grid(row=6, column=0, padx=14, pady=(0, 6), sticky="ew")

        # Add Step — full width
        mkbtn(card, "+ Add Step", self.add_step, ACCENT,
              height=40, bold=True, font_sz=13).grid(
            row=7, column=0, padx=14, pady=(0, 14), sticky="ew")

    # ── Card: Run Settings ────────────────────────────────────────────────────
    def _build_settings_card(self, parent, row):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        card.grid(row=row, column=0, sticky="ew", pady=(0, 8))
        card.grid_columnconfigure(1, weight=1)

        section_hdr(card, "Run Settings", row=0, colspan=3)

        # Delay row
        ctk.CTkLabel(card, text="Step Delay", font=mkfont(11),
                     text_color=SUBTEXT).grid(row=2, column=0, padx=(14, 6),
                                               pady=(8, 4), sticky="w")
        self.speed_slider = ctk.CTkSlider(
            card, from_=0.1, to=10.0,
            button_color=ACCENT, button_hover_color=ACCENT2,
            progress_color=ACCENT, fg_color=CARD2,
            command=lambda v: self.delay_lbl.configure(text=f"{float(v):.1f} s"),
        )
        self.speed_slider.set(0.2)
        self.speed_slider.grid(row=2, column=1, padx=6, pady=(8, 4), sticky="ew")

        self.delay_lbl = ctk.CTkLabel(card, text="0.2 s", font=mkfont(12, "bold"),
                                      text_color=ACCENT, width=46)
        self.delay_lbl.grid(row=2, column=2, padx=(4, 14), pady=(8, 4))

        # Start row
        ctk.CTkLabel(card, text="Start Row", font=mkfont(11),
                     text_color=SUBTEXT).grid(row=3, column=0, padx=(14, 6),
                                               pady=(4, 12), sticky="w")
        self.row_entry = ctk.CTkEntry(
            card, fg_color=INPUT, border_color=BORDER, border_width=1,
            text_color=TEXT, font=mkfont(12), justify="center",
        )
        self.row_entry.insert(0, "1")
        self.row_entry.grid(row=3, column=1, padx=6, pady=(4, 12), sticky="ew")

        # Target URL row
        ctk.CTkLabel(card, text="Target URL", font=mkfont(11),
                     text_color=SUBTEXT).grid(row=4, column=0, padx=(14, 6),
                                               pady=(4, 12), sticky="w")
        self.url_entry = ctk.CTkEntry(
            card, fg_color=INPUT, border_color=BORDER, border_width=1,
            text_color=TEXT, placeholder_text_color=SUBTEXT, font=mkfont(11),
        )
        self.url_entry.insert(0, "https://ppsapportal.eu.mt.mtnet/irj/portal#EP--2001628784-Customer_Data_Maintenance__MDG_C_")
        self.url_entry.grid(row=4, column=1, columnspan=2, padx=(6, 14), pady=(4, 12), sticky="ew")

    # ── Card: Execution Controls ──────────────────────────────────────────────
    def _build_execution_card(self, parent, row):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        card.grid(row=row, column=0, sticky="ew", pady=(0, 8))
        card.grid_columnconfigure(0, weight=1)

        section_hdr(card, "Execution Controls", row=0, colspan=1)

        self.launch_btn = mkbtn(card, "  Open Browser", self.launch_browser,
                                "#1d4ed8", hover="#1e40af", height=46, bold=True, font_sz=13)
        self.launch_btn.grid(row=2, column=0, sticky="ew", padx=14, pady=(8, 5))

        self.run_btn = mkbtn(card, "  Start Automation", self.start_automation_thread,
                             SUCCESS, hover="#047857", height=46, bold=True, font_sz=13,
                             state="disabled")
        self.run_btn.grid(row=3, column=0, sticky="ew", padx=14, pady=5)

        self.stop_btn = mkbtn(card, "  Stop", self.stop_automation,
                              DANGER, hover="#b91c1c", height=46, bold=True, font_sz=13,
                              state="disabled")
        self.stop_btn.grid(row=4, column=0, sticky="ew", padx=14, pady=(5, 14))

    # ── Card: Sequence List ───────────────────────────────────────────────────
    def _build_sequence_card(self, parent, row):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        card.grid(row=row, column=0, sticky="nsew", pady=(0, 6))
        card.grid_rowconfigure(2, weight=1)   # scrollable frame expands
        card.grid_columnconfigure(0, weight=1)

        def _right(frame):
            self.seq_count_lbl = ctk.CTkLabel(
                frame, text="0 steps", font=mkfont(10, "bold"),
                fg_color=CARD2, text_color=ACCENT, corner_radius=8, padx=8, pady=2,
            )
            self.seq_count_lbl.grid(row=0, column=1, sticky="e")

        section_hdr(card, "Automation Sequence", row=0, colspan=1, right_widget_fn=_right)

        self.steps_frame = ctk.CTkScrollableFrame(
            card, fg_color=INPUT, corner_radius=10,
            scrollbar_button_color=ACCENT, scrollbar_button_hover_color=ACCENT2,
        )
        self.steps_frame.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 6))
        self.steps_frame.grid_columnconfigure(0, weight=1)

        self._show_empty_state()

        mkbtn(card, "Remove Last Step", self.remove_last_step,
              DANGER, hover="#b91c1c", height=30, font_sz=11).grid(
            row=3, column=0, padx=14, pady=(0, 12), sticky="ew")

    # ── Card: Activity Log ────────────────────────────────────────────────────
    def _build_log_card(self, parent, row):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        card.grid(row=row, column=0, sticky="nsew")
        card.grid_rowconfigure(2, weight=1)   # textbox expands
        card.grid_columnconfigure(0, weight=1)

        def _right(frame):
            mkbtn(frame, "Clear", lambda: self.status_log.delete("1.0", "end"),
                  CARD2, height=24, font_sz=10).grid(row=0, column=1, sticky="e")

        section_hdr(card, "Activity Log", row=0, colspan=1, right_widget_fn=_right)

        self.status_log = ctk.CTkTextbox(
            card, fg_color="#060d1a", text_color="#34d399",
            font=ctk.CTkFont("Cascadia Code", 11),
            border_width=0, corner_radius=8,
        )
        self.status_log.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 14))

    # ─────────────────────────────────────────────────────────────────────── #
    #  LOGIC                                                                   #
    # ─────────────────────────────────────────────────────────────────────── #
    def _on_resize(self, event):
        if event.widget is not self:
            return
        size = max(14, min(24, int(event.width / 55)))
        self.title_lbl.configure(font=mkfont(size, "bold"))

    def _on_action_change(self, choice):
        self.action_strip.configure(fg_color=ACTION_COLORS.get(choice, ACCENT))

    def _set_status(self, text, color=CARD2, text_color=SUBTEXT):
        self.status_pill.configure(text=f"  {text}  ", fg_color=color, text_color=text_color)

    def _start_progress(self):
        self.progress_bar.grid()
        self.progress_bar.start()

    def _stop_progress(self):
        self.progress_bar.stop()
        self.progress_bar.grid_remove()

    def _update_counters(self):
        n = len(self.steps)
        label = f"{n} step{'s' if n != 1 else ''}"
        self.step_counter.configure(text=label)
        self.seq_count_lbl.configure(text=label)

    def _show_empty_state(self):
        ctk.CTkLabel(
            self.steps_frame,
            text="No steps yet.\nUse the Step Builder on the left to add actions.",
            font=mkfont(12), text_color=SUBTEXT,
        ).grid(row=0, column=0, padx=20, pady=40)

    def log(self, msg): 
        self.status_log.insert("end", f"[{time.strftime('%H:%M:%S')}]  {msg}\n")
        self.status_log.see("end")

    # ── File / JSON ───────────────────────────────────────────────────────────
    def save_json_steps(self):
        if not self.steps:
            return
        path = filedialog.asksaveasfilename(defaultextension=".json",
                                            filetypes=[("JSON files", "*.json")])
        if path:
            payload = {"url": self.url_entry.get().strip(), "steps": self.steps}
            with open(path, "w") as f:
                json.dump(payload, f, indent=2)
            self.log(f"Saved {len(self.steps)} steps → {os.path.basename(path)}")

    def load_json_steps(self):
        path = filedialog.askopenfilename(filetypes=[("JSON files", "*.json")])
        if not path:
            return
        with open(path, "r") as f:
            data = json.load(f)
        if isinstance(data, list):
            # Legacy save file — steps only, leave URL untouched
            self.steps = data
        elif isinstance(data, dict):
            self.steps = data.get("steps", [])
            saved_url = data.get("url", "")
            if saved_url:
                self.url_entry.delete(0, "end")
                self.url_entry.insert(0, saved_url)
        self.refresh_steps_display()
        self.log(f"Loaded {len(self.steps)} steps from {os.path.basename(path)}")

    def browse_file(self):
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx *.xls")])
        if path:
            self.excel_path = path
            name = os.path.basename(path)
            self.file_label.configure(text=name, text_color=TEXT)
            df = pd.read_excel(path, nrows=1)
            cols = df.columns.tolist()
            self.col_picker.configure(values=cols)
            self.col_picker.set(cols[0])
            self.log(f"Excel: {name}  ({len(cols)} columns)")

    # ── Steps ─────────────────────────────────────────────────────────────────
    def add_step(self):
        step = {"action": self.action_var.get(),
                "column": self.col_picker.get(),
                "element": self.ele_entry.get()}
        self.steps.append(step)
        self.refresh_steps_display()
        self.ele_entry.delete(0, "end")
        self.log(f"Step {len(self.steps)}: {step['action']}")

    def refresh_steps_display(self):
        for w in self.steps_frame.winfo_children():
            w.destroy()
        self._update_counters()

        if not self.steps:
            self._show_empty_state()
            return

        for i, s in enumerate(self.steps):
            ac = ACTION_COLORS.get(s["action"], ACCENT)
            rc = ctk.CTkFrame(self.steps_frame, fg_color=CARD, corner_radius=10,
                              border_color=ac, border_width=1)
            rc.grid(row=i, column=0, sticky="ew", pady=3, padx=4)
            rc.grid_columnconfigure(2, weight=1)

            # Badge
            badge = ctk.CTkLabel(rc, text=f"{i+1:02d}", fg_color=ac, text_color=TEXT,
                                 font=mkfont(11, "bold"), corner_radius=8,
                                 width=32, height=26)
            badge.grid(row=0, column=0, padx=(8, 6), pady=8)

            # Action pill
            pill = ctk.CTkLabel(rc, text=s["action"], fg_color=CARD2, text_color=ac,
                                font=mkfont(10, "bold"), corner_radius=6,
                                padx=6, pady=2)
            pill.grid(row=0, column=1, padx=(0, 6), pady=8, sticky="w")

            # Detail (expands)
            detail = s["element"]
            col = s.get("column", "")
            if col and col not in ("— Column —", "Pick Column..."):
                detail += (f"  ·  {col}" if detail else col)
            detail_lbl = ctk.CTkLabel(rc, text=detail or "—", anchor="w",
                                      text_color=SUBTEXT, font=mkfont(10))
            detail_lbl.grid(row=0, column=2, sticky="ew", padx=4)

            # Controls
            br = ctk.CTkFrame(rc, fg_color="transparent")
            br.grid(row=0, column=3, padx=(4, 8))

            def _b(parent, lbl, cmd, col, danger=False):
                ctk.CTkButton(
                    parent, text=lbl, command=cmd,
                    fg_color=DANGER if danger else CARD2,
                    hover_color="#b91c1c" if danger else "#334155",
                    text_color=TEXT, font=mkfont(11),
                    corner_radius=6, width=28, height=26,
                ).grid(row=0, column=col, padx=1)

            _b(br, "^",  lambda idx=i: self.move_step_up_idx(idx),     0)
            _b(br, "v",  lambda idx=i: self.move_step_down_idx(idx),   1)
            _b(br, "^^", lambda idx=i: self.move_step_top_idx(idx),    2)
            _b(br, "vv", lambda idx=i: self.move_step_bottom_idx(idx), 3)
            _b(br, "X",  lambda idx=i: self.remove_step_idx(idx),      4, danger=True)

            # ── Drag-and-Drop bindings (badge, pill, detail — not the buttons) ──
            for _t in (rc, badge, pill, detail_lbl):
                _t.bind("<Button-1>",
                        lambda e, idx=i, w=rc: self._on_drag_start(e, idx, w))
                _t.bind("<B1-Motion>", self._on_drag_motion)
                _t.bind("<ButtonRelease-1>", self._on_drag_release)

    def remove_last_step(self):
        if self.steps:
            self.steps.pop()
            self.refresh_steps_display()

    def move_step_up_idx(self, idx):
        if idx > 0:
            self.steps[idx-1], self.steps[idx] = self.steps[idx], self.steps[idx-1]
            self.refresh_steps_display()

    def move_step_down_idx(self, idx):
        if idx < len(self.steps)-1:
            self.steps[idx+1], self.steps[idx] = self.steps[idx], self.steps[idx+1]
            self.refresh_steps_display()

    def move_step_top_idx(self, idx):
        if idx > 0:
            self.steps.insert(0, self.steps.pop(idx))
            self.refresh_steps_display()

    def move_step_bottom_idx(self, idx):
        if idx < len(self.steps)-1:
            self.steps.append(self.steps.pop(idx))
            self.refresh_steps_display()

    def remove_step_idx(self, idx):
        if 0 <= idx < len(self.steps):
            self.steps.pop(idx)
            self.refresh_steps_display()

    # ── Drag-and-Drop ─────────────────────────────────────────────────────────
    def _on_drag_start(self, event, index, widget):
        """Record the grabbed card and give it a visible highlight."""
        self._drag_data["index"]  = index
        self._drag_data["y"]      = event.y_root
        self._drag_data["widget"] = widget
        widget.configure(border_color=ACCENT2, border_width=2)

    def _on_drag_motion(self, event):
        """Highlight the grabbed card (ACCENT2) and the current drop target (WARN)."""
        if self._drag_data["index"] is None:
            return
        target_idx = self._calc_drop_index(event.y_root)
        cards = [w for w in self.steps_frame.winfo_children()
                 if isinstance(w, ctk.CTkFrame)]
        for i, card in enumerate(cards):
            if card is self._drag_data["widget"]:
                card.configure(border_color=ACCENT2, border_width=2)
            elif i == target_idx and i != self._drag_data["index"]:
                card.configure(border_color=WARN, border_width=2)
            else:
                card.configure(
                    border_color=ACTION_COLORS.get(self.steps[i]["action"], ACCENT),
                    border_width=1,
                )

    def _on_drag_release(self, event):
        """Reorder self.steps based on where the card was dropped."""
        old_index = self._drag_data["index"]
        if old_index is None:
            return

        drag_widget = self._drag_data["widget"]
        start_y     = self._drag_data["y"]

        # Movements < 8 px are treated as normal clicks — don't reorder.
        if abs(event.y_root - start_y) < 8:
            self._drag_data = {"index": None, "y": 0, "widget": None}
            if drag_widget and drag_widget.winfo_exists():
                ac = ACTION_COLORS.get(self.steps[old_index]["action"], ACCENT)
                drag_widget.configure(border_color=ac, border_width=1)
            return

        new_index = self._calc_drop_index(event.y_root)
        self._drag_data = {"index": None, "y": 0, "widget": None}

        # Restore border before refresh (refresh destroys all widgets anyway)
        if drag_widget and drag_widget.winfo_exists():
            try:
                ac = ACTION_COLORS.get(self.steps[old_index]["action"], ACCENT)
                drag_widget.configure(border_color=ac, border_width=1)
            except Exception:
                pass

        if new_index != old_index:
            self.steps.insert(new_index, self.steps.pop(old_index))
            self.refresh_steps_display()

    def _calc_drop_index(self, y_root):
        """Return the list index at which the dragged card should be inserted."""
        cards = [w for w in self.steps_frame.winfo_children()
                 if isinstance(w, ctk.CTkFrame)]
        for i, card in enumerate(cards):
            if not card.winfo_exists():
                continue
            mid = card.winfo_rooty() + card.winfo_height() // 2
            if y_root < mid:
                return i
        return max(0, len(cards) - 1)

    # ── Browser / Automation ──────────────────────────────────────────────────
    def launch_browser(self):   
        target_url = self.url_entry.get().strip()
        if not target_url:
            messagebox.showwarning("Missing URL", "Please enter a Target URL.")
            return
        options = Options()
        options.page_load_strategy = 'eager'
        prefs = {"profile.managed_default_content_settings.images": 2}
        options.add_experimental_option("prefs", prefs)
        options.add_experimental_option("detach", True)
        # ── CORS Killer: allow cross-frame JS injection inside SAP's nested iframes ──
        options.add_argument("--disable-web-security")
        options.add_argument("--disable-site-isolation-trials")
        options.add_argument("--disable-features=IsolateOrigins,site-per-process")
        self.driver = webdriver.Edge(options=options)
        self.driver.get(target_url)
        self.run_btn.configure(state="normal")
        self._set_status("READY", SUCCESS, "#fff")
        self.log(f"Browser launched  ·  {target_url}")

    # ── Magic Element Picker ──────────────────────────────────────────────────
    def pick_element_from_browser(self):
        if not self.driver:
            messagebox.showerror("Browser Not Open", "Launch the browser first.")
            return

        self.pick_btn.configure(state="disabled", text="  Waiting for click…")
        self.log("Magic Picker active — click any SAP element in the browser.")

        # JavaScript payload — injected into EVERY reachable frame.
        # Strategy:
        #   • mousedown + capture phase  → beats SAP's own event hijackers
        #   • stopImmediatePropagation + preventDefault  → freezes SAP
        #   • Smart XPath priority: stable attrs → visible text → DOM path (no @id)
        #   • Fires alert('__SAP_XPATH__' + xpath) after 50 ms
        #     Alerts are global and pierce all cross-origin iframe boundaries,
        #     so Python can intercept the value via EC.alert_is_present().
        JS = r"""
(function() {
    if (window.__sapPickH) {
        document.removeEventListener('mousedown', window.__sapPickH, true);
    }

    function smartXPath(el) {
        if (!el || el.nodeType !== 1) return '';
        var tag = el.tagName.toLowerCase();

        // Priority 1: stable, readable attributes — works on any website
        var stableAttrs = ['name', 'placeholder', 'aria-label', 'title'];
        for (var i = 0; i < stableAttrs.length; i++) {
            var attr = stableAttrs[i];
            var val = (el.getAttribute(attr) || '').trim();
            if (val.length > 0) {
                return '//' + tag + '[@' + attr + '=\'' +
                       val.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + '\']';
            }
        }

        // Priority 2: visible inner text for interactive elements (≤50 chars)
        var interactives = ['button', 'a', 'span', 'div', 'td', 'th', 'li'];
        if (interactives.indexOf(tag) !== -1) {
            var raw = (el.innerText || el.textContent || '').trim();
            if (raw.length > 0 && raw.length <= 50) {
                return '//*[normalize-space(text())=\'' +
                       raw.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + '\']';
            }
        }

        // Priority 3: relative DOM path — NEVER uses @id (SAP IDs are dynamic)
        var parts = [];
        var node = el;
        while (node && node.nodeType === 1 && node.tagName.toLowerCase() !== 'html') {
            var t = node.tagName.toLowerCase();
            var idx = 1;
            var total = 0;
            var sib = node.parentNode ? node.parentNode.firstChild : null;
            var cur = node.previousSibling;
            while (cur) {
                if (cur.nodeType === 1 && cur.tagName === node.tagName) idx++;
                cur = cur.previousSibling;
            }
            while (sib) {
                if (sib.nodeType === 1 && sib.tagName === node.tagName) total++;
                sib = sib.nextSibling;
            }
            parts.unshift(total > 1 ? t + '[' + idx + ']' : t);
            node = node.parentNode;
        }
        return '//' + parts.join('/');
    }

    window.__sapPickH = function(e) {
        e.stopImmediatePropagation();
        e.preventDefault();
        document.removeEventListener('mousedown', window.__sapPickH, true);
        var xpath = smartXPath(e.target);
        // 50 ms delay lets SAP's own handlers bail out before the alert fires
        setTimeout(function() { alert('__SAP_XPATH__' + xpath); }, 50);
    };

    document.addEventListener('mousedown', window.__sapPickH, true);
})();
"""

        def _worker():
            try:
                # ── Step 1: Reset to top-level frame ──────────────────────────
                self.driver.switch_to.default_content()

                # ── Step 2: Recursively inject JS into every reachable frame ──
                def inject_recursively(driver):
                    try:
                        driver.execute_script(JS)
                    except Exception:
                        pass
                    try:
                        frames = driver.find_elements(By.CSS_SELECTOR, "iframe, frame")
                    except Exception:
                        return
                    for frame in frames:
                        try:
                            driver.switch_to.frame(frame)
                            inject_recursively(driver)
                            driver.switch_to.parent_frame()
                        except Exception:
                            # Completely locked cross-origin frame — skip it
                            try:
                                driver.switch_to.parent_frame()
                            except Exception:
                                driver.switch_to.default_content()

                inject_recursively(self.driver)
                self.driver.switch_to.default_content()

                # ── Step 3: Wait for the alert bridge (up to 20 s) ───────────
                alert = WebDriverWait(self.driver, 20).until(EC.alert_is_present())
                alert_text = alert.text
                alert.dismiss()

                if alert_text and alert_text.startswith("__SAP_XPATH__"):
                    xpath = alert_text[len("__SAP_XPATH__"):].strip()

                    def _update(v=xpath):
                        self.ele_entry.delete(0, "end")
                        self.ele_entry.insert(0, v)
                        self.pick_btn.configure(state="normal", text="  Pick in Browser")
                        self.log(f"Captured XPath: {v}")

                    self.after(0, _update)
                else:
                    # Unrelated alert — just reset the button
                    self.after(
                        0,
                        lambda: self.pick_btn.configure(
                            state="normal", text="  Pick in Browser"
                        ),
                    )
                    self.after(0, lambda: self.log("Picker: unexpected alert dismissed."))

            except Exception as e:
                err_msg = str(e)[:80]
                self.after(
                    0,
                    lambda: self.pick_btn.configure(
                        state="normal", text="  Pick in Browser"
                    ),
                )
                self.after(0, lambda err=err_msg: self.log(f"Picker error: {err}"))

        threading.Thread(target=_worker, daemon=True).start()

    def clean_error_msg(self, e: Exception) -> str:
        raw_msg = str(e)
        if "Stacktrace:" in raw_msg:
            raw_msg = raw_msg.split("Stacktrace:")[0].strip()
        if not raw_msg:
            return "Element not found or timed out."
        return raw_msg

    def stop_automation(self):
        self.is_running = False
        self._set_status("STOPPING", WARN, "#fff")

    def start_automation_thread(self):
        threading.Thread(target=self.execute_sequence, daemon=True).start()

    def execute_sequence(self):
        self.is_running = True
        self.run_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.after(0, lambda: self._set_status("RUNNING", ACCENT, "#fff"))
        self.after(0, self._start_progress)

        try:
            if not self.excel_path or not os.path.exists(self.excel_path):
                messagebox.showerror("Missing Excel",
                                     "Please select a valid Excel file before starting.")
                self.log("No Excel file selected.")
                return

            start_row = int(self.row_entry.get()) - 1
            df = pd.read_excel(self.excel_path)

            for index in range(start_row, len(df)):
                if not self.is_running:
                    break
                row = df.iloc[index]
                self.log(f"Row {index + 1}")
                self.row_entry.delete(0, "end")
                self.row_entry.insert(0, str(index + 1))

                for step in self.steps:
                    if not self.is_running:
                        break
                    try:
                        target = step["element"]
                        wait   = WebDriverWait(self.driver, 15)

                        if step["action"] == "Switch to Default Frame":
                            self.driver.switch_to.default_content()
                            self.log("  Switched to main frame")
                            continue

                        if step["action"] == "Switch Window":
                            windows = self.driver.window_handles
                            if windows:
                                self.driver.switch_to.window(windows[-1])
                                self.log("🪟 Switched to new window/tab")
                            continue

                        if step["action"] == "Wait for Element":
                            long_wait = WebDriverWait(self.driver, 60)
                            if target.startswith("/") or target.startswith("("):
                                long_wait.until(EC.presence_of_element_located((By.XPATH, target)))
                            else:
                                try:
                                    long_wait.until(EC.presence_of_element_located((By.ID, target)))
                                except Exception:
                                    long_wait.until(EC.presence_of_element_located((By.NAME, target)))
                            self.log("✅ Element loaded, resuming sequence...")
                            continue

                        if target.startswith("/") or target.startswith("("):
                            el = wait.until(EC.presence_of_element_located((By.XPATH, target)))
                        else:
                            try:
                                el = wait.until(EC.presence_of_element_located((By.ID, target)))
                            except Exception:
                                el = wait.until(EC.presence_of_element_located((By.NAME, target)))

                        if step["action"] == "Type (Send Keys)":
                            val = row[step["column"]]
                            clean = (str(int(val))
                                     if isinstance(val, float) and val.is_integer()
                                     else str(val))
                            el.clear()
                            el.send_keys(clean)
                        elif step["action"] == "Click Element":
                            self.driver.execute_script("arguments[0].click();", el)
                        elif step["action"] == "Double Click Element":
                            self.driver.execute_script(
                                "var e=new MouseEvent('dblclick',{bubbles:true});"
                                "arguments[0].dispatchEvent(e);", el)
                        elif step["action"] == "Press Enter":
                            el.send_keys(Keys.ENTER)
                        elif step["action"] == "Clear Field":
                            el.clear()
                            el.send_keys(Keys.CONTROL + "a")
                            el.send_keys(Keys.BACKSPACE)
                        elif step["action"] == "Switch to Iframe":
                            iframe_wait = WebDriverWait(self.driver, 30)
                            if target.startswith("/") or target.startswith("("):
                                iframe_wait.until(EC.frame_to_be_available_and_switch_to_it((By.XPATH, target)))
                            elif target:
                                try:
                                    iframe_wait.until(EC.frame_to_be_available_and_switch_to_it((By.ID, target)))
                                except Exception:
                                    iframe_wait.until(EC.frame_to_be_available_and_switch_to_it((By.NAME, target)))
                            else:
                                self.driver.switch_to.frame(el)
                            self.log(f"  ✅ Switched to Iframe: {target}")
                            continue
                        elif step["action"] == "Click Dynamic Value":
                            col_name = step.get("column")
                            if not col_name or col_name == "Unnamed: 0":
                                self.log("  ⚠️ Click Dynamic Value: no column assigned, skipping.")
                                continue
                            excel_val = str(row[col_name]).strip()
                            if not excel_val or excel_val.lower() in ("nan", "none"):
                                self.log(f"  ⚠️ Click Dynamic Value: empty value in column '{col_name}', skipping.")
                                continue
                            dynamic_xpath = (
                                f"//*[normalize-space(text())='{excel_val}'"
                                f" or contains(text(), '{excel_val}')]"
                            )
                            try:
                                dyn_el = WebDriverWait(self.driver, 15).until(
                                    EC.element_to_be_clickable((By.XPATH, dynamic_xpath))
                                )
                                dyn_el.click()
                                self.log(f"  ✅ Clicked dynamic value: {excel_val}")
                            except Exception as dyn_e:
                                self.log(f"  ❌ Click Dynamic Value failed: {self.clean_error_msg(dyn_e)}")
                            continue

                        time.sleep(self.speed_slider.get())

                    except Exception as e:
                        clean_msg = self.clean_error_msg(e)
                        self.log(f"  ❌ Step Failed: {clean_msg}")

        finally:
            self.is_running = False
            self.run_btn.configure(state="normal")
            self.stop_btn.configure(state="disabled")
            self.after(0, self._stop_progress)
            self.after(0, lambda: self._set_status("IDLE", CARD2, SUBTEXT))
            self.log("── Sequence finished ──")


if __name__ == "__main__":
    app = AutomationApp()
    app.mainloop()
