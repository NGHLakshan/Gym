import customtkinter as ctk
import openpyxl
import datetime
import os
import tkinter.messagebox as messagebox
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

EXCEL_FILE = "Gym_Management.xlsx"

# ─────────────── colour palette ───────────────
BG_COLOR      = "#111318"
SIDEBAR_COLOR = "#161b22"
CARD_COLOR    = "#1e2330"
ACCENT        = "#3b82f6"   # blue
GREEN         = "#22c55e"
ORANGE        = "#f59e0b"
RED           = "#ef4444"

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Ultimate Fitness Gym — Management")
        self.geometry("1100x680")
        self.minsize(900, 600)
        self.configure(fg_color=BG_COLOR)

        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(1, weight=1)

        self._build_sidebar()
        self._build_main_area()
        self.ensure_excel()
        self.show_page("dashboard")

    # ─────────────── sidebar ───────────────────
    def _build_sidebar(self):
        sb = ctk.CTkFrame(self, width=220, fg_color=SIDEBAR_COLOR, corner_radius=0)
        sb.grid(row=0, column=0, sticky="nsew")
        sb.grid_propagate(False)
        sb.grid_rowconfigure(10, weight=1)

        ctk.CTkLabel(sb, text="🏋️ Ultimate Fitness", font=ctk.CTkFont("Arial", 18, "bold"),
                     text_color=ACCENT).grid(row=0, column=0, pady=(30, 5), padx=20, sticky="w")
        ctk.CTkLabel(sb, text="Gym — Management", font=ctk.CTkFont("Arial", 10),
                     text_color="#888").grid(row=1, column=0, padx=20, sticky="w")

        ctk.CTkFrame(sb, height=1, fg_color="#2d353f").grid(
            row=2, column=0, sticky="ew", padx=15, pady=15)

        self._nav_btns = {}
        pages = [
            ("📊  Dashboard",   "dashboard"),
            ("✅  Attendance",  "attendance"),
            ("👤  Members",     "members"),
            ("💰  Payments",    "payments"),
            ("🕒  History",     "history"),
        ]
        for r, (label, key) in enumerate(pages, start=3):
            btn = ctk.CTkButton(sb, text=label, anchor="w",
                                font=ctk.CTkFont("Arial", 13),
                                height=42, corner_radius=8,
                                fg_color="transparent", hover_color="#22283a",
                                text_color="white",
                                command=lambda k=key: self.show_page(k))
            btn.grid(row=r, column=0, padx=12, pady=3, sticky="ew")
            self._nav_btns[key] = btn

        ctk.CTkLabel(sb, text="v2.0  •  Offline", font=ctk.CTkFont("Arial", 9),
                     text_color="#555").grid(row=99, column=0, pady=15)

    # ─────────────── main area ─────────────────
    def _build_main_area(self):
        self.main = ctk.CTkFrame(self, fg_color=BG_COLOR, corner_radius=0)
        self.main.grid(row=0, column=1, sticky="nsew")
        self.main.grid_rowconfigure(0, weight=1)
        self.main.grid_columnconfigure(0, weight=1)

        self.pages = {}
        for key, builder in [
            ("dashboard",  self._page_dashboard),
            ("attendance", self._page_attendance),
            ("members",    self._page_members),
            ("payments",   self._page_payments),
            ("history",    self._page_history),
        ]:
            frame = ctk.CTkFrame(self.main, fg_color=BG_COLOR, corner_radius=0)
            frame.grid(row=0, column=0, sticky="nsew")
            self.pages[key] = frame
            builder(frame)

    def show_page(self, key):
        for k, btn in self._nav_btns.items():
            btn.configure(fg_color=ACCENT if k == key else "transparent")
        for k, frame in self.pages.items():
            frame.tkraise() if k == key else None
        self.pages[key].tkraise()
        if key == "dashboard":
            self.refresh_dashboard()

    def _page_dashboard(self, root):
        root.grid_rowconfigure(0, weight=1)
        root.grid_columnconfigure(0, weight=1)

        # Main scrollable container for dashboard
        self.dash_scroll = ctk.CTkScrollableFrame(root, fg_color="transparent", corner_radius=0)
        self.dash_scroll.grid(row=0, column=0, sticky="nsew")
        self.dash_scroll.grid_columnconfigure(0, weight=1)

        # Header inside scroll
        ctk.CTkLabel(self.dash_scroll, text="Dashboard", font=ctk.CTkFont("Arial", 24, "bold"),
                     text_color="white").grid(row=0, column=0, sticky="w", padx=25, pady=(25, 5))
        self.dash_date_lbl = ctk.CTkLabel(self.dash_scroll, text="", font=ctk.CTkFont("Arial", 11),
                                           text_color="#888")
        self.dash_date_lbl.grid(row=1, column=0, sticky="w", padx=25, pady=(0, 15))

        # Stat cards + chart
        content = ctk.CTkFrame(self.dash_scroll, fg_color="transparent")
        content.grid(row=2, column=0, sticky="nsew", padx=20)
        content.grid_columnconfigure(0, weight=1)
        content.grid_rowconfigure(1, weight=1)

        # ── 4 stat cards row ──
        cards_row = ctk.CTkFrame(content, fg_color="transparent")
        cards_row.grid(row=0, column=0, sticky="ew", pady=(0, 18))
        for i in range(4):
            cards_row.grid_columnconfigure(i, weight=1)

        self._stat_cards = {}
        card_defs = [
            ("total_members",    "Total Members",    "👥", ACCENT),
            ("active_members",   "Active Members",   "✅",  GREEN),
            ("inactive_members", "Inactive Members", "🚫", "#888"),
            ("today_checkins",   "Today Check-Ins",  "📅", ORANGE),
            ("monthly_income",   "Monthly Income",   "💰", RED),
        ]
        for i in range(5):
            cards_row.grid_columnconfigure(i, weight=1)
        for col, (key, title, icon, color) in enumerate(card_defs):
            card = ctk.CTkFrame(cards_row, fg_color=CARD_COLOR, corner_radius=12)
            card.grid(row=0, column=col, padx=(0 if col == 0 else 8, 0), sticky="ew")
            ctk.CTkLabel(card, text=icon, font=ctk.CTkFont("Arial", 22)).pack(anchor="w", padx=14, pady=(12, 2))
            val_lbl = ctk.CTkLabel(card, text="—", font=ctk.CTkFont("Arial", 24, "bold"),
                                   text_color=color)
            val_lbl.pack(anchor="w", padx=14)
            ctk.CTkLabel(card, text=title, font=ctk.CTkFont("Arial", 10),
                         text_color="#888").pack(anchor="w", padx=14, pady=(0, 12))
            self._stat_cards[key] = val_lbl

        # ── chart + right panels in a split row ──
        bottom_row = ctk.CTkFrame(content, fg_color="transparent")
        bottom_row.grid(row=1, column=0, sticky="nsew", pady=(0, 8))
        bottom_row.grid_columnconfigure(0, weight=3)
        bottom_row.grid_columnconfigure(1, weight=2)
        bottom_row.grid_rowconfigure(0, weight=1)

        # ── status summary row below charts ──
        status_row = ctk.CTkFrame(content, fg_color="transparent")
        status_row.grid(row=2, column=0, sticky="nsew", pady=(0, 16))
        status_row.grid_columnconfigure(0, weight=1)
        status_row.grid_columnconfigure(1, weight=1)
        status_row.grid_rowconfigure(0, weight=1)
        content.grid_rowconfigure(2, weight=1)

        # Active members list
        act_frame = ctk.CTkFrame(status_row, fg_color=CARD_COLOR, corner_radius=12)
        act_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        ctk.CTkLabel(act_frame, text="✅ Active Members",
                     font=ctk.CTkFont("Arial", 13, "bold"),
                     text_color=GREEN).pack(anchor="w", padx=16, pady=(14, 2))
        self._active_list_scroll = ctk.CTkScrollableFrame(act_frame, fg_color="transparent", height=150)
        self._active_list_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 10))

        # Inactive members list
        inact_frame = ctk.CTkFrame(status_row, fg_color=CARD_COLOR, corner_radius=12)
        inact_frame.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        ctk.CTkLabel(inact_frame, text="🚫 Inactive Members",
                     font=ctk.CTkFont("Arial", 13, "bold"),
                     text_color="#888").pack(anchor="w", padx=16, pady=(14, 2))
        self._inactive_list_scroll = ctk.CTkScrollableFrame(inact_frame, fg_color="transparent", height=150)
        self._inactive_list_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 10))

        chart_frame = ctk.CTkFrame(bottom_row, fg_color=CARD_COLOR, corner_radius=12)
        chart_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        ctk.CTkLabel(chart_frame, text="Monthly Income  (Rs)",
                     font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="white").pack(anchor="w", padx=20, pady=(16, 0))
        self._chart_frame = chart_frame
        self._chart_canvas = None

        # ── Dashboard Alerts column (right side) ──
        alerts_col = ctk.CTkFrame(bottom_row, fg_color="transparent")
        alerts_col.grid(row=0, column=1, sticky="nsew")
        alerts_col.grid_rowconfigure(0, weight=1)
        alerts_col.grid_rowconfigure(1, weight=1)
        alerts_col.grid_columnconfigure(0, weight=1)

        # ── 1. Payment required panel ──
        pay_alert_frame = ctk.CTkFrame(alerts_col, fg_color=CARD_COLOR, corner_radius=12)
        pay_alert_frame.grid(row=0, column=0, sticky="nsew", pady=(0, 6))
        ctk.CTkLabel(pay_alert_frame, text="💰 Payment Required",
                     font=ctk.CTkFont("Arial", 13, "bold"),
                     text_color=RED).pack(anchor="w", padx=16, pady=(16, 2))
        ctk.CTkLabel(pay_alert_frame, text="3+ visits but no payment",
                     font=ctk.CTkFont("Arial", 10),
                     text_color="#888").pack(anchor="w", padx=16, pady=(0, 8))
        self._pay_alert_scroll = ctk.CTkScrollableFrame(pay_alert_frame, fg_color="transparent")
        self._pay_alert_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 12))

        # ── 2. attendance patterns panel ──
        pat_frame = ctk.CTkFrame(alerts_col, fg_color=CARD_COLOR, corner_radius=12)
        pat_frame.grid(row=1, column=0, sticky="nsew", pady=(6, 0))
        ctk.CTkLabel(pat_frame, text="⚠️ Low-Visit Members",
                     font=ctk.CTkFont("Arial", 13, "bold"),
                     text_color=ORANGE).pack(anchor="w", padx=16, pady=(16, 2))
        ctk.CTkLabel(pat_frame, text="≤ 4 visits this month",
                     font=ctk.CTkFont("Arial", 10),
                     text_color="#888").pack(anchor="w", padx=16, pady=(0, 8))
        self._pattern_scroll = ctk.CTkScrollableFrame(pat_frame, fg_color="transparent")
        self._pattern_scroll.pack(fill="both", expand=True, padx=8, pady=(0, 12))

    def refresh_dashboard(self):
        now = datetime.datetime.now()
        self.dash_date_lbl.configure(text=now.strftime("%A, %d %B %Y  •  %I:%M %p"))

        if not os.path.exists(EXCEL_FILE):
            return
        try:
            wb  = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            wm  = wb["Members"]
            wa  = wb["Attendance"]
            wp  = wb["Payments"]

            total = active = inactive = 0
            active_members_list   = []
            inactive_members_list = []
            for r in range(2, wm.max_row + 1):
                m_id   = wm.cell(r, 1).value
                m_name = wm.cell(r, 2).value
                m_plan = wm.cell(r, 6).value
                if m_id:
                    total += 1
                    if wm.cell(r, 8).value == "Active":
                        active += 1
                        active_members_list.append((m_id, m_name, m_plan))
                    else:
                        inactive += 1
                        inactive_members_list.append((m_id, m_name, m_plan))

            today_str = now.strftime("%Y-%m-%d")
            today_count = 0
            for r in range(2, wa.max_row + 1):
                d = wa.cell(r, 1).value
                if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                if str(d) == today_str:
                    today_count += 1

            # Monthly income from Payments sheet
            month_income = {}
            # Build set of member IDs who paid this month
            this_month = now.strftime("%B")
            paid_this_month = set()
            for r in range(2, wp.max_row + 1):
                month = wp.cell(r, 6).value
                amt   = wp.cell(r, 5).value
                mid_p = wp.cell(r, 2).value
                if month and isinstance(amt, (int, float)):
                    month_income[month] = month_income.get(month, 0) + amt
                if month == this_month and mid_p:
                    paid_this_month.add(str(mid_p))

            monthly_now = month_income.get(this_month, 0)

            self._stat_cards["total_members"].configure(text=str(total))
            self._stat_cards["active_members"].configure(text=str(active))
            self._stat_cards["inactive_members"].configure(text=str(inactive))
            self._stat_cards["today_checkins"].configure(text=str(today_count))
            self._stat_cards["monthly_income"].configure(text=f"Rs {monthly_now:,}")

            # Attendance patterns – count visits per active member this month
            this_m = now.strftime("%Y-%m")
            visit_count = {}
            for r in range(2, wa.max_row + 1):
                d = wa.cell(r, 1).value
                mid_v = wa.cell(r, 2).value
                if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                if d and str(d).startswith(this_m) and mid_v:
                    visit_count[mid_v] = visit_count.get(mid_v, 0) + 1

            # Collect active members with ≤ 4 visits
            low_visit = []
            # Collect members with ≥ 3 visits but no payment this month
            payment_pending = []
            for r in range(2, wm.max_row + 1):
                m_id   = wm.cell(r, 1).value
                m_name = wm.cell(r, 2).value
                status = wm.cell(r, 8).value
                if m_id and status == "Active":
                    visits = visit_count.get(m_id, 0)
                    if visits <= 4:
                        low_visit.append((m_id, m_name, visits))
                    if visits >= 3 and str(m_id) not in paid_this_month:
                        payment_pending.append((m_id, m_name, visits))

            wb.close()
            self._draw_chart(month_income)
            self._draw_patterns(low_visit)
            self._draw_payment_alerts(payment_pending)
            self._draw_member_status(active_members_list, inactive_members_list)
        except Exception as e:
            print("Dashboard refresh error:", e)

    def _draw_chart(self, data: dict):
        MONTH_ORDER = ["January","February","March","April","May","June",
                       "July","August","September","October","November","December"]
        labels  = [m[:3] for m in MONTH_ORDER if m in data]
        values  = [data[m] for m in MONTH_ORDER if m in data]

        if not labels:
            return

        if self._chart_canvas:
            self._chart_canvas.get_tk_widget().destroy()

        fig, ax = plt.subplots(figsize=(7, 3), dpi=96)
        fig.patch.set_facecolor("#1e2330")
        ax.set_facecolor("#1e2330")

        bars = ax.bar(labels, values, color=ACCENT, width=0.55, zorder=3)
        for bar, val in zip(bars, values):
            ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + max(values)*0.01,
                    f"Rs {int(val):,}", ha="center", va="bottom",
                    color="white", fontsize=8)

        ax.set_ylabel("Income (Rs)", color="#888", fontsize=9)
        ax.tick_params(colors="white", labelsize=9)
        ax.spines[:].set_visible(False)
        ax.yaxis.grid(True, color="#2d353f", zorder=0)
        ax.set_axisbelow(True)
        fig.tight_layout(pad=1.5)

        canvas = FigureCanvasTkAgg(fig, master=self._chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=15, pady=(5, 15))
        self._chart_canvas = canvas
        plt.close(fig)

    def _draw_payment_alerts(self, payment_pending):
        for w in self._pay_alert_scroll.winfo_children(): w.destroy()
        if not payment_pending:
            ctk.CTkLabel(self._pay_alert_scroll, text="All cleared! No pending payments ✅",
                         text_color=GREEN, font=ctk.CTkFont("Arial", 11)).pack(pady=8)
            return
        for mid, name, visits in sorted(payment_pending, key=lambda x: -x[2]):
            row = ctk.CTkFrame(self._pay_alert_scroll, fg_color="#2a1a1a", corner_radius=8)
            row.pack(fill="x", pady=3, padx=4)
            ctk.CTkLabel(row, text=f"{visits}x",
                         font=ctk.CTkFont("Arial", 13, "bold"),
                         text_color=RED, width=32).grid(row=0, column=0, padx=8, pady=6)
            ctk.CTkLabel(row, text=f"{name}",
                         font=ctk.CTkFont("Arial", 11),
                         text_color="white", anchor="w").grid(row=0, column=1, padx=4, sticky="w")
            ctk.CTkLabel(row, text=f"{mid}  •  ⚠️ No payment",
                         font=ctk.CTkFont("Arial", 9),
                         text_color="#e87070", anchor="w").grid(row=1, column=1, padx=4, sticky="w", pady=(0, 4))
            
            # Action button
            row.grid_columnconfigure(1, weight=1)
            ctk.CTkButton(row, text="Pay", width=50, height=22,
                          fg_color=GREEN, hover_color="#16a34a",
                          font=ctk.CTkFont("Arial", 10, "bold"),
                          command=lambda m=mid: self._quick_pay_from_dash(m)).grid(
                              row=0, rowspan=2, column=2, padx=10, sticky="e")

    def _draw_member_status(self, active_list, inactive_list):
        # Active panel
        for w in self._active_list_scroll.winfo_children(): w.destroy()
        if not active_list:
            ctk.CTkLabel(self._active_list_scroll, text="No active members",
                         text_color="#555", font=ctk.CTkFont("Arial", 11)).pack(pady=6)
        else:
            for mid, name, plan in active_list:
                row = ctk.CTkFrame(self._active_list_scroll, fg_color="#162116", corner_radius=7)
                row.pack(fill="x", pady=2, padx=4)
                ctk.CTkLabel(row, text="●", text_color=GREEN,
                             font=ctk.CTkFont("Arial", 11), width=16).grid(row=0, column=0, padx=(8, 4), pady=5)
                ctk.CTkLabel(row, text=str(name), text_color="white",
                             font=ctk.CTkFont("Arial", 11), anchor="w").grid(row=0, column=1, sticky="w")
                ctk.CTkLabel(row, text=f"{mid}  •  {plan or '—'}",
                             text_color="#5a8f5a", font=ctk.CTkFont("Arial", 9),
                             anchor="w").grid(row=1, column=1, sticky="w", pady=(0, 4))

        # Inactive panel
        for w in self._inactive_list_scroll.winfo_children(): w.destroy()
        if not inactive_list:
            ctk.CTkLabel(self._inactive_list_scroll, text="No inactive members",
                         text_color="#555", font=ctk.CTkFont("Arial", 11)).pack(pady=6)
        else:
            for mid, name, plan in inactive_list:
                row = ctk.CTkFrame(self._inactive_list_scroll, fg_color="#252525", corner_radius=7)
                row.pack(fill="x", pady=2, padx=4)
                ctk.CTkLabel(row, text="●", text_color="#555",
                             font=ctk.CTkFont("Arial", 11), width=16).grid(row=0, column=0, padx=(8, 4), pady=5)
                ctk.CTkLabel(row, text=str(name), text_color="#888",
                             font=ctk.CTkFont("Arial", 11), anchor="w").grid(row=0, column=1, sticky="w")
                ctk.CTkLabel(row, text=f"{mid}  •  {plan or '—'}",
                             text_color="#555", font=ctk.CTkFont("Arial", 9),
                             anchor="w").grid(row=1, column=1, sticky="w", pady=(0, 4))

    def _quick_pay_from_dash(self, mid):
        self.show_page("payments")
        self.pay_vars["mid"].set(mid)
        # Pre-fill amount by looking up member fee
        if os.path.exists(EXCEL_FILE):
            try:
                wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
                ws = wb["Members"]
                for r in range(2, ws.max_row + 1):
                    if str(ws.cell(r, 1).value) == mid:
                        fee = ws.cell(r, 7).value
                        if fee: self.pay_vars["amt"].set(str(fee))
                        break
                wb.close()
            except: pass

    def _draw_patterns(self, low_visit):
        for w in self._pattern_scroll.winfo_children(): w.destroy()
        if not low_visit:
            ctk.CTkLabel(self._pattern_scroll, text="All members attending well! ✅",
                         text_color=GREEN, font=ctk.CTkFont("Arial", 11)).pack(pady=8)
            return
        for mid, name, visits in sorted(low_visit, key=lambda x: x[2]):
            row = ctk.CTkFrame(self._pattern_scroll, fg_color="#252c3a", corner_radius=8)
            row.pack(fill="x", pady=3, padx=4)
            badge_col = RED if visits == 0 else ORANGE
            ctk.CTkLabel(row, text=f"{visits}x",
                         font=ctk.CTkFont("Arial", 13, "bold"),
                         text_color=badge_col, width=32).grid(row=0, column=0, padx=8, pady=6)
            ctk.CTkLabel(row, text=f"{name}",
                         font=ctk.CTkFont("Arial", 11),
                         text_color="white", anchor="w").grid(row=0, column=1, padx=4, sticky="w")
            ctk.CTkLabel(row, text=mid,
                         font=ctk.CTkFont("Arial", 9),
                         text_color="#666", anchor="w").grid(row=1, column=1, padx=4, sticky="w")

    # ─────────────── ATTENDANCE PAGE ───────────
    def _page_attendance(self, root):
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(3, weight=1)

        ctk.CTkLabel(root, text="Attendance", font=ctk.CTkFont("Arial", 24, "bold"),
                     text_color="white").grid(row=0, column=0, sticky="w", padx=30, pady=(25, 20))

        card = ctk.CTkFrame(root, fg_color=CARD_COLOR, corner_radius=14)
        card.grid(row=1, column=0, padx=30, pady=10, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(card, text="Enter Member ID to Check In or Check Out",
                     font=ctk.CTkFont("Arial", 13), text_color="#aaa").pack(pady=(20, 10))

        self.attn_id_var = ctk.StringVar()
        e = ctk.CTkEntry(card, textvariable=self.attn_id_var,
                         placeholder_text="e.g.  M001",
                         width=320, height=52, font=ctk.CTkFont("Arial", 20),
                         justify="center")
        e.pack(pady=10)
        e.bind("<Return>", lambda _: self._do_checkin())

        btn_row = ctk.CTkFrame(card, fg_color="transparent")
        btn_row.pack(pady=15)

        ctk.CTkButton(btn_row, text="✅  CHECK IN", command=self._do_checkin,
                      width=160, height=50, font=ctk.CTkFont("Arial", 15, "bold"),
                      fg_color=GREEN, hover_color="#16a34a", corner_radius=10).pack(side="left", padx=10)
        ctk.CTkButton(btn_row, text="🚪  CHECK OUT", command=self._do_checkout,
                      width=160, height=50, font=ctk.CTkFont("Arial", 15, "bold"),
                      fg_color=ORANGE, hover_color="#d97706", corner_radius=10).pack(side="left", padx=10)

        self.attn_status = ctk.CTkLabel(card, text="", font=ctk.CTkFont("Arial", 13))
        self.attn_status.pack(pady=(5, 20))

        # Recent log
        ctk.CTkLabel(root, text="Today's Log", font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="white").grid(row=2, column=0, sticky="w", padx=30, pady=(20, 6))

        log_frame = ctk.CTkScrollableFrame(root, fg_color=CARD_COLOR, corner_radius=12)
        log_frame.grid(row=3, column=0, sticky="nsew", padx=30, pady=(0, 20))
        self._log_frame = log_frame
        self._refresh_log()

    def _get_name(self, mid, wb):
        ws = wb["Members"]
        for r in range(2, ws.max_row + 1):
            if ws.cell(r, 1).value == mid:
                return ws.cell(r, 2).value
        return None

    def _do_checkin(self):
        mid = self.attn_id_var.get().strip().upper()
        if not mid:
            self._set_attn_status("Please enter a Member ID", RED); return
        try:
            wb   = openpyxl.load_workbook(EXCEL_FILE)
            name = self._get_name(mid, wb)
            if not name:
                self._set_attn_status(f"❌  Member '{mid}' not found", RED)
                wb.close(); return

            ws    = wb["Attendance"]
            now   = datetime.datetime.now()
            today = now.strftime("%Y-%m-%d")

            # Check if already visited today
            for r in range(2, ws.max_row + 1):
                d = ws.cell(r, 1).value
                if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                if str(d) == today and ws.cell(r, 2).value == mid:
                    self._set_attn_status(f"⚠️  {name} has already visited today!", ORANGE)
                    wb.close(); return

            nr = ws.max_row + 1
            ws.append([today, mid, name, now.time(), None,
                       f'=IF(AND(D{nr}<>"",E{nr}<>""),E{nr}-D{nr},"")'])
            ws.cell(nr, 6).number_format = '[h]:mm'

            wb.save(EXCEL_FILE)
            
            # Check for 3+ visits and no payment (Real-time alert)
            visits = 0
            this_m = now.strftime("%Y-%m")
            for r in range(2, ws.max_row + 1):
                d = ws.cell(r, 1).value
                if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                if str(d).startswith(this_m) and ws.cell(r, 2).value == mid:
                    visits += 1
            
            this_month_name = now.strftime("%B")
            paid = False
            wp = wb["Payments"]
            for r in range(2, wp.max_row + 1):
                if str(wp.cell(r, 2).value) == mid and wp.cell(r, 6).value == this_month_name:
                    paid = True
                    break
            
            msg = f"✅  {name} checked in at {now.strftime('%I:%M %p')}"
            if visits >= 3 and not paid:
                msg += f"\n⚠️  PAYMENT REQUIRED: {visits} visits this month!"
                self._set_attn_status(msg, RED)
                messagebox.showwarning("Payment Alert", f"{name} has {visits} visits this month but has not paid for {this_month_name}!")
            else:
                self._set_attn_status(msg, GREEN)

            self.attn_id_var.set("")
            self._refresh_log()
        except Exception as ex:
            self._set_attn_status(f"Error: {ex}", RED)

    def _do_checkout(self):
        mid = self.attn_id_var.get().strip().upper()
        if not mid:
            self._set_attn_status("Please enter a Member ID", RED); return
        try:
            wb   = openpyxl.load_workbook(EXCEL_FILE)
            name = self._get_name(mid, wb)
            if not name:
                self._set_attn_status(f"❌  Member '{mid}' not found", RED)
                wb.close(); return

            ws    = wb["Attendance"]
            now   = datetime.datetime.now()
            today = now.strftime("%Y-%m-%d")
            done  = False

            for r in range(ws.max_row, 1, -1):
                d = ws.cell(r, 1).value
                if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                if str(d) == today and ws.cell(r, 2).value == mid and ws.cell(r, 5).value is None:
                    ws.cell(r, 5).value = now.time()
                    done = True; break

            if done:
                wb.save(EXCEL_FILE)
                
                # Check for 3+ visits and no payment (Real-time alert)
                visits = 0
                this_m = now.strftime("%Y-%m")
                for r in range(2, ws.max_row + 1):
                    d = ws.cell(r, 1).value
                    if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                    if str(d).startswith(this_m) and ws.cell(r, 2).value == mid:
                        visits += 1
                
                this_month_name = now.strftime("%B")
                paid = False
                wp = wb["Payments"]
                for r in range(2, wp.max_row + 1):
                    if str(wp.cell(r, 2).value) == mid and wp.cell(r, 6).value == this_month_name:
                        paid = True
                        break

                msg = f"🚪  {name} checked out at {now.strftime('%I:%M %p')}"
                if visits >= 3 and not paid:
                    msg += f"\n⚠️  PAYMENT REQUIRED: {visits} visits this month!"
                    self._set_attn_status(msg, RED)
                    messagebox.showwarning("Payment Alert", f"{name} has {visits} visits this month but has not paid for {this_month_name}!")
                else:
                    self._set_attn_status(msg, ACCENT)

                self.attn_id_var.set("")
                self._refresh_log()
            else:
                self._set_attn_status(f"⚠️  No active check-in for {name} today.", ORANGE)
        except Exception as ex:
            self._set_attn_status(f"Error: {ex}", RED)

    def _set_attn_status(self, msg, color):
        self.attn_status.configure(text=msg, text_color=color)

    def _refresh_log(self):
        for w in self._log_frame.winfo_children(): w.destroy()
        if not os.path.exists(EXCEL_FILE): return
        try:
            wb    = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            ws    = wb["Attendance"]
            today = datetime.datetime.now().strftime("%Y-%m-%d")
            rows  = []
            for r in range(2, ws.max_row + 1):
                d = ws.cell(r, 1).value
                if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                if str(d) == today:
                    rows.append((ws.cell(r, 2).value, ws.cell(r, 3).value,
                                 ws.cell(r, 4).value, ws.cell(r, 5).value))
            wb.close()

            header = ctk.CTkFrame(self._log_frame, fg_color="#252c3a", corner_radius=6)
            header.pack(fill="x", padx=8, pady=(6, 2))
            for i, h in enumerate(["Member ID", "Name", "Check In", "Check Out"]):
                ctk.CTkLabel(header, text=h, font=ctk.CTkFont("Arial", 11, "bold"),
                             text_color="#aaa", width=140, anchor="w").grid(row=0, column=i, padx=10, pady=6)

            for mid, name, ci, co in reversed(rows):
                row_f = ctk.CTkFrame(self._log_frame, fg_color="transparent")
                row_f.pack(fill="x", padx=8, pady=1)
                def fmt_time(t):
                    if t is None: return "—"
                    if isinstance(t, datetime.time):
                        return t.strftime("%I:%M %p")
                    return str(t)
                for i, val in enumerate([mid, name, fmt_time(ci), fmt_time(co)]):
                    ctk.CTkLabel(row_f, text=val or "—", font=ctk.CTkFont("Arial", 12),
                                 text_color="white", width=140, anchor="w").grid(row=0, column=i, padx=10, pady=4)
        except Exception as ex:
            ctk.CTkLabel(self._log_frame, text=f"Error loading log: {ex}",
                         text_color=RED).pack(padx=10, pady=10)

    # ─────────────── MEMBERS PAGE ──────────────
    def _page_members(self, root):
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(1, weight=1)

        top = ctk.CTkFrame(root, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=28, pady=(25, 10))
        top.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(top, text="Members", font=ctk.CTkFont("Arial", 24, "bold"),
                     text_color="white").grid(row=0, column=0, sticky="w")

        ctk.CTkButton(top, text="+ New Member", command=self._open_new_member,
                      width=140, height=36, corner_radius=8,
                      fg_color=ACCENT, hover_color="#2563eb").grid(row=0, column=1, sticky="e")

        list_frame = ctk.CTkScrollableFrame(root, fg_color=CARD_COLOR, corner_radius=12)
        list_frame.grid(row=1, column=0, sticky="nsew", padx=28, pady=(0, 20))
        self._member_list_frame = list_frame
        self._refresh_member_list()

    def _refresh_member_list(self):
        for w in self._member_list_frame.winfo_children(): w.destroy()
        if not os.path.exists(EXCEL_FILE): return
        try:
            wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            ws = wb["Members"]

            # Count this-month visits per member
            wa = wb["Attendance"]
            this_m = datetime.datetime.now().strftime("%Y-%m")
            visit_count = {}
            for r in range(2, wa.max_row + 1):
                d   = wa.cell(r, 1).value
                mid = wa.cell(r, 2).value
                if isinstance(d, datetime.datetime): d = d.strftime("%Y-%m-%d")
                if d and str(d).startswith(this_m) and mid:
                    visit_count[mid] = visit_count.get(mid, 0) + 1

            wb.close()

            # Header
            header = ctk.CTkFrame(self._member_list_frame, fg_color="#252c3a", corner_radius=6)
            header.pack(fill="x", padx=8, pady=(6, 4))
            cols   = ["ID", "Name", "Phone", "Gender", "Joined", "Plan", "Fee", "Status", "Visits", "Actions"]
            widths = [60,   150,    110,     65,       95,       80,     70,    75,        55,       130]
            for i, (h, w) in enumerate(zip(cols, widths)):
                ctk.CTkLabel(header, text=h, font=ctk.CTkFont("Arial", 11, "bold"),
                             text_color="#aaa", width=w, anchor="w").grid(row=0, column=i, padx=5, pady=6)

            # Rows
            wb2 = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            ws2 = wb2["Members"]
            for r in range(2, ws2.max_row + 1):
                vals = [ws2.cell(r, c).value for c in range(1, 9)]
                if not vals[0]: continue
                mid    = str(vals[0])
                status = vals[7]
                visits = visit_count.get(mid, 0)

                row_f = ctk.CTkFrame(self._member_list_frame, fg_color="transparent")
                row_f.pack(fill="x", padx=8, pady=1)

                for i, (val, w) in enumerate(zip(vals, widths)):
                    if i == 7:   color = GREEN if val == "Active" else RED
                    elif i == 4: color = "white"
                    else:        color = "white"
                    text = str(val) if val is not None else "—"
                    if i == 4 and isinstance(val, datetime.datetime): text = val.strftime("%Y-%m-%d")
                    if i == 6 and isinstance(val, (int, float)):      text = f"Rs {int(val):,}"
                    ctk.CTkLabel(row_f, text=text, font=ctk.CTkFont("Arial", 11),
                                 text_color=color, width=w, anchor="w").grid(row=0, column=i, padx=5, pady=3)

                # visit badge
                visit_color = RED if visits == 0 else (ORANGE if visits <= 4 else GREEN)
                ctk.CTkLabel(row_f, text=str(visits), font=ctk.CTkFont("Arial", 11, "bold"),
                             text_color=visit_color, width=widths[8], anchor="w").grid(row=0, column=8, padx=5)

                # actions cell
                act = ctk.CTkFrame(row_f, fg_color="transparent", width=widths[9])
                act.grid(row=0, column=9, padx=5)

                if status == "Active":
                    ctk.CTkButton(act, text="Deactivate", width=90, height=26,
                                  fg_color=RED, hover_color="#b91c1c",
                                  font=ctk.CTkFont("Arial", 10),
                                  command=lambda m=mid: self._set_member_status(m, "Inactive")
                                  ).pack(side="left", padx=2)
                else:
                    ctk.CTkButton(act, text="Reactivate", width=90, height=26,
                                  fg_color=GREEN, hover_color="#16a34a",
                                  font=ctk.CTkFont("Arial", 10),
                                  command=lambda m=mid: self._set_member_status(m, "Active")
                                  ).pack(side="left", padx=2)
                ctk.CTkButton(act, text="✏", width=28, height=26,
                              fg_color="#334155", hover_color="#475569",
                              font=ctk.CTkFont("Arial", 11),
                              command=lambda row=r: self._open_edit_member(row)
                              ).pack(side="left", padx=2)
            wb2.close()
        except Exception as ex:
            ctk.CTkLabel(self._member_list_frame, text=f"Error: {ex}", text_color=RED).pack(padx=10, pady=10)

    def _set_member_status(self, mid, new_status):
        try:
            wb = openpyxl.load_workbook(EXCEL_FILE)
            ws = wb["Members"]
            for r in range(2, ws.max_row + 1):
                if ws.cell(r, 1).value == mid:
                    ws.cell(r, 8).value = new_status
                    break
            wb.save(EXCEL_FILE)
            self._refresh_member_list()
        except Exception as ex:
            messagebox.showerror("Error", str(ex))

    def _open_edit_member(self, row_num):
        try:
            wb   = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            ws   = wb["Members"]
            vals = [ws.cell(row_num, c).value for c in range(1, 12)]
            wb.close()
        except Exception as ex:
            messagebox.showerror("Error", str(ex)); return

        win = ctk.CTkToplevel(self)
        win.title(f"Edit Member – {vals[0]}")
        win.geometry("440x500")
        win.configure(fg_color=BG_COLOR)
        win.grab_set()

        ctk.CTkLabel(win, text=f"Edit  {vals[0]}",
                     font=ctk.CTkFont("Arial", 18, "bold")).pack(pady=(20, 10))

        sf = ctk.CTkScrollableFrame(win, fg_color=CARD_COLOR, corner_radius=12)
        sf.pack(fill="both", expand=True, padx=20, pady=(0, 10))

        fields = {}
        items = [
            ("Name",        "name",    1),
            ("Phone",       "phone",   2),
            ("Fee (Rs)",    "fee",     6),
            ("Height (cm)", "height",  8),
            ("Weight (kg)", "weight",  9),
            ("Address",     "address", 10)
        ]
        for label, key, idx in items:
            ctk.CTkLabel(sf, text=label, text_color="#aaa",
                         font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=16, pady=(10, 2))
            v = ctk.StringVar(value=str(vals[idx] if vals[idx] is not None else ""))
            ctk.CTkEntry(sf, textvariable=v, width=340, height=34).pack(padx=16)
            fields[key] = v

        ctk.CTkLabel(sf, text="Gender", text_color="#aaa",
                     font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=16, pady=(10, 2))
        gender_v = ctk.StringVar(value=vals[3] or "Male")
        ctk.CTkOptionMenu(sf, variable=gender_v, values=["Male","Female"], width=340).pack(padx=16)

        ctk.CTkLabel(sf, text="Plan", text_color="#aaa",
                     font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=16, pady=(10, 2))
        plan_v = ctk.StringVar(value=vals[5] or "Monthly")
        ctk.CTkOptionMenu(sf, variable=plan_v, values=["Daily","Monthly","Annual"], width=340).pack(padx=16)

        ctk.CTkLabel(sf, text="Status", text_color="#aaa",
                     font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=16, pady=(10, 2))
        status_v = ctk.StringVar(value=vals[7] or "Active")
        ctk.CTkOptionMenu(sf, variable=status_v, values=["Active","Inactive"], width=340).pack(padx=16, pady=(0, 16))

        err_lbl = ctk.CTkLabel(win, text="", font=ctk.CTkFont("Arial", 11))
        err_lbl.pack(pady=2)

        def save_edit():
            try:
                wb = openpyxl.load_workbook(EXCEL_FILE)
                ws = wb["Members"]
                ws.cell(row_num, 2).value = fields["name"].get()
                ws.cell(row_num, 3).value = fields["phone"].get()
                ws.cell(row_num, 4).value = gender_v.get()
                ws.cell(row_num, 6).value = plan_v.get()
                ws.cell(row_num, 7).value = int(fields["fee"].get() or 0)
                ws.cell(row_num, 8).value = status_v.get()
                ws.cell(row_num, 9).value  = fields["height"].get()
                ws.cell(row_num, 10).value = fields["weight"].get()
                ws.cell(row_num, 11).value = fields["address"].get()
                wb.save(EXCEL_FILE)
                self._refresh_member_list()
                err_lbl.configure(text="✅ Saved!", text_color=GREEN)
                win.after(900, win.destroy)
            except Exception as ex:
                err_lbl.configure(text=f"Error: {ex}", text_color=RED)

        ctk.CTkButton(win, text="Save Changes", command=save_edit,
                      height=38, fg_color=ACCENT, corner_radius=9).pack(pady=6)

    def _get_next_member_id(self):
        try:
            if not os.path.exists(EXCEL_FILE): return "M001"
            wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            ws = wb["Members"]
            last = "M000"
            for r in range(2, ws.max_row + 1):
                v = ws.cell(r, 1).value
                if v and str(v).startswith("M"):
                    try:
                        if str(v) > last: last = str(v)
                    except: pass
            wb.close()
            return f"M{int(last[1:]) + 1:03d}"
        except:
            return "M001"

    def _open_new_member(self):
        win = ctk.CTkToplevel(self)
        win.title("Register New Member")
        win.geometry("460x620")
        win.resizable(True, True)
        win.configure(fg_color=BG_COLOR)
        win.grab_set()

        ctk.CTkLabel(win, text="New Member",
                     font=ctk.CTkFont("Arial", 20, "bold")).pack(pady=(20, 8))

        # Scrollable form so nothing is ever hidden
        sf = ctk.CTkScrollableFrame(win, fg_color=CARD_COLOR, corner_radius=12)
        sf.pack(fill="both", expand=True, padx=20, pady=(0, 8))

        fields = {}
        # Auto-generated ID
        new_id_val = self._get_next_member_id()
        ctk.CTkLabel(sf, text="Member ID (Auto)", text_color=ACCENT,
                     font=ctk.CTkFont("Arial", 12, "bold")).pack(anchor="w", padx=18, pady=(14, 2))
        id_v = ctk.StringVar(value=new_id_val)
        id_entry = ctk.CTkEntry(sf, textvariable=id_v, width=360, height=36, state="disabled")
        id_entry.pack(padx=18)
        fields["mid"] = id_v

        for label, key, default in [
            ("Full Name *", "name",  ""),
            ("Phone",       "phone", ""),
            ("Fee (Rs)",    "fee",   "2000"),
            ("Height (cm)", "height", ""),
            ("Weight (kg)", "weight", ""),
            ("Address",     "address", ""),
        ]:
            ctk.CTkLabel(sf, text=label, text_color="#aaa",
                         font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=18, pady=(14, 2))
            v = ctk.StringVar(value=default)
            ctk.CTkEntry(sf, textvariable=v, width=360, height=36).pack(padx=18)
            fields[key] = v

        ctk.CTkLabel(sf, text="Gender", text_color="#aaa",
                     font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=18, pady=(14, 2))
        gender_v = ctk.StringVar(value="Male")
        ctk.CTkOptionMenu(sf, variable=gender_v,
                          values=["Male", "Female"], width=360).pack(padx=18)

        ctk.CTkLabel(sf, text="Membership Plan", text_color="#aaa",
                     font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=18, pady=(14, 2))
        plan_v = ctk.StringVar(value="Monthly")
        ctk.CTkOptionMenu(sf, variable=plan_v,
                          values=["Daily", "Monthly", "Annual"], width=360).pack(padx=18)

        ctk.CTkLabel(sf, text="Notes (optional)", text_color="#aaa",
                     font=ctk.CTkFont("Arial", 12)).pack(anchor="w", padx=18, pady=(14, 2))
        notes_v = ctk.StringVar()
        ctk.CTkEntry(sf, textvariable=notes_v, width=360, height=36,
                     placeholder_text="Any extra info...").pack(padx=18, pady=(0, 18))

        status_lbl = ctk.CTkLabel(win, text="", font=ctk.CTkFont("Arial", 11))
        status_lbl.pack(pady=4)

        def save():
            name = fields["name"].get().strip()
            if not name:
                status_lbl.configure(text="Name is required!", text_color=RED); return
            try:
                wb = openpyxl.load_workbook(EXCEL_FILE)
                ws = wb["Members"]
                new_id = fields["mid"].get()
                ws.append([new_id, name, fields["phone"].get(), gender_v.get(),
                           datetime.datetime.now().strftime("%Y-%m-%d"),
                           plan_v.get(), int(fields["fee"].get() or 0), "Active",
                           fields["height"].get(), fields["weight"].get(), fields["address"].get()])
                wb.save(EXCEL_FILE)
                self._refresh_member_list()
                status_lbl.configure(text=f"✅ Registered as {new_id}", text_color=GREEN)
                win.after(1200, win.destroy)
            except Exception as ex:
                status_lbl.configure(text=f"Error: {ex}", text_color=RED)

        ctk.CTkButton(win, text="Register Member", command=save, height=40,
                      fg_color=ACCENT, hover_color="#2563eb", corner_radius=10).pack(pady=6)

    # ─────────────── PAYMENTS PAGE ─────────────
    def _page_payments(self, root):
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(root, text="Payments", font=ctk.CTkFont("Arial", 24, "bold"),
                     text_color="white").grid(row=0, column=0, sticky="w", padx=28, pady=(25, 15))

        form_card = ctk.CTkFrame(root, fg_color=CARD_COLOR, corner_radius=12)
        form_card.grid(row=1, column=0, sticky="ew", padx=28, pady=(0, 18))
        form_card.grid_columnconfigure((0, 1, 2, 3), weight=1)

        self.pay_vars = {}
        for col, (label, key, default) in enumerate([
            ("Member ID", "mid", ""),
            ("Amount (Rs)", "amt", ""),
        ]):
            ctk.CTkLabel(form_card, text=label, text_color="#aaa",
                         font=ctk.CTkFont("Arial", 12)).grid(row=0, column=col, padx=14, pady=(16, 4), sticky="w")
            v = ctk.StringVar(value=default)
            ctk.CTkEntry(form_card, textvariable=v, width=180, height=38).grid(
                row=1, column=col, padx=14, sticky="w")
            self.pay_vars[key] = v

        ctk.CTkLabel(form_card, text="Month", text_color="#aaa",
                     font=ctk.CTkFont("Arial", 12)).grid(row=0, column=2, padx=14, pady=(16, 4), sticky="w")
        months = ["January","February","March","April","May","June",
                  "July","August","September","October","November","December"]
        self.pay_month = ctk.StringVar(value=datetime.datetime.now().strftime("%B"))
        ctk.CTkOptionMenu(form_card, variable=self.pay_month,
                          values=months, width=150).grid(row=1, column=2, padx=14, sticky="w")

        ctk.CTkButton(form_card, text="Save", command=self._save_payment,
                      width=100, height=38, fg_color=GREEN, hover_color="#16a34a",
                      corner_radius=8).grid(row=1, column=3, padx=14, pady=(0, 0))

        self.pay_status = ctk.CTkLabel(form_card, text="", font=ctk.CTkFont("Arial", 12))
        self.pay_status.grid(row=2, column=0, columnspan=4, pady=(6, 12))

        # Payment history
        ctk.CTkLabel(root, text="Payment History", font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="white").grid(row=2, column=0, sticky="w", padx=28, pady=(0, 6))
        hist_frame = ctk.CTkScrollableFrame(root, fg_color=CARD_COLOR, corner_radius=12)
        hist_frame.grid(row=3, column=0, sticky="nsew", padx=28, pady=(0, 20))
        root.grid_rowconfigure(3, weight=1)
        self._pay_history_frame = hist_frame
        self._refresh_payment_list()

    def _save_payment(self):
        mid = self.pay_vars["mid"].get().strip().upper()
        amt = self.pay_vars["amt"].get().strip()
        if not mid or not amt:
            self.pay_status.configure(text="Member ID and Amount required", text_color=RED); return
        try:
            wb   = openpyxl.load_workbook(EXCEL_FILE)
            name = self._get_name(mid, wb)
            if not name:
                self.pay_status.configure(text=f"Member '{mid}' not found", text_color=RED)
                wb.close(); return
            ws   = wb["Payments"]
            last = "P000"
            for r in range(2, ws.max_row + 1):
                v = ws.cell(r, 1).value
                if v and str(v) > last: last = str(v)
            new_id = f"P{int(last[1:]) + 1:03d}"
            ws.append([new_id, mid, name,
                       datetime.datetime.now().strftime("%Y-%m-%d"),
                       int(amt), self.pay_month.get(), "Paid"])
            wb.save(EXCEL_FILE)
            self.pay_status.configure(text=f"✅ Saved {amt} for {name}", text_color=GREEN)
            self.pay_vars["mid"].set(""); self.pay_vars["amt"].set("")
            self._refresh_payment_list()
        except Exception as ex:
            self.pay_status.configure(text=f"Error: {ex}", text_color=RED)

    def _refresh_payment_list(self):
        for w in self._pay_history_frame.winfo_children(): w.destroy()
        if not os.path.exists(EXCEL_FILE): return
        try:
            wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            ws = wb["Payments"]
            wb.close()

            header = ctk.CTkFrame(self._pay_history_frame, fg_color="#252c3a", corner_radius=6)
            header.pack(fill="x", padx=8, pady=(6, 4))
            cols    = ["Pay ID",  "Member ID", "Name",    "Date",    "Amount",  "Month",   "Status"]
            widths  = [80,        100,         160,       110,       100,       110,       80]
            for i, (h, w) in enumerate(zip(cols, widths)):
                ctk.CTkLabel(header, text=h, font=ctk.CTkFont("Arial", 11, "bold"),
                             text_color="#aaa", width=w, anchor="w").grid(row=0, column=i, padx=6, pady=6)

            for r in range(ws.max_row, 1, -1):
                vals = [ws.cell(r, c).value for c in range(1, 8)]
                if not vals[0]: continue
                row_f = ctk.CTkFrame(self._pay_history_frame, fg_color="transparent")
                row_f.pack(fill="x", padx=8, pady=1)
                for i, (val, w) in enumerate(zip(vals, widths)):
                    text  = str(val) if val is not None else "—"
                    if i == 4 and isinstance(val, (int, float)): text = f"Rs {int(val):,}"
                    color = GREEN if (i == 6 and val == "Paid") else "white"
                    ctk.CTkLabel(row_f, text=text, font=ctk.CTkFont("Arial", 12),
                                 text_color=color, width=w, anchor="w").grid(row=0, column=i, padx=6, pady=4)
        except Exception as ex:
            ctk.CTkLabel(self._pay_history_frame, text=f"Error: {ex}", text_color=RED).pack()

    # ─────────────── HISTORY PAGE ──────────────
    def _page_history(self, root):
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(2, weight=1)

        # Header & Search
        top = ctk.CTkFrame(root, fg_color="transparent")
        top.grid(row=0, column=0, sticky="ew", padx=30, pady=(25, 10))
        top.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(top, text="Member History", font=ctk.CTkFont("Arial", 24, "bold"),
                     text_color="white").grid(row=0, column=0, sticky="w")

        search_frame = ctk.CTkFrame(top, fg_color=CARD_COLOR, corner_radius=10)
        search_frame.grid(row=0, column=1, sticky="e")
        
        self.hist_mid_var = ctk.StringVar()
        ctk.CTkEntry(search_frame, textvariable=self.hist_mid_var, placeholder_text="M001",
                     width=100, height=32, corner_radius=6).pack(side="left", padx=(10, 5), pady=8)
        
        months = ["January", "February", "March", "April", "May", "June", 
                  "July", "August", "September", "October", "November", "December"]
        self.hist_month_var = ctk.StringVar(value=datetime.datetime.now().strftime("%B"))
        ctk.CTkOptionMenu(search_frame, values=months, variable=self.hist_month_var,
                          width=120, height=32, corner_radius=6).pack(side="left", padx=5)
        
        self.hist_year_var = ctk.StringVar(value=str(datetime.datetime.now().year))
        ctk.CTkOptionMenu(search_frame, values=[str(y) for y in range(2024, 2030)], 
                          variable=self.hist_year_var, width=80, height=32, 
                          corner_radius=6).pack(side="left", padx=5)

        ctk.CTkButton(search_frame, text="🔍 Search", width=90, height=32, corner_radius=6,
                      fg_color=ACCENT, hover_color="#2563eb",
                      command=self.refresh_history).pack(side="left", padx=(5, 10))

        self.hist_status = ctk.CTkLabel(top, text="", font=ctk.CTkFont("Arial", 11))
        self.hist_status.grid(row=1, column=0, columnspan=2, sticky="w", pady=(5, 0))

        # Stats row
        stats_frame = ctk.CTkFrame(root, fg_color="transparent")
        stats_frame.grid(row=1, column=0, sticky="ew", padx=30, pady=10)
        for i in range(3): stats_frame.grid_columnconfigure(i, weight=1)

        self._hist_stats = {}
        sdefs = [("visits",   "Total Visits",   "📅", ACCENT),
                 ("duration", "Avg. Duration",  "⏱", GREEN),
                 ("status",   "Payment Status", "💰", ORANGE)]
        for i, (key, title, icon, color) in enumerate(sdefs):
            f = ctk.CTkFrame(stats_frame, fg_color=CARD_COLOR, corner_radius=12)
            f.grid(row=0, column=i, padx=(0 if i==0 else 8, 0 if i==2 else 8), sticky="ew")
            ctk.CTkLabel(f, text=f"{icon} {title}", font=ctk.CTkFont("Arial", 11),
                         text_color="#888").pack(anchor="w", padx=15, pady=(12, 2))
            lbl = ctk.CTkLabel(f, text="—", font=ctk.CTkFont("Arial", 22, "bold"), text_color=color)
            lbl.pack(anchor="w", padx=15, pady=(0, 12))
            self._hist_stats[key] = lbl

        # Main content (Logs)
        content = ctk.CTkFrame(root, fg_color="transparent")
        content.grid(row=2, column=0, sticky="nsew", padx=30, pady=(10, 20))
        content.grid_columnconfigure(0, weight=2) # Attendance
        content.grid_columnconfigure(1, weight=1) # Payments
        content.grid_rowconfigure(0, weight=1)

        # Attendance Log
        attn_frame = ctk.CTkFrame(content, fg_color=CARD_COLOR, corner_radius=12)
        attn_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        ctk.CTkLabel(attn_frame, text="Attendance Log", font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="white").pack(anchor="w", padx=20, pady=(15, 5))
        self._hist_attn_scroll = ctk.CTkScrollableFrame(attn_frame, fg_color="transparent")
        self._hist_attn_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 15))

        # Member Payments Log
        pay_frame = ctk.CTkFrame(content, fg_color=CARD_COLOR, corner_radius=12)
        pay_frame.grid(row=0, column=1, sticky="nsew", padx=(10, 0))
        ctk.CTkLabel(pay_frame, text="Recent Payments", font=ctk.CTkFont("Arial", 14, "bold"),
                     text_color="white").pack(anchor="w", padx=20, pady=(15, 5))
        self._hist_pay_scroll = ctk.CTkScrollableFrame(pay_frame, fg_color="transparent")
        self._hist_pay_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 15))

    def refresh_history(self):
        self.hist_status.configure(text="")
        mid = self.hist_mid_var.get().strip().upper()
        if not mid:
            self.hist_status.configure(text="Please enter a Member ID", text_color=RED)
            return
        month_name = self.hist_month_var.get()
        year = self.hist_year_var.get()
        month_idx = ["January", "February", "March", "April", "May", "June", 
                     "July", "August", "September", "October", "November", "December"].index(month_name) + 1
        month_prefix = f"{year}-{month_idx:02d}"

        if not os.path.exists(EXCEL_FILE): return
        try:
            wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
            name = self._get_name(mid, wb)
            if not name:
                self.hist_status.configure(text=f"Member '{mid}' not found", text_color=RED)
                wb.close(); return
            
            self.hist_status.configure(text=f"Showing history for: {name}", text_color=ACCENT)
            
            wa = wb["Attendance"]
            wp = wb["Payments"]

            # Filter data
            member_attn = []
            total_dur = datetime.timedelta()
            dur_count = 0
            
            for r in range(2, wa.max_row + 1):
                d   = wa.cell(r, 1).value
                mid_v = wa.cell(r, 2).value
                if mid_v == mid:
                    if isinstance(d, datetime.datetime): d_str = d.strftime("%Y-%m-%d")
                    else: d_str = str(d)
                    
                    if d_str.startswith(month_prefix):
                        ci = wa.cell(r, 4).value
                        co = wa.cell(r, 5).value
                        dur = wa.cell(r, 6).value
                        member_attn.append((d_str, ci, co, dur))
                        if isinstance(dur, datetime.time):
                            td = datetime.timedelta(hours=dur.hour, minutes=dur.minute)
                            total_dur += td
                            dur_count += 1

            # Payments
            member_pays = []
            paid_status = "Not Paid"
            for r in range(2, wp.max_row+1):
                if str(wp.cell(r, 2).value) == mid:
                    m = wp.cell(r, 6).value
                    if m == month_name: paid_status = "Paid ✅"
                    member_pays.append((wp.cell(r, 4).value, wp.cell(r, 5).value, m))

            wb.close()

            # Update Stats
            self._hist_stats["visits"].configure(text=str(len(member_attn)))
            if dur_count > 0:
                avg_sec = total_dur.total_seconds() / dur_count
                avg_min = int(avg_sec // 60)
                self._hist_stats["duration"].configure(text=f"{avg_min // 60}h {avg_min % 60}m")
            else:
                self._hist_stats["duration"].configure(text="0h 0m")
            
            self._hist_stats["status"].configure(text=paid_status, 
                                                 text_color=GREEN if "Paid" in paid_status else RED)

            # Update Tables
            for w in self._hist_attn_scroll.winfo_children(): w.destroy()
            header = ctk.CTkFrame(self._hist_attn_scroll, fg_color="#252c3a", corner_radius=6)
            header.pack(fill="x", pady=(0, 5))
            for i, h in enumerate(["Date", "In", "Out", "Dur"]):
                ctk.CTkLabel(header, text=h, font=ctk.CTkFont("Arial", 10, "bold"), 
                             width=80 if i==0 else 60).pack(side="left", padx=5)

            for d, ci, co, dur in reversed(member_attn):
                row = ctk.CTkFrame(self._hist_attn_scroll, fg_color="transparent")
                row.pack(fill="x", pady=1)
                def f_t(t): 
                    if isinstance(t, datetime.time): return t.strftime("%I:%M%p")
                    return str(t) if t else "—"
                
                ctk.CTkLabel(row, text=d[5:], width=80).pack(side="left", padx=5)
                ctk.CTkLabel(row, text=f_t(ci), width=60).pack(side="left", padx=5)
                ctk.CTkLabel(row, text=f_t(co), width=60).pack(side="left", padx=5)
                ctk.CTkLabel(row, text=f_t(dur), width=60, text_color=ACCENT).pack(side="left", padx=5)

            for w in self._hist_pay_scroll.winfo_children(): w.destroy()
            for date, amt, mon in reversed(member_pays):
                prow = ctk.CTkFrame(self._hist_pay_scroll, fg_color="#1c2533", corner_radius=8)
                prow.pack(fill="x", pady=2, padx=2)
                ctk.CTkLabel(prow, text=f"Rs {amt:,}", font=ctk.CTkFont("Arial", 12, "bold"), 
                             text_color=GREEN).pack(side="top", anchor="w", padx=10, pady=(5, 0))
                ctk.CTkLabel(prow, text=f"{mon}  •  {date}", font=ctk.CTkFont("Arial", 10), 
                             text_color="#888").pack(side="top", anchor="w", padx=10, pady=(0, 5))

        except Exception as e:
            print("History refresh error:", e)

    # ─────────────── util ──────────────────────
    def ensure_excel(self):
        if not os.path.exists(EXCEL_FILE):
            messagebox.showerror("Excel Not Found",
                                 f"'{EXCEL_FILE}' was not found.\n"
                                 "Please run generate_gym_excel.py first.")
            return

        try:
            wb = openpyxl.load_workbook(EXCEL_FILE)
            ws = wb["Members"]
            # Check if new headers are missing
            headers = [ws.cell(1, c).value for c in range(1, 12)]
            new_headers = ["Height (cm)", "Weight (kg)", "Address"]
            if ws.cell(1, 9).value != new_headers[0]:
                for i, h in enumerate(new_headers):
                    cell = ws.cell(1, 9 + i)
                    cell.value = h
                    cell.font = openpyxl.styles.Font(bold=True)
                wb.save(EXCEL_FILE)
            wb.close()
        except Exception as e:
            print("Migration Error:", e)


if __name__ == "__main__":
    app = App()
    app.mainloop()
