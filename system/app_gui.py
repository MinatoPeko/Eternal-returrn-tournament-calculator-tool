import os
import sys
import csv
import datetime
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

import er_extract as er
import store
from export_excel import export_store_to_excel


ANALYTICS_COLS = [
    # Nhóm 1: Nhận diện & kết quả chính (lọt gọn trên màn hình, không cần cuộn ngang)
    ("round", "Ván", 62, "center"),
    ("rank", "Hạng", 52, "center"),
    ("teamName", "Tên đội", 125, "w"),
    ("nickname", "Tuyển thủ", 125, "w"),
    ("character", "Tướng", 135, "center"),
    ("tournament total score", "Tổng Điểm", 78, "center"),
    ("tournament rank score", "Đ.Hạng", 64, "center"),
    ("tournament kill score", "Đ.Kill", 60, "center"),
    ("kill", "Kill", 48, "center"),
    ("assist", "Assist", 54, "center"),
    ("team kill", "TK", 48, "center"),
    # Nhóm 2: Chi tiết giao tranh & build
    ("level", "Lv", 44, "center"),
    ("hunting", "Hunt", 52, "center"),
    ("elimination", "Elim", 52, "center"),
    ("total field kill", "Field K", 62, "center"),
    ("down can not eliminate", "Down Sớm", 78, "center"),
    ("repeat down can not eliminate", "Gục Lặp Sớm", 86, "center"),
    ("down can eliminate", "Down Cuối", 78, "center"),
    ("repeat down can eliminate", "Gục Lặp Cuối", 86, "center"),
    ("weapon", "Vũ khí", 95, "center"),
    ("best weapon mastery", "Thông thạo", 120, "center"),
    ("best weapon mastery level", "Lv TT", 55, "center"),
    ("killer", "Bị hạ bởi", 115, "w"),
    ("gameId", "Game ID", 95, "center"),
]

ANALYTICS_NUMERIC_COLS = {
    "round", "gameId", "rank", "level", "best weapon mastery level",
    "kill", "assist", "team kill", "total field kill", "elimination",
    "down can not eliminate", "repeat down can not eliminate",
    "down can eliminate", "repeat down can eliminate", "hunting",
    "tournament rank score", "tournament kill score", "tournament total score",
}
ANALYTICS_ASC_DEFAULT_COLS = {"round", "rank", "gameId", "teamName", "nickname", "character", "weapon", "best weapon mastery", "killer"}


class TournamentApp(tk.Tk):
    def __init__(self, store_path=None, migrate_excel=True):
        super().__init__()
        self.title("Eternal Return - Quản lý điểm giải đấu")
        self.geometry("1040x720")
        self.minsize(880, 620)
        self.configure(bg="#F5F7FA")

        self.config_data = er.load_config()
        raw_excel = self.config_data.get("excel_path", "tournament_results.xlsx")
        self.excel_path = raw_excel if os.path.isabs(raw_excel) else os.path.join(er.ROOT_DIR, raw_excel)
        self.store_path = store_path or store.STORE_FILE

        self.data, migrated = store.load_store(
            self.store_path,
            migrate_excel_path=(self.excel_path if migrate_excel else None),
        )
        self.csv_path = er.find_game_csv(self.config_data.get("game_csv_path", ""))
        self.custom_selected_csv = None
        self.current_csv_gid = None
        self.recent_matches = []
        self.roster_entries = []
        self.selected_match_id = None
        self._analytics_cache = []
        self._ana_sort_col = None
        self._ana_sort_desc = False

        self._setup_styles()
        self._build_ui()
        self._center_window()
        self.refresh_all(auto_select_recent=True)

        if migrated:
            self._set_status("Đã tự động chuyển dữ liệu cũ từ tournament_results.xlsx vào app (system/tournament.json).")

    def report_callback_exception(self, exc, val, tb):
        messagebox.showerror("Đã xảy ra lỗi", f"{exc.__name__}: {val}")

    def _setup_styles(self):
        style = ttk.Style(self)
        if "vista" in style.theme_names():
            style.theme_use("vista")
        elif "clam" in style.theme_names():
            style.theme_use("clam")

        style.configure("Treeview", font=("Segoe UI", 10), rowheight=26)
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"))
        style.configure("TNotebook.Tab", font=("Segoe UI", 9, "bold"), padding=(11, 7))

    def _center_window(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _persist(self):
        store.save_store(self.data, self.store_path)

    def _set_status(self, msg):
        self.var_status.set(msg)
        self.update_idletasks()

    def _build_ui(self):
        # Header
        header = tk.Frame(self, bg="#1F4E78", padx=18, pady=11)
        header.pack(fill="x")
        tk.Label(
            header,
            text="ETERNAL RETURN — QUẢN LÝ ĐIỂM GIẢI ĐẤU",
            font=("Segoe UI", 14, "bold"),
            fg="white",
            bg="#1F4E78",
        ).pack(anchor="w")
        tk.Label(
            header,
            text="Lưu trữ trực tiếp trong app (system/tournament.json) — xuất Excel bất cứ lúc nào tại Tab 3.",
            font=("Segoe UI", 9),
            fg="#DCE6F2",
            bg="#1F4E78",
        ).pack(anchor="w", pady=(2, 0))

        # 6 Tabs
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=(8, 4))

        self.tab_import = tk.Frame(self.notebook, bg="#F5F7FA", padx=10, pady=8)
        self.tab_staging = tk.Frame(self.notebook, bg="#F5F7FA", padx=10, pady=8)
        self.tab_summary = tk.Frame(self.notebook, bg="#F5F7FA", padx=10, pady=8)
        self.tab_roster = tk.Frame(self.notebook, bg="#F5F7FA", padx=10, pady=8)
        self.tab_analytics = tk.Frame(self.notebook, bg="#F5F7FA", padx=10, pady=8)
        self.tab_mini = tk.Frame(self.notebook, bg="#F5F7FA", padx=10, pady=8)

        self.notebook.add(self.tab_import, text="1. Nhập trận")
        self.notebook.add(self.tab_staging, text="2. Lịch sử & Chi tiết ván")
        self.notebook.add(self.tab_summary, text="3. Bảng tổng kết")
        self.notebook.add(self.tab_roster, text="4. Quản lý đội (Roster)")
        self.notebook.add(self.tab_analytics, text="5. Phân tích (22 chỉ số)")
        self.notebook.add(self.tab_mini, text="6. BXH Mini")

        self._mini_popout = None
        self._mini_popout_canvas = None
        self._mini_tag_vars = []

        self._build_tab_import()
        self._build_tab_staging()
        self._build_tab_summary()
        self._build_tab_roster()
        self._build_tab_analytics()
        self._build_tab_mini()

        # Footer
        footer = tk.Frame(self, bg="#E6ECF2", padx=14, pady=6)
        footer.pack(fill="x", side="bottom")
        self.var_status = tk.StringVar(value="Sẵn sàng.")
        tk.Label(
            footer,
            textvariable=self.var_status,
            font=("Segoe UI", 9),
            bg="#E6ECF2",
            fg="#1F4E78",
            anchor="w",
        ).pack(side="left", fill="x", expand=True)
        ttk.Button(footer, text="Reset giải đấu", command=self.reset_tournament).pack(side="right")

    # =========================================================================
    # TAB 1: NHẬP TRẬN
    # =========================================================================
    def _build_tab_import(self):
        list_frame = tk.LabelFrame(
            self.tab_import,
            text="  10 trận Custom gần nhất (bấm vào một dòng để xem trước)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#1F4E78",
            padx=10,
            pady=6,
        )
        list_frame.pack(fill="x")

        self.tree_recent = ttk.Treeview(list_frame, columns=("stt", "game_id", "time", "note"), show="headings", height=6)
        self.tree_recent.heading("stt", text="#")
        self.tree_recent.heading("game_id", text="Game ID")
        self.tree_recent.heading("time", text="Thời gian xuất")
        self.tree_recent.heading("note", text="Ghi chú")
        self.tree_recent.column("stt", width=45, anchor="center", stretch=False)
        self.tree_recent.column("game_id", width=155, anchor="center", stretch=False)
        self.tree_recent.column("time", width=180, anchor="center", stretch=False)
        self.tree_recent.column("note", width=260, anchor="w")

        sb = ttk.Scrollbar(list_frame, orient="vertical", command=self.tree_recent.yview)
        self.tree_recent.configure(yscrollcommand=sb.set)
        self.tree_recent.pack(side="left", fill="x", expand=True)
        sb.pack(side="right", fill="y")
        self.tree_recent.bind("<<TreeviewSelect>>", self._on_select_recent)

        tool_row = tk.Frame(self.tab_import, bg="#F5F7FA")
        tool_row.pack(fill="x", pady=7)
        ttk.Button(tool_row, text="Làm mới danh sách", command=lambda: self.refresh_recent(False)).pack(side="left")
        ttk.Button(tool_row, text="Chọn file CSV khác...", command=self.pick_csv_file).pack(side="left", padx=(8, 0))
        self.lbl_csv_status = tk.Label(tool_row, text="", font=("Segoe UI", 9), fg="#555", bg="#F5F7FA")
        self.lbl_csv_status.pack(side="left", padx=(12, 0))

        action_frame = tk.Frame(self.tab_import, bg="#FFFFFF", bd=1, relief="solid", padx=12, pady=10)
        action_frame.pack(fill="x", pady=(0, 8))

        tk.Label(action_frame, text="Game ID:", font=("Segoe UI", 10, "bold"), bg="#FFFFFF").pack(side="left")
        self.var_game_id = tk.StringVar()
        ent_gid = ttk.Entry(action_frame, textvariable=self.var_game_id, width=18, font=("Segoe UI", 11))
        ent_gid.pack(side="left", padx=(6, 16))
        ent_gid.bind("<Return>", lambda _e: self.save_match_to_staging())

        tk.Label(action_frame, text="Ván số:", font=("Segoe UI", 10, "bold"), bg="#FFFFFF").pack(side="left")
        self.var_round = tk.IntVar(value=1)
        ttk.Spinbox(action_frame, from_=1, to=99, textvariable=self.var_round, width=5, font=("Segoe UI", 11)).pack(side="left", padx=(6, 18))

        tk.Button(
            action_frame,
            text="  Chọn / Lưu trận đấu  ",
            font=("Segoe UI", 10, "bold"),
            bg="#1F4E78",
            fg="white",
            activebackground="#163A5A",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.save_match_to_staging,
        ).pack(side="left")

        self.lbl_tab1_summary = tk.Label(action_frame, text="", font=("Segoe UI", 9), fg="#555", bg="#FFFFFF")
        self.lbl_tab1_summary.pack(side="right")

        preview_frame = tk.LabelFrame(
            self.tab_import,
            text="  Xem trước kết quả 8 đội  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#1F4E78",
            padx=10,
            pady=6,
        )
        preview_frame.pack(fill="both", expand=True)

        cols_prev = ("rank", "team", "kills", "day1", "rank_pts", "kill_pts", "total_pts", "members")
        self.tree_prev = ttk.Treeview(preview_frame, columns=cols_prev, show="headings", height=8)
        for key, title, width, anchor in [
            ("rank", "Hạng", 65, "center"),
            ("team", "Tên đội", 150, "w"),
            ("kills", "Kill", 55, "center"),
            ("day1", "Day 1", 60, "center"),
            ("rank_pts", "Đ.Hạng", 68, "center"),
            ("kill_pts", "Đ.Kill", 68, "center"),
            ("total_pts", "Tổng", 68, "center"),
            ("members", "Thành viên", 300, "w"),
        ]:
            self.tree_prev.heading(key, text=title)
            self.tree_prev.column(key, width=width, anchor=anchor, stretch=(key == "members"))

        sb_p = ttk.Scrollbar(preview_frame, orient="vertical", command=self.tree_prev.yview)
        self.tree_prev.configure(yscrollcommand=sb_p.set)
        self.tree_prev.pack(side="left", fill="both", expand=True)
        sb_p.pack(side="right", fill="y")

    # =========================================================================
    # TAB 2: LỊCH SỬ & CHI TIẾT VÁN
    # =========================================================================
    def _build_tab_staging(self):
        top_frame = tk.LabelFrame(
            self.tab_staging,
            text="  Lịch sử các ván đã lưu  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#1F4E78",
            padx=8,
            pady=6,
        )
        top_frame.pack(fill="x")

        cols_m = ("round", "game_id", "saved_at", "top1", "teams")
        self.tree_matches = ttk.Treeview(top_frame, columns=cols_m, show="headings", height=7)
        for key, title, width, anchor in [
            ("round", "Ván", 80, "center"),
            ("game_id", "Game ID", 130, "center"),
            ("saved_at", "Thời gian lưu", 160, "center"),
            ("top1", "Top 1", 200, "w"),
            ("teams", "Số đội", 80, "center"),
        ]:
            self.tree_matches.heading(key, text=title)
            self.tree_matches.column(key, width=width, anchor=anchor, stretch=(key == "top1"))

        sb_m = ttk.Scrollbar(top_frame, orient="vertical", command=self.tree_matches.yview)
        self.tree_matches.configure(yscrollcommand=sb_m.set)
        self.tree_matches.pack(side="left", fill="x", expand=True)
        sb_m.pack(side="right", fill="y")
        self.tree_matches.bind("<<TreeviewSelect>>", self._on_select_saved_match)

        btn_row = tk.Frame(self.tab_staging, bg="#F5F7FA")
        btn_row.pack(fill="x", pady=8)

        ttk.Button(btn_row, text="Sửa số ván", command=self.edit_match_round).pack(side="left")
        ttk.Button(btn_row, text="Xóa ván", command=self.delete_selected_match).pack(side="right")

        detail_frame = tk.LabelFrame(
            self.tab_staging,
            text="  Chi tiết 8 đội của ván đang chọn (bấm đúp hoặc chọn dòng để sửa Kill Day 1)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#1F4E78",
            padx=8,
            pady=6,
        )
        detail_frame.pack(fill="both", expand=True)

        cols_d = ("rank", "team", "kills", "day1", "rank_pts", "kill_pts", "total_pts", "members")
        self.tree_detail = ttk.Treeview(detail_frame, columns=cols_d, show="headings", height=8)
        for key, title, width, anchor in [
            ("rank", "Hạng", 65, "center"),
            ("team", "Tên đội", 150, "w"),
            ("kills", "Kill", 55, "center"),
            ("day1", "Day 1", 60, "center"),
            ("rank_pts", "Đ.Hạng", 68, "center"),
            ("kill_pts", "Đ.Kill", 68, "center"),
            ("total_pts", "Tổng", 68, "center"),
            ("members", "Thành viên", 300, "w"),
        ]:
            self.tree_detail.heading(key, text=title)
            self.tree_detail.column(key, width=width, anchor=anchor, stretch=(key == "members"))

        sb_d = ttk.Scrollbar(detail_frame, orient="vertical", command=self.tree_detail.yview)
        self.tree_detail.configure(yscrollcommand=sb_d.set)
        self.tree_detail.pack(side="left", fill="both", expand=True)
        sb_d.pack(side="right", fill="y")
        self.tree_detail.bind("<Double-1>", lambda _e: self.edit_day1_kills())

        ttk.Button(self.tab_staging, text="Sửa Kill Day 1 của đội đang chọn", command=self.edit_day1_kills).pack(anchor="w", pady=(6, 0))

    # =========================================================================
    # TAB 3: BẢNG TỔNG KẾT + PENALTY + XUẤT EXCEL
    # =========================================================================
    def _build_tab_summary(self):
        top_bar = tk.Frame(self.tab_summary, bg="#F5F7FA")
        top_bar.pack(fill="x", pady=(0, 8))

        tk.Label(
            top_bar,
            text="BẢNG TỔNG KẾT GIẢI ĐẤU",
            font=("Segoe UI", 13, "bold"),
            fg="#1F4E78",
            bg="#F5F7FA",
        ).pack(side="left")

        self.lbl_sum_rounds = tk.Label(top_bar, text="", font=("Segoe UI", 10), fg="#555", bg="#F5F7FA")
        self.lbl_sum_rounds.pack(side="left", padx=(12, 0))

        tk.Button(
            top_bar,
            text="  Xuất ra Excel (.xlsx)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#1F4E78",
            fg="white",
            activebackground="#163A5A",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=5,
            cursor="hand2",
            command=self.export_excel_dialog,
        ).pack(side="right")

        board_frame = tk.Frame(self.tab_summary, bg="#F5F7FA")
        board_frame.pack(fill="x")

        # Đúng 5 cột gọn theo yêu cầu: Hạng | Tên đội | Kill Score | Total Score | Penalty
        cols_b = ("rank", "team", "kill_score", "total_score", "penalty")
        self.tree_board = ttk.Treeview(board_frame, columns=cols_b, show="headings", height=9)
        for key, title, width, anchor in [
            ("rank", "Hạng", 80, "center"),
            ("team", "Tên đội", 280, "w"),
            ("kill_score", "Kill Score", 150, "center"),
            ("total_score", "Total Score", 160, "center"),
            ("penalty", "Penalty", 130, "center"),
        ]:
            self.tree_board.heading(key, text=title)
            self.tree_board.column(key, width=width, anchor=anchor, stretch=(key == "team"))

        self.tree_board.tag_configure("top1", background="#DCEAF7", font=("Segoe UI", 10, "bold"))
        self.tree_board.tag_configure("top_other", background="#DCEAF7")
        self.tree_board.bind("<<TreeviewSelect>>", self._on_select_board_team)

        self.tree_board.pack(fill="x", expand=False, pady=(0, 8))

        # Khu vực Penalty
        pen_frame = tk.LabelFrame(
            self.tab_summary,
            text="  Điểm phạt (Penalty)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#B00020",
            padx=10,
            pady=8,
        )
        pen_frame.pack(fill="both", expand=True)

        row_ctrl = tk.Frame(pen_frame, bg="#F5F7FA")
        row_ctrl.pack(fill="x", pady=(0, 8))

        tk.Label(row_ctrl, text="Đội:", font=("Segoe UI", 9, "bold"), bg="#F5F7FA").pack(side="left")
        self.var_pen_team = tk.StringVar()
        self.cmb_pen_team = ttk.Combobox(row_ctrl, textvariable=self.var_pen_team, state="readonly", width=18, font=("Segoe UI", 9))
        self.cmb_pen_team.pack(side="left", padx=(4, 10))

        tk.Button(
            row_ctrl,
            text="-1 Ngoài zone",
            font=("Segoe UI", 9, "bold"),
            bg="#FCE4D6",
            fg="#8C2D19",
            relief="groove",
            padx=8,
            command=lambda: self.apply_penalty(-1, "Chết ngoài zone"),
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            row_ctrl,
            text="-3 Không pick tướng",
            font=("Segoe UI", 9, "bold"),
            bg="#FDECEA",
            fg="#B00020",
            relief="groove",
            padx=8,
            command=lambda: self.apply_penalty(-3, "Không pick nhân vật trước khi bắt đầu"),
        ).pack(side="left", padx=(0, 12))

        tk.Label(row_ctrl, text="Điểm khác:", font=("Segoe UI", 9), bg="#F5F7FA").pack(side="left")
        self.var_pen_pts = tk.StringVar(value="-1")
        ttk.Entry(row_ctrl, textvariable=self.var_pen_pts, width=6, font=("Segoe UI", 9)).pack(side="left", padx=(4, 8))

        tk.Label(row_ctrl, text="Lý do:", font=("Segoe UI", 9), bg="#F5F7FA").pack(side="left")
        self.var_pen_reason = tk.StringVar()
        ttk.Entry(row_ctrl, textvariable=self.var_pen_reason, width=22, font=("Segoe UI", 9)).pack(side="left", padx=(4, 8))

        ttk.Button(row_ctrl, text="Thêm phạt", command=self.apply_custom_penalty).pack(side="left")

        list_row = tk.Frame(pen_frame, bg="#F5F7FA")
        list_row.pack(fill="both", expand=True)

        self.tree_pen = ttk.Treeview(list_row, columns=("team", "points", "reason", "time"), show="headings", height=4)
        for key, title, width, anchor in [
            ("team", "Tên đội", 160, "w"),
            ("points", "Điểm phạt", 90, "center"),
            ("reason", "Lý do phạt", 340, "w"),
            ("time", "Thời gian", 150, "center"),
        ]:
            self.tree_pen.heading(key, text=title)
            self.tree_pen.column(key, width=width, anchor=anchor, stretch=(key == "reason"))

        sb_pen = ttk.Scrollbar(list_row, orient="vertical", command=self.tree_pen.yview)
        self.tree_pen.configure(yscrollcommand=sb_pen.set)
        self.tree_pen.pack(side="left", fill="both", expand=True)
        sb_pen.pack(side="right", fill="y")

        ttk.Button(pen_frame, text="Xóa dòng phạt đang chọn", command=self.delete_selected_penalty).pack(anchor="e", pady=(6, 0))

    # =========================================================================
    # TAB 4: QUẢN LÝ ĐỘI (ROSTER) + DỰ BỊ TỰ ĐỘNG
    # =========================================================================
    def _build_tab_roster(self):
        tk.Label(
            self.tab_roster,
            text="DANH SÁCH 8 ĐỘI & TUYỂN THỦ (ROSTER)",
            font=("Segoe UI", 13, "bold"),
            fg="#1F4E78",
            bg="#F5F7FA",
        ).pack(anchor="w", pady=(0, 8))

        grid_frame = tk.Frame(self.tab_roster, bg="#FFFFFF", bd=1, relief="solid", padx=12, pady=12)
        grid_frame.pack(fill="x")

        col_headers = [
            ("ID", 5),
            ("Tên Đội", 20),
            ("Tuyển thủ 1 (IGN)", 18),
            ("Tuyển thủ 2 (IGN)", 18),
            ("Tuyển thủ 3 (IGN)", 18),
            ("Dự bị (IGN) — cách nhau dấu phẩy", 24),
        ]
        for c_idx, (label, _w) in enumerate(col_headers):
            tk.Label(
                grid_frame,
                text=label,
                font=("Segoe UI", 9, "bold"),
                bg="#1F4E78",
                fg="white",
                padx=6,
                pady=6,
            ).grid(row=0, column=c_idx, sticky="ew", padx=1, pady=(0, 4))

        self.roster_entries = []
        for i in range(8):
            tk.Label(
                grid_frame,
                text=f"T{i + 1}",
                font=("Segoe UI", 10, "bold"),
                bg="#F0F4F8",
                fg="#1F4E78",
                width=5,
                pady=4,
            ).grid(row=i + 1, column=0, sticky="ew", padx=1, pady=2)

            row_vars = []
            for c_idx in range(1, 6):
                var = tk.StringVar()
                ent = ttk.Entry(grid_frame, textvariable=var, font=("Segoe UI", 10), width=col_headers[c_idx][1])
                ent.grid(row=i + 1, column=c_idx, sticky="ew", padx=2, pady=2)
                row_vars.append(var)
            self.roster_entries.append(row_vars)

        for c_idx in range(1, 6):
            grid_frame.columnconfigure(c_idx, weight=1)

        btn_row = tk.Frame(self.tab_roster, bg="#F5F7FA")
        btn_row.pack(fill="x", pady=12)

        tk.Button(
            btn_row,
            text="  Lưu Roster  ",
            font=("Segoe UI", 10, "bold"),
            bg="#1F4E78",
            fg="white",
            activebackground="#163A5A",
            activeforeground="white",
            relief="flat",
            padx=12,
            pady=6,
            cursor="hand2",
            command=self.save_roster_from_form,
        ).pack(side="left")

        ttk.Button(btn_row, text="Quét tên lạ từ lịch sử ván", command=self.scan_subs_from_history).pack(side="left", padx=(10, 0))
        ttk.Button(btn_row, text="Tải lại", command=self.load_roster_into_form).pack(side="left", padx=(8, 0))
        ttk.Button(btn_row, text="Xóa trắng ô", command=self.clear_roster_form).pack(side="left", padx=(8, 0))

        tk.Label(
            self.tab_roster,
            text="Tự động: ở trận đầu tiên sẽ lấy tên 8 đội & 3 tuyển thủ chính (chừa ô Dự bị). Các trận sau nếu thấy tên lạ cùng đội sẽ tự thêm vào ô Dự bị.",
            font=("Segoe UI", 9, "italic"),
            fg="#595959",
            bg="#F5F7FA",
        ).pack(anchor="w")

    # =========================================================================
    # TAB 5: PHÂN TÍCH 22 CHỈ SỐ GỐC CSV
    # =========================================================================
    def _build_tab_analytics(self):
        filter_row = tk.Frame(self.tab_analytics, bg="#F5F7FA")
        filter_row.pack(fill="x", pady=(0, 8))

        tk.Label(filter_row, text="Lọc ván:", font=("Segoe UI", 9, "bold"), bg="#F5F7FA").pack(side="left")
        self.var_ana_round = tk.StringVar(value="Tất cả")
        self.cmb_ana_round = ttk.Combobox(filter_row, textvariable=self.var_ana_round, state="readonly", width=22, font=("Segoe UI", 9))
        self.cmb_ana_round.pack(side="left", padx=(5, 14))
        self.cmb_ana_round.bind("<<ComboboxSelected>>", lambda _e: self._apply_analytics_filter())

        tk.Label(filter_row, text="Tìm đội / tuyển thủ / tướng:", font=("Segoe UI", 9, "bold"), bg="#F5F7FA").pack(side="left")
        self.var_ana_search = tk.StringVar()
        ent_s = ttk.Entry(filter_row, textvariable=self.var_ana_search, width=22, font=("Segoe UI", 9))
        ent_s.pack(side="left", padx=(5, 8))
        ent_s.bind("<KeyRelease>", lambda _e: self._apply_analytics_filter())

        ttk.Button(filter_row, text="Làm mới", command=self.refresh_analytics).pack(side="right")
        tk.Button(
            filter_row,
            text="  Thống kê Pick / Ban  ",
            font=("Segoe UI", 9, "bold"),
            bg="#1F4E78",
            fg="white",
            activebackground="#163A5A",
            activeforeground="white",
            relief="flat",
            padx=10,
            pady=3,
            cursor="hand2",
            command=self.open_pick_ban_window,
        ).pack(side="right", padx=(0, 8))

        table_frame = tk.Frame(self.tab_analytics, bg="#F5F7FA")
        table_frame.pack(fill="both", expand=True)

        col_ids = [c[0] for c in ANALYTICS_COLS]
        self.tree_ana = ttk.Treeview(table_frame, columns=col_ids, show="headings")
        for key, title, width, anchor in ANALYTICS_COLS:
            self.tree_ana.heading(key, text=title, command=lambda c=key: self._sort_analytics_by(c))
            self.tree_ana.column(key, width=width, anchor=anchor, stretch=False)

        sb_y = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree_ana.yview)
        sb_x = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree_ana.xview)
        self.tree_ana.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)

        self.tree_ana.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self.lbl_ana_count = tk.Label(self.tab_analytics, text="", font=("Segoe UI", 9), fg="#595959", bg="#F5F7FA")
        self.lbl_ana_count.pack(anchor="w", pady=(5, 0))

    # =========================================================================
    # TAB 6: BXH MINI (KIỂU OVERLAY ESPORTS, PHÓNG TO SẮC NÉT ĐỂ CHỤP SNIPPING TOOL)
    # =========================================================================
    def _build_tab_mini(self):
        mb = self.data.get("mini_board", store.DEFAULT_MINI_BOARD)

        container = tk.Frame(self.tab_mini, bg="#F5F7FA")
        container.pack(fill="both", expand=True)

        # Bên trái: vùng canvas có thanh cuộn để phóng to 150% - 200% vẫn chụp rõ nét
        left_frame = tk.LabelFrame(
            container,
            text="  Xem trước BXH Mini  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#1F4E78",
            padx=8,
            pady=8,
        )
        left_frame.pack(side="left", fill="both", expand=True, padx=(0, 10))

        canvas_wrap = tk.Frame(left_frame, bg="#E6ECF2")
        canvas_wrap.pack(fill="both", expand=True)

        self.mini_canvas = tk.Canvas(canvas_wrap, bg="#E6ECF2", highlightthickness=0)
        sb_y = ttk.Scrollbar(canvas_wrap, orient="vertical", command=self.mini_canvas.yview)
        sb_x = ttk.Scrollbar(canvas_wrap, orient="horizontal", command=self.mini_canvas.xview)
        self.mini_canvas.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.mini_canvas.grid(row=0, column=0, sticky="nsew")
        sb_y.grid(row=0, column=1, sticky="ns")
        sb_x.grid(row=1, column=0, sticky="ew")
        canvas_wrap.rowconfigure(0, weight=1)
        canvas_wrap.columnconfigure(0, weight=1)

        # Bên phải: bảng tùy chỉnh
        right_frame = tk.LabelFrame(
            container,
            text="  Tùy chỉnh  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#1F4E78",
            padx=12,
            pady=10,
            width=300,
        )
        right_frame.pack(side="right", fill="y")
        right_frame.pack_propagate(False)

        tk.Label(right_frame, text="Tiêu đề bảng:", font=("Segoe UI", 9, "bold"), bg="#F5F7FA").pack(anchor="w")
        self.var_mini_title = tk.StringVar(value=mb.get("title", "LEADERBOARD"))
        ent_t = ttk.Entry(right_frame, textvariable=self.var_mini_title, font=("Segoe UI", 10))
        ent_t.pack(fill="x", pady=(2, 8))
        ent_t.bind("<KeyRelease>", lambda _e: self._on_mini_setting_changed())

        row_topn = tk.Frame(right_frame, bg="#F5F7FA")
        row_topn.pack(fill="x", pady=(0, 8))
        tk.Label(row_topn, text="Số đội tô màu (Top N):", font=("Segoe UI", 9, "bold"), bg="#F5F7FA").pack(side="left")
        self.var_mini_topn = tk.IntVar(value=int(mb.get("top_n", 4)))
        spin_topn = ttk.Spinbox(row_topn, from_=0, to=8, textvariable=self.var_mini_topn, width=4, font=("Segoe UI", 10), command=self._on_mini_setting_changed)
        spin_topn.pack(side="right")
        spin_topn.bind("<Return>", lambda _e: self._on_mini_setting_changed())
        self.var_mini_topn.trace_add("write", lambda *_a: self._on_mini_setting_changed(save=False))

        row_zoom = tk.Frame(right_frame, bg="#F5F7FA")
        row_zoom.pack(fill="x", pady=(0, 8))
        tk.Label(row_zoom, text="Tỉ lệ phóng to:", font=("Segoe UI", 9, "bold"), bg="#F5F7FA").pack(side="left")
        self.var_mini_zoom = tk.StringVar(value=f"{int(mb.get('zoom', 150))}%")
        cmb_zoom = ttk.Combobox(
            row_zoom,
            textvariable=self.var_mini_zoom,
            values=["100%", "125%", "150%", "175%", "200%"],
            state="readonly",
            width=7,
            font=("Segoe UI", 9),
        )
        cmb_zoom.pack(side="right")
        cmb_zoom.bind("<<ComboboxSelected>>", lambda _e: self._on_mini_setting_changed())

        self.var_mini_use_tags = tk.BooleanVar(value=bool(mb.get("use_tags", False)))
        mode_row = tk.Frame(right_frame, bg="#F5F7FA")
        mode_row.pack(fill="x", pady=(0, 6))
        ttk.Radiobutton(mode_row, text="Tên đầy đủ", variable=self.var_mini_use_tags, value=False, command=self._on_mini_setting_changed).pack(side="left")
        ttk.Radiobutton(mode_row, text="Tên viết tắt (Tag)", variable=self.var_mini_use_tags, value=True, command=self._on_mini_setting_changed).pack(side="left", padx=(10, 0))

        # 8 ô Tag ngắn cho từng đội
        tag_box = tk.LabelFrame(right_frame, text="  Tag ngắn (tuỳ chọn)  ", font=("Segoe UI", 9, "bold"), bg="#F5F7FA", fg="#1F4E78", padx=6, pady=4)
        tag_box.pack(fill="x", pady=(2, 8))
        self._mini_tag_vars = []
        self._mini_tag_labels = []
        for i in range(8):
            r = tk.Frame(tag_box, bg="#F5F7FA")
            r.pack(fill="x", pady=1)
            lbl = tk.Label(r, text=f"T{i + 1}", font=("Segoe UI", 8), bg="#F5F7FA", fg="#333", width=16, anchor="w")
            lbl.pack(side="left")
            var = tk.StringVar()
            ent = ttk.Entry(r, textvariable=var, width=8, font=("Segoe UI", 9))
            ent.pack(side="right")
            self._mini_tag_labels.append(lbl)
            self._mini_tag_vars.append(var)

        ttk.Button(right_frame, text="Lưu Tag & Cài đặt", command=self.save_mini_tags).pack(fill="x", pady=(0, 6))
        tk.Button(
            right_frame,
            text="  Mở cửa sổ lớn để chụp  ",
            font=("Segoe UI", 9, "bold"),
            bg="#1F4E78",
            fg="white",
            activebackground="#163A5A",
            activeforeground="white",
            relief="flat",
            pady=6,
            cursor="hand2",
            command=self.open_mini_popout,
        ).pack(fill="x")

    def _get_mini_settings(self):
        title = self.var_mini_title.get().strip() or "LEADERBOARD"
        try:
            top_n = max(0, min(8, int(self.var_mini_topn.get())))
        except (ValueError, tk.TclError):
            top_n = 4
        try:
            zoom = max(100, min(250, int(self.var_mini_zoom.get().replace("%", "").strip())))
        except ValueError:
            zoom = 150
        use_tags = bool(self.var_mini_use_tags.get())
        return title, top_n, zoom, use_tags

    def _on_mini_setting_changed(self, save=True):
        title, top_n, zoom, use_tags = self._get_mini_settings()
        self.data["mini_board"] = {"title": title, "top_n": top_n, "zoom": zoom, "use_tags": use_tags}
        if save:
            self._persist()
        self.refresh_summary()

    def _sync_mini_tag_editor(self):
        if not self._mini_tag_vars:
            return
        roster = self.data.get("roster", store.empty_roster())
        for i in range(8):
            tname = (roster[i].get("team_name") or "").strip()
            self._mini_tag_labels[i].config(text=(tname[:16] if tname else f"T{i + 1} (trống)"))
            self._mini_tag_vars[i].set(roster[i].get("tag", ""))

    def save_mini_tags(self):
        roster = self.data.get("roster", store.empty_roster())
        for i in range(8):
            roster[i]["tag"] = self._mini_tag_vars[i].get().strip()
        title, top_n, zoom, use_tags = self._get_mini_settings()
        self.data["mini_board"] = {"title": title, "top_n": top_n, "zoom": zoom, "use_tags": use_tags}
        self._persist()
        self.refresh_mini_board()
        self._set_status("Đã lưu Tag & cài đặt BXH Mini.")

    def _draw_mini_board_on_canvas(self, canvas):
        canvas.delete("all")
        title, top_n, zoom, use_tags = self._get_mini_settings()
        scale = zoom / 100.0

        ranked, _match_count = store.compute_standings(self.data)
        tag_map = {}
        for entry in self.data.get("roster", []):
            tn = (entry.get("team_name") or "").strip().lower()
            tg = (entry.get("tag") or "").strip()
            if tn and tg:
                tag_map[tn] = tg

        rows = []
        for idx, (tname, s) in enumerate(ranked[:8], start=1):
            disp = tag_map.get(tname.lower(), tname) if use_tags else tname
            rows.append((idx, disp.upper(), f"{s['total_score']:g}"))
        while len(rows) < 8:
            rows.append((len(rows) + 1, "-", "-"))

        # Tính chiều rộng tự động nếu hiển thị tên đội dài
        max_name_len = max((len(r[1]) for r in rows), default=6)
        base_name_w = max(145, min(280, max_name_len * 11 + 24)) if not use_tags else 135

        pad_outer = round(10 * scale)
        frame_pad = round(8 * scale)
        header_h = round(34 * scale)
        row_h = round(28 * scale)
        gap = round(3 * scale)
        rank_w = round(32 * scale)
        name_w = round(base_name_w * scale)
        score_w = round(68 * scale)
        col_gap = round(3 * scale)

        board_w = frame_pad * 2 + rank_w + col_gap + name_w + col_gap + score_w
        board_h = frame_pad * 2 + header_h + 8 * row_h + 7 * gap
        total_w = board_w + pad_outer * 2
        total_h = board_h + pad_outer * 2

        x0, y0 = pad_outer, pad_outer
        # Khung nền đen kiểu broadcast
        canvas.create_rectangle(x0, y0, x0 + board_w, y0 + board_h, fill="#090B0E", outline="#1F2937", width=max(1, round(2 * scale)))

        # Tiêu đề
        font_hdr = ("Segoe UI", max(10, round(15 * scale)), "bold")
        canvas.create_text(x0 + board_w / 2, y0 + frame_pad + header_h / 2 - round(2 * scale), text=title, fill="#FFFFFF", font=font_hdr)

        font_rank = ("Segoe UI", max(9, round(11 * scale)), "bold")
        font_name = ("Segoe UI", max(9, round(11 * scale)), "bold")
        font_score = ("Segoe UI", max(9, round(11 * scale)), "bold")

        y = y0 + frame_pad + header_h + round(2 * scale)
        for idx, disp_name, score_str in rows:
            is_top = idx <= top_n
            badge_bg = "#5EEAF0" if is_top else "#666B73"
            badge_fg = "#111827" if is_top else "#F3F4F6"

            rx1 = x0 + frame_pad
            nx1 = rx1 + rank_w + col_gap
            sx1 = nx1 + name_w + col_gap

            # Ô số hạng
            canvas.create_rectangle(rx1, y, rx1 + rank_w, y + row_h, fill=badge_bg, outline="")
            canvas.create_text(rx1 + rank_w / 2, y + row_h / 2, text=str(idx), fill=badge_fg, font=font_rank)

            # Ô tên đội
            canvas.create_rectangle(nx1, y, nx1 + name_w, y + row_h, fill="#161A21", outline="")
            canvas.create_text(nx1 + round(10 * scale), y + row_h / 2, text=disp_name, fill="#FFFFFF", font=font_name, anchor="w")

            # Ô điểm
            canvas.create_rectangle(sx1, y, sx1 + score_w, y + row_h, fill="#1E242E", outline="")
            canvas.create_text(sx1 + score_w / 2, y + row_h / 2, text=score_str, fill="#FFFFFF", font=font_score)

            y += row_h + gap

        canvas.configure(width=total_w, height=total_h, scrollregion=(0, 0, total_w, total_h))

    def refresh_mini_board(self):
        if not hasattr(self, "mini_canvas"):
            return
        self._draw_mini_board_on_canvas(self.mini_canvas)
        if self._mini_popout is not None and self._mini_popout.winfo_exists() and self._mini_popout_canvas is not None:
            self._draw_mini_board_on_canvas(self._mini_popout_canvas)

    def open_mini_popout(self):
        if self._mini_popout is not None and self._mini_popout.winfo_exists():
            self._mini_popout.lift()
            self.refresh_mini_board()
            return
        win = tk.Toplevel(self)
        win.title("BXH Mini")
        win.configure(bg="#090B0E")
        win.resizable(False, False)
        c = tk.Canvas(win, bg="#090B0E", highlightthickness=0)
        c.pack(padx=6, pady=6)
        self._mini_popout = win
        self._mini_popout_canvas = c
        self._draw_mini_board_on_canvas(c)

        def on_close():
            self._mini_popout = None
            self._mini_popout_canvas = None
            win.destroy()

        win.protocol("WM_DELETE_WINDOW", on_close)

    # =========================================================================
    # REFRESH HELPERS
    # =========================================================================
    def refresh_all(self, auto_select_recent=False):
        self.refresh_recent(auto_select=auto_select_recent)
        self.refresh_staging()
        self.refresh_summary()
        self.load_roster_into_form()
        self.refresh_analytics()

    def _resolve_csv_for_game(self, game_id):
        if self.custom_selected_csv and os.path.exists(self.custom_selected_csv):
            if er.get_csv_game_id(self.custom_selected_csv) == game_id:
                return self.custom_selected_csv
        if self.csv_path and os.path.exists(self.csv_path) and self.current_csv_gid == game_id:
            return self.csv_path
        archived = os.path.join(er.MATCHES_ARCHIVE_DIR, f"Game_{game_id}.csv")
        if os.path.exists(archived):
            return archived
        return None

    def _fill_squad_tree(self, tree, squads):
        for item in tree.get_children():
            tree.delete(item)
        rules = self.data.get("rules", store.DEFAULT_RULES)
        for idx, sq in enumerate(squads):
            r_pts, k_pts, t_pts = store.compute_squad_score(sq, rules)
            tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(
                    f"Top {sq.get('game_rank', 8)}",
                    sq.get("team_name", ""),
                    sq.get("team_kills", 0),
                    sq.get("day1_kills", 0),
                    f"{r_pts:g}",
                    f"{k_pts:g}",
                    f"{t_pts:g}",
                    ", ".join(sq.get("players", [])),
                ),
            )

    def _preview_game(self, game_id):
        csv_file = self._resolve_csv_for_game(game_id)
        if not csv_file:
            for item in self.tree_prev.get_children():
                self.tree_prev.delete(item)
            return
        ign_map, team_lookup, _teams, _blank = store.get_roster_maps(self.data)
        squads, parsed_gid = er.parse_custom_game_csv(csv_file, ign_map, team_lookup)
        if squads:
            self._fill_squad_tree(self.tree_prev, squads)
            self._set_status(f"Đang xem trước trận {parsed_gid or game_id} ({os.path.basename(csv_file)})")

    def refresh_recent(self, auto_select=False):
        self.csv_path = er.find_game_csv(self.config_data.get("game_csv_path", ""))
        self.current_csv_gid = er.archive_custom_csv(self.csv_path) if self.csv_path and os.path.exists(self.csv_path) else None

        if self.csv_path and os.path.exists(self.csv_path):
            self.lbl_csv_status.config(
                text=f"Tự tìm thấy GameResult_.csv (ID: {self.current_csv_gid or 'N/A'})",
                fg="#1B6B3A",
            )
        else:
            self.lbl_csv_status.config(
                text="Chưa thấy GameResult_.csv — bấm 'Chọn file CSV khác...'",
                fg="#B25E00",
            )

        self.recent_matches = er.list_recent_custom_matches(10)
        for item in self.tree_recent.get_children():
            self.tree_recent.delete(item)
        for idx, (gid, mtime) in enumerate(self.recent_matches, start=1):
            dt_str = datetime.datetime.fromtimestamp(mtime).strftime("%H:%M - %d/%m/%Y")
            note = "Mới xuất từ game" if gid == self.current_csv_gid else ""
            self.tree_recent.insert("", "end", iid=gid, values=(idx, gid, dt_str, note))

        self.var_round.set(store.next_round_number(self.data))
        self.lbl_tab1_summary.config(text=f"Đã lưu: {len(self.data['matches'])} ván")

        if auto_select:
            default_gid = self.current_csv_gid or (self.recent_matches[0][0] if self.recent_matches else "")
            if default_gid:
                if self.tree_recent.exists(default_gid):
                    self.tree_recent.selection_set(default_gid)
                    self.tree_recent.focus(default_gid)
                else:
                    self.var_game_id.set(default_gid)
                    self._preview_game(default_gid)

    def refresh_staging(self, keep_selected_id=None):
        target_id = keep_selected_id or self.selected_match_id
        for item in self.tree_matches.get_children():
            self.tree_matches.delete(item)

        for m in self.data["matches"]:
            mid = m["id"]
            top1_name = ""
            for sq in m.get("squads", []):
                if sq.get("game_rank") == 1:
                    top1_name = sq.get("team_name", "")
                    break
            self.tree_matches.insert(
                "",
                "end",
                iid=mid,
                values=(
                    f"Ván {m.get('round_num', '')}",
                    m.get("game_id", ""),
                    m.get("saved_at", ""),
                    top1_name,
                    len(m.get("squads", [])),
                ),
            )

        children = self.tree_matches.get_children()
        if target_id and self.tree_matches.exists(target_id):
            self.tree_matches.selection_set(target_id)
            self.tree_matches.focus(target_id)
            self._show_match_detail(target_id)
        elif children:
            last_id = children[-1]
            self.tree_matches.selection_set(last_id)
            self.tree_matches.focus(last_id)
            self._show_match_detail(last_id)
        else:
            self.selected_match_id = None
            for item in self.tree_detail.get_children():
                self.tree_detail.delete(item)

        self.lbl_tab1_summary.config(text=f"Đã lưu: {len(self.data['matches'])} ván")

    def _find_match(self, mid):
        for m in self.data["matches"]:
            if m.get("id") == mid:
                return m
        return None

    def _show_match_detail(self, mid):
        self.selected_match_id = mid
        m = self._find_match(mid)
        if not m:
            return
        self._fill_squad_tree(self.tree_detail, m.get("squads", []))

    def refresh_summary(self):
        ranked, match_count = store.compute_standings(self.data)
        self.lbl_sum_rounds.config(text=f"({match_count} ván)")

        for item in self.tree_board.get_children():
            self.tree_board.delete(item)

        team_names = []
        top_n = max(0, min(8, int(self.data.get("mini_board", {}).get("top_n", 4))))
        for idx, (tname, s) in enumerate(ranked, start=1):
            team_names.append(tname)
            if idx == 1 and top_n >= 1:
                tag = "top1"
            elif idx <= top_n:
                tag = "top_other"
            else:
                tag = ""
            pen_val = s["penalty"]
            pen_str = f"{pen_val:g}" if pen_val != 0 else "0"
            self.tree_board.insert(
                "",
                "end",
                iid=tname,
                values=(idx, tname, f"{s['kill_pts']:g}", f"{s['total_score']:g}", pen_str),
                tags=(tag,) if tag else (),
            )

        self.cmb_pen_team["values"] = team_names
        if not team_names:
            self.var_pen_team.set("")
        elif self.var_pen_team.get() not in team_names:
            self.var_pen_team.set(team_names[0])

        for item in self.tree_pen.get_children():
            self.tree_pen.delete(item)
        for p in self.data.get("penalties", []):
            self.tree_pen.insert(
                "",
                "end",
                iid=p["id"],
                values=(p.get("team", ""), f"{float(p.get('points') or 0):g}", p.get("reason", ""), p.get("created_at", "")),
            )
        self.refresh_mini_board()

    def load_roster_into_form(self):
        roster = self.data.get("roster", store.empty_roster())
        for i in range(8):
            entry = roster[i]
            self.roster_entries[i][0].set(entry.get("team_name", ""))
            players = entry.get("players", ["", "", ""])
            for j in range(3):
                self.roster_entries[i][j + 1].set(players[j] if j < len(players) else "")
            self.roster_entries[i][4].set(entry.get("sub", ""))
        self._sync_mini_tag_editor()

    def refresh_analytics(self):
        self._analytics_cache = []
        round_options = ["Tất cả"]
        for m in self.data.get("matches", []):
            rlabel = f"Ván {m.get('round_num', '')} ({m.get('game_id', '')})"
            if rlabel not in round_options:
                round_options.append(rlabel)
            csv_file = os.path.join(er.MATCHES_ARCHIVE_DIR, f"Game_{m.get('game_id', '')}.csv")
            if not os.path.isfile(csv_file):
                continue
            with open(csv_file, mode="r", encoding="utf-8-sig", errors="replace") as f:
                reader = csv.DictReader(f)
                rows = [{k.strip(): (v.strip() if v else "") for k, v in raw.items() if k} for raw in reader]
            rows.sort(key=lambda r: (int(r.get("rank") or 99), r.get("teamName", "")))
            for r in rows:
                r["_round_label"] = rlabel
                r["_round_num"] = int(m.get("round_num") or 0)
                r["round"] = f"Ván {m.get('round_num', '')}"
                self._analytics_cache.append(r)

        self.cmb_ana_round["values"] = round_options
        if self.var_ana_round.get() not in round_options:
            self.var_ana_round.set("Tất cả")
        self._apply_analytics_filter()

    def _sort_analytics_by(self, col_key):
        if self._ana_sort_col == col_key:
            self._ana_sort_desc = not self._ana_sort_desc
        else:
            self._ana_sort_col = col_key
            self._ana_sort_desc = col_key not in ANALYTICS_ASC_DEFAULT_COLS
        self._update_analytics_headings()
        self._apply_analytics_filter()

    def _update_analytics_headings(self):
        for key, title, _w, _a in ANALYTICS_COLS:
            if key == self._ana_sort_col:
                arrow = " ▼" if self._ana_sort_desc else " ▲"
                self.tree_ana.heading(key, text=f"{title}{arrow}")
            else:
                self.tree_ana.heading(key, text=title)

    def _analytics_sort_key(self, row, col_key):
        if col_key == "round":
            return row.get("_round_num", 0)
        raw = row.get(col_key, "")
        if col_key in ANALYTICS_NUMERIC_COLS:
            try:
                return float(raw)
            except (TypeError, ValueError):
                return float("-inf") if self._ana_sort_desc else float("inf")
        return str(raw).lower()

    def _aggregate_analytics_rows(self, rows):
        """Gộp tất cả các dòng cùng nickname (không phân biệt hoa/thường) thành 1 dòng số liệu tổng."""
        sum_cols = (
            "kill", "assist", "team kill", "total field kill", "elimination",
            "down can not eliminate", "repeat down can not eliminate",
            "down can eliminate", "repeat down can eliminate", "hunting",
            "tournament rank score", "tournament kill score", "tournament total score",
        )
        avg_cols = ("rank", "level", "best weapon mastery level")
        grouped = {}

        def to_num(val):
            try:
                return float(val)
            except (TypeError, ValueError):
                return 0.0

        for r in rows:
            nick = (r.get("nickname") or "").strip()
            if not nick:
                continue
            key = nick.lower()
            if key not in grouped:
                grouped[key] = {
                    "nickname": nick,
                    "teamName": (r.get("teamName") or "").strip(),
                    "count": 0,
                    "sums": {c: 0.0 for c in sum_cols},
                    "avgs": {c: 0.0 for c in avg_cols},
                    "chars": {},
                    "weapons": [],
                    "masteries": [],
                    "rounds": set(),
                }
            g = grouped[key]
            g["count"] += 1
            if r.get("teamName"):
                g["teamName"] = r["teamName"].strip()
            if r.get("_round_label"):
                g["rounds"].add(r["_round_label"])
            for c in sum_cols:
                g["sums"][c] += to_num(r.get(c))
            for c in avg_cols:
                g["avgs"][c] += to_num(r.get(c))
            ch = (r.get("character") or "").strip()
            if ch:
                g["chars"][ch] = g["chars"].get(ch, 0) + 1
            for field, bucket in (("weapon", "weapons"), ("best weapon mastery", "masteries")):
                val = (r.get(field) or "").strip()
                if val and val not in g[bucket]:
                    g[bucket].append(val)

        merged = []
        for g in grouped.values():
            cnt = g["count"]
            char_items = sorted(g["chars"].items(), key=lambda kv: (-kv[1], kv[0].lower()))
            char_str = ", ".join(f"{ch} ({n})" if n > 1 else ch for ch, n in char_items) or "-"
            out = {
                "round": f"{cnt} ván",
                "_round_num": cnt,
                "gameId": f"{cnt} trận",
                "teamName": g["teamName"],
                "nickname": g["nickname"],
                "character": char_str,
                "weapon": ", ".join(g["weapons"]) or "-",
                "best weapon mastery": ", ".join(g["masteries"]) or "-",
                "killer": "-",
            }
            for c in sum_cols:
                out[c] = f"{g['sums'][c]:g}"
            for c in avg_cols:
                avg_val = round(g["avgs"][c] / cnt, 1) if cnt else 0
                out[c] = f"{avg_val:g}"
            merged.append(out)
        return merged

    def _apply_analytics_filter(self):
        selected_round = self.var_ana_round.get()
        keyword = self.var_ana_search.get().strip().lower()
        for item in self.tree_ana.get_children():
            self.tree_ana.delete(item)

        if selected_round == "Tất cả":
            source_rows = self._aggregate_analytics_rows(self._analytics_cache)
        else:
            source_rows = [r for r in self._analytics_cache if r.get("_round_label") == selected_round]

        filtered = []
        for r in source_rows:
            if keyword:
                hay = f"{r.get('teamName', '')} {r.get('nickname', '')} {r.get('character', '')} {r.get('gameId', '')}".lower()
                if keyword not in hay:
                    continue
            filtered.append(r)

        if self._ana_sort_col:
            filtered.sort(
                key=lambda r: self._analytics_sort_key(r, self._ana_sort_col),
                reverse=self._ana_sort_desc,
            )
        elif selected_round == "Tất cả":
            filtered.sort(
                key=lambda r: (float(r.get("tournament total score") or 0), float(r.get("kill") or 0)),
                reverse=True,
            )

        for r in filtered:
            self.tree_ana.insert("", "end", values=[r.get(col[0], "") for col in ANALYTICS_COLS])

        sort_note = ""
        if self._ana_sort_col:
            col_title = next((t for k, t, _w, _a in ANALYTICS_COLS if k == self._ana_sort_col), self._ana_sort_col)
            sort_note = f"  |  Sắp xếp: {col_title} ({'giảm dần' if self._ana_sort_desc else 'tăng dần'})"

        if selected_round == "Tất cả":
            n_rounds = len({r.get("_round_label") for r in self._analytics_cache if r.get("_round_label")})
            self.lbl_ana_count.config(
                text=f"Đang hiển thị {len(filtered)} tuyển thủ (gộp từ {len(self._analytics_cache)} dòng qua {n_rounds} ván — Hạng/Lv/Lv TT là TB).{sort_note}"
            )
        else:
            self.lbl_ana_count.config(
                text=f"Đang hiển thị {len(filtered)} / {len(source_rows)} dòng dữ liệu gốc CSV.{sort_note}"
            )

    def _compute_erm_bans(self, target_round):
        """
        Luật ERM: trong 1 ván r (< target_round), nếu 1 tướng được pick k >= 3 lần:
        ban_games = k - 2 (3->1, 4->2, 5->3), cấm ở các ván [r+1 .. r+ban_games].
        Trả về list dict đã sắp theo (ban_until desc, char asc).
        """
        per_round = {}
        for r in self._analytics_cache:
            rnum = int(r.get("_round_num") or 0)
            ch = (r.get("character") or "").strip()
            if rnum <= 0 or rnum >= target_round or not ch:
                continue
            bucket = per_round.setdefault(rnum, {})
            bucket[ch] = bucket.get(ch, 0) + 1

        active = {}
        for rnum in sorted(per_round.keys()):
            for ch, k in per_round[rnum].items():
                if k < 3:
                    continue
                ban_len = k - 2
                ban_until = rnum + ban_len
                if target_round <= ban_until:
                    prev = active.get(ch)
                    if not prev or ban_until > prev["ban_until"] or (ban_until == prev["ban_until"] and k > prev["picks"]):
                        active[ch] = {
                            "character": ch,
                            "trigger_round": rnum,
                            "picks": k,
                            "ban_len": ban_len,
                            "ban_start": rnum + 1,
                            "ban_until": ban_until,
                            "remaining": ban_until - target_round + 1,
                        }
        return sorted(active.values(), key=lambda x: (-x["remaining"], -x["picks"], x["character"].lower()))

    def _compute_kel_summary(self):
        """
        Luật KEL: chỉ liệt kê các đội đã có tướng pick >= 2 lần và chỉ hiện các tướng đó (ẩn tướng pick 1 lần).
        """
        ign_map, team_lookup, _teams, _blank = store.get_roster_maps(self.data)
        team_picks = {}
        for r in self._analytics_cache:
            ch = (r.get("character") or "").strip()
            if not ch:
                continue
            ign = (r.get("nickname") or "").strip().lower()
            raw_t = (r.get("teamName") or "").strip()
            tname = ign_map.get(ign) or team_lookup.get(raw_t.lower()) or raw_t or "Chưa rõ"
            bucket = team_picks.setdefault(tname, {})
            bucket[ch] = bucket.get(ch, 0) + 1

        result = []
        for tname in sorted(team_picks.keys(), key=lambda x: x.lower()):
            banned_items = sorted(
                ((ch, n) for ch, n in team_picks[tname].items() if n >= 2),
                key=lambda kv: (-kv[1], kv[0].lower()),
            )
            if not banned_items:
                continue
            banned_str = ", ".join(f"{ch} ({n})" for ch, n in banned_items)
            result.append({"team": tname, "picked": banned_str})
        return result

    def open_pick_ban_window(self):
        if not self._analytics_cache:
            messagebox.showinfo("Chưa có dữ liệu", "Chưa có ván đấu nào trong lịch sử để thống kê Pick / Ban.")
            return

        win = tk.Toplevel(self)
        win.title("Thống kê Pick / Ban (Luật ERM & KEL)")
        win.geometry("820x600")
        win.minsize(700, 480)
        win.configure(bg="#F5F7FA")
        win.transient(self)

        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True, padx=12, pady=10)

        tab_erm = tk.Frame(nb, bg="#F5F7FA", padx=10, pady=8)
        tab_kel = tk.Frame(nb, bg="#F5F7FA", padx=10, pady=8)
        nb.add(tab_erm, text="  ERM — Ban toàn giải (3/4/5 pick)  ")
        nb.add(tab_kel, text="  KEL — Cấm trùng theo đội  ")

        # ---------- TAB ERM ----------
        ctrl_erm = tk.Frame(tab_erm, bg="#F5F7FA")
        ctrl_erm.pack(fill="x", pady=(0, 8))

        tk.Label(ctrl_erm, text="Chuẩn bị cho ván số:", font=("Segoe UI", 10, "bold"), bg="#F5F7FA").pack(side="left")
        default_next = store.next_round_number(self.data)
        var_target = tk.IntVar(value=default_next)
        spin_target = ttk.Spinbox(ctrl_erm, from_=2, to=99, textvariable=var_target, width=5, font=("Segoe UI", 10))
        spin_target.pack(side="left", padx=(6, 14))

        tk.Label(
            ctrl_erm,
            text="Luật: 3 pick → ban 1 game | 4 pick → ban 2 game | 5 pick → ban 3 game",
            font=("Segoe UI", 9, "italic"),
            fg="#555",
            bg="#F5F7FA",
        ).pack(side="left")

        btn_copy_erm = ttk.Button(ctrl_erm, text="Copy danh sách Ban")
        btn_copy_erm.pack(side="right")

        ban_frame = tk.LabelFrame(
            tab_erm,
            text="  Tướng đang bị BAN (ERM)  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#B00020",
            padx=8,
            pady=6,
        )
        ban_frame.pack(fill="x", pady=(0, 10))

        cols_ban = ("char", "trigger", "picks", "duration", "range", "rem")
        tree_ban = ttk.Treeview(ban_frame, columns=cols_ban, show="headings", height=6)
        for key, title, width, anchor in [
            ("char", "Tướng bị BAN", 145, "w"),
            ("trigger", "Ván pick", 85, "center"),
            ("picks", "Số pick", 75, "center"),
            ("duration", "Số game ban", 95, "center"),
            ("range", "Cấm ở các ván", 130, "center"),
            ("rem", "Còn lại (tính từ ván này)", 160, "center"),
        ]:
            tree_ban.heading(key, text=title)
            tree_ban.column(key, width=width, anchor=anchor, stretch=(key == "char"))
        sb_ban = ttk.Scrollbar(ban_frame, orient="vertical", command=tree_ban.yview)
        tree_ban.configure(yscrollcommand=sb_ban.set)
        tree_ban.pack(side="left", fill="x", expand=True)
        sb_ban.pack(side="right", fill="y")

        pick_frame = tk.LabelFrame(
            tab_erm,
            text="  Tần suất pick theo ván  ",
            font=("Segoe UI", 10, "bold"),
            bg="#F5F7FA",
            fg="#1F4E78",
            padx=8,
            pady=6,
        )
        pick_frame.pack(fill="both", expand=True)

        p_ctrl = tk.Frame(pick_frame, bg="#F5F7FA")
        p_ctrl.pack(fill="x", pady=(0, 6))
        tk.Label(p_ctrl, text="Xem ván:", font=("Segoe UI", 9, "bold"), bg="#F5F7FA").pack(side="left")

        round_labels = []
        for m in self.data.get("matches", []):
            rl = f"Ván {m.get('round_num', '')} ({m.get('game_id', '')})"
            if rl not in round_labels:
                round_labels.append(rl)
        pick_opts = ["Tất cả các ván"] + round_labels
        var_pick_scope = tk.StringVar(value=(round_labels[-1] if round_labels else "Tất cả các ván"))
        cmb_pick = ttk.Combobox(p_ctrl, textvariable=var_pick_scope, values=pick_opts, state="readonly", width=24)
        cmb_pick.pack(side="left", padx=(6, 0))

        cols_pf = ("char", "count", "note")
        tree_pf = ttk.Treeview(pick_frame, columns=cols_pf, show="headings", height=8)
        for key, title, width, anchor in [
            ("char", "Tướng", 180, "w"),
            ("count", "Số lần pick", 110, "center"),
            ("note", "Ghi chú ERM", 260, "w"),
        ]:
            tree_pf.heading(key, text=title)
            tree_pf.column(key, width=width, anchor=anchor, stretch=(key == "note"))
        sb_pf = ttk.Scrollbar(pick_frame, orient="vertical", command=tree_pf.yview)
        tree_pf.configure(yscrollcommand=sb_pf.set)
        tree_pf.pack(side="left", fill="both", expand=True)
        sb_pf.pack(side="right", fill="y")

        latest_bans = []

        def render_erm(*_args):
            nonlocal latest_bans
            try:
                t_round = max(2, int(var_target.get()))
            except (ValueError, tk.TclError):
                return
            ban_frame.config(text=f"  Tướng đang bị BAN cho Ván {t_round} (ERM)  ")
            for item in tree_ban.get_children():
                tree_ban.delete(item)
            latest_bans = self._compute_erm_bans(t_round)
            for b in latest_bans:
                rng = f"Ván {b['ban_start']}" if b["ban_start"] == b["ban_until"] else f"Ván {b['ban_start']}–{b['ban_until']}"
                tree_ban.insert(
                    "",
                    "end",
                    values=(
                        b["character"],
                        f"Ván {b['trigger_round']}",
                        b["picks"],
                        f"{b['ban_len']} game",
                        rng,
                        f"Còn {b['remaining']} game",
                    ),
                )

            scope = var_pick_scope.get()
            counts = {}
            for r in self._analytics_cache:
                if scope != "Tất cả các ván" and r.get("_round_label") != scope:
                    continue
                ch = (r.get("character") or "").strip()
                if ch:
                    counts[ch] = counts.get(ch, 0) + 1
            for item in tree_pf.get_children():
                tree_pf.delete(item)
            for ch, cnt in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0].lower())):
                note = f"BAN {cnt - 2} game tiếp theo" if (scope != "Tất cả các ván" and cnt >= 3) else ""
                tree_pf.insert("", "end", values=(ch, cnt, note))

        def copy_erm_bans():
            try:
                t_round = max(2, int(var_target.get()))
            except (ValueError, tk.TclError):
                t_round = default_next
            if not latest_bans:
                txt = f"BAN Ván {t_round} (ERM): Không có tướng nào bị ban."
            else:
                parts = []
                for b in latest_bans:
                    rng = f"V{b['ban_start']}" if b["ban_start"] == b["ban_until"] else f"V{b['ban_start']}-V{b['ban_until']}"
                    parts.append(f"{b['character']} ({b['picks']} pick, cấm {rng})")
                txt = f"BAN Ván {t_round} (ERM): " + ", ".join(parts)
            win.clipboard_clear()
            win.clipboard_append(txt)
            messagebox.showinfo("Đã copy", txt, parent=win)

        btn_copy_erm.config(command=copy_erm_bans)
        var_target.trace_add("write", render_erm)
        spin_target.config(command=render_erm)
        cmb_pick.bind("<<ComboboxSelected>>", render_erm)

        # ---------- TAB KEL ----------
        tk.Label(
            tab_kel,
            text="Luật KEL: Danh sách các đội đã có tướng bị ban (pick ≥ 2 lần). Các tướng pick 1 lần được ẩn.",
            font=("Segoe UI", 9, "italic"),
            fg="#555",
            bg="#F5F7FA",
        ).pack(anchor="w", pady=(0, 8))

        kel_frame = tk.Frame(tab_kel, bg="#F5F7FA")
        kel_frame.pack(fill="both", expand=True)

        cols_k = ("team", "picked")
        tree_kel = ttk.Treeview(kel_frame, columns=cols_k, show="headings")
        for key, title, width, anchor in [
            ("team", "Tên đội", 160, "w"),
            ("picked", "Tướng đã bị ban (≥ 2 lần)", 590, "w"),
        ]:
            tree_kel.heading(key, text=title)
            tree_kel.column(key, width=width, anchor=anchor, stretch=(key == "picked"))
        sb_k = ttk.Scrollbar(kel_frame, orient="vertical", command=tree_kel.yview)
        tree_kel.configure(yscrollcommand=sb_k.set)
        tree_kel.pack(side="left", fill="both", expand=True)
        sb_k.pack(side="right", fill="y")

        for item in self._compute_kel_summary():
            tree_kel.insert("", "end", values=(item["team"], item["picked"]))

        render_erm()

    # =========================================================================
    # TAB 1 ACTIONS
    # =========================================================================
    def _on_select_recent(self, _event=None):
        sel = self.tree_recent.selection()
        if not sel:
            return
        gid = sel[0]
        self.var_game_id.set(gid)
        self._preview_game(gid)

    def pick_csv_file(self):
        path = filedialog.askopenfilename(title="Chọn file GameResult_.csv", filetypes=[("CSV files", "*.csv"), ("All files", "*.*")])
        if not path:
            return
        gid = er.archive_custom_csv(path)
        if not gid:
            messagebox.showwarning("File không hợp lệ", "Không đọc được Game ID từ file CSV này.")
            return
        self.custom_selected_csv = path
        self.refresh_recent(auto_select=False)
        self.var_game_id.set(gid)
        if self.tree_recent.exists(gid):
            self.tree_recent.selection_set(gid)
            self.tree_recent.focus(gid)
        self._preview_game(gid)

    def save_match_to_staging(self):
        game_id = self.var_game_id.get().strip()
        if not game_id:
            messagebox.showwarning("Thiếu Game ID", "Vui lòng chọn một trận trong danh sách hoặc nhập Game ID.")
            return
        try:
            round_num = int(self.var_round.get())
            if round_num < 1:
                raise ValueError
        except (ValueError, tk.TclError):
            messagebox.showwarning("Ván số không hợp lệ", "Vui lòng nhập số ván (>= 1).")
            return

        selected_csv = self._resolve_csv_for_game(game_id)
        if not selected_csv:
            messagebox.showwarning(
                "Không tìm thấy CSV",
                f"Không tìm thấy file CSV cho Game ID {game_id}.\n"
                "Hãy xuất GameResult_.csv từ trong game hoặc bấm 'Chọn file CSV khác...'.",
            )
            return

        ign_map, team_lookup, _teams, _blank = store.get_roster_maps(self.data)
        squads, parsed_gid = er.parse_custom_game_csv(selected_csv, ign_map, team_lookup)
        if not squads:
            messagebox.showerror("Lỗi đọc CSV", "File CSV không đúng định dạng Custom Game Tournament của Eternal Return.")
            return
        game_id = parsed_gid or game_id

        dup = [m for m in self.data["matches"] if str(m.get("game_id")) == str(game_id)]
        if dup:
            if not messagebox.askyesno(
                "Trận đã có trong lịch sử",
                f"Game ID {game_id} đã được lưu ở Tab 2.\nBạn vẫn muốn lưu thêm một lần nữa?",
            ):
                return

        match_entry, filled_initial, auto_added = store.add_pending_match(self.data, game_id, round_num, squads, status="committed")
        self._persist()

        self.refresh_recent(auto_select=False)
        self.refresh_staging(keep_selected_id=match_entry["id"])
        self.refresh_summary()
        self.load_roster_into_form()
        self.refresh_analytics()

        msg_lines = [f"Đã lưu Ván {round_num} (ID: {game_id}) vào Tab 2 và tính trực tiếp sang Tab 3."]
        if filled_initial:
            msg_lines.append("• Đây là trận đầu tiên: đã tự lấy tên 8 đội & 3 tuyển thủ chính vào Tab 4 (chừa trống ô Dự bị).")
        if auto_added:
            pairs = ", ".join(f"{t} → {p}" for t, p in auto_added)
            msg_lines.append(f"• Phát hiện tên lạ cùng đội, đã tự thêm vào Tab 4 (Dự bị): {pairs}")

        self._set_status(msg_lines[0])
        messagebox.showinfo("Đã lưu trận đấu", "\n".join(msg_lines))

    # =========================================================================
    # TAB 2 ACTIONS
    # =========================================================================
    def _on_select_saved_match(self, _event=None):
        sel = self.tree_matches.selection()
        if not sel:
            return
        self._show_match_detail(sel[0])

    def edit_match_round(self):
        m = self._find_match(self.selected_match_id)
        if not m:
            return
        new_num = simpledialog.askinteger(
            "Sửa số ván",
            f"Nhập số ván mới cho Game ID {m['game_id']}:",
            initialvalue=int(m.get("round_num") or 1),
            minvalue=1,
            maxvalue=999,
            parent=self,
        )
        if new_num is None:
            return
        m["round_num"] = new_num
        self._persist()
        self.refresh_staging(keep_selected_id=m["id"])
        self.refresh_analytics()
        self.var_round.set(store.next_round_number(self.data))

    def edit_day1_kills(self):
        m = self._find_match(self.selected_match_id)
        sel = self.tree_detail.selection()
        if not m or not sel:
            messagebox.showinfo("Chưa chọn đội", "Hãy chọn 1 dòng đội trong bảng chi tiết bên dưới.")
            return
        idx = int(sel[0])
        sq = m["squads"][idx]
        max_k = int(sq.get("team_kills") or 0)
        new_d1 = simpledialog.askinteger(
            "Sửa Kill Day 1",
            f"Đội {sq['team_name']} (Tổng Kill: {max_k})\nNhập số Kill Day 1 (0–{max_k}):",
            initialvalue=int(sq.get("day1_kills") or 0),
            minvalue=0,
            maxvalue=max_k,
            parent=self,
        )
        if new_d1 is None:
            return
        sq["day1_kills"] = new_d1
        self._persist()
        self._show_match_detail(m["id"])
        self.refresh_summary()
        self._set_status(f"Đã cập nhật Kill Day 1 = {new_d1} cho {sq['team_name']} (Ván {m['round_num']}).")

    def delete_selected_match(self):
        m = self._find_match(self.selected_match_id)
        if not m:
            return
        if not messagebox.askyesno("Xác nhận xóa", f"Xóa Ván {m['round_num']} (ID: {m['game_id']}) khỏi lịch sử Tab 2?"):
            return
        self.data["matches"] = [x for x in self.data["matches"] if x["id"] != m["id"]]
        if not self.data["matches"]:
            self.data["roster"] = store.empty_roster()
            self.data["penalties"] = []
        self._persist()
        self.refresh_staging()
        self.refresh_summary()
        self.load_roster_into_form()
        self.refresh_analytics()
        self.var_round.set(store.next_round_number(self.data))
        self._set_status(f"Đã xóa Ván {m['round_num']} (ID: {m['game_id']}).")

    # =========================================================================
    # TAB 3 ACTIONS (PENALTY & EXPORT EXCEL)
    # =========================================================================
    def _on_select_board_team(self, _event=None):
        sel = self.tree_board.selection()
        if sel:
            self.var_pen_team.set(sel[0])

    def apply_penalty(self, points, reason):
        team = self.var_pen_team.get().strip()
        if not team:
            messagebox.showwarning("Chưa chọn đội", "Hãy chọn một đội trên bảng tổng kết hoặc trong ô chọn đội.")
            return
        store.add_penalty(self.data, team, points, reason)
        self._persist()
        self.refresh_summary()
        self._set_status(f"Đã trừ {points:g} điểm cho {team} ({reason}).")

    def apply_custom_penalty(self):
        raw = self.var_pen_pts.get().strip().replace(",", ".")
        try:
            pts = float(raw)
            if pts == 0:
                raise ValueError
        except ValueError:
            messagebox.showwarning("Số điểm không hợp lệ", "Nhập số điểm phạt khác 0 (ví dụ: -1, -3 hoặc 1, 3).")
            return
        reason = self.var_pen_reason.get().strip() or "Phạt vi phạm"
        self.apply_penalty(pts, reason)
        self.var_pen_reason.set("")

    def delete_selected_penalty(self):
        sel = self.tree_pen.selection()
        if not sel:
            return
        store.remove_penalty(self.data, sel[0])
        self._persist()
        self.refresh_summary()
        self._set_status("Đã xóa dòng điểm phạt.")

    def export_excel_dialog(self):
        path = filedialog.asksaveasfilename(
            title="Xuất kết quả ra file Excel",
            initialdir=er.ROOT_DIR,
            initialfile=os.path.basename(self.excel_path),
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        while True:
            try:
                export_store_to_excel(self.data, path)
                break
            except PermissionError:
                if not messagebox.askretrycancel(
                    "File Excel đang mở",
                    f"Không thể ghi vì file đang được mở:\n{path}\nHãy đóng Excel rồi bấm Retry.",
                ):
                    return
        self._set_status(f"Đã xuất Excel thành công: {path}")
        if messagebox.askyesno("Xuất thành công", f"Đã xuất file Excel tại:\n{path}\n\nBạn có muốn mở file ngay không?"):
            try:
                os.startfile(path)
            except OSError:
                messagebox.showinfo(
                    "Chưa có ứng dụng mở Excel",
                    f"Máy chưa có phần mềm mở file .xlsx.\n\nFile đã được lưu tại:\n{path}\n\n"
                    "Bạn có thể tải file này lên Google Sheets trên web để xem.",
                )

    # =========================================================================
    # TAB 4 ACTIONS (ROSTER)
    # =========================================================================
    def save_roster_from_form(self):
        new_roster = []
        old_roster = self.data.get("roster", store.empty_roster())
        for i, row_vars in enumerate(self.roster_entries):
            new_roster.append({
                "id": f"T{i + 1}",
                "team_name": row_vars[0].get().strip(),
                "players": [row_vars[1].get().strip(), row_vars[2].get().strip(), row_vars[3].get().strip()],
                "sub": row_vars[4].get().strip(),
                "tag": old_roster[i].get("tag", "") if i < len(old_roster) else "",
            })
        self.data["roster"] = new_roster
        self._persist()
        self.refresh_summary()
        gid = self.var_game_id.get().strip()
        if gid:
            self._preview_game(gid)
        self._set_status("Đã lưu Roster (Tab 4).")
        messagebox.showinfo("Hoàn tất", "Đã lưu danh sách đội (Roster) vào ứng dụng!")

    def scan_subs_from_history(self):
        added = store.scan_all_history_for_subs(self.data)
        self._persist()
        self.load_roster_into_form()
        self.refresh_summary()
        if added:
            detail = "\n".join(f"• {t} → {p}" for t, p in added)
            self._set_status(f"Đã thêm {len(added)} tên dự bị mới từ lịch sử ván.")
            messagebox.showinfo("Đã phát hiện dự bị mới", f"Đã tự động thêm vào ô Dự bị:\n{detail}")
        else:
            messagebox.showinfo("Không có tên lạ", "Tất cả tuyển thủ trong lịch sử ván đều đã có trong Roster.")

    def clear_roster_form(self):
        if not messagebox.askyesno("Xác nhận", "Xóa trắng toàn bộ ô Roster trên màn hình?\n(Chưa lưu cho đến khi bấm Lưu Roster.)"):
            return
        for row_vars in self.roster_entries:
            for var in row_vars:
                var.set("")

    # =========================================================================
    # RESET
    # =========================================================================
    def reset_tournament(self):
        if not messagebox.askyesno(
            "Xác nhận reset giải đấu",
            "Xóa toàn bộ ván đấu, Roster và điểm phạt để bắt đầu giải mới?\n"
            "(Dữ liệu cũ sẽ tự động sao lưu vào system/backups/.)",
        ):
            return
        self.data, backup_path = store.reset_store(self.store_path)
        self.refresh_all(auto_select_recent=True)
        msg = f"Đã reset giải đấu. Bản cũ sao lưu tại: {os.path.basename(backup_path)}" if backup_path else "Đã reset giải đấu."
        self._set_status(msg)
        messagebox.showinfo("Hoàn tất", msg)


def main():
    try:
        app = TournamentApp()
        app.mainloop()
    except Exception as exc:
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Lỗi khởi động", f"Không thể mở ứng dụng:\n{exc}")
            root.destroy()
        except Exception:
            pass
        raise


if __name__ == "__main__":
    main()
