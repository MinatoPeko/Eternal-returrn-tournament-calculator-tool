import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

import store
from add_recent_matches_sheet import build_recent_matches_sheet
from create_analytics_sheet import build_advanced_analytics_sheet


def export_store_to_excel(data, excel_path):
    """Xuất toàn bộ dữ liệu từ store (system/tournament.json) ra file Excel đầy đủ 6 sheet."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    silver_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    bronze_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    pen_fill = PatternFill(start_color="FDECEA", end_color="FDECEA", fill_type="solid")

    font_title = Font(name="Segoe UI", size=15, bold=True, color="1F4E78")
    font_header = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    font_bold = Font(name="Segoe UI", size=11, bold=True)
    font_regular = Font(name="Segoe UI", size=11)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    rules = data.get("rules", store.DEFAULT_RULES)

    # 1. RULES
    ws_rules = wb.create_sheet(title="Rules")
    ws_rules["A1"] = "BẢNG QUY ĐỔI ĐIỂM GIẢI ĐẤU"
    ws_rules["A1"].font = font_title
    for col, label in ((1, "Thứ hạng"), (2, "Điểm Hạng"), (4, "Giai đoạn Kill"), (5, "Hệ số Điểm Kill")):
        c = ws_rules.cell(3, col, label)
        c.fill = header_fill
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")

    pp = rules.get("placement_points", store.DEFAULT_RULES["placement_points"])
    for idx in range(1, 9):
        row = idx + 3
        c_rk = ws_rules.cell(row, 1, idx)
        c_pt = ws_rules.cell(row, 2, float(pp.get(str(idx), 0)))
        c_rk.alignment = Alignment(horizontal="center")
        c_pt.alignment = Alignment(horizontal="center")
        c_rk.font = font_regular
        c_pt.font = font_bold
        c_rk.border = thin_border
        c_pt.border = thin_border

    for row, label, val in (
        (4, "Kill Day 1", float(rules.get("kill_day1_multiplier", 0.5))),
        (5, "Kill Day 2+", float(rules.get("kill_day2_multiplier", 1.0))),
    ):
        c_l = ws_rules.cell(row, 4, label)
        c_v = ws_rules.cell(row, 5, val)
        c_l.font = font_regular
        c_v.font = font_bold
        c_v.alignment = Alignment(horizontal="center")
        c_l.border = thin_border
        c_v.border = thin_border

    for col_l, w in (("A", 14), ("B", 14), ("C", 5), ("D", 18), ("E", 18)):
        ws_rules.column_dimensions[col_l].width = w

    # 2. ROSTER
    ws_roster = wb.create_sheet(title="Roster")
    ws_roster["A1"] = "DANH SÁCH 8 ĐỘI THI ĐẤU & TUYỂN THỦ"
    ws_roster["A1"].font = font_title
    headers_roster = ["Team ID", "Tên Đội", "Tuyển thủ 1 (IGN)", "Tuyển thủ 2 (IGN)", "Tuyển thủ 3 (IGN)", "Dự bị (IGN)"]
    for col_idx, h in enumerate(headers_roster, start=1):
        c = ws_roster.cell(3, col_idx, h)
        c.fill = header_fill
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, entry in enumerate(data.get("roster", [])[:8], start=1):
        row = idx + 3
        players = entry.get("players", ["", "", ""])
        vals = [
            entry.get("id") or f"T{idx}",
            entry.get("team_name") or "",
            players[0] if len(players) > 0 else "",
            players[1] if len(players) > 1 else "",
            players[2] if len(players) > 2 else "",
            entry.get("sub") or "",
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws_roster.cell(row, col_idx, val or None)
            c.font = font_bold if col_idx == 2 else font_regular
            c.border = thin_border
            if col_idx == 1:
                c.alignment = Alignment(horizontal="center")

    for col_l, w in (("A", 11), ("B", 22), ("C", 20), ("D", 20), ("E", 20), ("F", 24)):
        ws_roster.column_dimensions[col_l].width = w

    # 3. LEADERBOARD (có cột Penalty + chi tiết lý do phạt)
    ws_board = wb.create_sheet(title="Leaderboard")
    ws_board["A1"] = "BẢNG TỔNG KẾT GIẢI ĐẤU (LEADERBOARD)"
    ws_board["A1"].font = font_title

    ranked, committed_count = store.compute_standings(data, only_committed=True)
    ws_board["A2"] = f"Số ván đã chốt cộng điểm: {committed_count} | Tie-breaker: Total Score → Tổng Kill → Số Top 1 → Hạng cao nhất."
    ws_board["A2"].font = Font(name="Segoe UI", size=9, italic=True, color="595959")

    headers_lb = ["Hạng", "Tên Đội", "Kill Score", "Penalty", "Total Score", "Điểm Hạng", "Tổng Kill", "Số Top 1"]
    for col_idx, h in enumerate(headers_lb, start=1):
        c = ws_board.cell(3, col_idx, h)
        c.fill = header_fill
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")

    for i, (tname, s) in enumerate(ranked, start=1):
        row = i + 3
        vals = [
            i,
            tname,
            s["kill_pts"],
            s["penalty"],
            f"=C{row}+D{row}+F{row}",
            s["rank_pts"],
            s["kills"],
            s["wins"],
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws_board.cell(row, col_idx, val)
            c.border = thin_border
            c.alignment = Alignment(horizontal="left" if col_idx == 2 else "center")
            if col_idx == 5:
                c.font = Font(name="Segoe UI", size=12, bold=True, color="1F4E78")
            elif col_idx in (1, 2):
                c.font = font_bold
            elif col_idx == 4 and s["penalty"] < 0:
                c.font = Font(name="Segoe UI", size=11, bold=True, color="B00020")
                c.fill = pen_fill
            else:
                c.font = font_regular
        if i == 1:
            ws_board.cell(row, 1).fill = gold_fill
        elif i == 2:
            ws_board.cell(row, 1).fill = silver_fill
        elif i == 3:
            ws_board.cell(row, 1).fill = bronze_fill

    # Chi tiết các dòng Penalty (nếu có)
    penalties = data.get("penalties", [])
    if penalties:
        pr = max(len(ranked), 8) + 6
        ws_board.cell(pr, 1, "CHI TIẾT ĐIỂM PHẠT (PENALTY)").font = Font(name="Segoe UI", size=12, bold=True, color="B00020")
        pr += 1
        for col_idx, h in enumerate(["STT", "Tên Đội", "Điểm phạt", "Lý do", "Thời gian"], start=1):
            c = ws_board.cell(pr, col_idx, h)
            c.fill = PatternFill(start_color="B00020", end_color="B00020", fill_type="solid")
            c.font = font_header
            c.alignment = Alignment(horizontal="center")
            c.border = thin_border
        pr += 1
        for idx, p in enumerate(penalties, start=1):
            for col_idx, val in enumerate([idx, p.get("team", ""), float(p.get("points") or 0), p.get("reason", ""), p.get("created_at", "")], start=1):
                c = ws_board.cell(pr, col_idx, val)
                c.border = thin_border
                c.font = font_regular
                c.alignment = Alignment(horizontal="left" if col_idx in (2, 4) else "center")
            pr += 1

    for col_l, w in (("A", 9), ("B", 22), ("C", 13), ("D", 12), ("E", 14), ("F", 13), ("G", 12), ("H", 11)):
        ws_board.column_dimensions[col_l].width = w

    # 4. MATCHES (chỉ các ván Đã cộng)
    ws_matches = wb.create_sheet(title="Matches")
    ws_matches["A1"] = "CHI TIẾT KẾT QUẢ CÁC VÁN ĐÃ CHỐT"
    ws_matches["A1"].font = font_title
    headers_matches = [
        "Ván (Round)", "Mã Trận (Game ID)", "Tên Đội", "Hạng Ván",
        "Điểm Hạng", "Tổng Kill", "Kill Day 1", "Kill Day 2+",
        "Điểm Kill", "Tổng Điểm Ván", "Tổng Damage", "Thành viên thi đấu",
    ]
    for col_idx, h in enumerate(headers_matches, start=1):
        c = ws_matches.cell(3, col_idx, h)
        c.fill = header_fill
        c.font = font_header
        c.alignment = Alignment(horizontal="center", vertical="center")

    curr_row = 4
    for match in data.get("matches", []):
        if match.get("status") != "committed":
            continue
        rlabel = f"Ván {match.get('round_num', '')}"
        gid = str(match.get("game_id", ""))
        for sq in match.get("squads", []):
            ws_matches.cell(curr_row, 1, rlabel).alignment = Alignment(horizontal="center")
            ws_matches.cell(curr_row, 2, gid).alignment = Alignment(horizontal="center")
            ws_matches.cell(curr_row, 3, sq.get("team_name", "")).font = font_bold
            ws_matches.cell(curr_row, 4, int(sq.get("game_rank") or 8)).alignment = Alignment(horizontal="center")
            ws_matches.cell(curr_row, 5, f"=VLOOKUP(D{curr_row}, Rules!$A$4:$B$11, 2, FALSE)").alignment = Alignment(horizontal="center")
            ws_matches.cell(curr_row, 6, int(sq.get("team_kills") or 0)).alignment = Alignment(horizontal="center")
            ws_matches.cell(curr_row, 7, int(sq.get("day1_kills") or 0)).alignment = Alignment(horizontal="center")
            ws_matches.cell(curr_row, 8, f"=F{curr_row}-G{curr_row}").alignment = Alignment(horizontal="center")
            ws_matches.cell(curr_row, 9, f"=G{curr_row}*Rules!$E$4 + H{curr_row}*Rules!$E$5").alignment = Alignment(horizontal="center")
            c_tot = ws_matches.cell(curr_row, 10, f"=E{curr_row}+I{curr_row}")
            c_tot.alignment = Alignment(horizontal="center")
            c_tot.font = font_bold
            ws_matches.cell(curr_row, 11, int(sq.get("total_damage") or 0)).number_format = "#,##0"
            ws_matches.cell(curr_row, 12, ", ".join(sq.get("players", [])))
            for col_idx in range(1, 13):
                c = ws_matches.cell(curr_row, col_idx)
                c.border = thin_border
                if col_idx not in (3, 10):
                    c.font = font_regular
            curr_row += 1

    for col_l, w in (("A", 13), ("B", 16), ("C", 22), ("D", 11), ("E", 13), ("F", 11), ("G", 12), ("H", 13), ("I", 12), ("J", 15), ("K", 14), ("L", 36)):
        ws_matches.column_dimensions[col_l].width = w

    os.makedirs(os.path.dirname(os.path.abspath(excel_path)), exist_ok=True)
    wb.save(excel_path)
    wb.close()

    # 5 & 6. Tái sử dụng 2 sheet lịch sử & phân tích gốc CSV (dựa trên sheet Matches vừa xuất)
    build_recent_matches_sheet(excel_path)
    build_advanced_analytics_sheet(excel_path)
    return excel_path
