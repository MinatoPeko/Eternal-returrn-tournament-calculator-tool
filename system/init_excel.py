import os
import shutil
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(SCRIPT_DIR)
DEFAULT_EXCEL_PATH = os.path.join(ROOT_DIR, "tournament_results.xlsx")
BACKUPS_DIR = os.path.join(SCRIPT_DIR, "backups")

def create_tournament_excel(file_path=DEFAULT_EXCEL_PATH):
    if os.path.exists(file_path):
        os.makedirs(BACKUPS_DIR, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = os.path.join(BACKUPS_DIR, f"backup_{ts}.xlsx")
        try:
            shutil.copy2(file_path, backup_path)
            print(f"[i] Đã sao lưu file cũ vào: {backup_path}")
        except Exception:
            pass

    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # Remove default sheet

    # Colors & Styles
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    silver_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    bronze_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    font_header = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    font_bold = Font(name="Segoe UI", size=11, bold=True)
    font_regular = Font(name="Segoe UI", size=11)
    font_title = Font(name="Segoe UI", size=16, bold=True, color="1F4E78")

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    # ==========================================
    # 1. SHEET: Rules (Quy tắc tính điểm)
    # ==========================================
    ws_rules = wb.create_sheet(title="Rules")
    ws_rules.views.sheetView[0].showGridLines = True

    ws_rules["A1"] = "BẢNG QUY ĐỔI ĐIỂM GIẢI ĐẤU (ER MASTERS KOREA)"
    ws_rules["A1"].font = font_title
    
    # Placement rules table
    ws_rules["A3"] = "Thứ hạng"
    ws_rules["B3"] = "Điểm Hạng"
    ws_rules["A3"].fill = header_fill
    ws_rules["B3"].fill = header_fill
    ws_rules["A3"].font = font_header
    ws_rules["B3"].font = font_header

    placement_points = [
        (1, 10),
        (2, 7),
        (3, 5),
        (4, 4),
        (5, 3),
        (6, 2),
        (7, 1),
        (8, 0),
    ]

    for idx, (rank, pts) in enumerate(placement_points, start=4):
        ws_rules[f"A{idx}"] = rank
        ws_rules[f"B{idx}"] = pts
        ws_rules[f"A{idx}"].alignment = Alignment(horizontal="center")
        ws_rules[f"B{idx}"].alignment = Alignment(horizontal="center")
        ws_rules[f"A{idx}"].font = font_regular
        ws_rules[f"B{idx}"].font = font_bold
        ws_rules[f"A{idx}"].border = thin_border
        ws_rules[f"B{idx}"].border = thin_border

    # Kill rules table
    ws_rules["D3"] = "Giai đoạn Kill"
    ws_rules["E3"] = "Hệ số Điểm Kill"
    ws_rules["D3"].fill = header_fill
    ws_rules["E3"].fill = header_fill
    ws_rules["D3"].font = font_header
    ws_rules["E3"].font = font_header

    kill_points = [
        ("Kill Day 1", 0.5),
        ("Kill Day 2+", 1.0)
    ]
    for idx, (k_type, pts) in enumerate(kill_points, start=4):
        ws_rules[f"D{idx}"] = k_type
        ws_rules[f"E{idx}"] = pts
        ws_rules[f"D{idx}"].font = font_regular
        ws_rules[f"E{idx}"].font = font_bold
        ws_rules[f"D{idx}"].border = thin_border
        ws_rules[f"E{idx}"].border = thin_border
        ws_rules[f"E{idx}"].alignment = Alignment(horizontal="center")

    # ==========================================
    # 2. SHEET: Roster (Danh sách 8 đội)
    # ==========================================
    ws_roster = wb.create_sheet(title="Roster")
    ws_roster.views.sheetView[0].showGridLines = True

    ws_roster["A1"] = "DANH SÁCH 8 ĐỘI THI ĐẤU & TUYỂN THỦ"
    ws_roster["A1"].font = font_title

    headers_roster = [
        "Team ID", "Tên Đội (Team Name)",
        "Tuyển thủ 1 (IGN)", "Tuyển thủ 2 (IGN)", "Tuyển thủ 3 (IGN)",
        "Thành viên dự bị (IGN)"
    ]
    for col_idx, h in enumerate(headers_roster, start=1):
        cell = ws_roster.cell(row=3, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for i in range(1, 9):
        row_idx = i + 3
        c_id = ws_roster.cell(row=row_idx, column=1, value=f"T{i}")
        c_id.font = font_regular
        c_id.border = thin_border
        c_id.alignment = Alignment(horizontal="center")
        for col_idx in range(2, 7):
            cell = ws_roster.cell(row=row_idx, column=col_idx, value=None)
            cell.font = font_regular
            cell.border = thin_border

    # ==========================================
    # 3. SHEET: Leaderboard (Bảng tổng sắp)
    # ==========================================
    ws_board = wb.create_sheet(title="Leaderboard")
    ws_board.views.sheetView[0].showGridLines = True

    ws_board["A1"] = "BẢNG XẾP HẠNG TỔNG (LEADERBOARD)"
    ws_board["A1"].font = font_title

    headers_lb = [
        "Hạng", "Tên Đội",
        "Điểm Hạng", "Điểm Kill", "TỔNG ĐIỂM",
        "Tổng Kill", "Tổng Damage"
    ]

    for col_idx, h in enumerate(headers_lb, start=1):
        cell = ws_board.cell(row=3, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for i in range(1, 9):
        row = i + 3
        # Rank label
        c1 = ws_board.cell(row=row, column=1, value=i)
        c1.alignment = Alignment(horizontal="center")
        c1.font = font_bold
        c1.border = thin_border
        if i == 1:
            c1.fill = gold_fill
        elif i == 2:
            c1.fill = silver_fill
        elif i == 3:
            c1.fill = bronze_fill

        # Team name reference from Roster
        c2 = ws_board.cell(row=row, column=2, value=f'=IF(Roster!B{i+3}="", "", Roster!B{i+3})')
        c2.font = font_bold
        c2.border = thin_border

        # Total Placement Points: sum column E in Matches
        c3 = ws_board.cell(row=row, column=3, value=f'=IF(B{row}="", 0, SUMIF(Matches!C:C, B{row}, Matches!E:E))')
        c3.alignment = Alignment(horizontal="center")
        c3.font = font_regular
        c3.border = thin_border

        # Total Kill Points: sum column I in Matches
        c4 = ws_board.cell(row=row, column=4, value=f'=IF(B{row}="", 0, SUMIF(Matches!C:C, B{row}, Matches!I:I))')
        c4.alignment = Alignment(horizontal="center")
        c4.font = font_regular
        c4.border = thin_border

        # Total Points: Placement + Kill
        c5 = ws_board.cell(row=row, column=5, value=f'=C{row}+D{row}')
        c5.alignment = Alignment(horizontal="center")
        c5.font = Font(name="Segoe UI", size=12, bold=True, color="1F4E78")
        c5.border = thin_border

        # Total Kills: sum column F in Matches
        c6 = ws_board.cell(row=row, column=6, value=f'=IF(B{row}="", 0, SUMIF(Matches!C:C, B{row}, Matches!F:F))')
        c6.alignment = Alignment(horizontal="center")
        c6.font = font_regular
        c6.border = thin_border

        # Total Damage: sum column K in Matches
        c7 = ws_board.cell(row=row, column=7, value=f'=IF(B{row}="", 0, SUMIF(Matches!C:C, B{row}, Matches!K:K))')
        c7.alignment = Alignment(horizontal="right")
        c7.font = font_regular
        c7.number_format = '#,##0'
        c7.border = thin_border

    # ==========================================
    # 4. SHEET: Matches (Chi tiết các ván đấu)
    # ==========================================
    ws_matches = wb.create_sheet(title="Matches")
    ws_matches.views.sheetView[0].showGridLines = True

    ws_matches["A1"] = "CHI TIẾT KẾT QUẢ TỪNG VÁN ĐẤU"
    ws_matches["A1"].font = font_title

    headers_matches = [
        "Ván (Round)", "Mã Trận (Game ID)", "Tên Đội", "Hạng Ván", 
        "Điểm Hạng", "Tổng Kill", "Kill Day 1", "Kill Day 2+", 
        "Điểm Kill", "Tổng Điểm Ván", "Tổng Damage", "Thành viên thi đấu"
    ]

    for col_idx, h in enumerate(headers_matches, start=1):
        cell = ws_matches.cell(row=3, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Column dimensions
    ws_rules.column_dimensions["A"].width = 15
    ws_rules.column_dimensions["B"].width = 15
    ws_rules.column_dimensions["C"].width = 5
    ws_rules.column_dimensions["D"].width = 18
    ws_rules.column_dimensions["E"].width = 18

    ws_roster.column_dimensions["A"].width = 12
    ws_roster.column_dimensions["B"].width = 22
    ws_roster.column_dimensions["C"].width = 20
    ws_roster.column_dimensions["D"].width = 20
    ws_roster.column_dimensions["E"].width = 20
    ws_roster.column_dimensions["F"].width = 22

    ws_board.column_dimensions["A"].width = 10
    ws_board.column_dimensions["B"].width = 22
    ws_board.column_dimensions["C"].width = 15
    ws_board.column_dimensions["D"].width = 15
    ws_board.column_dimensions["E"].width = 16
    ws_board.column_dimensions["F"].width = 15
    ws_board.column_dimensions["G"].width = 18

    ws_matches.column_dimensions["A"].width = 14
    ws_matches.column_dimensions["B"].width = 18
    ws_matches.column_dimensions["C"].width = 22
    ws_matches.column_dimensions["D"].width = 12
    ws_matches.column_dimensions["E"].width = 14
    ws_matches.column_dimensions["F"].width = 12
    ws_matches.column_dimensions["G"].width = 13
    ws_matches.column_dimensions["H"].width = 14
    ws_matches.column_dimensions["I"].width = 13
    ws_matches.column_dimensions["J"].width = 16
    ws_matches.column_dimensions["K"].width = 16
    ws_matches.column_dimensions["L"].width = 36

    wb.save(file_path)
    wb.close()
    print(f"Template {file_path} successfully initialized!")

if __name__ == "__main__":
    create_tournament_excel()
