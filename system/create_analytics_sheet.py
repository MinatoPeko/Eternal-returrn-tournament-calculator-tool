import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from add_recent_matches_sheet import _collect_match_csvs

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))


def build_advanced_analytics_sheet(excel_path=None, csv_path=None):
    if excel_path is None:
        excel_path = os.path.join(os.path.dirname(SCRIPT_DIR), "tournament_results.xlsx")
    wb = openpyxl.load_workbook(excel_path)
    sheet_title = "Match_Analytics"

    if sheet_title in wb.sheetnames:
        wb.remove(wb[sheet_title])

    ws = wb.create_sheet(title=sheet_title)
    ws.views.sheetView[0].showGridLines = True

    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    silver_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    bronze_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    font_title = Font(name="Segoe UI", size=15, bold=True, color="1F4E78")
    font_header = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    font_regular = Font(name="Segoe UI", size=10)
    font_total = Font(name="Segoe UI", size=11, bold=True, color="1F4E78")

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    # Giữ toàn bộ lịch sử tất cả các trận đã nhập trong sheet Matches
    matches = _collect_match_csvs(wb, fallback_csv=csv_path, limit=None)

    ws["A1"] = "BẢNG DỮ LIỆU ĐẦY ĐỦ CÁC TRẬN ĐẤU CUSTOM (100% THÔNG SỐ GỐC TỪ GAME)"
    ws["A1"].font = font_title

    ws["A3"] = f"Tổng số trận đã lưu: {len(matches)} trận | Chế độ: Custom Tournament Squad | Nguồn: system/matches/Game_*.csv"
    ws["A3"].font = Font(name="Segoe UI", size=11, bold=True, color="595959")

    # 24 cột = Ván + Game ID + 22 trường gốc từ GameResult_.csv (hỗ trợ AutoFilter)
    headers = [
        "Ván (Round)",                       # 1
        "Mã Trận (Game ID)",                 # 2
        "Hạng (Rank)",                       # 3
        "Tên Đội (Team)",                    # 4
        "Tuyển Thủ (Nickname)",              # 5
        "Tướng (Character)",                 # 6
        "Vũ Khí (Weapon)",                   # 7
        "Cấp (Level)",                       # 8
        "Thông Thạo Cao Nhất",               # 9
        "Cấp Thông Thạo",                    # 10
        "Kills Cá Nhân",                     # 11
        "Hỗ Trợ (Assist)",                   # 12
        "Team Kills (TK)",                   # 13
        "Field Kills (Mạng trên sân)",       # 14
        "Elimination (Tiêu diệt hoàn toàn)", # 15
        "Đánh Gục Đầu Game (Downs Early)",   # 16
        "Gục Lặp Lại Đầu Game",              # 17
        "Đánh Gục Cuối Game (Downs Late)",   # 18
        "Gục Lặp Lại Cuối Game",             # 19
        "Quái Rừng (Hunting)",               # 20
        "Bị Hạ Bởi (Killer)",                # 21
        "Điểm Thứ Hạng (Rank Score)",        # 22
        "Điểm Kill (Kill Score)",            # 23
        "TỔNG ĐIỂM (Total Score)",           # 24
    ]

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=5, column=col_idx, value=h)
        cell.fill = navy_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[5].height = 34

    curr_row = 6
    for rlabel, gid, rows in matches:
        sorted_rows = sorted(rows, key=lambda r: (int(r.get("rank", 99)), r.get("teamName", "")))
        for r in sorted_rows:
            rank = int(r.get("rank", 99))
            vals = [
                rlabel,
                gid,
                rank,
                r.get("teamName", ""),
                r.get("nickname", ""),
                r.get("character", ""),
                r.get("weapon", "-") or "-",
                int(r.get("level") or 0),
                r.get("best weapon mastery", "") or "-",
                int(r.get("best weapon mastery level") or 0),
                int(r.get("kill") or 0),
                int(r.get("assist") or 0),
                int(r.get("team kill") or 0),
                int(r.get("total field kill") or 0),
                int(r.get("elimination") or 0),
                int(r.get("down can not eliminate") or 0),
                int(r.get("repeat down can not eliminate") or 0),
                int(r.get("down can eliminate") or 0),
                int(r.get("repeat down can eliminate") or 0),
                int(r.get("hunting") or 0),
                r.get("killer", "") or "-",
                float(r.get("tournament rank score") or 0),
                float(r.get("tournament kill score") or 0),
                float(r.get("tournament total score") or 0),
            ]
            for c, val in enumerate(vals, start=1):
                cell = ws.cell(row=curr_row, column=c, value=val)
                cell.alignment = Alignment(horizontal="center")
                cell.border = thin_border
                cell.font = font_total if c == 24 else font_regular

            if rank == 1:
                ws.cell(row=curr_row, column=3).fill = gold_fill
                ws.cell(row=curr_row, column=4).fill = gold_fill
            elif rank == 2:
                ws.cell(row=curr_row, column=3).fill = silver_fill
                ws.cell(row=curr_row, column=4).fill = silver_fill
            elif rank == 3:
                ws.cell(row=curr_row, column=3).fill = bronze_fill
                ws.cell(row=curr_row, column=4).fill = bronze_fill

            curr_row += 1

    if curr_row > 6:
        ws.auto_filter.ref = f"A5:X{curr_row - 1}"
    ws.freeze_panes = "A6"

    for col_idx in range(1, 25):
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = 14

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 15
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 16
    ws.column_dimensions["I"].width = 20
    ws.column_dimensions["U"].width = 18
    ws.column_dimensions["X"].width = 16

    wb.save(excel_path)
    wb.close()
    print(f"[✓] Đã cập nhật sheet '{sheet_title}' ({len(matches)} trận, {curr_row - 6} dòng)!")


if __name__ == "__main__":
    build_advanced_analytics_sheet()
