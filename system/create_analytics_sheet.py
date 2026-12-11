import openpyxl
import csv
import os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def build_advanced_analytics_sheet(excel_path=None, 
                                   csv_path=r"D:\SteamLibrary\steamapps\common\Eternal Return\GameResult_.csv"):
    if excel_path is None:
        excel_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tournament_results.xlsx")
    wb = openpyxl.load_workbook(excel_path)
    sheet_title = "Match_Analytics"
    
    if sheet_title in wb.sheetnames:
        wb.remove(wb[sheet_title])
        
    ws = wb.create_sheet(title=sheet_title)
    ws.views.sheetView[0].showGridLines = True

    # Styling Palette
    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    dark_header = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    sub_header = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
    gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    silver_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    bronze_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    font_title = Font(name="Segoe UI", size=15, bold=True, color="1F4E78")
    font_header = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Segoe UI", size=10, bold=True)
    font_regular = Font(name="Segoe UI", size=10)

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    # Read authentic data from GameResult_.csv
    rows = []
    game_id = "N/A"
    if os.path.exists(csv_path):
        with open(csv_path, mode='r', encoding='utf-8-sig', errors='replace') as f:
            reader = csv.DictReader(f)
            rows = [{k.strip(): (v.strip() if v else "") for k, v in raw.items() if k} for raw in reader]
            if rows:
                game_id = rows[0].get('gameId', 'N/A')

    # Title & Match Header
    ws["A1"] = "BẢNG DỮ LIỆU ĐẦY ĐỦ TRẬN ĐẤU CUSTOM (100% THÔNG SỐ GỐC TỪ GAME)"
    ws["A1"].font = font_title

    ws["A3"] = f"Mã Trận Đấu (Game ID): {game_id} | Chế độ: Custom Tournament Squad | File nguồn: GameResult_.csv"
    ws["A3"].font = Font(name="Segoe UI", size=11, bold=True, color="595959")

    # 100% Exact Fields from GameResult_.csv (22 columns, arranged logically)
    headers = [
        "Hạng (Rank)",                      # 1: rank
        "Tên Đội (Team)",                   # 2: teamName
        "Tuyển Thủ (Nickname)",             # 3: nickname
        "Tướng (Character)",                # 4: character
        "Vũ Khí (Weapon)",                  # 5: weapon
        "Cấp (Level)",                      # 6: level
        "Thông Thạo Cao Nhất",              # 7: best weapon mastery
        "Cấp Thông Thạo",                   # 8: best weapon mastery level
        "Kills Cá Nhân",                    # 9: kill
        "Hỗ Trợ (Assist)",                  # 10: assist
        "Team Kills (TK)",                  # 11: team kill
        "Field Kills (Mạng trên sân)",      # 12: total field kill
        "Elimination (Tiêu diệt hoàn toàn)",# 13: elimination
        "Đánh Gục Đầu Game (Downs Early)",  # 14: down can not eliminate
        "Gục Lặp Lại Đầu Game",             # 15: repeat down can not eliminate
        "Đánh Gục Cuối Game (Downs Late)",   # 16: down can eliminate
        "Gục Lặp Lại Cuối Game",            # 17: repeat down can eliminate
        "Quái Rừng (Hunting)",              # 18: hunting
        "Bị Hạ Bởi (Killer)",               # 19: killer
        "Điểm Thứ Hạng (Rank Score)",       # 20: tournament rank score
        "Điểm Kill (Kill Score)",           # 21: tournament kill score
        "TỔNG ĐIỂM (Total Score)"           # 22: tournament total score
    ]

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=5, column=col_idx, value=h)
        cell.fill = navy_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border
    ws.row_dimensions[5].height = 32

    curr_row = 6
    if rows:
        # Sort by rank ascending (1 to 8)
        sorted_rows = sorted(rows, key=lambda r: (int(r.get('rank', 99)), r.get('teamName', '')))

        for r in sorted_rows:
            rank = int(r.get('rank', 99))
            team_name = r.get('teamName', '')
            ign = r.get('nickname', '')
            char_name = r.get('character', '')
            weapon = r.get('weapon', '-') or '-'
            level = int(r.get('level') or 0)
            mastery_name = r.get('best weapon mastery', '') or '-'
            mastery_lv = int(r.get('best weapon mastery level') or 0)
            pk = int(r.get('kill') or 0)
            ast = int(r.get('assist') or 0)
            tk = int(r.get('team kill') or 0)
            field_k = int(r.get('total field kill') or 0)
            elim = int(r.get('elimination') or 0)
            down_early = int(r.get('down can not eliminate') or 0)
            rep_down_early = int(r.get('repeat down can not eliminate') or 0)
            down_late = int(r.get('down can eliminate') or 0)
            rep_down_late = int(r.get('repeat down can eliminate') or 0)
            hunting = int(r.get('hunting') or 0)
            killer = r.get('killer', '') or '-'
            r_pts = float(r.get('tournament rank score') or 0)
            k_pts = float(r.get('tournament kill score') or 0)
            tot_pts = float(r.get('tournament total score') or 0)

            ws.cell(row=curr_row, column=1, value=rank).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=2, value=team_name).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=3, value=ign).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=4, value=char_name).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=5, value=weapon).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=6, value=level).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=7, value=mastery_name).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=8, value=mastery_lv).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=9, value=pk).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=10, value=ast).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=11, value=tk).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=12, value=field_k).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=13, value=elim).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=14, value=down_early).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=15, value=rep_down_early).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=16, value=down_late).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=17, value=rep_down_late).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=18, value=hunting).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=19, value=killer).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=20, value=r_pts).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=21, value=k_pts).alignment = Alignment(horizontal="center")
            
            c_tot = ws.cell(row=curr_row, column=22, value=tot_pts)
            c_tot.alignment = Alignment(horizontal="center")
            c_tot.font = Font(name="Segoe UI", size=11, bold=True, color="1F4E78")

            # Rank colors
            if rank == 1:
                ws.cell(row=curr_row, column=1).fill = gold_fill
                ws.cell(row=curr_row, column=2).fill = gold_fill
            elif rank == 2:
                ws.cell(row=curr_row, column=1).fill = silver_fill
                ws.cell(row=curr_row, column=2).fill = silver_fill
            elif rank == 3:
                ws.cell(row=curr_row, column=1).fill = bronze_fill
                ws.cell(row=curr_row, column=2).fill = bronze_fill

            for c in range(1, 23):
                cell = ws.cell(row=curr_row, column=c)
                cell.border = thin_border
                if c != 22 and not cell.font:
                    cell.font = font_regular

            curr_row += 1

    # Column width auto-adjustment
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if not val_str.startswith('='):
                max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 11)

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["G"].width = 20
    ws.column_dimensions["L"].width = 16
    ws.column_dimensions["M"].width = 16
    ws.column_dimensions["N"].width = 16
    ws.column_dimensions["P"].width = 16
    ws.column_dimensions["S"].width = 18
    ws.column_dimensions["V"].width = 16

    wb.save(excel_path)
    wb.close()
    print(f"[✓] Đã tạo thành công sheet '{sheet_title}' với 100% dữ liệu gốc chuẩn xác!")

if __name__ == "__main__":
    build_advanced_analytics_sheet()
