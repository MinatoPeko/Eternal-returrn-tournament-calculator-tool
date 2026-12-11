import openpyxl
import csv
import os
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def build_recent_matches_sheet(excel_path=None, sample_csv=r"D:\SteamLibrary\steamapps\common\Eternal Return\GameResult_.csv"):
    if excel_path is None:
        excel_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "tournament_results.xlsx")
    wb = openpyxl.load_workbook(excel_path)
    
    # Remove existing sheet if re-running
    if "Recent_10_Matches" in wb.sheetnames:
        wb.remove(wb["Recent_10_Matches"])
        
    ws = wb.create_sheet(title="Recent_10_Matches")
    ws.views.sheetView[0].showGridLines = True

    # Styles
    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    dark_blue_fill = PatternFill(start_color="203764", end_color="203764", fill_type="solid")
    accent_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    zebra_fill = PatternFill(start_color="F9FBFD", end_color="F9FBFD", fill_type="solid")

    font_title = Font(name="Segoe UI", size=16, bold=True, color="1F4E78")
    font_section = Font(name="Segoe UI", size=13, bold=True, color="203764")
    font_header = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Segoe UI", size=10, bold=True)
    font_regular = Font(name="Segoe UI", size=10)

    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )

    # Title
    ws["A1"] = "BẢNG THEO DÕI 10 TRẬN CUSTOM GẦN NHẤT & CHI TIẾT ĐẦY ĐỦ THÔNG SỐ"
    ws["A1"].font = font_title

    # =========================================================================
    # PHẦN 1: TỔNG QUAN NHANH 10 TRẬN GẦN NHẤT (QUICK OVERVIEW TABLE)
    # =========================================================================
    ws["A3"] = "I. BẢNG TỔNG QUAN 10 TRẬN GẦN NHẤT (QUICK SCAN)"
    ws["A3"].font = font_section

    headers_overview = [
        "Trận #", "Mã Trận (Game ID)", "Đội Vô Địch (Top 1)", "Điểm Top 1 (TS)", 
        "Kill Top 1 (TK)", "Đội Á Quân (Top 2)", "Đội Top 3", "Tổng Kill Cả Trận", 
        "MVP Trận (Nhiều Kill Nhất)", "Trạng Thái"
    ]

    for col_idx, h in enumerate(headers_overview, start=1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.fill = navy_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin_border

    # Read data from sample CSV if available
    match_data = None
    if os.path.exists(sample_csv):
        with open(sample_csv, mode='r', encoding='utf-8-sig', errors='replace') as f:
            reader = csv.DictReader(f)
            rows = [{k.strip(): (v.strip() if v else "") for k, v in raw.items() if k} for raw in reader]
            if rows:
                match_data = rows

    # Fill Overview slots for 10 matches
    for i in range(1, 11):
        row = i + 4
        ws.cell(row=row, column=1, value=f"Trận {i}").alignment = Alignment(horizontal="center")
        ws.cell(row=row, column=1).font = font_bold
        ws.cell(row=row, column=1).border = thin_border

        if i == 1 and match_data:
            # Analyze match 1
            gid = match_data[0].get('gameId', '62514608')
            # Top 1 team
            top1_rows = [r for r in match_data if r.get('rank') == '1']
            top2_rows = [r for r in match_data if r.get('rank') == '2']
            top3_rows = [r for r in match_data if r.get('rank') == '3']
            
            top1_team = top1_rows[0].get('teamName', 'N/A') if top1_rows else 'N/A'
            top1_ts = top1_rows[0].get('tournament total score', '0') if top1_rows else '0'
            top1_tk = top1_rows[0].get('team kill', '0') if top1_rows else '0'

            top2_team = top2_rows[0].get('teamName', 'N/A') if top2_rows else 'N/A'
            top3_team = top3_rows[0].get('teamName', 'N/A') if top3_rows else 'N/A'

            tot_match_kills = sum(int(r.get('kill') or 0) for r in match_data)
            
            # Find MVP (most kills)
            mvp_row = max(match_data, key=lambda r: int(r.get('kill') or 0))
            mvp_str = f"{mvp_row.get('nickname')} ({mvp_row.get('character')}, {mvp_row.get('kill')} kills)"

            ws.cell(row=row, column=2, value=gid).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=3, value=top1_team).font = font_bold
            ws.cell(row=row, column=3).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=3).fill = gold_fill
            
            ws.cell(row=row, column=4, value=float(top1_ts)).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=4).font = font_bold
            
            ws.cell(row=row, column=5, value=int(top1_tk)).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=6, value=top2_team).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=7, value=top3_team).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=8, value=tot_match_kills).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=9, value=mvp_str).alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=10, value="Đã nạp vào giải").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=10).font = font_bold
        else:
            # Placeholder for upcoming matches 2-10
            ws.cell(row=row, column=2, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=3, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=4, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=5, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=6, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=7, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=8, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=9, value="--").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=10, value="Chờ đấu").alignment = Alignment(horizontal="center")

        for c in range(1, 11):
            ws.cell(row=row, column=c).border = thin_border
            if not ws.cell(row=row, column=c).font:
                ws.cell(row=row, column=c).font = font_regular

    # =========================================================================
    # PHẦN 2: CHI TIẾT TOÀN DIỆN CỦA TỪNG TRẬN ĐẤU (FULL DETAILED STATS)
    # =========================================================================
    curr_row = 17
    ws.cell(row=curr_row, column=1, value="II. CHI TIẾT ĐẦY ĐỦ TẤT CẢ THÔNG TIN CỦA CÁC TRẬN ĐẤU (FULL MATCH BREAKDOWN)").font = font_section
    curr_row += 2

    headers_detail = [
        "Hạng", "Tên Đội", "Tuyển thủ", "Nhân vật (Character)", "Cấp (Lv)",
        "Kills", "Assists", "Quái (Hunt)", "Vũ khí / Mastery", "Bị hạ bởi (Killer)",
        "Team Kills", "Elimination", "Điểm Hạng", "Điểm Kill", "TỔNG ĐIỂM"
    ]

    if match_data:
        gid = match_data[0].get('gameId', '62514608')
        
        # Banner for Match 1
        ws.cell(row=curr_row, column=1, value=f"★ TRẬN #1 | Mã Trận (Game ID): {gid} | Custom Squad (8 Đội - 24 Tuyển thủ)").font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
        for c in range(1, 16):
            ws.cell(row=curr_row, column=c).fill = dark_blue_fill
            ws.cell(row=curr_row, column=c).border = thin_border
        curr_row += 1

        # Header
        for c_idx, h in enumerate(headers_detail, start=1):
            c_cell = ws.cell(row=curr_row, column=c_idx, value=h)
            c_cell.fill = navy_fill
            c_cell.font = font_header
            c_cell.alignment = Alignment(horizontal="center", vertical="center")
            c_cell.border = thin_border
        curr_row += 1

        # Sort match_data by rank (int) then teamName
        sorted_rows = sorted(match_data, key=lambda r: (int(r.get('rank', 99)), r.get('teamName', '')))
        
        for r_idx, r in enumerate(sorted_rows):
            rank = int(r.get('rank', 99))
            team_name = r.get('teamName', '')
            ign = r.get('nickname', '')
            char_name = r.get('character', '')
            level = int(r.get('level') or 0)
            pk = int(r.get('kill') or 0)
            ast = int(r.get('assist') or 0)
            hunt = int(r.get('hunting') or 0)
            mastery = f"{r.get('best weapon mastery', '')} ({r.get('best weapon mastery level', '')})"
            killer = r.get('killer', '-') or '-'
            tk = int(r.get('team kill') or 0)
            elim = int(r.get('elimination') or 0)
            r_pts = float(r.get('tournament rank score') or 0)
            k_pts = float(r.get('tournament kill score') or 0)
            tot_pts = float(r.get('tournament total score') or 0)

            ws.cell(row=curr_row, column=1, value=rank).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=2, value=team_name).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=3, value=ign).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=4, value=char_name).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=5, value=level).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=6, value=pk).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=7, value=ast).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=8, value=hunt).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=9, value=mastery).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=10, value=killer).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=11, value=tk).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=12, value=elim).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=13, value=r_pts).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=14, value=k_pts).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=15, value=tot_pts).alignment = Alignment(horizontal="center")
            ws.cell(row=curr_row, column=15).font = font_bold

            # Highlight top 3 teams
            if rank == 1:
                ws.cell(row=curr_row, column=1).fill = gold_fill
                ws.cell(row=curr_row, column=2).fill = gold_fill
            elif rank == 2:
                ws.cell(row=curr_row, column=1).fill = PatternFill(start_color="F2F2F2", fill_type="solid")
                ws.cell(row=curr_row, column=2).fill = PatternFill(start_color="F2F2F2", fill_type="solid")
            elif rank == 3:
                ws.cell(row=curr_row, column=1).fill = PatternFill(start_color="FCE4D6", fill_type="solid")
                ws.cell(row=curr_row, column=2).fill = PatternFill(start_color="FCE4D6", fill_type="solid")

            for c in range(1, 16):
                cell = ws.cell(row=curr_row, column=c)
                cell.border = thin_border
                if c != 15 and not cell.font:
                    cell.font = font_regular

            curr_row += 1

    # Column widths formatting
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if not val_str.startswith('='):
                max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["I"].width = 22
    ws.column_dimensions["J"].width = 18

    wb.save(excel_path)
    wb.close()
    print(f"[✓] Đã tạo sheet 'Recent_10_Matches' thành công trong {excel_path}!")

if __name__ == "__main__":
    build_recent_matches_sheet()
