import csv
import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
MATCHES_ARCHIVE_DIR = os.path.join(SCRIPT_DIR, "matches")


def _read_csv_rows(path):
    if not path or not os.path.isfile(path):
        return []
    with open(path, mode="r", encoding="utf-8-sig", errors="replace") as f:
        reader = csv.DictReader(f)
        return [{k.strip(): (v.strip() if v else "") for k, v in raw.items() if k} for raw in reader]


def _collect_match_csvs(wb, fallback_csv=None, limit=None):
    """Thu thập danh sách (round_label, game_id, rows) từ sheet Matches + thư mục matches/."""
    entries = []
    seen = set()
    if "Matches" in wb.sheetnames:
        ws_m = wb["Matches"]
        for r in range(4, ws_m.max_row + 1):
            gid = ws_m.cell(row=r, column=2).value
            if gid is None or not str(gid).strip():
                continue
            gid_str = str(gid).strip()
            rlabel = str(ws_m.cell(row=r, column=1).value or "").strip()
            if gid_str in seen:
                continue
            seen.add(gid_str)
            entries.append((rlabel, gid_str))

    if fallback_csv and os.path.isfile(fallback_csv):
        fb_rows = _read_csv_rows(fallback_csv)
        if fb_rows:
            fb_gid = fb_rows[0].get("gameId", "").strip()
            if fb_gid and fb_gid not in seen:
                entries.append((f"Ván {len(entries) + 1}", fb_gid))

    if limit is not None and len(entries) > limit:
        entries = entries[-limit:]

    results = []
    for rlabel, gid_str in entries:
        archived = os.path.join(MATCHES_ARCHIVE_DIR, f"Game_{gid_str}.csv")
        rows = _read_csv_rows(archived)
        if not rows and fallback_csv and os.path.isfile(fallback_csv):
            fb_rows = _read_csv_rows(fallback_csv)
            if fb_rows and fb_rows[0].get("gameId", "").strip() == gid_str:
                rows = fb_rows
        if rows:
            results.append((rlabel or f"ID {gid_str}", gid_str, rows))
    return results


def build_recent_matches_sheet(excel_path=None, sample_csv=None):
    if excel_path is None:
        excel_path = os.path.join(os.path.dirname(SCRIPT_DIR), "tournament_results.xlsx")
    wb = openpyxl.load_workbook(excel_path)

    if "Recent_10_Matches" in wb.sheetnames:
        wb.remove(wb["Recent_10_Matches"])

    ws = wb.create_sheet(title="Recent_10_Matches")
    ws.views.sheetView[0].showGridLines = True

    navy_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    dark_blue_fill = PatternFill(start_color="203764", end_color="203764", fill_type="solid")
    gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    silver_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    bronze_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    font_title = Font(name="Segoe UI", size=16, bold=True, color="1F4E78")
    font_section = Font(name="Segoe UI", size=13, bold=True, color="203764")
    font_header = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    font_bold = Font(name="Segoe UI", size=10, bold=True)
    font_regular = Font(name="Segoe UI", size=10)

    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    matches = _collect_match_csvs(wb, fallback_csv=sample_csv, limit=10)

    ws["A1"] = "BẢNG THEO DÕI 10 TRẬN CUSTOM GẦN NHẤT & CHI TIẾT ĐẦY ĐỦ THÔNG SỐ"
    ws["A1"].font = font_title

    # =========================================================================
    # PHẦN 1: TỔNG QUAN NHANH 10 TRẬN GẦN NHẤT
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
    ws.row_dimensions[4].height = 28

    for i in range(1, 11):
        row = i + 4
        if i <= len(matches):
            rlabel, gid, match_data = matches[i - 1]
            top1_rows = [r for r in match_data if r.get("rank") == "1"]
            top2_rows = [r for r in match_data if r.get("rank") == "2"]
            top3_rows = [r for r in match_data if r.get("rank") == "3"]

            top1_team = top1_rows[0].get("teamName", "N/A") if top1_rows else "N/A"
            top1_ts = float(top1_rows[0].get("tournament total score") or 0) if top1_rows else 0.0
            top1_tk = int(top1_rows[0].get("team kill") or 0) if top1_rows else 0
            top2_team = top2_rows[0].get("teamName", "N/A") if top2_rows else "N/A"
            top3_team = top3_rows[0].get("teamName", "N/A") if top3_rows else "N/A"
            tot_match_kills = sum(int(r.get("kill") or 0) for r in match_data)
            mvp_row = max(match_data, key=lambda r: int(r.get("kill") or 0))
            mvp_str = f"{mvp_row.get('nickname')} ({mvp_row.get('character')}, {mvp_row.get('kill')} kills)"

            values = [rlabel or f"Trận {i}", gid, top1_team, top1_ts, top1_tk, top2_team, top3_team, tot_match_kills, mvp_str, "Đã nạp vào giải"]
            for c, val in enumerate(values, start=1):
                cell = ws.cell(row=row, column=c, value=val)
                cell.alignment = Alignment(horizontal="center")
                cell.border = thin_border
                cell.font = font_bold if c in (1, 3, 4, 10) else font_regular
            ws.cell(row=row, column=3).fill = gold_fill
        else:
            ws.cell(row=row, column=1, value=f"Trận {i}").alignment = Alignment(horizontal="center")
            ws.cell(row=row, column=1).font = font_bold
            ws.cell(row=row, column=1).border = thin_border
            for c in range(2, 10):
                cell = ws.cell(row=row, column=c, value="--")
                cell.alignment = Alignment(horizontal="center")
                cell.font = font_regular
                cell.border = thin_border
            c_status = ws.cell(row=row, column=10, value="Chờ đấu")
            c_status.alignment = Alignment(horizontal="center")
            c_status.font = font_regular
            c_status.border = thin_border

    # =========================================================================
    # PHẦN 2: CHI TIẾT TỪNG TRẬN ĐẤU (GIỮ NGUYÊN LỊCH SỬ TẤT CẢ CÁC TRẬN)
    # =========================================================================
    curr_row = 17
    ws.cell(row=curr_row, column=1, value="II. CHI TIẾT ĐẦY ĐỦ TẤT CẢ THÔNG TIN CỦA CÁC TRẬN ĐẤU (FULL MATCH BREAKDOWN)").font = font_section
    curr_row += 2

    headers_detail = [
        "Hạng", "Tên Đội", "Tuyển thủ", "Nhân vật (Character)", "Cấp (Lv)",
        "Kills", "Assists", "Quái (Hunt)", "Vũ khí / Mastery", "Bị hạ bởi (Killer)",
        "Team Kills", "Elimination", "Điểm Hạng", "Điểm Kill", "TỔNG ĐIỂM"
    ]

    for idx, (rlabel, gid, match_data) in enumerate(matches, start=1):
        banner = ws.cell(
            row=curr_row,
            column=1,
            value=f"★ {rlabel.upper() or f'TRẬN #{idx}'} | Mã Trận (Game ID): {gid} | Custom Squad",
        )
        banner.font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
        for c in range(1, 16):
            ws.cell(row=curr_row, column=c).fill = dark_blue_fill
            ws.cell(row=curr_row, column=c).border = thin_border
        curr_row += 1

        for c_idx, h in enumerate(headers_detail, start=1):
            c_cell = ws.cell(row=curr_row, column=c_idx, value=h)
            c_cell.fill = navy_fill
            c_cell.font = font_header
            c_cell.alignment = Alignment(horizontal="center", vertical="center")
            c_cell.border = thin_border
        curr_row += 1

        sorted_rows = sorted(match_data, key=lambda r: (int(r.get("rank", 99)), r.get("teamName", "")))
        for r in sorted_rows:
            rank = int(r.get("rank", 99))
            mastery = f"{r.get('best weapon mastery', '')} ({r.get('best weapon mastery level', '')})"
            vals = [
                rank,
                r.get("teamName", ""),
                r.get("nickname", ""),
                r.get("character", ""),
                int(r.get("level") or 0),
                int(r.get("kill") or 0),
                int(r.get("assist") or 0),
                int(r.get("hunting") or 0),
                mastery,
                r.get("killer", "-") or "-",
                int(r.get("team kill") or 0),
                int(r.get("elimination") or 0),
                float(r.get("tournament rank score") or 0),
                float(r.get("tournament kill score") or 0),
                float(r.get("tournament total score") or 0),
            ]
            for c, val in enumerate(vals, start=1):
                cell = ws.cell(row=curr_row, column=c, value=val)
                cell.alignment = Alignment(horizontal="center")
                cell.border = thin_border
                cell.font = font_bold if c == 15 else font_regular

            if rank == 1:
                ws.cell(row=curr_row, column=1).fill = gold_fill
                ws.cell(row=curr_row, column=2).fill = gold_fill
            elif rank == 2:
                ws.cell(row=curr_row, column=1).fill = silver_fill
                ws.cell(row=curr_row, column=2).fill = silver_fill
            elif rank == 3:
                ws.cell(row=curr_row, column=1).fill = bronze_fill
                ws.cell(row=curr_row, column=2).fill = bronze_fill

            curr_row += 1

        curr_row += 1  # dòng trống tách giữa các trận

    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or "")
            if not val_str.startswith("=") and len(val_str) < 40:
                max_len = max(max_len, len(val_str))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 12)

    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["I"].width = 24
    ws.column_dimensions["J"].width = 18

    wb.save(excel_path)
    wb.close()
    print(f"[✓] Đã cập nhật sheet 'Recent_10_Matches' ({len(matches)} trận) trong {excel_path}!")


if __name__ == "__main__":
    build_recent_matches_sheet()
