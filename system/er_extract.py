import os
import sys
import json
import csv
import glob
import shutil
import datetime
import requests
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from collections import defaultdict

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(SCRIPT_DIR)
CONFIG_FILE = os.path.join(SCRIPT_DIR, "config.json")
BASE_URL = "https://open-api.bser.io/v1"
DEFAULT_GAME_CSV = r"D:\SteamLibrary\steamapps\common\Eternal Return\GameResult_.csv"
MATCHES_ARCHIVE_DIR = os.path.join(SCRIPT_DIR, "matches")

thin_border = Border(
    left=Side(style='thin', color='D9D9D9'),
    right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'),
    bottom=Side(style='thin', color='D9D9D9')
)
font_regular = Font(name="Segoe UI", size=11)
font_bold = Font(name="Segoe UI", size=11, bold=True)
gold_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
silver_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
bronze_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

def load_config():
    if not os.path.exists(CONFIG_FILE):
        config = {
            "api_key": "YOUR_API_KEY_HERE",
            "excel_path": "tournament_results.xlsx",
            "game_csv_path": DEFAULT_GAME_CSV
        }
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(config, f, indent=2, ensure_ascii=False)
        return config
    
    with open(CONFIG_FILE, "r", encoding="utf-8") as f:
        config = json.load(f)
        if "game_csv_path" not in config:
            config["game_csv_path"] = DEFAULT_GAME_CSV
            save_config(config)
        return config

def save_config(config):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2, ensure_ascii=False)

def get_api_key(config):
    key = config.get("api_key", "").strip()
    if not key or key == "YOUR_API_KEY_HERE":
        print("\n[!] Bạn chưa cấu hình API Key.")
        key = input(">> Nhập Eternal Return API Key của bạn: ").strip()
        if key:
            config["api_key"] = key
            save_config(config)
            print("[+] Đã lưu API Key vào config.json!")
        else:
            print("[-] API Key không được để trống. Thoát.")
            sys.exit(1)
    return key

def get_csv_game_id(csv_path):
    """Đọc Game ID từ dòng đầu tiên của file CSV kết quả trận đấu."""
    if not csv_path or not os.path.exists(csv_path):
        return None
    try:
        with open(csv_path, mode='r', encoding='utf-8-sig', errors='replace') as f:
            reader = csv.DictReader(f)
            for raw_row in reader:
                row = {k.strip(): (v.strip() if v else "") for k, v in raw_row.items() if k}
                gid = row.get('gameId', '').strip()
                if gid:
                    return gid
    except Exception:
        pass
    return None

def archive_custom_csv(csv_path):
    """Tự động sao lưu file GameResult_.csv vào thư mục matches/Game_{gameId}.csv."""
    gid = get_csv_game_id(csv_path)
    if not gid:
        return None
    os.makedirs(MATCHES_ARCHIVE_DIR, exist_ok=True)
    archive_path = os.path.join(MATCHES_ARCHIVE_DIR, f"Game_{gid}.csv")
    try:
        if not os.path.exists(archive_path) or os.path.getmtime(csv_path) > os.path.getmtime(archive_path):
            shutil.copy2(csv_path, archive_path)
    except Exception:
        pass
    return gid

def list_recent_custom_matches(limit=10):
    """Liệt kê tối đa `limit` trận Custom gần nhất từ thư mục matches/ kèm timestamp (mới nhất trước)."""
    if not os.path.exists(MATCHES_ARCHIVE_DIR):
        return []
    items = []
    for path in glob.glob(os.path.join(MATCHES_ARCHIVE_DIR, "Game_*.csv")):
        name = os.path.basename(path)
        if name.startswith("Game_") and name.endswith(".csv"):
            gid = name[5:-4]
            try:
                mtime = os.path.getmtime(path)
            except Exception:
                mtime = 0
            items.append((gid, mtime))
    items.sort(key=lambda x: x[1], reverse=True)
    return items[:limit]

def load_roster_mapping(excel_path):
    """
    Đọc sheet Roster trong Excel để map (nickname viết thường) -> Tên Đội.
    Đọc cả 3 tuyển thủ chính (cột C, D, E) và thành viên dự bị (cột F).
    Trả về: (mapping, all_teams, team_name_lookup, is_roster_blank)
    """
    mapping = {}
    all_teams = []
    team_name_lookup = {}
    has_any_player = False
    if not os.path.exists(excel_path):
        return mapping, all_teams, team_name_lookup, True
    
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        if "Roster" in wb.sheetnames:
            ws = wb["Roster"]
            for row in range(4, 12):  # 8 đội (row 4 đến 11)
                team_name = ws.cell(row=row, column=2).value
                if team_name and str(team_name).strip():
                    t_clean = str(team_name).strip()
                    all_teams.append(t_clean)
                    team_name_lookup[t_clean.lower()] = t_clean
                else:
                    t_clean = None

                for col in [3, 4, 5, 6]:  # Tuyển thủ 1, 2, 3 và Dự bị
                    ign = ws.cell(row=row, column=col).value
                    if ign and str(ign).strip():
                        ign_clean = str(ign).strip()
                        if not ign_clean.startswith("Tuyển thủ "):
                            has_any_player = True
                        if t_clean:
                            mapping[ign_clean.lower()] = t_clean
        wb.close()
    except Exception as e:
        print(f"[!] Cảnh báo: Không thể đọc danh sách Roster: {e}")

    is_default_teams = (not all_teams) or (all_teams == [f"Team {i}" for i in range(1, 9)])
    is_roster_blank = (not has_any_player) and is_default_teams
    # Trường hợp user chỉ để trống hoàn toàn tên tuyển thủ
    if not has_any_player:
        is_roster_blank = True

    return mapping, all_teams, team_name_lookup, is_roster_blank

def parse_custom_game_csv(csv_path, roster_map, team_name_lookup=None):
    """
    Đọc trực tiếp file GameResult_.csv do chính game xuất ra trong phòng Custom Game.
    Chỉ chấp nhận các trận Custom Tournament hợp lệ.
    """
    if not os.path.exists(csv_path):
        print(f"[-] Không tìm thấy file: {csv_path}")
        return None, None
    
    teams = defaultdict(lambda: {
        "team_number": 0,
        "game_rank": 99,
        "team_kills": 0,
        "total_damage": 0,
        "day1_kills": 0,
        "kill_score": None,
        "total_score": None,
        "players": [],
        "team_name": ""
    })
    
    game_id = None
    with open(csv_path, mode='r', encoding='utf-8-sig', errors='replace') as f:
        reader = csv.DictReader(f)
        fieldnames = [fn.strip().lower() for fn in (reader.fieldnames or [])]
        
        # Kiểm tra tính hợp lệ: phải có các trường của Custom Game Tournament
        if 'rank' not in fieldnames or 'tournament kill score' not in fieldnames:
            print("[-] File CSV không đúng định dạng Custom Game Tournament của Eternal Return.")
            return None, None
        
        for raw_row in reader:
            row = {k.strip(): (v.strip() if v else "") for k, v in raw_row.items() if k}
            if not row.get('rank'):
                continue
            
            try:
                rank = int(row['rank'])
            except ValueError:
                continue

            raw_team_name = row.get('teamName', f'Team {rank}')
            gid = row.get('gameId', '')
            if gid and not game_id:
                game_id = gid
            
            t_key = (rank, raw_team_name)
            t_data = teams[t_key]
            t_data["game_rank"] = rank
            
            tk = int(row.get('team kill') or 0)
            t_data["team_kills"] = max(t_data["team_kills"], tk)
            
            ks = row.get('tournament kill score')
            if ks:
                t_data["kill_score"] = float(ks)
                
            ts = row.get('tournament total score')
            if ts:
                t_data["total_score"] = float(ts)
                
            ign = row.get('nickname', '')
            if ign and ign not in t_data["players"]:
                t_data["players"].append(ign)
                
            t_data["_raw_team_name"] = raw_team_name

    for t_data in teams.values():
        # Tính Kill Day 1: TK - KS = 0.5 * D1 => D1 = 2 * (TK - KS)
        if t_data["kill_score"] is not None:
            tk = t_data["team_kills"]
            ks = t_data["kill_score"]
            if tk >= ks:
                t_data["day1_kills"] = max(0, round((tk - ks) * 2))
                
        # Ánh xạ tên đội từ Roster (theo nickname hoặc tên đội), nếu không lấy tên đội từ trong game
        found_name = None
        for ign in t_data["players"]:
            k = ign.lower()
            if k in roster_map:
                found_name = roster_map[k]
                break
        if not found_name and team_name_lookup:
            raw_k = t_data["_raw_team_name"].strip().lower()
            if raw_k in team_name_lookup:
                found_name = team_name_lookup[raw_k]
        t_data["team_name"] = found_name or t_data["_raw_team_name"]

    sorted_teams = sorted(teams.values(), key=lambda x: x["game_rank"])
    return sorted_teams, game_id

def sync_roster_to_excel(excel_path, squads):
    """
    Khi sheet Roster còn trống (chưa có tuyển thủ), tự động điền tên đội và 3 tuyển thủ vào Roster.
    Cột Thành viên dự bị (cột F) được để trống.
    """
    if not os.path.exists(excel_path):
        return
    try:
        wb = openpyxl.load_workbook(excel_path)
        if "Roster" in wb.sheetnames:
            ws = wb["Roster"]
            # Đảm bảo cột F có tiêu đề Thành viên dự bị
            if not ws.cell(row=3, column=6).value:
                h_cell = ws.cell(row=3, column=6, value="Thành viên dự bị (IGN)")
                h_cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                h_cell.font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
                h_cell.alignment = Alignment(horizontal="center", vertical="center")
                ws.column_dimensions["F"].width = 22

            for idx, team in enumerate(squads[:8]):
                row = idx + 4
                c_id = ws.cell(row=row, column=1, value=f"T{idx + 1}")
                c_id.font = font_regular
                c_id.border = thin_border
                c_id.alignment = Alignment(horizontal="center")

                c_name = ws.cell(row=row, column=2, value=team["team_name"])
                c_name.font = font_regular
                c_name.border = thin_border

                for p_idx in range(3):
                    ign = team["players"][p_idx] if p_idx < len(team["players"]) else None
                    c_p = ws.cell(row=row, column=3 + p_idx, value=ign)
                    c_p.font = font_regular
                    c_p.border = thin_border

                # Cột dự bị (cột 6) luôn để trống
                c_sub = ws.cell(row=row, column=6, value=None)
                c_sub.font = font_regular
                c_sub.border = thin_border

            wb.save(excel_path)
            print("[+] Sheet Roster đang trống -> Đã tự động điền 8 đội & tuyển thủ (cột Dự bị để trống)!")
        wb.close()
    except Exception as e:
        print(f"[!] Lỗi khi đồng bộ Roster: {e}")

def fetch_game_data(game_id, api_key):
    """
    Gọi Eternal Return Open API lấy dữ liệu trận đấu (chỉ dùng cho Normal/Rank)
    """
    url = f"{BASE_URL}/games/{game_id}"
    headers = {
        "x-api-key": api_key,
        "Accept": "application/json"
    }

    try:
        response = requests.get(url, headers=headers, timeout=15)
    except requests.exceptions.RequestException as e:
        print(f"[-] Lỗi kết nối tới Eternal Return API: {e}")
        return None

    if response.status_code != 200:
        print(f"[-] HTTP Error {response.status_code}: {response.text}")
        return None

    data = response.json()
    code = data.get("code")
    if code != 200:
        print(f"[-] API trả về lỗi (code {code}): {data.get('message', 'Không rõ')}")
        return None

    user_games = data.get("userGames", [])
    if not user_games:
        print("[-] Không tìm thấy dữ liệu người chơi (userGames) trong trận đấu.")
        return None

    return user_games

def process_squad_data(user_games, roster_map):
    """
    Gom 24 người chơi thành 8 đội theo teamNumber (dành cho API)
    """
    teams = defaultdict(lambda: {
        "team_number": 0,
        "game_rank": 99,
        "team_kills": 0,
        "total_damage": 0,
        "day1_kills": 0,
        "kill_score": None,
        "total_score": None,
        "players": [],
        "team_name": ""
    })

    tournament_fields_found = False

    for p in user_games:
        t_num = p.get("teamNumber", 0)
        t_data = teams[t_num]
        t_data["team_number"] = t_num
        t_data["game_rank"] = p.get("gameRank", 99)
        
        tk = p.get("teamKill")
        if tk is not None:
            t_data["team_kills"] = max(t_data["team_kills"], tk)
        
        pk = p.get("playerKill", 0)
        t_data["_sum_pk"] = t_data.get("_sum_pk", 0) + pk
        
        dmg = p.get("damageToPlayer", 0)
        t_data["total_damage"] += dmg

        kp1 = p.get("killsPhaseOne", 0)
        t_data["_sum_kp1"] = t_data.get("_sum_kp1", 0) + (kp1 if kp1 is not None else 0)

        mtks = p.get("milliTournamentKillScore")
        if mtks is not None and mtks >= 0:
            tournament_fields_found = True
            t_data["kill_score"] = float(mtks) / 1000.0

        trs = p.get("tournamentRankScore")
        if trs is not None and trs >= 0:
            tournament_fields_found = True
            t_data["rank_score"] = float(trs)

        ks = p.get("killScore") or p.get("kill_score") or p.get("ks") or p.get("tournamentKillScore")
        if ks is not None:
            tournament_fields_found = True
            t_data["kill_score"] = float(ks)
            
        ts = p.get("tournamentScore") or p.get("totalScore") or p.get("ts")
        if ts is not None:
            tournament_fields_found = True
            t_data["total_score"] = float(ts)

        d1 = p.get("day1Kill") or p.get("day1_kill") or p.get("earlyKill")
        if d1 is not None:
            tournament_fields_found = True
            t_data["day1_kills"] = max(t_data["day1_kills"], int(d1))

        ign = p.get("nickname", "").strip()
        if ign:
            t_data["players"].append(ign)

    if tournament_fields_found:
        print("[✓] ĐÃ TỰ ĐỘNG PHÁT HIỆN DỮ LIỆU ĐIỂM TỪ TOURNAMENT MODE CỦA GAME!")
    else:
        print("[i] API đang trả về dữ liệu trận cơ bản (teamKill).")

    for t_data in teams.values():
        if t_data["team_kills"] == 0 and t_data.get("_sum_pk", 0) > 0:
            t_data["team_kills"] = t_data["_sum_pk"]

        if t_data.get("_sum_kp1", 0) > 0 and t_data["day1_kills"] == 0:
            t_data["day1_kills"] = t_data["_sum_kp1"]

        if t_data["kill_score"] is not None:
            tk = t_data["team_kills"]
            ks = t_data["kill_score"]
            if tk >= ks:
                t_data["day1_kills"] = max(0, round((tk - ks) * 2))

        found_team_name = None
        for ign in t_data["players"]:
            key = ign.lower()
            if key in roster_map:
                found_team_name = roster_map[key]
                break
        
        t_data["team_name"] = found_team_name or f"Team {t_data['team_number']}"

    sorted_teams = sorted(teams.values(), key=lambda x: x["game_rank"])
    return sorted_teams

def save_to_excel(excel_path, game_id, round_num, squads, all_teams, source_csv_path=None):
    """
    Ghi dữ liệu trận đấu vào sheet Matches và cập nhật Leaderboard
    """
    if not os.path.exists(excel_path):
        print(f"[-] Không tìm thấy file {excel_path}. Hãy chạy `init_excel.py` trước.")
        return False

    wb = openpyxl.load_workbook(excel_path)
    if "Matches" not in wb.sheetnames or "Leaderboard" not in wb.sheetnames:
        print("[-] File Excel thiếu sheet 'Matches' hoặc 'Leaderboard'.")
        wb.close()
        return False

    ws_matches = wb["Matches"]
    ws_board = wb["Leaderboard"]

    existing_games = []
    for r in range(4, ws_matches.max_row + 1):
        gid_val = ws_matches.cell(row=r, column=2).value
        if gid_val is not None and str(gid_val).strip() == str(game_id).strip():
            existing_games.append(r)
    
    if existing_games:
        print(f"[!] Cảnh báo: Trận đấu {game_id} đã tồn tại trong Matches (dòng {existing_games}).")
        confirm = input(">> Bạn có muốn tiếp tục ghi thêm kết quả này không? (y/n): ").strip().lower()
        if confirm != 'y':
            print("[-] Đã hủy ghi dữ liệu.")
            wb.close()
            return False

    start_row = ws_matches.max_row + 1
    if start_row < 4:
        start_row = 4

    for idx, team in enumerate(squads):
        curr_row = start_row + idx
        
        ws_matches.cell(row=curr_row, column=1, value=f"Ván {round_num}").alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=2, value=str(game_id)).alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=3, value=team["team_name"]).font = font_bold
        ws_matches.cell(row=curr_row, column=4, value=team["game_rank"]).alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=5, value=f"=VLOOKUP(D{curr_row}, Rules!$A$4:$B$11, 2, FALSE)").alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=6, value=team["team_kills"]).alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=7, value=team.get("day1_kills", 0)).alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=8, value=f"=F{curr_row}-G{curr_row}").alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=9, value=f"=G{curr_row}*Rules!$E$4 + H{curr_row}*Rules!$E$5").alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=10, value=f"=E{curr_row}+I{curr_row}").alignment = Alignment(horizontal="center")
        ws_matches.cell(row=curr_row, column=10).font = font_bold
        ws_matches.cell(row=curr_row, column=11, value=team.get("total_damage", 0)).number_format = '#,##0'
        ws_matches.cell(row=curr_row, column=12, value=", ".join(team["players"]))

        for c in range(1, 13):
            cell = ws_matches.cell(row=curr_row, column=c)
            cell.border = thin_border
            if c not in (3, 10):
                cell.font = font_regular

    rank_pts_table = {1: 10, 2: 7, 3: 5, 4: 4, 5: 3, 6: 2, 7: 1, 8: 0}
    
    # Tính điểm tích lũy trong Python để sắp xếp thứ tự hiển thị Top 1 -> Top 8
    team_scores = {t: {"points": 0, "kills": 0, "damage": 0} for t in all_teams}
    
    for r in range(4, ws_matches.max_row + 1):
        tname = ws_matches.cell(row=r, column=3).value
        if tname and tname in team_scores:
            rank = ws_matches.cell(row=r, column=4).value or 8
            tk = ws_matches.cell(row=r, column=6).value or 0
            d1k = ws_matches.cell(row=r, column=7).value or 0
            d2k = tk - d1k
            dmg = ws_matches.cell(row=r, column=11).value or 0
            
            p_pts = rank_pts_table.get(rank, 0)
            k_pts = d1k * 0.5 + d2k * 1.0
            
            team_scores[tname]["points"] += (p_pts + k_pts)
            team_scores[tname]["kills"] += tk
            team_scores[tname]["damage"] += dmg

    sorted_teams = sorted(
        all_teams, 
        key=lambda t: (team_scores[t]["points"], team_scores[t]["kills"], team_scores[t]["damage"]), 
        reverse=True
    )

    # Đảm bảo cấu trúc 7 cột mới của Leaderboard (không còn cột Số ván)
    headers_lb = [
        "Hạng", "Tên Đội",
        "Điểm Hạng", "Điểm Kill", "TỔNG ĐIỂM",
        "Tổng Kill", "Tổng Damage"
    ]
    header_fill_lb = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    font_header_lb = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    for col_idx, h in enumerate(headers_lb, start=1):
        h_cell = ws_board.cell(row=3, column=col_idx, value=h)
        h_cell.fill = header_fill_lb
        h_cell.font = font_header_lb
        h_cell.alignment = Alignment(horizontal="center", vertical="center")
    if ws_board.max_column > 7:
        ws_board.delete_cols(8, ws_board.max_column - 7)

    for i, tname in enumerate(sorted_teams[:8], start=1):
        row = i + 3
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
        else:
            c1.fill = PatternFill(fill_type=None)

        c2 = ws_board.cell(row=row, column=2, value=tname)
        c2.font = font_bold
        c2.border = thin_border

        ws_board.cell(row=row, column=3, value=f'=SUMIF(Matches!C:C, B{row}, Matches!E:E)').alignment = Alignment(horizontal="center")
        ws_board.cell(row=row, column=4, value=f'=SUMIF(Matches!C:C, B{row}, Matches!I:I)').alignment = Alignment(horizontal="center")

        c5 = ws_board.cell(row=row, column=5, value=f'=C{row}+D{row}')
        c5.alignment = Alignment(horizontal="center")
        c5.font = Font(name="Segoe UI", size=12, bold=True, color="1F4E78")

        ws_board.cell(row=row, column=6, value=f'=SUMIF(Matches!C:C, B{row}, Matches!F:F)').alignment = Alignment(horizontal="center")
        c7 = ws_board.cell(row=row, column=7, value=f'=SUMIF(Matches!C:C, B{row}, Matches!K:K)')
        c7.alignment = Alignment(horizontal="right")
        c7.number_format = '#,##0'

        for c in range(3, 8):
            ws_board.cell(row=row, column=c).border = thin_border
            if c != 5:
                ws_board.cell(row=row, column=c).font = font_regular

    for col_letter, w in [("A", 10), ("B", 22), ("C", 15), ("D", 15), ("E", 16), ("F", 15), ("G", 18)]:
        ws_board.column_dimensions[col_letter].width = w

    wb.save(excel_path)
    wb.close()

    # Cập nhật sheet 10 trận Custom gần nhất kèm chi tiết đầy đủ
    try:
        from add_recent_matches_sheet import build_recent_matches_sheet
        if source_csv_path and os.path.exists(source_csv_path):
            build_recent_matches_sheet(excel_path, sample_csv=source_csv_path)
        else:
            build_recent_matches_sheet(excel_path)
    except Exception as e:
        print(f"[!] Cảnh báo: Không thể cập nhật sheet Recent_10_Matches: {e}")

    # Cập nhật sheet phân tích chuyên sâu Match_Analytics (100% dữ liệu gốc)
    try:
        from create_analytics_sheet import build_advanced_analytics_sheet
        if source_csv_path and os.path.exists(source_csv_path):
            build_advanced_analytics_sheet(excel_path, csv_path=source_csv_path)
        else:
            build_advanced_analytics_sheet(excel_path)
    except Exception as e:
        print(f"[!] Cảnh báo: Không thể cập nhật sheet Match_Analytics: {e}")

    return True

def auto_detect_next_round(excel_path):
    if not os.path.exists(excel_path):
        return 1
    try:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        if "Matches" in wb.sheetnames:
            ws = wb["Matches"]
            count = 0
            for r in range(4, ws.max_row + 1):
                if ws.cell(row=r, column=2).value:
                    count += 1
            wb.close()
            return (count // 8) + 1
        wb.close()
    except Exception:
        pass
    return 1

def print_summary_table(round_num, game_id, squads):
    print("\n" + "=" * 80)
    print(f"  KẾT QUẢ VÁN {round_num} (Game ID: {game_id}) - CUSTOM TOURNAMENT")
    print("=" * 80)
    print(f"{'Hạng':<6}{'Tên Đội':<20}{'Tổng Kill':<12}{'Kill Day 1':<13}{'Kill Score':<12}{'Thành viên thi đấu'}")
    print("-" * 80)
    for team in squads:
        members = ", ".join(team["players"][:2])
        if len(team["players"]) > 2:
            members += f", {team['players'][2]}"
        ks_str = f"{team['kill_score']}đ" if team['kill_score'] is not None else "-"
        print(f"Top {team['game_rank']:<2} {team['team_name']:<20}{team['team_kills']:<12}{team.get('day1_kills', 0):<13}{ks_str:<12}{members}")
    print("=" * 80 + "\n")

def main():
    config = load_config()
    raw_excel = config.get("excel_path", "tournament_results.xlsx")
    excel_path = raw_excel if os.path.isabs(raw_excel) else os.path.join(ROOT_DIR, raw_excel)
    csv_path = config.get("game_csv_path", DEFAULT_GAME_CSV)

    if not os.path.exists(excel_path):
        print(f"[i] Chưa có file {excel_path}, đang tự động khởi tạo file mới...")
        from init_excel import create_tournament_excel
        create_tournament_excel(excel_path)

    print("\n=======================================================")
    print("  ETERNAL RETURN - CÔNG CỤ TRÍCH XUẤT KẾT QUẢ ĐẤU GIẢI")
    print("=======================================================")
    print(f"[*] File Excel kết quả: {excel_path}")

    # Tự động sao lưu GameResult_.csv hiện tại vào matches/Game_{gameId}.csv
    current_csv_gid = None
    if os.path.exists(csv_path):
        current_csv_gid = archive_custom_csv(csv_path)

    recent_matches = list_recent_custom_matches(10)
    if recent_matches:
        print("\n[+] 10 trận Custom gần nhất:")
        for idx, (gid, mtime) in enumerate(recent_matches, start=1):
            dt_str = datetime.datetime.fromtimestamp(mtime).strftime("%H:%M - %d/%m/%Y")
            latest_tag = " (Mới xuất từ game)" if gid == current_csv_gid else ""
            print(f"    [{idx:>2}] ID: {gid:<12} | Thời gian: {dt_str}{latest_tag}")
    else:
        print("\n[i] Chưa có trận Custom nào được lưu trong thư mục matches/.")

    default_gid = current_csv_gid or (recent_matches[0][0] if recent_matches else None)

    # Nhận Game ID từ tham số dòng lệnh hoặc hỏi người dùng
    if len(sys.argv) > 1:
        game_id = sys.argv[1].strip()
    else:
        if default_gid:
            prompt_msg = f"\n>> Nhập Game ID (hoặc chọn số 1-{len(recent_matches)}, Enter lấy [{default_gid}]): "
        else:
            prompt_msg = "\n>> Nhập Game ID trận đấu muốn tính (hoặc gõ 'exit' để thoát): "
        raw_input = input(prompt_msg).strip()
        if not raw_input and default_gid:
            game_id = default_gid
        elif raw_input.isdigit() and 1 <= int(raw_input) <= len(recent_matches):
            game_id = recent_matches[int(raw_input) - 1][0]
        else:
            game_id = raw_input

    if not game_id or game_id.lower() == 'exit':
        print("[*] Tạm biệt!")
        return

    # Tìm nguồn dữ liệu theo Game ID: (1) GameResult_.csv -> (2) matches/Game_{id}.csv -> (3) Open API
    selected_csv = None
    if os.path.exists(csv_path) and current_csv_gid == game_id:
        selected_csv = csv_path
    elif os.path.exists(os.path.join(MATCHES_ARCHIVE_DIR, f"Game_{game_id}.csv")):
        selected_csv = os.path.join(MATCHES_ARCHIVE_DIR, f"Game_{game_id}.csv")

    roster_map, all_teams, team_name_lookup, is_roster_blank = load_roster_mapping(excel_path)

    if selected_csv:
        print(f"\n[*] Đang đọc dữ liệu trận {game_id} từ file CSV: {selected_csv}")
        squads, parsed_gid = parse_custom_game_csv(selected_csv, roster_map, team_name_lookup)
        if not squads:
            print("[-] Không thể trích xuất dữ liệu từ file CSV.")
            return
        game_id = parsed_gid or game_id
    else:
        print(f"\n[*] Không có file CSV cục bộ cho Game ID {game_id}. Đang thử kéo qua Open API...")
        api_key = get_api_key(config)
        user_games = fetch_game_data(game_id, api_key)
        if not user_games:
            print(f"\n[!] LƯU Ý QUAN TRỌNG VỀ CUSTOM GAME:")
            print(f"    API công khai của Eternal Return KHÔNG lưu trữ trận đấu Custom (luôn trả về 404).")
            print(f"    Để tính trận Custom ID {game_id}, bạn cần vào game, mở kết quả trận đó và bấm")
            print(f"    nút Xuất kết quả (Export) để game tạo file GameResult_.csv, rồi chạy lại tool!")
            return
        squads = process_squad_data(user_games, roster_map)

    # Nếu Roster đang trắng (chưa có tuyển thủ) -> tự động điền đội & tuyển thủ, cột Dự bị để trống.
    # Nếu đã có tuyển thủ -> giữ nguyên Roster, chỉ cập nhật Matches & Leaderboard.
    if is_roster_blank:
        sync_roster_to_excel(excel_path, squads)
        all_teams = [s["team_name"] for s in squads[:8]]
    else:
        for s in squads:
            if s["team_name"] not in all_teams and len(all_teams) < 8:
                all_teams.append(s["team_name"])

    suggested_round = auto_detect_next_round(excel_path)
    round_input = input(f">> Nhập số thứ tự ván [Mặc định: Ván {suggested_round}]: ").strip()
    round_num = int(round_input) if round_input.isdigit() else suggested_round

    print_summary_table(round_num, game_id, squads)
    success = save_to_excel(excel_path, game_id, round_num, squads, all_teams, source_csv_path=selected_csv)
    if success:
        print(f"[✓] ĐÃ GHI THÀNH CÔNG VÀO FILE: {excel_path}")
        print(f"[*] Bảng 'Leaderboard' và 'Matches' đã tự động cập nhật và xếp hạng theo điểm chuẩn!")
    else:
        print("[-] Ghi dữ liệu thất bại.")

if __name__ == "__main__":
    main()
