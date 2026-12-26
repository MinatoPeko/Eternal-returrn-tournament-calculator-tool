import os
import json
import copy
import shutil
import datetime
import openpyxl

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(SCRIPT_DIR)
STORE_FILE = os.path.join(SCRIPT_DIR, "tournament.json")
BACKUPS_DIR = os.path.join(SCRIPT_DIR, "backups")
MATCHES_ARCHIVE_DIR = os.path.join(SCRIPT_DIR, "matches")

DEFAULT_RULES = {
    "placement_points": {"1": 10, "2": 7, "3": 5, "4": 4, "5": 3, "6": 2, "7": 1, "8": 0},
    "kill_day1_multiplier": 0.5,
    "kill_day2_multiplier": 1.0,
}


DEFAULT_MINI_BOARD = {
    "title": "LEADERBOARD",
    "top_n": 4,
    "zoom": 150,
    "use_tags": False,
}


def empty_roster():
    return [
        {"id": f"T{i + 1}", "team_name": "", "players": ["", "", ""], "sub": "", "tag": ""}
        for i in range(8)
    ]


def default_store():
    return {
        "version": 1,
        "rules": copy.deepcopy(DEFAULT_RULES),
        "roster": empty_roster(),
        "matches": [],
        "penalties": [],
        "mini_board": copy.deepcopy(DEFAULT_MINI_BOARD),
    }


def split_sub_igns(sub_text):
    """Tách danh sách IGN dự bị (cho phép nhiều dự bị cách nhau bởi dấu phẩy)."""
    if not sub_text:
        return []
    return [x.strip() for x in str(sub_text).split(",") if x.strip()]


def save_store(data, path=STORE_FILE):
    """Ghi JSON an toàn qua file tạm + os.replace để tránh hỏng dữ liệu."""
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    tmp_path = f"{path}.tmp"
    with open(tmp_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    os.replace(tmp_path, path)


def backup_store(path=STORE_FILE):
    if not os.path.exists(path):
        return None
    os.makedirs(BACKUPS_DIR, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = os.path.join(BACKUPS_DIR, f"tournament_backup_{ts}.json")
    shutil.copy2(path, dst)
    return dst


def reset_store(path=STORE_FILE):
    backup_path = backup_store(path)
    data = default_store()
    save_store(data, path)
    return data, backup_path


def _normalize_store(data):
    base = default_store()
    if not isinstance(data, dict):
        return base
    if isinstance(data.get("rules"), dict):
        pp = data["rules"].get("placement_points")
        if isinstance(pp, dict):
            base["rules"]["placement_points"].update({str(k): float(v) for k, v in pp.items()})
        if "kill_day1_multiplier" in data["rules"]:
            base["rules"]["kill_day1_multiplier"] = float(data["rules"]["kill_day1_multiplier"])
        if "kill_day2_multiplier" in data["rules"]:
            base["rules"]["kill_day2_multiplier"] = float(data["rules"]["kill_day2_multiplier"])

    roster = data.get("roster")
    if isinstance(roster, list):
        norm_roster = empty_roster()
        for i in range(min(8, len(roster))):
            item = roster[i] if isinstance(roster[i], dict) else {}
            players = item.get("players") if isinstance(item.get("players"), list) else []
            padded = [(str(players[j]).strip() if j < len(players) and players[j] else "") for j in range(3)]
            norm_roster[i] = {
                "id": str(item.get("id") or f"T{i + 1}").strip(),
                "team_name": str(item.get("team_name") or "").strip(),
                "players": padded,
                "sub": str(item.get("sub") or "").strip(),
                "tag": str(item.get("tag") or "").strip(),
            }
        base["roster"] = norm_roster

    if isinstance(data.get("matches"), list):
        base["matches"] = data["matches"]
    if isinstance(data.get("penalties"), list):
        base["penalties"] = data["penalties"]
    if isinstance(data.get("mini_board"), dict):
        mb = data["mini_board"]
        base["mini_board"]["title"] = str(mb.get("title") or "LEADERBOARD")
        try:
            base["mini_board"]["top_n"] = max(0, min(8, int(mb.get("top_n", 4))))
        except (TypeError, ValueError):
            base["mini_board"]["top_n"] = 4
        try:
            base["mini_board"]["zoom"] = max(100, min(250, int(mb.get("zoom", 150))))
        except (TypeError, ValueError):
            base["mini_board"]["zoom"] = 150
        base["mini_board"]["use_tags"] = bool(mb.get("use_tags", False))
    return base


def migrate_from_excel(excel_path):
    """Chuyển dữ liệu 1 lần từ tournament_results.xlsx sang cấu trúc store (mặc định ván cũ là Đã cộng)."""
    data = default_store()
    if not excel_path or not os.path.isfile(excel_path):
        return data

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    try:
        # 1. Rules
        if "Rules" in wb.sheetnames:
            ws_r = wb["Rules"]
            for r in range(4, 12):
                rk = ws_r.cell(r, 1).value
                pts = ws_r.cell(r, 2).value
                if rk is not None and pts is not None:
                    try:
                        data["rules"]["placement_points"][str(int(rk))] = float(pts)
                    except (TypeError, ValueError):
                        pass
            d1 = ws_r.cell(4, 5).value
            d2 = ws_r.cell(5, 5).value
            if d1 is not None:
                data["rules"]["kill_day1_multiplier"] = float(d1)
            if d2 is not None:
                data["rules"]["kill_day2_multiplier"] = float(d2)

        # 2. Roster
        if "Roster" in wb.sheetnames:
            ws_ro = wb["Roster"]
            for i in range(8):
                r = i + 4
                tid = str(ws_ro.cell(r, 1).value or f"T{i + 1}").strip()
                tname = str(ws_ro.cell(r, 2).value or "").strip()
                players = [str(ws_ro.cell(r, c).value or "").strip() for c in (3, 4, 5)]
                sub = str(ws_ro.cell(r, 6).value or "").strip()
                data["roster"][i] = {
                    "id": tid,
                    "team_name": tname,
                    "players": players,
                    "sub": sub,
                }

        # 3. Matches (gom theo cặp (Ván, Game ID))
        if "Matches" in wb.sheetnames:
            ws_m = wb["Matches"]
            grouped = {}
            order = []
            for r in range(4, ws_m.max_row + 1):
                gid = ws_m.cell(r, 2).value
                tname = ws_m.cell(r, 3).value
                if gid is None or not str(gid).strip() or not tname:
                    continue
                gid_str = str(gid).strip()
                rlabel = str(ws_m.cell(r, 1).value or "").strip()
                digits = "".join(ch for ch in rlabel if ch.isdigit())
                round_num = int(digits) if (digits and digits != gid_str and int(digits) < 1000) else (len(order) + 1)
                key = (rlabel, gid_str)
                if key not in grouped:
                    grouped[key] = {
                        "id": f"{gid_str}_{len(order) + 1}",
                        "round_num": round_num,
                        "game_id": gid_str,
                        "status": "committed",
                        "saved_at": datetime.datetime.now().strftime("%H:%M - %d/%m/%Y"),
                        "squads": [],
                    }
                    order.append(key)

                try:
                    rank = int(ws_m.cell(r, 4).value or 8)
                except (TypeError, ValueError):
                    rank = 8
                try:
                    tk = int(ws_m.cell(r, 6).value or 0)
                except (TypeError, ValueError):
                    tk = 0
                try:
                    d1k = int(ws_m.cell(r, 7).value or 0)
                except (TypeError, ValueError):
                    d1k = 0
                try:
                    dmg = int(ws_m.cell(r, 11).value or 0)
                except (TypeError, ValueError):
                    dmg = 0
                players_raw = str(ws_m.cell(r, 12).value or "")
                players = [p.strip() for p in players_raw.split(",") if p.strip()]
                grouped[key]["squads"].append({
                    "team_name": str(tname).strip(),
                    "game_rank": rank,
                    "team_kills": tk,
                    "day1_kills": d1k,
                    "total_damage": dmg,
                    "players": players,
                })

            for key in order:
                m = grouped[key]
                m["squads"].sort(key=lambda s: s["game_rank"])
                data["matches"].append(m)
    finally:
        wb.close()

    return data


def load_store(path=STORE_FILE, migrate_excel_path=None):
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                raw = json.load(f)
            return _normalize_store(raw), False
        except (OSError, json.JSONDecodeError):
            backup_store(path)
    if migrate_excel_path and os.path.isfile(migrate_excel_path):
        data = migrate_from_excel(migrate_excel_path)
        save_store(data, path)
        return data, True
    data = default_store()
    save_store(data, path)
    return data, False


def get_roster_maps(data):
    """Trả về (ign_to_team, team_name_lookup, all_teams, is_roster_blank)."""
    ign_to_team = {}
    team_lookup = {}
    all_teams = []
    has_any_player = False

    for entry in data.get("roster", []):
        tname = (entry.get("team_name") or "").strip()
        if tname:
            all_teams.append(tname)
            team_lookup[tname.lower()] = tname
        igns = [p.strip() for p in entry.get("players", []) if p and p.strip()]
        igns.extend(split_sub_igns(entry.get("sub", "")))
        if igns:
            has_any_player = True
        if tname:
            for ign in igns:
                ign_to_team[ign.lower()] = tname

    is_blank = not has_any_player
    return ign_to_team, team_lookup, all_teams, is_blank


def sync_roster_from_squads(data, squads):
    """
    - Nếu Roster đang trống: tự điền 8 đội và 3 tuyển thủ chính, để chừa ô Dự bị.
    - Nếu Roster đã có đội: so sánh từng thành viên với cùng tên đội (hoặc trùng IGN cũ),
      nếu phát hiện tên lạ -> tự điền vào ô trống chính hoặc nối vào ô Dự bị!
    Trả về (filled_initial: bool, auto_added: list[(team_name, ign)]).
    """
    roster = data["roster"]
    ign_to_team, _team_lookup, _all_teams, is_blank = get_roster_maps(data)

    if is_blank:
        for i, squad in enumerate(squads[:8]):
            players = [str(p).strip() for p in squad.get("players", []) if str(p).strip()]
            padded = [(players[j] if j < len(players) else "") for j in range(3)]
            roster[i] = {
                "id": f"T{i + 1}",
                "team_name": str(squad.get("team_name") or "").strip(),
                "players": padded,
                "sub": "",
            }
        return True, []

    auto_added = []
    for squad in squads:
        raw_tname = str(squad.get("_raw_team_name") or squad.get("team_name") or "").strip()
        sq_tname = str(squad.get("team_name") or "").strip()
        sq_players = [str(p).strip() for p in squad.get("players", []) if str(p).strip()]

        # Tìm đội tương ứng trong Roster: ưu tiên trùng tên đội, sau đó trùng IGN
        target = None
        for entry in roster:
            et = (entry.get("team_name") or "").strip().lower()
            if et and (et == sq_tname.lower() or et == raw_tname.lower()):
                target = entry
                break
        if target is None:
            for ign in sq_players:
                mapped = ign_to_team.get(ign.lower())
                if mapped:
                    for entry in roster:
                        if (entry.get("team_name") or "").strip().lower() == mapped.lower():
                            target = entry
                            break
                    if target is not None:
                        break
        if target is None:
            continue

        # Cập nhật lại team_name chuẩn cho squad
        squad["team_name"] = target["team_name"]

        existing_lower = {p.strip().lower() for p in target.get("players", []) if p and p.strip()}
        subs = split_sub_igns(target.get("sub", ""))
        existing_lower.update(s.lower() for s in subs)

        for ign in sq_players:
            if ign.lower() in existing_lower:
                continue
            # Nếu còn ô tuyển thủ chính trống thì điền vào trước, không thì thêm vào Dự bị
            placed = False
            for j in range(3):
                if not target["players"][j].strip():
                    target["players"][j] = ign
                    placed = True
                    break
            if not placed:
                subs.append(ign)
                target["sub"] = ", ".join(subs)
            existing_lower.add(ign.lower())
            ign_to_team[ign.lower()] = target["team_name"]
            auto_added.append((target["team_name"], ign))

    return False, auto_added


def scan_all_history_for_subs(data):
    """Quét lại toàn bộ các trận đã lưu trong store để phát hiện & bổ sung tên lạ vào Tab 4 (Dự bị)."""
    total_added = []
    for match in data.get("matches", []):
        _init, added = sync_roster_from_squads(data, match.get("squads", []))
        total_added.extend(added)
    return total_added


def next_round_number(data):
    matches = data.get("matches", [])
    if not matches:
        return 1
    return max(int(m.get("round_num") or 0) for m in matches) + 1


def add_pending_match(data, game_id, round_num, squads, status="committed"):
    """Lưu 1 trận vào lịch sử Tab 2 (mặc định 'committed' để tính thẳng vào Tab 3) và tự cập nhật Roster/Dự bị."""
    clean_squads = []
    for s in squads:
        clean_squads.append({
            "team_name": str(s.get("team_name") or "").strip(),
            "_raw_team_name": str(s.get("_raw_team_name") or s.get("team_name") or "").strip(),
            "game_rank": int(s.get("game_rank") or 8),
            "team_kills": int(s.get("team_kills") or 0),
            "day1_kills": int(s.get("day1_kills") or 0),
            "total_damage": int(s.get("total_damage") or 0),
            "players": [str(p).strip() for p in s.get("players", []) if str(p).strip()],
        })
    clean_squads.sort(key=lambda x: x["game_rank"])

    filled_initial, auto_added = sync_roster_from_squads(data, clean_squads)
    # Bỏ field nội bộ _raw_team_name trước khi lưu JSON
    for s in clean_squads:
        s.pop("_raw_team_name", None)

    ts = datetime.datetime.now().strftime("%H:%M - %d/%m/%Y")
    match_entry = {
        "id": f"{game_id}_{int(datetime.datetime.now().timestamp() * 1000)}",
        "round_num": int(round_num),
        "game_id": str(game_id).strip(),
        "status": status,
        "saved_at": ts,
        "squads": clean_squads,
    }
    data["matches"].append(match_entry)
    return match_entry, filled_initial, auto_added


def compute_squad_score(squad, rules):
    pp = rules.get("placement_points", DEFAULT_RULES["placement_points"])
    d1_mult = float(rules.get("kill_day1_multiplier", 0.5))
    d2_mult = float(rules.get("kill_day2_multiplier", 1.0))

    rank = int(squad.get("game_rank") or 8)
    tk = int(squad.get("team_kills") or 0)
    d1 = max(0, min(int(squad.get("day1_kills") or 0), tk))
    d2 = max(0, tk - d1)

    rank_pts = float(pp.get(str(rank), 0))
    kill_pts = d1 * d1_mult + d2 * d2_mult
    return rank_pts, kill_pts, rank_pts + kill_pts


def compute_standings(data, only_committed=False):
    """
    Tính bảng tổng kết cho Tab 3 và xuất Excel (tính toàn bộ lịch sử ván đang có ở Tab 2).
    - Total Score = Tổng Điểm Hạng + Kill Score + Penalty (Penalty lưu số âm, ví dụ -1, -3).
    - Tie-breaker: Total Score -> Tổng Kill -> Số Top 1 -> Hạng cao nhất từng ván.
    """
    if not data.get("matches"):
        return [], 0

    rules = data.get("rules", DEFAULT_RULES)
    scores = {}

    def ensure_team(name):
        if name not in scores:
            scores[name] = {
                "rank_pts": 0.0,
                "kill_pts": 0.0,
                "penalty": 0.0,
                "total_score": 0.0,
                "kills": 0,
                "wins": 0,
                "best_rank": 99,
            }
        return scores[name]

    for entry in data.get("roster", []):
        tname = (entry.get("team_name") or "").strip()
        if tname:
            ensure_team(tname)

    match_count = 0
    for match in data.get("matches", []):
        match_count += 1
        for sq in match.get("squads", []):
            tname = (sq.get("team_name") or "").strip()
            if not tname:
                continue
            s = ensure_team(tname)
            r_pts, k_pts, _t_pts = compute_squad_score(sq, rules)
            rank = int(sq.get("game_rank") or 8)
            tk = int(sq.get("team_kills") or 0)
            s["rank_pts"] += r_pts
            s["kill_pts"] += k_pts
            s["kills"] += tk
            if rank == 1:
                s["wins"] += 1
            if rank < s["best_rank"]:
                s["best_rank"] = rank

    for pen in data.get("penalties", []):
        tname = (pen.get("team") or "").strip()
        if not tname:
            continue
        s = ensure_team(tname)
        try:
            s["penalty"] += float(pen.get("points") or 0)
        except (TypeError, ValueError):
            pass

    for s in scores.values():
        s["total_score"] = s["rank_pts"] + s["kill_pts"] + s["penalty"]

    ranked = sorted(
        scores.items(),
        key=lambda item: (item[1]["total_score"], item[1]["kills"], item[1]["wins"], -item[1]["best_rank"]),
        reverse=True,
    )
    return ranked, match_count


def add_penalty(data, team_name, points, reason=""):
    """Lưu 1 dòng phạt. Nếu người dùng nhập số dương (vd 1, 3) sẽ tự đổi thành âm (-1, -3)."""
    pts = float(points)
    if pts > 0:
        pts = -pts
    entry = {
        "id": f"pen_{int(datetime.datetime.now().timestamp() * 1000)}_{len(data['penalties'])}",
        "team": str(team_name).strip(),
        "points": pts,
        "reason": str(reason).strip() or "Phạt vi phạm",
        "created_at": datetime.datetime.now().strftime("%H:%M - %d/%m/%Y"),
    }
    data["penalties"].append(entry)
    return entry


def remove_penalty(data, penalty_id):
    data["penalties"] = [p for p in data.get("penalties", []) if p.get("id") != penalty_id]
