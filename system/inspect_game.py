import sys
import json
import requests
from er_extract import load_config, get_api_key, BASE_URL

def inspect_match(game_id):
    config = load_config()
    api_key = get_api_key(config)

    url = f"{BASE_URL}/games/{game_id}"
    headers = {"x-api-key": api_key, "Accept": "application/json"}

    print(f"[*] Đang truy vấn trận đấu {game_id}...")
    res = requests.get(url, headers=headers)
    if res.status_code != 200:
        print(f"[-] HTTP Error: {res.status_code}")
        return

    data = res.json()
    if data.get("code") != 200:
        print(f"[-] API Error: {data.get('code')} - {data.get('message')}")
        return

    user_games = data.get("userGames", [])
    if not user_games:
        print("[-] Không có userGames trong trận.")
        return

    print(f"[+] Tìm thấy {len(user_games)} người chơi trong trận đấu.")
    sample = user_games[0]
    print("\n--- CÁC TRƯỜNG DỮ LIỆU ĐƯỢC API TRẢ VỀ ---")
    keys = list(sample.keys())
    print(", ".join(keys))

    # Tìm các trường liên quan đến score, kill, tournament
    print("\n--- KIỂM TRA CÁC TRƯỜNG TOURNAMENT / SCORE / KILL ---")
    found_special = False
    for k in keys:
        if any(term in k.lower() for term in ["score", "kill", "tourn", "day", "rank", "pre"]):
            print(f"  * {k}: {sample[k]}")
            found_special = True

    if not found_special:
        print("  Không phát hiện trường đặc biệt.")

if __name__ == "__main__":
    if len(sys.argv) > 1:
        inspect_match(sys.argv[1].strip())
    else:
        gid = input(">> Nhập Game ID cần soi dữ liệu API: ").strip()
        if gid:
            inspect_match(gid)
