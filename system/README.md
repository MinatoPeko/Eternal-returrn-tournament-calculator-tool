# HƯỚNG DẪN SỬ DỤNG TOOL TÍNH ĐIỂM ETERNAL RETURN

## 1. Cấu trúc thư mục
* Ngoài thư mục gốc chỉ có 3 file làm việc trực tiếp + 1 thư mục `system/`:
  * `Nhap_Tran_Dau.bat`: **Nhấp đúp chuột** để mở terminal xem 10 trận Custom gần nhất kèm thời gian, nhập `Game ID` và tự động tính điểm vào Excel.
  * `Reset_Excel.bat`: **Nhấp đúp chuột** để sao lưu file cũ vào `system/backups/` và reset `tournament_results.xlsx` về file trắng mới.
  * `tournament_results.xlsx`: File Excel tổng kết giải đấu.
* Trong thư mục `system/`: chứa `er_extract.py`, `init_excel.py`, `config.json`, `matches/`, `backups/`, `docs/`, v.v.
* Các sheet trong `tournament_results.xlsx`:
  * **Leaderboard**: Bảng xếp hạng tổng 7 cột (đã bỏ cột Số ván).
  * **Matches**: Chi tiết từng ván (Tên đội, Hạng, Kill Day 1, Kill Day 2+, Sát thương, Tuyển thủ).
  * **Roster**: Danh sách 8 đội, 3 tuyển thủ chính và 1 cột **Thành viên dự bị (IGN)** (nếu để trống ban đầu, khi nhập trận đầu sẽ tự động điền đội & 3 thành viên chính, cột dự bị để trống; các trận sau chỉ cập nhật Leaderboard).
  * **Rules**: Quy tắc tính điểm chuẩn ER Masters Hàn Quốc (Top 1: 10đ, Kill Day 1: 0.5đ, Kill Day 2+: 1.0đ).
* `config.json`: Nơi lưu `API Key` và đường dẫn `GameResult_.csv`.
* `init_excel.py`: Script tạo lại file Excel trắng nếu bạn muốn reset mùa giải mới.

---

## 2. Chuẩn bị trước ngày thi đấu (Làm 1 lần)
1. **Điền API Key**: Mở file `config.json` và thay `YOUR_API_KEY_HERE` bằng API Key của bạn.
2. **Điền danh sách đội**: Mở file `tournament_results.xlsx`, vào tab **Roster**:
   * Điền Tên 8 đội thi đấu vào cột **B**.
   * Điền Nickname trong game của 3 tuyển thủ mỗi đội vào các cột **C, D, E**.
   *(Tool sẽ dùng nickname này để tự động nhận diện đội khi kéo trận đấu từ API).*

---

## 3. Sử dụng trong ngày thi đấu (Mỗi ván chỉ mất 3 giây)
Sau khi kết thúc mỗi ván đấu:
1. Trọng tài lấy mã **Game ID** (ở góc màn hình kết thúc hoặc trong lịch sử đấu).
2. Chạy lệnh:
   ```bash
   python er_extract.py
   ```
3. Nhập `Game ID` và bấm **Enter**.
4. Tool sẽ:
   * Kéo toàn bộ dữ liệu trận đấu từ Eternal Return API.
   * Tự động nhận diện đội, gom kill, tính damage.
   * Ghi ván đấu vào sheet **Matches**.
   * Tự động cập nhật bảng xếp hạng trong sheet **Leaderboard**.

*(Bạn cũng có thể chạy tắt bằng lệnh: `python er_extract.py <Game_ID>`)*

---

## 4. Xử lý Kill Day 1 (0.5 điểm)
* Tool mặc định điền Kill Day 1 = 0 và Kill Day 2+ = Tổng kill.
* Nếu trong ván có đội ăn kill ở Day 1:
  * Trọng tài chỉ cần mở file Excel, vào sheet **Matches**, gõ số kill Day 1 vào cột **Kill Day 1** (Cột G).
  * Điểm Kill và Tổng điểm sẽ **tự động tính lại ngay lập tức** theo công thức:
    `Điểm Kill = (Kill Day 1 * 0.5) + (Kill Day 2+ * 1.0)`.
