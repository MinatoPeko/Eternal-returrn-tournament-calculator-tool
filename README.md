# Eternal Return Tournament Tool

## Cách sử dụng

1. **Máy mới chưa có Python:** nhấp đúp **`Cai_Dat_Va_Kiem_Tra.bat`** (cài Python 3.12 kèm `tkinter`, `openpyxl`, `requests` và kiểm tra file `GameResult_.csv`).
2. **Mở app:** nhấp đúp **`start.bat`** (không hiện cửa sổ terminal đen).
3. **Sau mỗi ván đấu:**
   - Xuất kết quả trận Custom trong game (`GameResult_.csv`).
   - Vào **Tab 1 (`1. Nhập trận`)** → chọn trận → bấm **`Chọn / Lưu trận đấu`** (trận sẽ lưu vào Tab 2 và tính thẳng sang Tab 3).
   - Nếu cần chỉnh điểm phạt (**Penalty**), chọn đội ở **Tab 3 (`3. Bảng tổng kết`)** → bấm nút trừ nhanh (`-1 Ngoài zone`, `-3 Không pick tướng`) hoặc nhập điểm & lý do.
   - Bấm **`Xuất ra Excel (.xlsx)`** ở **Tab 3** khi cần gửi file bảng tính.

> Dữ liệu giải đấu lưu trực tiếp tại `system/tournament.json` (tự động chuyển từ `tournament_results.xlsx` ở lần mở đầu tiên).

---

## Tính năng

- **Tab 1 — Nhập trận:** tự dò `GameResult_.csv` trên mọi ổ đĩa Steam (hoặc chọn file CSV thủ công), liệt kê 10 trận Custom gần nhất và xem trước kết quả 8 đội.
- **Tab 2 — Lịch sử & Chi tiết ván:** xem lại mọi ván đã lưu, sửa số ván, sửa tay `Kill Day 1`, xóa ván nhập nhầm, tạm bỏ từng ván / **`Bỏ tất cả`** hoặc **`Chốt tất cả`** vào bảng tổng kết.
- **Tab 3 — Bảng tổng kết:** hiển thị gọn `Hạng | Tên đội | Kill Score | Penalty | Total Score`, quản lý danh sách trừ Penalty kèm lý do (thêm/xóa từng dòng), và xuất báo cáo Excel đủ 6 sheet (`Rules`, `Roster`, `Leaderboard`, `Matches`, `Recent_10_Matches`, `Match_Analytics`).
- **Tab 4 — Quản lý đội (Roster):** sửa trực tiếp 8 đội, 3 tuyển thủ chính và ô `Dự bị`. Trận đầu tiên tự điền 8 đội & 3 tuyển thủ chính (chừa ô `Dự bị`); các trận sau tự phát hiện **tên lạ cùng đội** và thêm vào ô `Dự bị` (hỗ trợ quét lại từ lịch sử ván).
- **Tab 5 — Phân tích (22 chỉ số):** toàn bộ 22 thông số gốc CSV, ưu tiên cột quan trọng lên đầu, bấm tiêu đề cột để sắp xếp tăng/giảm, lọc theo ván hoặc tìm đội/tuyển thủ/tướng. Khi chọn **`Tất cả`**, tự gộp các dòng cùng tuyển thủ thành 1 dòng số liệu tổng.
- **An toàn dữ liệu:** ghi JSON qua file tạm (`os.replace`), tự sao lưu vào `system/backups/` khi reset giải đấu, không còn lỗi khóa file Excel khi đang nhập trận.
