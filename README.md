# QLYC — Hệ thống Giám sát & Xác minh (bản exe, dùng chung qua LAN)

Máy chủ chạy bằng một file `QLYC_Server.exe`, các máy khác trong mạng nội bộ
mở trình duyệt vào địa chỉ máy chủ là dùng được, không cần cài gì.

- Dữ liệu và file YC đính kèm lưu trong thư mục do người dùng tự chọn
- Cơ sở dữ liệu SQLite chế độ WAL, máy chủ 24 luồng — nhiều máy dùng cùng lúc vẫn nhanh
- Khóa bằng mã kích hoạt (mã máy → mã mở khóa)
- Chạy hoàn toàn offline

Xem `HUONG_DAN.txt` để biết cách dùng.

## Build
Đẩy lên nhánh `main`, GitHub Actions tự build và tạo bản phát hành kèm file exe.
Cần secret `UNLOCK_PUBKEY` (khóa công khai Ed25519, dạng base64).
