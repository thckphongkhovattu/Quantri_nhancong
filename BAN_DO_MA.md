# Bản đồ mã nguồn: Hệ thống giao việc
Gửi file này (kèm file cần sửa) ở đầu mỗi lần nhờ cập nhật.

## Luồng chạy
Trình duyệt → Cloudflare Pages (`/api`) → Apps Script `doPost` → Google Sheets.
Mở bằng link Apps Script thì đi thẳng qua `google.script.run`.

## File
| File | Vai trò |
|---|---|
| src/Code.gs | Xử lý dữ liệu, đăng nhập, phân quyền |
| src/Index.html | Toàn bộ giao diện (CSS + JS), dùng chung cho cả hai link |
| src/appsscript.json | Cấu hình web app |
| functions/api.js | Chuyển tiếp yêu cầu từ Cloudflare sang Apps Script |
| .github/workflows/deploy.yml | Đẩy `src/` lên Apps Script |

## Code.gs
- `ymd`, `hash`, `log`: tiện ích
- `doGet`, `doPost`: cổng vào
- `setup`, `capLaiMatKhauAdmin`: chạy tay trong trình soạn thảo
- `find`, `pub`, `login`: tài khoản và phiên (6 giờ)
- `api(token, action, p)`: `doiMK`, `form`, `luu`, `data`, `users`, `them`, `capMK`, `sua`

## Index.html
| Phần | Hàm |
|---|---|
| Gọi máy chủ | `run`, `api` |
| Đăng nhập, đổi mật khẩu | `SIDE`, `auth`, `field`, `bind`, `loginView`, `passView` |
| Khung, menu | `shell`, `open_`, `MENU` |
| Giao việc (lưới LSX, tìm kiếm) | `giaoviec` |
| Tổng quan, Dashboard | `range`, `group`, `report` |
| Phân quyền | `phanquyen` |

## Sheet (theo thứ tự cột)
- NHAN_SU: STT, MSNV, HO_TEN, PASS, THOIGIAN_TAO, VAI_TRO, TRANG_THAI, QUYEN, DOI_MK
- CONG_VIEC: B công việc, C tiêu chí
- KE_HOACH: B ngày, C LSX, D mô tả
- DATA: STT, NGAY_THANG, MSNV, HO_TEN, CONG_VIEC, LSX, TIEU_CHI
- LOG: thời gian, MSNV, hành động
- GHC: `setup` đọc cột E (MSNV), F (họ tên)

## Quy tắc khi sửa
- Đổi thứ tự cột thì phải sửa Code.gs.
- Thêm quyền mới: sửa cả danh sách trong action `sua` và `phanquyen`.
- Sau khi sửa, ghi một dòng vào Nhật ký.

## Nhật ký
- 22/12/2026: thêm `doPost` và `functions/api.js` để chạy trên Cloudflare.
