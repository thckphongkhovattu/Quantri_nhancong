# Cách cập nhật khi thay đổi mã

| Sửa file | Cloudflare | Apps Script |
|---|---|---|
| src/Css.html (kiểu dáng), src/Java.html (chức năng giao diện), src/Index.html (khung) | Tự build khi commit | Cần cập nhật nếu còn dùng link /exec |
| src/Code.gs | Không liên quan | **Bắt buộc cập nhật** |
| worker.js, functions/api.js, wrangler.jsonc, ghep.mjs, thư mục anh | Tự build khi commit | Không liên quan |

## Lần đầu chuyển sang bản tách file (đợt 12)
Không cần đổi cài đặt trên Cloudflare, không cần chạy `nangCap`.

**Apps Script**
1. Mở `Code.gs`, Ctrl+A, dán nội dung mới.
2. Bấm **+** cạnh Tệp → **HTML**, đặt tên `Css` (không gõ .html). Ctrl+A, dán nội dung Css.html.
3. Làm tương tự với tên `Java`, dán nội dung Java.html.
4. Mở `Index`, Ctrl+A, dán nội dung Index.html mới (chỉ 16 dòng).
5. Ctrl+S, rồi triển khai phiên bản mới như mục B.

**GitHub**
1. Ở trang chính của repo, bấm **Add file → Upload files**.
2. Kéo thả cùng lúc: cả thư mục `src`, file `ghep.mjs`, `wrangler.jsonc`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`.
3. Bấm **Commit changes** một lần. File cùng tên được thay hết, không lo dán chồng.

Nếu dán từng file: `src/Css.html`, `src/Java.html`, `ghep.mjs` trước, rồi `wrangler.jsonc`, `src/Index.html` sau cùng.

## Đợt 15: logo, nền đăng nhập, icon cài đặt
Bản này gồm cả đợt 14. Không cần chạy `nangCap`.
1. **GitHub trước:** Add file → Upload files, kéo thả cùng lúc thư mục `anh`, thư mục `src`, file `ghep.mjs`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần. Thiếu thư mục `anh` thì Cloudflare báo lỗi và web giữ bản cũ.
2. **Apps Script sau:** dán lại `Code.gs`, `Css`, `Java`, `Index`, rồi triển khai phiên bản mới như mục B.
3. **Cài lên điện thoại:** mở link workers.dev (không dùng link /exec). Android: Chrome → ⋮ → Thêm vào màn hình chính hoặc Cài đặt ứng dụng. iPhone: Safari → Chia sẻ → Thêm vào MH chính. Máy đã lưu từ trước thì xóa biểu tượng cũ rồi thêm lại.

## Đợt 16: import bắt đầu việc, tô màu file mẫu
Không cần chạy `nangCap`, không đổi cột Sheet.
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, rồi triển khai phiên bản mới như mục B.
2. **GitHub sau:** Add file → Upload files, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Tải lại web bằng Ctrl+F5, tải file mẫu mới. File mẫu cũ đã điền vẫn import được.

## Đợt 17: khóa danh mục công việc, tiêu chí khi giao việc
Có cột mới TIEU_CHI ở cuối sheet GIAO_VIEC (cột W), nên **phải chạy `nangCap`**. Làm đúng thứ tự:
1. Tạo một bản sao Google Sheets. Kiểm tra cột W của GIAO_VIEC đang trống.
2. **Apps Script:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S.
3. Chọn hàm `nangCap` ở thanh trên, bấm **Chạy**. Nhật ký thực thi ghi "thêm cột TIEU_CHI" là được. Chạy lại không sao.
4. Triển khai phiên bản mới như mục B. Chưa chạy `nangCap` mà đã triển khai thì app báo thiếu cột và chưa giao việc được.
5. **GitHub sau cùng:** Add file → Upload files, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
6. Tải lại web bằng Ctrl+F5, tải file mẫu mới. File mẫu cũ vẫn import được.

Quay lại bản cũ thì giữ nguyên cột TIEU_CHI, bản cũ không dùng tới nên vẫn chạy.

## A. Đưa lên GitHub
1. Mở file trong repo, bấm biểu tượng bút chì. Hoặc dùng **Add file → Upload files** như trên.
2. **Ctrl+A** rồi dán nội dung mới, bấm **Commit changes** vào `main`.
3. Cloudflare → **Deployments**: chờ bản mới báo **Ready**. Nếu báo lỗi có tên file và "dán thiếu hoặc dán chồng", dán lại file đó; web vẫn chạy bản cũ trong lúc này.
4. Tải lại web bằng Ctrl+F5.

## B. Cập nhật Apps Script bằng tay
1. Dán file đã sửa (`Code.gs`, `Css`, `Java` hoặc `Index`), nhớ Ctrl+A trước khi dán, rồi Ctrl+S.
2. **Triển khai → Quản lý các tùy chọn triển khai → bút chì → Phiên bản mới → Triển khai.**
3. Không chọn "Tùy chọn triển khai mới", vì link sẽ đổi và phải sửa lại `GAS_URL`.

## C. Tự động cập nhật Apps Script (làm một lần)
1. Bật Apps Script API tại https://script.google.com/home/usersettings
2. Máy cài Node.js, chạy `npm i -g @google/clasp@2.4.2` rồi `clasp login` bằng tài khoản chủ file.
3. GitHub → Settings → Secrets and variables → Actions, tạo:
   - `CLASPRC_JSON`: nội dung file `.clasprc.json` trong thư mục người dùng
   - `SCRIPT_ID`: ID tập lệnh ở Cài đặt dự án
   - `DEPLOYMENT_ID`: mã triển khai (đoạn giữa `/s/` và `/exec` của link)
4. Sửa thử một file, xem tab **Actions** báo xanh.

Khi đã bật C, chỉ sửa mã trên GitHub. Sửa trực tiếp trong Apps Script sẽ bị ghi đè.

## Nếu bản mới bị lỗi
- Cloudflare: **Deployments** → chọn bản trước → **Rollback**. Sau đó sửa mã trên GitHub, nếu không lần build sau lại lỗi.
- Apps Script: sửa triển khai, chọn lại phiên bản cũ.
- Trước khi đổi cấu trúc sheet, tạo một bản sao Google Sheets.
