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

## Đợt 18: chi phí nhân công
Có sheet mới CAI_DAT. Không đổi cột của các sheet khác.
1. **Apps Script:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S.
2. Chọn hàm `nangCap`, bấm **Chạy**. Nhật ký ghi "CAI_DAT: vừa tạo" là được.
3. Trên Google Sheets, mở sheet CAI_DAT, nhập chi phí một ngày công 8 giờ vào ô **B2**. Không ghi số này vào file mã, vì repo GitHub đang công khai.
4. Triển khai phiên bản mới như mục B.
5. **GitHub sau cùng:** kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
6. Tải lại web bằng Ctrl+F5, đăng nhập bằng Admin hoặc Quản lý để xem.

## Đợt 19: giờ còn lại, LSX tháng, định mức
Bản này gồm cả đợt 18. Có sheet mới DINH_MUC, nên **phải chạy `nangCap`**. Làm đúng thứ tự:
1. Tạo một bản sao Google Sheets.
2. **Apps Script:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S.
3. Chọn hàm `nangCap`, bấm **Chạy**. Nhật ký ghi "DINH_MUC: vừa tạo" là được. Chạy lại không sao, sheet Data_Kế hoạch không bị đụng tới.
4. Sheet CAI_DAT: ô **B2** là chi phí một ngày công 8 giờ (bỏ qua nếu đã nhập). Dòng **DON_GIA_GIO_DM** là số đồng một giờ dùng để đổi định mức ra giờ: nhập đúng đơn giá đang dùng ở Data_Kế hoạch. Để trống thì app lấy B2 chia 8.
5. Sheet DINH_MUC: chép cột A đến J của Data_Kế hoạch, dán vào A2 bằng **Ctrl+Shift+V** (chỉ dán giá trị). Cột K (TO) ghi tên tổ, nhiều tổ cách nhau dấu phẩy; để trống thì lấy tổ ở KE_HOACH. Hoặc sau khi triển khai, vào Kế hoạch, thẻ "LSX theo tháng, định mức", tải file mẫu rồi import.
6. Triển khai phiên bản mới như mục B.
7. **GitHub sau cùng:** kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần. Không ghi đơn giá vào các file này.
8. Tải lại web bằng Ctrl+F5.

Quay lại bản cũ thì giữ nguyên sheet DINH_MUC và CAI_DAT, bản cũ vẫn chạy.

## Đợt 20: chi phí định mức, chi phí theo LSX
Không đổi cột Sheet, không cần chạy `nangCap` (đợt 19 đã chạy rồi).
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. Sheet CAI_DAT: kiểm tra dòng **DON_GIA_GIO_DM** đã có đơn giá giờ. Để trống thì app lấy ô B2 chia 8.
3. **GitHub sau:** từ thư mục trên máy, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
4. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, đăng nhập bằng Admin hoặc Quản lý, mở Dashboard.

Quay lại bản cũ thì không phải sửa gì trên Sheet.

## Đợt 21: nút loại trừ Quản lý, Admin, Leader; số nhân sự đã giao
Không đổi cột Sheet, không cần chạy `nangCap`.
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub sau:** từ thư mục trên máy, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, mở Dashboard. Không thấy nút loại trừ là Apps Script chưa có bản mới.

## Đợt 22: chọn số dòng mỗi trang
Không đổi `Code.gs`, không đổi cột Sheet, không cần chạy `nangCap`. Chưa dán đợt 21 thì dán cả `Code.gs`.
1. **Apps Script:** dán lại `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub:** từ thư mục trên máy, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5. Ô "Mỗi trang" nằm cuối các danh sách có trên 25 dòng.

## Đợt 23: xem từ ngày đến ngày, chi tiết LSX, thời gian thực hiện so với định mức
Không đổi cột Sheet, không cần chạy `nangCap`. Bản này gồm cả đợt 22.
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub sau:** từ thư mục trên máy, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, kể cả cửa sổ app đã cài.

## Đợt 24: báo vắng
Bản này gồm cả đợt 23. Có sheet mới VANG_MAT, nên **phải chạy `nangCap`**. Làm đúng thứ tự:
1. Tạo một bản sao Google Sheets.
2. **Apps Script:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S.
3. Chọn hàm `nangCap`, bấm **Chạy**. Nhật ký ghi "VANG_MAT: vừa tạo" là được. Chạy lại không sao, các sheet khác giữ nguyên.
4. Triển khai phiên bản mới như mục B. Chưa chạy `nangCap` thì app vẫn chạy, chỉ chưa báo vắng được.
5. **GitHub sau cùng:** từ thư mục trên máy, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
6. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, kể cả cửa sổ app đã cài. Mở Giao việc, thẻ **Báo vắng**.

Quay lại bản cũ thì giữ nguyên sheet VANG_MAT, bản cũ không dùng tới nên vẫn chạy, nhưng người vắng lại giao việc được.

## Đợt 25: tách cột NHOM và TO, KPI theo tổ
Bản này gồm cả đợt 23, 24. Có đổi cột, nên **phải chạy `nangCap`**. Nên làm lúc ít người dùng, vì từ bước 3 đến hết bước 4 bản đang chạy sẽ báo lỗi khi báo vắng và import định mức. Làm đúng thứ tự:
1. Tạo một bản sao Google Sheets.
2. **Apps Script:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S.
3. Chọn hàm `nangCap`, bấm **Chạy**. Hàm đổi tiêu đề TO thành NHOM ở KE_HOACH, GIAO_VIEC, DINH_MUC, VANG_MAT, thêm cột TO cuối GIAO_VIEC và điền tổ cho việc cũ theo tổ hiện tại. Không cần sửa tay tiêu đề nào. Nếu báo "Chưa có gì bị đổi" thì sửa cột được nêu rồi chạy lại. Chạy lại không sao.
4. **Triển khai phiên bản mới ngay** như mục B.
5. Đọc nhật ký của `nangCap`: người chưa có tổ, nhóm nằm ở nhiều tổ thì sửa ở cột K của NHAN_SU hoặc ở Thiết lập phân quyền.
6. **GitHub sau cùng:** từ thư mục trên máy, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
7. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, kể cả cửa sổ app đã cài. Mở Dashboard, bảng **KPI**.

Nên điền đủ cột TO trong NHAN_SU trước bước 3, vì tổ của việc cũ được chép tại lúc đó và không tự đổi về sau.

Quay lại bản cũ: dán lại ba file cũ, đổi tiêu đề NHOM về TO ở ba ô NHAN_SU J1, DINH_MUC K1, VANG_MAT F1 (bản cũ kiểm tra ba ô này), rồi triển khai lại. Cột TO mới để nguyên, bản cũ không dùng tới.

## Đợt 26: các tổ trên một hàng
Chỉ đổi giao diện, không đổi cột Sheet, không cần chạy `nangCap` (nếu đang chạy đợt 25).
1. **Apps Script:** dán lại `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub:** kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, mở Dashboard, kéo xuống khối chi tiết theo tổ.

## Đợt 27: khóa nội dung công việc, kế hoạch theo nhóm trong file mẫu
Bản này gồm cả đợt 26. Không đổi cột Sheet, không cần chạy `nangCap` (nếu đang chạy đợt 25 hoặc 26).
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub ngay sau đó:** kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần. Giữa hai bước, trang cũ gõ tiêu chí ngoài danh mục sẽ bị báo lỗi.
3. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, tải file mẫu giao việc mới. File mẫu cũ vẫn import được, nhưng cột TIEU_CHI phải theo danh mục.

## Đợt 28: giờ và chi phí ở Giao việc, cột DINH_MUC_PHUT, Manager và Sub-leader
Bản này gồm cả đợt 26, 27 (cần đang chạy đợt 25 trở lên). Có thêm cột và đổi tên vai trò, nên **phải chạy `nangCap`**. Làm đúng thứ tự:
1. Tạo một bản sao Google Sheets.
2. **Apps Script:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S.
3. **Triển khai phiên bản mới** như mục B. Làm trước `nangCap`, vì bản mới đọc được cả `Quản lý` và `Manager`, còn bản cũ không hiểu `Manager`.
4. Chọn hàm `nangCap`, bấm **Chạy**. Hàm đổi `Quản lý` thành `Manager` ở cột VAI_TRO, thêm Manager, Sub-leader vào danh sách thả xuống nếu có, và thêm cột L **DINH_MUC_PHUT** ở DINH_MUC. Nếu báo "Chưa có gì bị đổi" thì sửa cột được nêu rồi chạy lại. Chạy lại không sao.
5. **GitHub ngay sau đó:** kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần. Trong lúc chờ, không sửa vai trò ở Thiết lập phân quyền trên web cũ.
6. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5.
7. Nhập số phút ở cột L của DINH_MUC: phút của cả dòng, đã gồm hết SO_LUONG. App tự cộng các dòng cùng LSX. Dòng để trống thì tạm đổi từ TONG_DINH_MUC.
8. Ở Thiết lập phân quyền, chọn Sub-leader (nhóm trưởng) cho người cần, và kiểm tra người đó đã có nhóm.

Quay lại bản cũ: trong NHAN_SU đổi `Manager` về `Quản lý`, `Sub-leader` về `Leader`, rồi dán lại ba file cũ và triển khai lại. Cột L để nguyên, bản cũ không đọc tới; riêng import định mức của bản cũ có thể cần bỏ cột L nếu báo lỗi tiêu đề.

## Đợt 29: bắt buộc chọn nội dung công việc
Bản này gồm cả đợt 28. **Chưa đưa đợt 28 lên** thì làm theo các bước của đợt 28 ở trên với các file này, gồm cả chạy `nangCap`. Đã chạy đợt 28 rồi thì không cần `nangCap`:
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub ngay sau đó:** kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5, tải file mẫu giao việc mới. File mẫu cũ vẫn dùng được nếu có cột TIEU_CHI và đã điền nội dung cho các dòng LSX.

## Đợt 30: số phút và giờ tự động khi giao việc
Bản này gồm cả đợt 28 và 29. `Code.gs` giống hệt đợt 29. **Chưa đưa đợt 28 hoặc 29 lên** thì làm theo các bước của đợt đó ở trên với các file này. Đã đưa đợt 29 lên rồi thì không cần dán `Code.gs`, không cần `nangCap`:
1. **GitHub:** kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần. Chờ Cloudflare báo xong, tải lại web bằng Ctrl+F5.
2. **Apps Script (nếu còn dùng link /exec):** dán lại `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.

Cột Định mức theo LSX lấy từ cột L DINH_MUC_PHUT của sheet DINH_MUC. LSX chưa nhập thì hộp ghi "Chưa có định mức", trừ khi dòng có TONG_DINH_MUC.

## Đợt 32: tối ưu tốc độ, xóa code thừa
Bản này gồm cả đợt 30. Không cần chạy `nangCap` nếu đã chạy ở đợt 28, không đổi cột Sheet, không đổi cách dùng.
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub sau:** Add file → Upload files, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Tải lại web bằng Ctrl+F5.

## Đợt 33: chữ theo mẫu, giờ nối tiếp, công tắc tự động bắt đầu
Bản này gồm cả đợt 30 và 32. Không đổi cột Sheet. Không bắt buộc chạy `nangCap`: lần đầu bật công tắc, app tự thêm hai dòng TU_DONG_BAT_DAU vào sheet CAI_DAT.
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub sau:** Add file → Upload files, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Tải lại web bằng Ctrl+F5.
4. Công tắc đang Off. Bật ở menu Giao việc, cạnh tiêu đề bảng, bằng tài khoản Admin hoặc Manager.

## Đợt 34: công tắc tự động bắt đầu | kết thúc theo lần giao và theo dòng đang lọc
Bản này gồm cả đợt 33. Không đổi cột Sheet, không cần chạy `nangCap`.
1. **Apps Script trước:** dán lại `Code.gs`, `Css`, `Java`, bấm Ctrl+S, rồi triển khai phiên bản mới như mục B.
2. **GitHub sau:** Add file → Upload files, kéo thả thư mục `src`, `BAN_DO_MA.md`, `HUONG_DAN_CAP_NHAT.md`, rồi Commit changes một lần.
3. Tải lại web bằng Ctrl+F5.
4. Công tắc chung của đợt 33 không còn tác dụng. Việc đã giao trước đó đều đang Off: lọc rồi bật ở bảng Giao việc nếu cần.

## Đợt 35: hộp Giao việc theo mẫu
Không chạy `nangCap`.
1. **Apps Script:** dán lại `Css`, `Java`, triển khai như mục B. Chưa dán đợt 34 thì dán thêm `Code.gs`.
2. **GitHub:** Upload files, kéo thả thư mục `src` và hai file .md, Commit changes.
3. Tải lại web bằng Ctrl+F5.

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
