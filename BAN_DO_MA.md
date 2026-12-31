# Bản đồ mã nguồn: Hệ thống giao việc
Gửi file này (kèm file cần sửa) ở đầu mỗi lần nhờ cập nhật.

## 1. Tổng quan
- **Mục đích:** Leader giao việc cho người trong nhóm, nhân viên bấm giờ bắt đầu và kết thúc; ghi nhận mỗi nhân viên làm công việc gì, trên lệnh sản xuất (LSX) nào, vào ngày nào; tổng hợp theo ngày, công việc và người.
- **Đơn vị dùng:** Phòng cung ứng vật tư, THACO (theo màn hình đăng nhập).
- **Đơn vị dữ liệu:** một dòng GIAO_VIEC = một việc giao cho một người trong một ngày, gồm cả kết quả. Việc tự ghi ngoài việc được giao cũng là một dòng GIAO_VIEC, cột NGUON ghi `Tự ghi`: một người + một công việc (+Add LSX ghi "Sản xuất") + một LSX (+ Add Công việc để trống) + một ngày. Giao diện gọi là "lượt giao việc".
- **Người nhập:** Leader, Manager, Admin giao việc kèm tiêu chí hoàn thành; nhân viên chỉ ghi giờ, tiến độ, ghi chú và báo hủy việc được giao cho mình. +Add LSX và + Add Công việc (ghi việc ngoài việc được giao) là hai quyền riêng `theolsx`, `theoviec`, bật cho từng tài khoản ở Thiết lập phân quyền. Kế hoạch (`kehoach`) và Thiết lập nhân sự (`nhansu`) cũng là quyền cấp thêm.

| Vai trò | Được làm |
|---|---|
| User | Có sẵn: Việc cần làm, Thống kê. Cấp thêm: Dashboard, +Add LSX, + Add Công việc, Kế hoạch. Xem được việc và dữ liệu của cả nhóm mình, chỉ sửa việc của mình. Chưa có nhóm thì chỉ thấy mình |
| Leader | Tổ trưởng. Như User, có sẵn thêm: Dashboard; giao, sửa, xóa việc, bấm giờ giúp, duyệt hủy, báo vắng cho người cùng nhóm (cần đã gán nhóm); import (giao việc, bắt đầu việc, kết thúc việc) cần thêm quyền `import`; thêm nhân sự vào nhóm mình cần quyền `nhansu`; Kế hoạch cần quyền `kehoach`. Không sửa, xóa việc giao đã hoàn thành; việc tự ghi thì được |
| Sub-leader | Nhóm trưởng. Quyền đúng như Leader (tổ trưởng), trong phạm vi nhóm của mình; cũng cần đã gán nhóm. Trong mã, `u.leader` và `laTruong` gồm cả hai vai trò. Chỗ nào trong tài liệu này ghi quyền của Leader thì Sub-leader cũng vậy |
| User có `xemtatca` | Xem dữ liệu mọi người trong các menu được cấp |
| Manager | Tên cũ là Quản lý (đổi ở đợt 28; Sheet còn ghi `Quản lý` thì mã vẫn đọc là Manager). Toàn quyền như Admin, trừ: không đổi tài khoản Admin, không cấp vai trò Admin. Phải có mật khẩu do Admin cấp, không đăng nhập lần đầu bằng MSNV |
| Admin | Mọi menu, xem mọi người, quản lý tài khoản. Không tự sửa tài khoản mình ở Thiết lập phân quyền |

## 2. Luồng chạy
- **Link chính:** Trình duyệt → Cloudflare Worker (`POST /api`) → Apps Script `doPost` → Google Sheets. Đường dẫn khác trả file trong `public/`.
- **Link Apps Script (/exec):** `doGet` trả Index, trong đó `nhung_` chèn sẵn Css và Java; giao diện gọi thẳng `google.script.run`.
- **Ghép giao diện:** Index.html chỉ là khung, có hai dòng `<?!= nhung_('Css') ?>` và `<?!= nhung_('Java') ?>`. Apps Script chèn lúc mở trang; Cloudflare chèn lúc build bằng `ghep.mjs`. Hai bên ra cùng một trang.
- `run()` trong Java.html tự chọn đường: có `google.script` thì gọi thẳng, không thì gọi `/api`.
- Gửi: `{fn:'login'|'api', a:[...]}`. Nhận: `{data}` hoặc `{error}`.
- Web app chạy bằng quyền chủ file, ai có link cũng mở được (`ANYONE_ANONYMOUS`). Mọi kiểm tra quyền phải nằm trong Code.gs.

## 3. File
| File | Vai trò |
|---|---|
| src/Code.gs | Xử lý dữ liệu, đăng nhập, phân quyền |
| src/Index.html | Khung trang, chỉ có thẻ mở đầu và hai dòng chèn Css, Java. Hầu như không phải sửa |
| src/Css.html | Toàn bộ kiểu dáng, nằm trong một thẻ `<style>` |
| src/Java.html | Toàn bộ mã giao diện (JavaScript), nằm trong một thẻ `<script>`. Đuôi là .html vì Apps Script chỉ nhận .gs và .html |
| ghep.mjs | Cloudflare chạy trước mỗi lần triển khai: ghép ba file trên thành `public/index.html`; dán thiếu hoặc dán chồng Index, Css, Java thì dừng và báo tên file. Không kiểm tra Code.gs |
| anh/ | Ảnh dùng chung: icon cài ứng dụng (`icon-…png`, `icon-day-512.png` cho Android cắt tròn, `icon-iphone-180.png`), icon tab trình duyệt (`tab-…png`), nền đăng nhập, `manifest.webmanifest` (tên, icon, màu khi cài). `ghep.mjs` chép vào `public/anh/`, thiếu file thì dừng và báo tên |
| src/appsscript.json | Cấu hình web app: múi giờ, V8, quyền chạy và truy cập |
| worker.js | Nhận `POST /api`, còn lại trả file giao diện |
| functions/api.js | Được worker.js gọi; chuyển tiếp yêu cầu sang `GAS_URL` |
| wrangler.jsonc | Cấu hình Cloudflare, có dòng `build` để chạy `ghep.mjs` |
| .github/workflows/deploy.yml | Mỗi lần đẩy lên `main`: đẩy `src/` lên Apps Script và triển khai. Cần 3 secret, hiện chưa dùng |
| HUONG_DAN_CAP_NHAT.md | Các bước cập nhật, tự động hóa và quay lại bản cũ |

`public/` được tạo lúc build, không có trong thư mục mã.

## 4. Triển khai đang dùng
- Web: https://quantri-nhancong.thckphongkhovattu.workers.dev/
- Repo: thckphongkhovattu/Quantri_nhancong, nhánh main
- Build command: `mkdir public && cp src/Index.html public/index.html` (giữ nguyên; `ghep.mjs` chạy sau và ghi đè file này)
- Deploy command: `npx wrangler deploy`
- Secret trên Cloudflare: `GAS_URL` (link /exec, không ghi vào repo)
- Apps Script: cập nhật bằng cách dán mã tay (HUONG_DAN_CAP_NHAT.md, mục B). Chưa dùng `deploy.yml`; nếu chưa tạo 3 secret thì tab Actions báo đỏ sau mỗi commit, không ảnh hưởng web.
- Google Sheets: 9.QTNC_Kho vật tư

## 5. Code.gs
| Nhóm | Hàm |
|---|---|
| Hằng, tiện ích | `LOAI_`, `TT_`, `COT_GV_`, `con_` (dòng chưa xóa), `conLam_` (chưa xóa, chưa hủy), `NGHI_TRUA_` (giờ nghỉ trưa, sửa ở đây), `TZ`, `ADMIN`, `sh`, `rows`, `fmt`, `uid`, `safe`, `chu_` (chữ sạch, cắt độ dài), `hoa_` (bỏ khoảng trắng, viết hoa), `homNay_`, `kiemNgay_` (kiểm tra khoảng ngày), `ke_` (liệt kê tối đa 20 mục cho LOG), `ymd_`, `hash_`, `log`, `ma` (chuẩn hóa MSNV) |
| Cổng vào | `doGet`, `nhung_` (chèn Css, Java), `doPost` (chỉ cho `login`, `api`) |
| Chạy tay, chỉ chủ file | `setup`, `capLaiMatKhauAdmin`, `nangCap` (đổi tiêu đề TO cũ thành NHOM, thêm cột TO ở NHAN_SU và GIAO_VIEC, sheet GIAO_VIEC hoặc cột còn thiếu, chép DATA sang GIAO_VIEC bằng `chepDATA_`, tiêu đề LOG, cột còn thiếu ở cuối DINH_MUC, đổi vai trò Quản lý thành Manager, vai trò trong danh sách thả xuống; cố định dòng và cột; chạy lại không sao), kiểm tra bằng `laChuFile_` |
| Tài khoản, phiên | `VAI_TRO_`, `docVT_` (đọc vai trò từ Sheet; mọi chỗ xét vai trò dùng `u.vt`, `u.full`, `u.leader`), `taiKhoan`, `dsTK_`, `bangTK_` (mọi tài khoản), `find_`, `pub`, `phien`, `login(msnv, pass, tb)`, `doiMK_` |
| Phân quyền | `dsTaiKhoan_`, `timTK_`, `capMK_`, `suaTK_` |
| Sửa tay trên Sheet | `onEdit` (Google tự gọi), `onOpen` (menu Giao việc), `dongBoLai` (tính lại cả sheet), `dongBo_` (bổ sung ID, tên, nhóm, số phút, trạng thái cho các dòng), `chuan_` (đưa dòng vừa đọc về đúng dạng, chỉ trong bộ nhớ), `tienDo_`, `tron_`, `khop_`, `donDaXoa` (menu Dọn các dòng Đã xóa: xóa hẳn dòng cũ còn trạng thái đó, có hỏi lại), `ban_`, `tangBan_` (số bản dữ liệu, để trang đang mở biết mà tải lại) |
| Nhân sự | `coNhanSu_`, `cacTo_`, `nhanSu_`, `themNV_`, `dongTrong_`, `tenMoi_` (tên hiển thị theo NHAN_SU) |
| Tiêu chí | `chuTC_` (làm sạch, tối đa 500 ký tự), `tieuChiSan_` (nội dung có sẵn của một công việc: cột C của CONG_VIEC, không có thì chính tên công việc), điền ở `kiemGiao_` và `dongBo_`. Kiểm tra theo danh mục: `kiemND_` (mọi chỗ nhận tiêu chí phải qua hàm này), `docND_` (tách chuỗi thành các nội dung), `mauND_`, `gonND_`, `laKhac_` |
| Kế hoạch | `KHOA_CV_` (lời báo danh mục công việc đã khóa), `thayKH_` (ai thấy LSX của nhóm nào; mọi chỗ trả hoặc nhận LSX phải qua hàm này), `coKeHoach_`, `dsKeHoach_`, `kiemLSX_`, `themKeHoach_` (thêm tay và import), `suaKeHoach_` (sửa, xóa LSX), `danhSTT_`, `demGiao_` |
| Khung giờ, kế hoạch tháng, định mức | `KHUNG_` (khung giờ, giờ nghỉ; sửa ở đây), `HIEU_SUAT_`, `COT_DM_`, `docThang_`, `docSo_`, `docTien_`, `tongDM_`, `cacToDM_`, `docDM_`, `lsxThang_` (LSX cả tháng, lọc theo quyền), `donGiaGio_`, `khThang_` (mọi LSX của tháng, chỉ dùng trong máy chủ), `tinhLSX_` (giờ giao, giờ thực hiện, tình trạng của mọi LSX trên cả app; mọi nơi so định mức theo giờ phải qua hàm này), `chiTietLSX_`, `dinhMucLSX_`, `boDM_` (gọi sau khi giờ đã giao đổi), `doanDK_`, `phutDK_` (phút dự kiến, chia đều phần trùng giờ), `canDoi_`, `themDinhMuc_` |
| Đọc KE_HOACH, GIAO_VIEC theo khoảng ngày | `docNgay_(ten, cot, tu, den)`, mỗi dòng có thêm `r.dong` là số dòng trong sheet; `docCacNgay_` (vài ngày rời nhau), `docLai_` (đọc lại khi có người xóa dòng giữa hai lần đọc) |
| Xóa dòng | `xoaDong_(s, dong)`: xóa hẳn các dòng, gọi trong `khoa_`; mọi chỗ xóa dòng phải qua hàm này |
| Giao việc | `sheetGV_`, `khoa_`, `timGiao_` (tìm theo ID), `docTheoID_` (đọc nhiều dòng theo ID), `gon_`, `dsGiao_`, `kiemGiao_` (kiểm tra chung cho giao, import, sửa), `giao_`, `suaDuoc_`, `suaGiao_`, `xoaGiao_`, `batDau_` (import bắt đầu), `ketThuc_` (import kết thúc và báo hủy), hai hàm này dùng chung `kiemTep_` (quyền, số dòng) và `timViecTep_` (tìm việc theo ID hoặc nội dung), `danhDau_` (đọc ô đánh dấu x), `luotGiao_` (khóa của một lần giao), `lanGiao_` (các lần giao của từng LSX, tính từ LUC_GIAO), `ghiGiao_`, `duyetHuy_`, `choHuy_` (ngày khác có yêu cầu hủy) |
| Báo vắng | `COT_VANG_`, `sheetVang_`, `vang_` (các đợt vắng trong khoảng ngày; mọi nơi cần biết ai vắng phải qua hàm này), `vangCua_`, `traVang_` (trả cho trang, không kèm lý do), `chuVang_`, `vnNgay_`, `loiVang_`, `viecVang_` (việc chưa bắt đầu của người vắng), `dsVang_`, `timVang_`, `themVang_` (thêm, sửa), `xoaVang_`, `dienVang_` (điền ID, tên, nhóm khi sửa tay). Chặn giao ở `kiemGiao_`, bỏ khỏi giờ đã giao ở `tinhLSX_` |
| Việc cần làm | `cuaToi_`, `capNhat_` (giờ, tiến độ, ghi chú, báo hủy, rút lại; một hoặc nhiều việc), `dienGio_` (điền giờ, tiến độ; chặn kết thúc dưới 100% không ghi chú), `tdGui_`, `phutCong_` (trừ nghỉ trưa), `congNgay_`, `homQua_`, `quaDem_` |
| Đổi nhiều việc một lần | `doiNhieu_` (khóa, đọc, đổi, ghi), `timNhieu_` (tìm theo ID), `ghiKQ_` (chỉ ghi từ cột BAT_DAU trở đi của dòng đã đổi) |
| Tự động bắt đầu, kết thúc theo giờ giao | `tuDong_` (được `api`, `manDau_` gọi; bộ nhớ tạm `tubd` giữ thời điểm cần xem lại nên bình thường không đọc sheet), `ghiTuDong_` (ghi giờ một dòng, `giao_` cũng gọi), `choKT_` (việc nào tự kết thúc được), `lucGiao_`, `lucKetThuc_` (hai thời điểm dự kiến), `datTuDong_` (bật, tắt cho các dòng đang lọc), `quenTBD_` (gọi khi việc có thể trở lại chưa bắt đầu), `banTrang_` (số bản gửi cho trang); trang: `veTuDong` (công tắc ở bảng), `#tubd` trong `hopGiao` |
| Danh mục có nhớ tạm 2 phút | `nho_` (quá 30.000 ký tự thì chia nhiều phần, vì Google giới hạn 100 KB mỗi mục), `viec_`, `keHoach_`; `bangKH_`, `bangViec_`, `bangLoai_` (bảng tra nhanh khi kiểm tra dòng nhập) |
| Ghi GIAO_VIEC | `themGV_` (thêm dòng một lần, tự thêm dòng trống), `idGV_`, `ngayGV_`; việc tự ghi: `khoaDong_`, `phanLoai_` (so trùng, việc đã giao, chồng giờ), `ghi_` |
| Giờ | `gioDung_`, `gioO_`, `phutNgay_`, `soPhut_`, `loiGio_` |
| Tổ báo cáo | `cacToBC_` (tên các tổ), `toCuaNhom_`, `motTo_` (tổ của nhóm nếu chỉ có một), `themGV_` (ghi dòng GIAO_VIEC kèm tổ lúc giao) |
| Quyền | `SAN_` (có sẵn theo vai trò), `QUYEN_` (cấp thêm được), `to_` (so tên nhóm), `vaiTro_`, `coGiao_`, `coImport_`, `nhapKQ_` (quyền `theolsx`, `theoviec`), `cungTo_`, `quanLy_` (toàn quyền hoặc cùng nhóm); báo lỗi khi thiếu quyền: `need_`, `canGiao_`, `canImport_`, `canNhanSu_`, `canKeHoach_`, `canQuyen_` |
| Màn hình đầu, báo cáo, tự ghi, import | `manDau_`, `form_`, `luu_`, `baoCao_`, `caiDat_` (đọc CAI_DAT một lần, truyền cho `chiPhi_`, `donGiaGio_`), `chiPhi_`, `chiPhiLSX_` (định mức, giờ cả LSX), `phutLam_` (phút làm thật, cùng quy tắc với `doanLam`, `chiaPhut` của trang: sửa một bên thì sửa cả hai), `nhom_`, `nhap_` |
| Nghiệp vụ | `api(token, action, p)`: kiểm tra phiên rồi gọi hàm theo bảng `VIEC_` (action → hàm). Action không có trong bảng thì báo "Yêu cầu không hợp lệ." |

| action | Tham số | Quyền | Trả về |
|---|---|---|---|
| thoat | | | true, hủy phiên |
| doiMK | cu, moi | đã đăng nhập | true |
| toi | | đã đăng nhập | thông tin tài khoản mới nhất (nút Làm mới dùng) |
| cuatoi | ngay | có sẵn | list: việc của mình trong ngày, kèm việc hôm trước còn dở hoặc qua đêm; to: {nv, list} người và việc cùng nhóm trong ngày |
| capnhat | viec [{id, dong}], lam (`bd`, `kt`, `gio`, `td`, `gc`, `huy`, `rut`), kèm bd, kt / td / gc / lyDo (`kt`, `gio`, `td` nhận kèm td, gc); giup (true: Leader bấm `bd`, `kt` giúp) | có sẵn, đúng người được giao; giup cần quyền giao việc, đúng nhóm | list (việc làm được), loi [[id, lý do]] |
| duyethuy | viec [{id, dong}], duyet (true: hủy, false: giữ việc), lyDo | quyền giao việc, đúng nhóm | list, loi |
| dsgiao | ngay (LSX của ngày này), tu, den (khoảng ngày của list, tối đa 31 ngày; trống thì chỉ ngay), moi | quyền giao việc | tu, den, list, nv, viec, lsx, thang (LSX cả tháng), cacTo, choHuy [[ngày ngoài khoảng, số việc chờ duyệt hủy]] |
| giao | dong [[số dòng, ngày, MSNV, LSX, công việc, loại giờ, bắt đầu, kết thúc, ghi chú, nội dung công việc (bắt buộc, trong danh mục; null: lấy nội dung có sẵn của công việc, việc theo LSX thì báo lỗi), nội dung khác (cột NOI_DUNG_KHAC của file import)]], thu, tep (true: import) | quyền giao việc; tep cần quyền import | luu hoặc moi, trung, loi, list |
| suagiao | id, dong, moi (một dòng như `giao`), bd, kt, td, gcnv | quyền giao việc, đúng nhóm | dòng mới |
| xoagiao | ids | quyền giao việc, đúng nhóm | xoa |
| vang | tu, den, moi | quyền giao việc | coSheet (false: chưa chạy `nangCap`), list các đợt vắng (Leader: nhóm mình), nay, nv, cacTo |
| baovang | nv [MSNV], tu, den, lyDo, huy (true: hủy việc chưa bắt đầu), thu (true: chỉ kiểm tra), id (có: sửa đợt đó) | quyền giao việc, đúng nhóm | luu hoặc moi, loi, chua (số việc chưa bắt đầu), lam (số việc đang làm), huy, ban, lan |
| xoavang | id | quyền giao việc, đúng nhóm | xoa, ban |
| form | ngay, moi (true: đọc lại sheet) | theolsx hoặc theoviec | viec, lsx, xong {lsx, viec}: tên các mục mình đã kết thúc trong ngày |
| luu | ngay, kieu (`lsx`/`viec`), dong [{ten, bd, kt, loai}] | theolsx hoặc theoviec theo kieu | luu, trung, giao (tên việc đã được giao, không ghi), khac (tên dòng đã có nhưng khác giờ), chong [[số dòng, nội dung]], thieu |
| data | view, tu, den | quyền ghi ở `view` | giao (GIAO_VIEC, `tg`: việc tự ghi), nv (`ql`: Admin, Manager hoặc Leader; dsgiao cũng có), tong; cp: chi phí một ngày công, chỉ trả cho Admin, Manager (0 là chưa nhập); với `dashboard` thêm gia (đơn giá giờ), lsx [{k, ten, dm, sp, co, phut, phutNV}]: định mức, giờ cả LSX, giờ của riêng User, cũng chỉ Admin, Manager |
| nhom | | quyền import | msnv, ten của người được phép import |
| nhap | kieu, dong [[số dòng, ngày, MSNV, giá trị, bắt đầu, kết thúc, loại giờ]], thu (true: chỉ kiểm tra) | quyền import và quyền của mục | luu hoặc moi, trung, khac (số dòng), chong, loi [[số dòng, lý do]] |
| users | | Admin, Manager | danh sách tài khoản |
| ban | | có phiên | số bản dữ liệu; không đọc sheet nào |
| ketthuc | dong [[số dòng, ID, ngày, MSNV, LSX, công việc, loại giờ, dự kiến bắt đầu, bắt đầu, kết thúc, tiến độ, ghi chú, báo hủy, nguyên nhân hủy]], thu | giao việc và import | luu hoặc moi, huy (số việc báo hủy), duoi (số việc dưới 100%), trung, loi, list |
| batdau | dong [[số dòng, ID, ngày, MSNV, LSX, công việc, loại giờ, dự kiến bắt đầu, bắt đầu]], thu | giao việc và import | luu hoặc moi, trung (đã có giờ bắt đầu), loi, list |
| nhansu | | `nhansu` | cacTo, nv [{msnv, ten, to, vaiTro, active, coMK}] |
| themnv | msnv, ten, to (chỉ Admin, Manager) | `nhansu` | msnv, ten, to, chuyen (true: người đã có, vừa đưa vào nhóm) |
| kehoach | tu, den (tối đa 92 ngày) | `kehoach` | lsx [{dong, d, lsx, moTa, to, loai, giao}], viec, cacTo |
| kehoachthem | lsx [{so, ngay, lsx, moTa, to, loai}], viec [{so}] (từ file mẫu cũ, luôn báo lỗi), thu, tep | `kehoach` | lsx (số dòng thêm), viec (luôn 0), trung, loi |
| kehoachsua | kieu (`lsx`; `viec` bị từ chối), dong, cu (nội dung đang thấy), moi hoặc xoa, chac | `kehoach` | xong, doi; hoặc dung (số việc đang dùng mã, chờ xác nhận) |
| candoi | thang (`2026-12`), moi | giao việc hoặc `kehoach` | list [{lsx, moTa, to, sp, sl, dm, phut (đã giao), lam (thực hiện), tt (0 chưa giao, 1 chưa đủ, 2 đủ, 3 vượt), giao theo nhóm, ghi: nhóm chỉ có việc tự ghi}], giờ tính bằng phút trên mọi nhóm; chung (số tổng cả app, mọi người nhận như nhau); cacTo; tien, gia chỉ trả cho Admin, Manager |
| candoict | thang, lsx | như candoi, LSX phải là LSX được thấy | list các việc của LSX trong tháng (toàn quyền: mọi nhóm, còn lại: nhóm mình), thêm toNay, pd (phút dự kiến), pl (phút làm thật) |
| dmuc | thang, lsx [mã] | đã đăng nhập | dm {mã: [định mức, giao, thực hiện, tt]}, phút, không có tiền; nhớ tạm 2 phút |
| dinhmuc | dong [[số dòng, các cột COT_DM_]], thu | Admin, Manager | số dòng thêm, trung, loi |
| capMK | msnv | Admin, Manager | temp |
| sua | msnv, vaiTro, to, active, quyen[] | Admin, Manager | |

Các action `cuatoi`, `dsgiao`, `giao`, `suagiao`, `xoagiao`, `duyethuy`, `form`, `data`, `kehoach` trả kèm `lan`: {LSX: [khóa từng lần giao, cũ trước]}. Mỗi việc có `lg` là khóa lần giao của nó.

`dsgiao`, `data`, `cuatoi` trả thêm `vang`: [{msnv, tu, den}], không có lý do.

## 6. Java.html và Css.html
Tên hàm dưới đây nằm trong Java.html, chia khối theo màn hình, mỗi khối mở đầu bằng `/* ---- Tên khối ---- */`. CSS nằm trong Css.html, mỗi quy tắc một dòng; quy tắc sau đè quy tắc trước nên không đổi thứ tự.

| Phần | Hàm |
|---|---|
| Biến chung | `T` token, `U` người dùng, `view` menu đang mở, `F` bộ lọc báo cáo |
| Tiện ích | `$`, `esc`, `vn`, `tenViec` (LSX hoặc công việc), `maViec`, `baoLoi` (báo các việc không làm được), `luaChon` (các lựa chọn của ô chọn), `nutNhanh` (nút chọn nhanh khoảng ngày), `chuO`, `demDong`, `store` (nhớ MSNV), `tb` (mã thiết bị quen), `COL` (màu biểu đồ) |
| Gọi máy chủ | `run`, `api` |
| Đăng nhập, đổi mật khẩu | `LOGO` (logo THACO dạng nét vẽ, dùng ở đăng nhập, menu, thanh đầu điện thoại), `SIDE`, `auth`, `field`, `bind`, `loginView`, `passView` |
| Khung điện thoại (đến 700 px) | `khungDT` (thanh menu đáy: bốn mục theo vai trò và Thêm), `bamDT`; CSS trong khối "Điện thoại" ở cuối Css.html |
| Khung, menu | `shell`, `open_`, `nhanU`, `lamMoi` (Làm mới: tải lại dữ liệu và quyền), `MENU`, `QUYEN` (menu dùng chung quyền khác tên) |
| Lần giao | `LAN` (bảng dùng chung mọi màn hình, `api` tự cập nhật từ `lan`), `lanCua`, `nhanLan` (Lần 2/3 của một việc), `nhanSo` (Đã giao 3 lần của một LSX) |
| Ẩn mục đã kết thúc | `nutAn` (nút Hiện, Ẩn), `moDan` (mờ dần), `roi`, `dsHien` trong `cuatoi`; trạng thái ở `TOI.het`, `G.het`, `NHAP.het` |
| Lọc theo cột | `moLoc` (hộp chọn giá trị), `locCot` (lọc dòng), `thLoc` (ô tiêu đề có nút phễu), `hangLoc` (hàng nút cho màn hình dạng thẻ, lưới), `nhacLoc` (các cột đang lọc). `LC` giữ giá trị đang chọn, `LCB` khai báo cột của bảng đang hiện. Thêm bảng mới: khai báo `cot`, đặt `LCB[tên]`, dùng `locCot` trước khi vẽ |
| Phần chung của bảng việc | `COT_VIEC`, `cotViec`, `locDau` (bộ lọc đầu màn hình của Giao việc, Việc cần làm), `locHet`, `phutViec` và `oDai` (thời lượng riêng của một việc), `chuTrungGio` |
| Tải và nhớ dữ liệu trong trang | `NHO`, `MOI`, `tai`, `taiForm`, `quen` (bỏ bản nhớ theo tên, gọi sau khi lưu), `quenBaoCao` |
| Sản xuất | `theolsx`, `theoviec` nạp dữ liệu; `manNhap` vẽ màn hình chung; `NHAP` giữ phần đang nhập dở; `CHU` lời hiển thị |
| Giờ | `docGio` (đọc giờ gõ tay, Excel), `loiGio`, `soPhut` (cùng quy tắc với Code.gs), `gopPhut` (gộp giờ chồng nhau) |
| Thông báo, hộp nhập, phân trang | `bao`, `hoi`, `cat`, `soTrang`, `nutTrang`, `bamTrang`, `bang`; `SO_DONG` các mức số dòng, `soDong(tên bảng)` mức đang chọn, `datSoDong` nhớ trên máy (localStorage `sodong`). Bảng mới có phân trang phải có tên riêng. Không dùng `alert`, `prompt` |
| File mẫu, import Excel | `THU_VIEN`, `thuVien`, `nutExcel`, `bamExcel`, `docFile`, `docTep`, `xemTruoc`, `banNut` (khóa nút trong lúc chờ) |
| Cột của file mẫu | Khai báo một lần ở `COT_G`, `COT_B`, `COT_K` (chung `COT_TIM`), `COT_KH`, `cotTuGhi`: tên, độ rộng, mức, ghi chú ngắn, cách điền, ví dụ. `MUC` là bốn mức và màu; `trangNhap` vẽ trang nhập, `trangHD` vẽ trang HUONG_DAN, `dongDau` tìm dòng tiêu đề khi đọc file |
| Thống kê | `range`, `group`, `report` (việc giao đã có giờ và việc tự ghi) |
| Trạng thái, số giờ | `LOAI`, `TT`, `trangThai`, `daLam`, `doanLam`, `chiaPhut` (việc trùng giờ chia đều), `dem3` (ba chỉ số chính), `tienCong` (đổi phút ra tiền), `dong` (viết số tiền) |
| Chi phí trên Dashboard | `khoiDM` (định mức, đã giao, đã hoàn thành), `gopLSX`, `theLSX`, `veLSX` trong `dash` (bảng theo LSX, nút ẩn nhớ ở `D.anLsx`), `nhanLech`, `mauLech` |
| Dashboard theo tổ, nhóm | `veKPI`, `COT_KPI` (bảng KPI), `veAnKPI` (nút Ẩn bảng, Hiện bảng, nhớ ở `D.anKPI` đến khi tải lại trang), `cacMuc`, `nutXem` (nút Theo tổ, Theo nhóm), `khoaV`, `khoaN` (tổ hoặc nhóm của việc, của người), `coTBC` (ai thấy số theo tổ), `dash` (mọi số lấy từ `nvTinh`, `viecTinh`; `demNguoi` đếm nhân sự), `boQL`, `locQL`, `nutQL`, `bamQL` (nút loại trừ), `oSo`, `o6`, `bangDG`, `xuatExcel`; bộ lọc ở `D` |
| Thẻ tổ, nhóm xếp một hàng | `cacThe` trong `dash`, `cotThe` (số thẻ mỗi hàng, thẻ rộng ít nhất 250), `xepThe` (đặt `--cot`, lớp `rong`), `doThe` (xếp lại khi đổi cỡ cửa sổ); kiểu `.cthe`, `.tto` cuối Css. Dòng các thẻ thẳng nhau nhờ subgrid: không đặt `container-type` lên `.tto` |
| Giao việc | `giao`, `hopGiao`, `suaViec`, `hopExcel` (Import Excel: giao việc, bắt đầu việc, kết thúc việc), `MAU_G` (ba file mẫu), `nhapGiao`, `nhapBat`, `nhapKet`, `docGiao`, `docBat`, `docKet`, `docCot`, `xemFile`, `moHop`, `chanHop` (hàng nút cuối hộp), `hopNho` (hộp nhỏ có kiểm tra); trong `giao`: `duyet`, `veHuy`, `bamGio` (bấm giờ giúp); `trongNgay` (còn bấm giờ được không); bộ lọc ở `G`; giờ gợi ý ở `khungNhanh`; `ganKeo` (kéo thả đổi thứ tự các dòng `.utd` bằng nút `.keo`: chuột, chạm, phím mũi tên); trong `hopGiao`: `thuTu` (thứ tự ưu tiên), `phut` (số phút đang gõ), `tinhGio` (định mức còn, phút còn của nhân sự, giờ tự động, cảnh báo), `cap` (điền các cột, không vẽ lại ô đang gõ; `hoiDM` gọi qua `d.capGio`), `tichViec`, `nhanViec`, `veViec` (việc điền vào LSX hay thành dòng riêng); `congPhut` (cộng phút, nhảy qua giờ nghỉ), `COT_UT` (tên bốn cột) |
| Giờ còn lại | `gioNguoi`, `gioNhom`, `congGio`, `khoiGio`, `thanhNgay`, `doanDK` (cùng quy tắc với `doanDK_`), `manGio`, `daiGio`; khung giờ lấy từ máy chủ (`U.khung`), `KHUNG_CU` chỉ dùng khi Apps Script chưa cập nhật |
| Báo vắng | `manVang` (thẻ Báo vắng trong Giao việc), `hopVang` (hộp báo, sửa, hỏi lại khi còn việc), `moVang`, `doiVang`, `ttVang`, `LY_VANG` (lý do gợi ý), `traVang` (ai vắng ngày nào, lấy từ `vang` của máy chủ), `soNgay`; bộ lọc ở `V`. CSS ở khối "Báo vắng" cuối Css.html |
| Khoảng ngày ở Giao việc | `G.tu`, `G.den`, `datKhoang`, `ngayGiao` (ngày để giao việc), `chuKhoang`, `NHANH_G`, `DAI_NGAY`; `G.ngay` chỉ cho Giờ còn lại |
| Nhãn định mức cạnh mã LSX | `nhanDM(lsx, ngày)` chèn nhãn, tự hỏi máy chủ (`hoiDM`) rồi điền vào chỗ; `chuDM`, `cuDM`. Màn hình mới có LSX chỉ cần gọi `nhanDM` |
| LSX theo nhóm, định mức | `canDoi`, `theCD` (bốn thẻ tổng cả app), `chuCD`, `tiLeDM`, `hopCanDoi` (nút mắt), `viecCD` (các việc dưới dòng nhóm), `maTo`, `theTo` (mã và màu của nhóm), `keHoachThang`, `COT_DM`; thẻ trong Giao việc chuyển bằng `tabGiao` |
| Việc cần làm | `cuatoi`: `gui` từng việc, hiện ngay khi bấm, lỗi thì trả lại như cũ; `hangLoat` cả nhóm trong một lượt gọi; `veTo` thẻ Nhóm của tôi. Ngày và thẻ đang xem ở `TOI` |
| Kết thúc việc | `hopKT` (hỏi tiến độ, ghi chú), `oKT`, `docKT`, `thieu` (đã kết thúc mà dưới 100%), `pilV` |
| Tự cập nhật | `tuCapNhat` (mỗi phút hỏi `ban`; chỉ khi trang đang mở và có thao tác trong 10 phút), `dangDo` (đang nhập dở thì chờ), `MAN` (hàm vẽ từng menu) |
| Tiêu chí hoàn thành | `oTC` (dòng Tiêu chí của một việc), `tcSan` (lấy theo danh mục, cùng quy tắc với `tieuChiSan_`), `taoND` (dữ liệu của một ô chọn), `oND` (vẽ ô xổ xuống), `ganND` (nối thao tác), `chuND` (ra chuỗi để lưu), `thieuND` (lý do ô chưa đủ), `loiND` (chặn lưu, tô đỏ mọi ô thiếu, báo ở khung `.loi.chan`); `laKhac`, `gonND`, `mauND`, `docND` cùng quy tắc với Code.gs, sửa một bên thì sửa cả hai; trong `hopGiao`: `veTC`, `ndCua` |
| Kế hoạch, Thiết lập nhân sự | `kehoach`, `nhansu`, `hopNhanSu`, `moQuyen`, `hopGui` (hộp gửi máy chủ, lỗi hiện trong hộp); bộ lọc ở `K`, `NS` |
| Màu, phông chữ | Bảng màu ở `:root` đầu Css.html, theo mẫu THACO Support: `--xanh` thanh đầu, `--nhan` mục đang chọn, `--luc` nút chính, `--vang` chờ xử lý. Màu trạng thái ở `TT`, loại giờ ở `MAU`, chỉ số ở `o6`, `COL`, màn hình đăng nhập ở `SIDE` (Java.html). Phông Inter, khai báo ở Index.html |
| Biểu tượng | `IC` (nét vẽ, bộ Lucide), `ic(tên)` để chèn, `ICM` (biểu tượng của từng menu). Không dùng emoji |
| Khung máy tính (trên 700 px) | Thanh đầu xanh, menu trái nền trắng, thu gọn được; `chuDau` (chữ trong vòng tròn tên). CSS ngay sau `main` ở đầu Css.html |
| Màn hình rộng | CSS nằm trong `@media(min-width:1024px)`; bộ lọc một hàng từ 1200 px |
| Thiết lập phân quyền | `phanquyen` |

## 7. Sheet (theo thứ tự cột, dòng 1 là tiêu đề)
- NHAN_SU: STT, MSNV, HO_TEN, PASS, THOIGIAN_TAO, VAI_TRO (`Admin`/`Manager`/`Leader`/`Sub-leader`/`User`), TRANG_THAI (`Đang dùng`/`Khóa`), QUYEN, DOI_MK (1 = phải đổi mật khẩu), NHOM (cột J, quyết định mọi quyền; tên nhóm, so không tính khoảng trắng và hoa thường: `H.VŨ` và `H. Vũ` là một). QUYEN chỉ để cấp thêm: `dashboard`, `xemtatca`, `import`, `theolsx`, `theoviec`, `nhansu`, `kehoach`; vẫn ghi `giaoviec,tongquan` để quay lại bản cũ được
- NHAN_SU cột K là TO: tổ sản xuất gồm nhiều nhóm, **chỉ dùng cho báo cáo, Dashboard, KPI, không xét quyền**. Trống thì hiện "Chưa gán tổ".
- CONG_VIEC: A số thứ tự, B công việc, C tiêu chí. App chỉ đọc sheet này
- KE_HOACH: A số thứ tự, B ngày, C LSX, D mô tả, E nhóm, F, G, H đánh dấu x cho Hành chính, Tăng ca, Làm ca (F đến H chỉ để gợi ý lúc giao; cột E quyết định nhóm nào thấy LSX, xem mục 8). Cột E là danh sách thả xuống lấy từ cột NHOM của NHAN_SU, nên app chỉ ghi tên nhóm có trong đó
- GIAO_VIEC (do `nangCap` tạo): ID, NGAY, MSNV, HO_TEN, NHOM, CONG_VIEC, LSX, LOAI_GIO, DK_BAT_DAU, DK_KET_THUC, GHI_CHU, NGUOI_GIAO, LUC_GIAO, BAT_DAU, KET_THUC, SO_PHUT, TRANG_THAI, NGUON (`Giao`, `Giao tự động` là có bật tự động bắt đầu, kết thúc, hoặc `Tự ghi`, trống tính là Giao), TIEN_DO (0 đến 100, giữ nguyên khi kết thúc), GHI_CHU_NV, LY_DO_HUY (lý do nhân viên báo, hoặc câu "Không duyệt hủy: …" của Leader), CAP_NHAT (lần đổi kết quả gần nhất), TIEU_CHI (tiêu chí hoàn thành của lần giao đó). TRANG_THAI: Chưa bắt đầu, Đang làm, Hoàn thành, Chờ hủy, Đã hủy, Đã xóa. Việc tự ghi không có giờ dự kiến; dòng chép từ DATA không có loại giờ. Không sửa cột ID. Xóa trên web là xóa hẳn dòng, LOG ghi lại; trạng thái `Đã xóa` chỉ còn ở dòng cũ hoặc ghi tay, dọn bằng menu Giao việc, Dọn các dòng Đã xóa
- GIAO_VIEC cột X là TO: tổ của người làm lúc giao, app tự ghi. Đổi tổ của người ở NHAN_SU không đổi dòng cũ; đổi MSNV của dòng thì tổ theo người mới.
- DATA: cách ghi cũ, từ đợt 5 không còn đọc hay ghi. `nangCap` chép sang GIAO_VIEC rồi phải xóa sheet này: còn DATA mà chạy lại `nangCap` thì việc tự ghi đã xóa trên web bị chép lại
- LOG: THOI_GIAN, MSNV, HANH_DONG
- CAI_DAT (do `nangCap` tạo): MUC, GIA_TRI, GHI_CHU. Ô B2 là chi phí một người một ngày công 8 giờ, tính bằng đồng. Repo GitHub đang công khai nên không ghi số tiền vào mã, bản đồ mã hay hướng dẫn. Ai mở được file Google Sheets thì thấy ô này. Hai dòng TU_DONG_BAT_DAU, TU_DONG_BAT_DAU_TU (nếu có) là của đợt 33, từ đợt 34 không còn tác dụng, xóa được
  Dòng DON_GIA_GIO_DM (đợt 19): số đồng một giờ để đổi định mức ra giờ, trống thì lấy chi phí ngày công chia 8
- DINH_MUC (do `nangCap` tạo): THANG, LSX, MA_SP, TEN_SP, KHACH_HANG, DVT, SO_LUONG, NHAN_SU_TNDH, DINH_MUC_SP, TONG_DINH_MUC, NHOM, DINH_MUC_PHUT (cột L: số phút thực hiện của cả dòng, đã gồm SO_LUONG, người dùng nhập; không nhân thêm SO_LUONG). Cột A đến J cùng vị trí với Data_Kế hoạch. J là tổng của cả dòng, trống thì lấy G × I. NHOM ghi được nhiều nhóm, cách nhau dấu phẩy; trống thì theo nhóm ở KE_HOACH. App không đọc, không sửa Data_Kế hoạch
- VANG_MAT (do `nangCap` tạo): ID, TU_NGAY, DEN_NGAY, MSNV, HO_TEN, NHOM, LY_DO, NGUOI_BAO, LUC_BAO. Mỗi dòng là một đợt vắng cả ngày của một người, tính cả hai đầu. DEN_NGAY trống là vắng một ngày
- GHC (không bắt buộc): `setup` đọc cột E (MSNV), F (họ tên)

Ngày trong sheet phải là kiểu ngày hoặc chữ dạng `ngày/tháng/năm`. Chữ dạng `2026-12-22` sẽ không được nhận.

## 8. Quy tắc nghiệp vụ trong mã
### Giao việc
- Loại giờ do người giao chọn (Hành chính, Tăng ca, Làm ca); cả việc tính vào loại đó. Người dùng chọn cách này ngày 23/12/2026.
- Việc Hành chính làm qua trưa bị trừ 11:30–12:30 (giả định, sửa `NGHI_TRUA_`). Tăng ca, Làm ca không trừ.
- Ba chỉ số: Việc giao (số việc), Giờ hoàn thành (giờ của việc đã xong), Thời gian tổng (ô chỉ số ghi là "Tổng giờ"; thêm việc đang làm và việc tự ghi). Việc tự ghi không tính vào Việc giao. Dòng cũ không có loại giờ hiện là "Tự ghi, chưa phân loại".
- Việc trùng giờ của cùng một người chia đều phần trùng, nên tổng không vượt giờ làm thật. SO_PHUT trong sheet là giờ của riêng từng việc, chưa chia. Cột Thời lượng ở Giao việc, Nhóm của tôi hiện đúng số này; việc đang làm thì hiện thời gian đến lúc xem, chữ nhạt. Các chỉ số, Dashboard dùng số đã chia; file Excel của Dashboard có cả hai cột.
- Quá hạn: hết giờ dự kiến mà chưa bắt đầu, hoặc đã bắt đầu quá 16 giờ mà chưa kết thúc.
- Giao trước tối đa 60 ngày, mỗi lần tối đa 2.000 dòng. Trùng người, ngày, việc, loại giờ và giờ bắt đầu dự kiến thì bỏ qua.
- Việc đã bắt đầu không đổi được ngày, người, nội dung. Leader không sửa, xóa việc đã hoàn thành.
- Nhân viên ghi giờ trong ngày; việc qua đêm ghi được sang hôm sau; quá hạn đó thì Leader nhập giúp. Giờ chưa tới không nhận, cho lệch 5 phút.
- Nút bắt đầu, kết thúc lấy giờ máy chủ, không theo đồng hồ điện thoại.
- Leader, Manager bấm bắt đầu, kết thúc giúp người trong nhóm ở Giao việc, từng việc hoặc nhiều việc; giờ máy chủ, cùng quy tắc ngày, LOG ghi người bấm. Ngày đã qua thì dùng Sửa.
- Tiến độ: chỉ báo được sau khi bắt đầu và được giữ khi kết thúc. Kết thúc lúc dưới 100% thì bắt buộc có ghi chú (GHI_CHU_NV) và bấm xác nhận; áp dụng cho nhân viên, bấm giúp, Sửa, nhập giờ và import. Chọn 100% không tự kết thúc việc.
- Việc kết thúc dưới 100% vẫn là trạng thái Hoàn thành và vẫn tính vào Giờ hoàn thành, hiện là "Kết thúc 70%", được đếm riêng ở Dashboard. Việc đã xong từ trước mà ô TIEN_DO trống tính là 100%.
- Import kết thúc: tìm việc theo ID, không có ID thì theo ngày, MSNV, nội dung, loại giờ. Việc đã kết thúc thì bỏ qua, giữ kết quả cũ.
- Import bắt đầu: file mẫu có sẵn việc chưa bắt đầu của ngày, chỉ điền BAT_DAU; dòng trống được bỏ qua. Cách tìm việc như import kết thúc. Việc thành Đang làm; việc đã có giờ bắt đầu thì bỏ qua, giữ giờ cũ; giờ chưa tới, việc chờ hủy hoặc đã hủy thì báo lỗi. Không giới hạn ngày cũ, như nút Sửa.
- File mẫu (mọi màn hình): dòng 1 ghi cột nào bắt buộc, dòng 2 là tên cột, dữ liệu từ dòng 3; đỏ là bắt buộc, cam là tùy trường hợp, xanh nhạt là không bắt buộc, xám là có sẵn; kèm trang hướng dẫn. File mẫu cũ (tên cột ở dòng 1) vẫn import được. Người dùng yêu cầu 28/12/2026.
- Import báo hủy (cùng file kết thúc việc): điền x ở BAO_HUY và lý do ở NGUYEN_NHAN_HUY, để trống KET_THUC. Việc thành Chờ hủy, người có quyền duyệt ở Giao việc rồi mới hủy, như khi nhân viên báo. Việc đã hoàn thành thì báo lỗi; đã báo hủy thì bỏ qua, giữ lý do cũ.
- Lọc theo cột: có ở mọi bảng danh sách và lưới chọn LSX, công việc; không có ở bảng nhập giờ và bảng lỗi import. Chỉ số ở Giao việc, Việc cần làm tính theo kết quả lọc. Việc đánh dấu mà bị lọc khỏi bảng thì bỏ đánh dấu, để không xóa nhầm. Bộ lọc giữ đến khi đăng xuất hoặc F5.
- Việc trong ngày xem được từ ngày đến ngày, tối đa 31 ngày; chỉ số, dải Giờ chưa giao, lọc, thao tác hàng loạt, file mẫu bắt đầu và kết thúc đều theo khoảng đó; xem nhiều ngày thì có thêm cột Ngày. Giao việc mỗi lần cho một ngày, chọn ở ô Ngày làm trong hộp.
- Ô lọc Nhóm ở Giao việc chỉ hiện khi người xem thấy từ hai nhóm trở lên.
- Hủy việc: nhân viên báo kèm lý do, việc thành Chờ hủy và khóa giờ, tiến độ; Leader duyệt mới thành Đã hủy (người dùng chọn 24/12/2026). Rút lại hoặc không duyệt thì về Đang làm nếu đã có giờ bắt đầu, không thì Chưa bắt đầu. Việc đã hoàn thành và việc tự ghi không báo hủy được.
- Việc đã hủy không tính vào Việc giao, Quá hạn và giờ, được đếm riêng ở Dashboard và file Excel; giao lại hoặc tự ghi lại cùng nội dung được.
- Ghi chú và báo hủy làm được ở mọi ngày; giờ và tiến độ theo quy tắc ngày ở trên. Hàng loạt tối đa 500 việc mỗi lần, việc không hợp lệ được báo lý do, các việc khác vẫn lưu.
- Lần giao của LSX: các dòng cùng LSX, cùng ngày làm, giao trong một lượt bấm Giao việc hoặc một file import là một lần, dù cho nhiều người. Đếm trên cả sheet, mọi ngày, mọi nhóm; không tính việc đã hủy, đã xóa, tự ghi. Hủy hoặc xóa hết một lần thì các lần sau được đánh số lại. Công việc không gắn LSX không đánh số. Không có cột riêng, tính từ LUC_GIAO nên không sửa tay cột này.
- Việc đã kết thúc (kể cả dưới 100%) tự ẩn ở Việc cần làm, Nhóm của tôi, Giao việc; ở +Add LSX, + Add Công việc thì ẩn mục chính người đó đã kết thúc trong ngày. Bấm "Hiện … đã kết thúc" để xem, sửa. Chỉ ẩn trên màn hình: các chỉ số, báo cáo, Excel vẫn tính đủ.
- Chi phí nhân công (người dùng yêu cầu 28/12/2026): Thời gian tổng chia 8 giờ, nhân chi phí một ngày công. Gồm việc đã xong, đang làm và tự ghi; việc trùng giờ không tính hai lần; việc đã hủy không tính. Tăng ca, Làm ca tính cùng đơn giá, chưa có hệ số (giả định). Đổi đơn giá thì số của các ngày cũ cũng tính lại. Chỉ Admin, Manager thấy, ở Dashboard, bảng Thống kê và file Excel; máy chủ không gửi số này cho vai trò khác, kể cả người có `xemtatca`.
- Nội dung công việc (đợt 27, người dùng yêu cầu 30/12/2026, thay ô gõ tự do của đợt 17): ô Tiêu chí hoàn thành chỉ chọn trong cột B của CONG_VIEC, được chọn nhiều. Chọn "Khác (ghi rõ nội dung)" thì phải ghi chữ. Công việc có tiêu chí ghi sẵn ở cột C (như 5S) thì nội dung đó cũng được nhận, chỉ cho chính công việc đó. Bắt buộc từ đợt 29, xem dòng dưới.
- Nội dung công việc là bắt buộc (đợt 29, người dùng yêu cầu 30/12/2026): thiếu thì không giao, không lưu Sửa, không import dòng đó. Việc theo LSX phải chọn. Việc theo Công việc lấy sẵn tiêu chí ở cột C, không có thì chính tên công việc, nên để trống TIEU_CHI trong file vẫn được. Việc Khác phải ghi rõ. Việc cũ còn trống: mở Sửa thì phải chọn mới lưu được; bấm giờ, báo tiến độ, import bắt đầu, kết thúc không bị chặn. File giao việc thiếu hẳn cột TIEU_CHI thì chặn cả file. Thêm tay trên Sheet mà thiếu thì nhắc, không chặn.
- Lưu ở GIAO_VIEC cột TIEU_CHI, cách nhau `; `, mục Khác nằm cuối dạng `Khác: nội dung`. Sau `Khác:` là chữ tự do đến hết. Tên công việc mới không được chứa dấu `;`. Mục Khác nhận ra theo tên bắt đầu bằng "Khác" rồi đến dấu ngoặc hoặc hết chữ.
- Chữ gõ tự do từ trước đợt 27 được giữ nguyên, sửa giờ hay ghi chú vẫn lưu được. Gõ tay thẳng vào cột TIEU_CHI trên Google Sheets thì không bị kiểm tra.
- File mẫu giao việc, trang DANH_MUC: LSX của ngày xếp theo nhóm, cột NHOM_LSX, cột TINH_TRANG là số giờ đã giao của LSX trong tháng (lấy từ `candoi`, cộng mọi nhóm, không tính việc hủy và người vắng), trống là chưa giao. LSX lặp trong cùng nhóm ghi một dòng; nằm ở hai nhóm thì mỗi nhóm một dòng, cùng số giờ.
- Tiêu chí hoàn thành (người dùng yêu cầu 28/12/2026): điều cần chú ý để việc được coi là xong. Hộp Giao việc điền sẵn theo cột C của CONG_VIEC cho từng việc, người giao sửa được; lưu ở GIAO_VIEC theo từng lần giao, không ghi ngược về CONG_VIEC, lần giao cũ giữ nguyên. Việc theo LSX lấy theo dòng "Sản xuất" trong CONG_VIEC, không có dòng đó thì để trống cho người giao nhập.
- Import giao việc có cột TIEU_CHI: bắt buộc với dòng điền LSX; dòng điền CONG_VIEC để trống thì lấy theo công việc đó. Việc trùng vẫn bị bỏ qua, kể cả khi tiêu chí khác; muốn đổi thì dùng Sửa. File bắt đầu, kết thúc có cột TIEU_CHI chỉ để xem.
- Việc giao trước đợt 17 không có tiêu chí. Việc tự ghi không ghi tiêu chí.
### Giờ còn lại, LSX theo nhóm (người dùng yêu cầu 29/12/2026)
- Khung giờ người dùng đưa: Hành chính 07:30–16:30 nghỉ 11:30–12:30; Tăng ca đến 20:45, nghỉ 16:30–17:15; Ca ngắn 20:45–05:30 nghỉ 01:00–02:00; Ca dài 20:45–07:30 nghỉ 01:00–02:15. Hiệu suất 93%.
- Các dòng dưới là cách hiểu của Claude, chưa được xác nhận:
- Tổng giờ = khung giờ trừ nghỉ, nhân 93%. Còn lại = tổng giờ trừ giờ dự kiến đã giao; việc trùng giờ của một người tính một lần; việc hủy không tính, việc tự ghi có tính là đã bận. Hiệu suất giao việc = đã giao / tổng giờ.
- Hành chính tính cho mọi người đang hoạt động, kể cả Leader, trừ Chủ nhật không có việc và người chỉ làm ca. Tăng ca, Làm ca chỉ tính cho người đã được giao loại đó. Người được báo vắng ngày nào thì không tính ngày đó.
- Giờ nghỉ của Tăng ca, Làm ca chỉ trừ ở giờ dự kiến và giờ còn lại. Giờ làm thật và chi phí nhân công giữ cách tính cũ.
- LSX tháng = LSX trong KE_HOACH các ngày của tháng gộp với DINH_MUC của tháng.
- Đủ: mọi nhóm trong kế hoạch đã có việc và giờ đã giao từ 93% đến 100% định mức. Trên 100% là Vượt định mức. Chưa có định mức thì chỉ xét các nhóm. Chỉ tính việc giao trong tháng.
- Người dùng yêu cầu 29/12/2026: so thêm tổng thời gian thực hiện với định mức; làm nổi LSX đã giao đủ, còn lại, vượt định mức; con số tính trên cả app, không riêng nhóm, ai cũng thấy được.
- Cách làm (Claude hiểu, chưa được xác nhận): tình trạng vẫn xét theo giờ đã giao; Thực hiện là giờ của việc đã xong, đang làm và tự ghi trong tháng, mọi nhóm, hiện cạnh bên, vượt thì đỏ. Tình trạng do máy chủ tính trên mọi nhóm nên Leader và Admin thấy như nhau. Bốn thẻ tổng là của cả app; danh sách LSX vẫn theo quyền nhóm của đợt 9.
- Nhãn cạnh mã LSX (Giao việc, hộp Giao việc, Việc cần làm, +Add LSX, Kế hoạch): Đủ định mức, Còn x giờ, Vượt x giờ, Đủ giờ thiếu nhóm. LSX chưa có định mức không có nhãn. User cũng thấy số giờ này, không thấy tiền.
- Admin, Manager thấy mọi nhóm và số tiền; Leader chỉ thấy LSX, phần giao của nhóm mình và số giờ, không thấy tiền.
### Giờ, chi phí, chênh lệch ở Giao việc (người dùng duyệt mẫu 30/12/2026)
- Hai hàng dưới 6 ô chỉ số: Giờ giao, Giờ thực hiện, chi phí của hai loại giờ, Chênh lệch; và 5 số tương tự chỉ tính việc có LSX. Theo khoảng ngày và bộ lọc đang xem. Chênh lệch = thực hiện trừ giao.
- Giờ giao: giờ dự kiến trừ giờ nghỉ, chia đều phần trùng, bỏ việc hủy, việc tự ghi, việc chưa làm của người vắng. Giờ thực hiện: việc đã xong, đang làm, tự ghi. Chi phí = giờ × `donGiaGio_()`.
- `gia` của `dsgiao` chỉ trả cho Admin, Manager. Leader, Sub-leader thấy 6 ô giờ, không có tiền.
- Định mức giờ của một LSX = tổng DINH_MUC_PHUT các dòng của LSX trong tháng (như SUMIF); dòng để trống phút thì đổi TONG_DINH_MUC ra phút theo đơn giá giờ. Tính ở `khThang_` (`pdm`, `tienD`) và `tinhLSX_`, nên mọi nhãn định mức theo giờ trên app đổi theo.
- Bảng Chênh lệch giờ so định mức LSX: định mức, đã giao, thực hiện của cả tháng, mọi nhóm; cảnh báo vượt khi trên 100%, thiếu khi dưới 93% (`HIEU_SUAT_`). Hàm `hangGio`, `lechGio`, `bangLech`, `chiaPhutDK` trong Java.html.
- Chi phí định mức bằng tiền ở Dashboard vẫn lấy từ TONG_DINH_MUC, không lấy từ phút.

### Báo vắng (người dùng yêu cầu 29/12/2026)
- Người dùng yêu cầu: báo vắng một hoặc nhiều ngày; người vắng bị chặn giao việc, không xuất hiện trong danh sách giao việc, không tính vào định mức và tổng giờ còn lại.
- Hộp Giao việc (đợt 30): mỗi việc một dòng, dòng trên làm trước. Số phút là phút của mỗi người. Để trống thì việc lấy giờ dự kiến chung. Có số phút: dòng đầu bắt đầu theo giờ đã chọn, dòng sau nối tiếp, nhảy qua giờ nghỉ của khung. Từ đợt 33 tính riêng từng người (`xep` trong `tinhGio`): nối tiếp việc đã giao trong ngày, hoặc vào khoảng trống đủ dài trước đó; nhiều người khác giờ thì hiện bảng giờ từng người; máy chủ nhận giờ riêng từng dòng, không lưu số phút thành cột.
- Định mức còn = tổng DINH_MUC_PHUT của LSX, trừ giờ đã giao cả tháng ở mọi nhóm, trừ số phút × số người. Còn lại của nhân sự = khung giờ đang chọn × 93%, trừ việc đã giao cùng loại giờ trong ngày, trừ dần theo thứ tự; nhiều người thì hiện người còn ít nhất. Vượt định mức, vượt giờ, quá khung, giao lại việc giống hệt chỉ cảnh báo, vẫn cho giao.
- Đã chọn LSX rồi tích công việc: việc điền vào nội dung của mọi LSX đang chọn, LSX chọn sau cũng nhận. Chưa chọn LSX: mỗi công việc là một dòng giao riêng.
- Sai khác đã biết ở Làm ca: `doanDK` chọn giờ nghỉ theo giờ kết thúc từng việc, nên việc qua 01:00 của Ca dài mà xong trước 05:30 được tính giờ giao nhiều hơn số phút đã gõ 15 phút; việc của Ca ngắn kéo quá 05:30 thì ít hơn 15 phút.
- Ngày vắng: không có trong ô chọn người của hộp Giao việc, Sửa việc và file mẫu; máy chủ chặn giao tay, import, chuyển việc sang người đó. Không tính vào tổng giờ, giờ đã giao, còn lại, hiệu suất; Dashboard đếm riêng "Nhân sự vắng" (vắng mọi ngày đang xem, không kể Chủ nhật).
- Các dòng dưới do Claude chọn, chưa được xác nhận:
- Leader báo cho nhóm mình, Admin, Manager báo cho mọi nhóm; nhân viên không tự báo. Chỉ có vắng cả ngày. Mỗi ngày cách hôm nay tối đa một năm. Trùng đợt đã có thì bỏ qua.
- Người còn việc chưa bắt đầu trong các ngày đó: app hỏi lại, mặc định đánh dấu hủy (thành Đã hủy, lý do "Nhân viên vắng"). Bỏ đánh dấu thì việc vẫn còn để Sửa sang người khác, nhưng không tính vào giờ đã giao của LSX. Việc đang làm, đã xong giữ nguyên và vẫn tính.
- Xóa đợt vắng thì giao lại được ngay, việc đã hủy không tự khôi phục. Tự ghi việc và bấm giờ không bị chặn.
- Lý do chỉ hiện ở thẻ Báo vắng. Nhân viên thấy lời nhắc ngày vắng của mình và ai trong nhóm vắng, không thấy lý do.
### Chi phí định mức và chi phí theo LSX (người dùng duyệt mẫu 29/12/2026)
- Chỉ Admin, Manager thấy; đơn giá là dòng DON_GIA_GIO_DM của CAI_DAT, trống thì lấy chi phí ngày công chia 8. Thẻ Chi phí nhân công của đợt 18 giữ cách tính theo ngày công.
- Theo bộ lọc: chi phí định mức = tổng giờ nhân sự × đơn giá; đã giao = giờ đã giao × đơn giá; đã hoàn thành = giờ của việc giao đã kết thúc × đơn giá.
- LSX hiện khi có việc giao (không hủy) trong bộ lọc. Định mức = tổng TONG_DINH_MUC của LSX trong các tháng đang xem. Thực tế = giờ của việc đã kết thúc × đơn giá, tính cả LSX: mọi ngày của các tháng đó, mọi nhóm, mọi loại giờ, gồm cả việc tự ghi.
- Chênh lệch = thực tế trừ định mức: + đỏ là vượt, − xanh là dưới. LSX chưa có định mức vẫn hiện nhưng không cộng vào ba thẻ tiền; LSX mới có định mức một phần thì có nhãn "2/3 dòng".
### Loại trừ QL, TT, NT, AD (Manager, Leader, Sub-leader, Admin); số nhân sự (người dùng yêu cầu 29/12/2026)
- Nút ở thẻ Chi phí nhân công (người không thấy chi phí: cạnh ba ô nhân sự) và ở Giao việc, thẻ Giờ còn lại. Hai nơi dùng chung một trạng thái, nhớ trên từng máy (`localStorage.boql`), mặc định tắt.
- Bật: bỏ người có vai trò khác User và mọi việc của họ khỏi mọi số trên Dashboard (ô chỉ số, nhân sự, chi phí, LSX, giờ còn lại, thẻ nhóm, biểu đồ, thống kê, Excel), thẻ Giờ còn lại và dải Giờ chưa giao. Nhóm chỉ có người bị loại thì ẩn thẻ. Thống kê và danh sách việc không đổi. Xét theo vai trò hiện tại.
- Chi phí thực tế của LSX khi bật chỉ gồm giờ của User (`phutNV`), nên thấp hơn chi phí thật nếu Leader có làm. LSX chỉ quản lý làm thì không hiện.
- Đã được giao: người đang hoạt động có ít nhất một việc giao, không hủy, trong bộ lọc; việc tự ghi không tính. Còn lại = tổng trừ đã giao, trừ người vắng.
- Chữ trên màn hình viết tắt theo mẫu người dùng duyệt 31/12/2026: QL là Manager, TT là Leader (tổ trưởng), NT là Sub-leader (nhóm trưởng), AD là Admin. Giá trị VAI_TRO trên Sheet không đổi.
### Tự động bắt đầu, kết thúc theo giờ giao (người dùng yêu cầu 31/12/2026, đợt 34 thay đợt 33)
- Người dùng yêu cầu: On là tự động bắt đầu và kết thúc, Off làm như cũ. Công tắc ở hộp Giao việc, theo từng lần giao, phải nhập số phút mới bật được; việc để trống số phút làm như cũ. Thêm công tắc ở bảng Giao việc, chỉ áp dụng cho các dòng đang lọc.
- Lưu theo từng việc: NGUON là `Giao tự động`. Không còn công tắc chung cho cả app.
- Các dòng dưới do Claude chọn, chưa được xác nhận:
- Tới giờ dự kiến thì BAT_DAU, KET_THUC lấy đúng giờ dự kiến. Bấm tay trước thì giữ giờ bấm.
- Tự kết thúc thì tiến độ 100%. Người làm đã báo dưới 100% thì giữ số đã báo, ghi chú trống thì ghi "Tự động kết thúc theo giờ giao".
- Bỏ qua người vắng (việc chưa bắt đầu), việc chờ hủy, đã hủy. Bắt đầu trễ hơn cả giờ kết thúc dự kiến thì không tự kết thúc.
- Công tắc ở hộp Giao việc trở lại Off mỗi lần mở. Ai giao việc được thì bật, tắt được cho người mình quản lý.
- Công tắc ở bảng tính mọi trang của danh sách đang lọc: việc chưa kết thúc của hôm nay, ngày sau, ca đêm hôm qua. App không lưu việc cũ có nhập số phút hay không, nên việc nào có giờ dự kiến cũng bật được ở đây. Hiện On khi mọi việc đó đều bật. Tắt không xóa giờ đã ghi.
- Không ai mở app thì lượt mở kế tiếp ghi bù theo giờ dự kiến, trong 7 ngày.
- Việc đang bật mà xóa giờ bắt đầu hoặc kết thúc đã qua thì app ghi lại; muốn mở lại việc thì sửa giờ dự kiến, hoặc trên Sheet đổi NGUON thành `Giao`.
- Làm ca bắt đầu sau 0 giờ thuộc đêm của ngày giao, nên tự bắt đầu vào hôm sau.
### Sửa tay trên Google Sheets
- Sửa, dán, thêm dòng ở GIAO_VIEC, KE_HOACH, DINH_MUC, CONG_VIEC, NHAN_SU, VANG_MAT thì trang đang mở tự tải lại trong khoảng một phút; bấm Làm mới để thấy ngay. Đang nhập dở thì chờ nhập xong.
- GIAO_VIEC: trạng thái tính theo giờ (đủ hai giờ là Hoàn thành, chỉ có giờ bắt đầu là Đang làm). Muốn mở lại việc thì xóa KET_THUC. Chờ hủy, Đã hủy, Đã xóa ghi tay thì được giữ.
- Đổi MSNV thì HO_TEN, NHOM theo NHAN_SU. Dòng thêm tay cần NGAY, MSNV và CONG_VIEC hoặc LSX; ID, số phút, trạng thái được điền tự động; TIEU_CHI để trống thì lấy theo CONG_VIEC. Dòng chép có ID mới.
- VANG_MAT: thêm tay chỉ cần TU_NGAY, MSNV; ID, HO_TEN, NHOM, DEN_NGAY được điền tự động. Thêm tay không hủy việc đã giao.
- Xóa hẳn dòng, hoặc ghi bằng công cụ khác thì Google không báo cho app: chọn menu Giao việc, Đồng bộ lại dữ liệu (chủ file), hoặc bấm Làm mới.
- Đổi mã LSX, tên công việc, tiêu chí trên sheet không đổi các việc đã giao. Đổi mã LSX ở menu Kế hoạch thì đổi theo sau khi xác nhận.
### Kế hoạch, nhân sự
- Kế hoạch của nhóm nào chỉ nhóm đó thấy (cột NHOM của KE_HOACH so với nhóm của tài khoản), ở +Add LSX, Kế hoạch, Giao việc và file mẫu; máy chủ cũng chặn giao, tự ghi, import, sửa, xóa LSX của nhóm khác. Admin, Manager thấy tất cả; quyền `xemtatca` chỉ áp dụng cho báo cáo. Dòng trống cột NHOM là chưa phân nhóm, nhóm nào cũng thấy. Người dùng yêu cầu ngày 25/12/2026.
- Người có quyền `kehoach` vẫn thêm, import được LSX cho nhóm khác, nhưng không thấy các dòng đó sau khi thêm. Việc đã giao từ trước với LSX của nhóm khác giữ nguyên.
- Danh mục công việc đã khóa trên app với mọi vai trò (người dùng yêu cầu 28/12/2026, thay cho nút Thêm công việc của đợt 14): thêm, sửa, xóa chỉ ở sheet CONG_VIEC. Kế hoạch, thẻ Công việc chỉ để xem. Danh mục dùng chung mọi nhóm.
- Số lần giao và cột Việc đã giao đếm chung mọi nhóm có cùng mã LSX.
- LSX trùng ngày, mã, nhóm (không tính dấu, hoa thường) thì bỏ qua khi thêm, import. LSX đang có việc được giao thì không đổi ngày được; đổi mã hoặc xóa phải xác nhận.
- Xóa việc ở Giao việc là xóa hẳn dòng trong GIAO_VIEC (người dùng yêu cầu 25/12/2026); LOG ghi số việc và tối đa 20 việc đầu gồm ID, MSNV, nội dung. Việc Đã hủy vẫn giữ dòng. Số dòng thay đổi sau khi xóa nên khi ghi luôn tìm theo ID trong `khoa_`, không tin số dòng trang gửi lên.
- Xóa ở Kế hoạch là xóa hẳn dòng trong sheet; LOG ghi nội dung đã xóa.
- Leader chỉ thêm được User vào nhóm mình; người đã ở nhóm khác phải nhờ Admin, Manager chuyển.
### Tự ghi và tài khoản
- Bấm Làm mới là nhận vai trò, nhóm, quyền mới, không cần đăng nhập lại.
- Không nhập cho ngày tương lai. Ngày quá khứ không giới hạn.
- +Add LSX: chỉ chọn LSX, mỗi LSX một dòng, CONG_VIEC ghi "Sản xuất" (hằng `SX_`). TIEU_CHI lấy theo dòng "Sản xuất" trong CONG_VIEC nếu có. Chỉ lưu LSX có trong KE_HOACH đúng ngày đó.
- + Add Công việc: chỉ chọn công việc, cột LSX để trống, không cần kế hoạch của ngày. Báo cáo không đếm LSX trống vào số lệnh sản xuất.
- Mỗi dòng tự ghi phải chọn loại giờ. Việc cùng nội dung, cùng loại giờ đã được giao trong ngày thì không cho tự ghi thêm.
- Kế hoạch và danh mục công việc được nhớ tạm 2 phút ở máy chủ và trong trang, báo cáo 1 phút trong trang; sửa tay trên sheet thì bản nhớ ở máy chủ bỏ ngay.
- Việc tự ghi chống trùng theo người + công việc + ngày + LSX + loại giờ. Hai người khác nhau vẫn ghi được cùng LSX.
- Việc tự ghi: nhân viên sửa giờ ở Việc cần làm trong ngày; Leader sửa, xóa ở Giao việc.
- Họ tên và nhóm được chép vào GIAO_VIEC lúc ghi, đổi về sau không ảnh hưởng dòng cũ.
- Phiên 6 giờ tính từ lúc đăng nhập. Token chỉ ở bộ nhớ trang, nên F5 là phải đăng nhập lại.
- Đăng xuất hủy phiên. Đổi hoặc cấp lại mật khẩu hủy mọi phiên khác của tài khoản đó.
- Sai mật khẩu 5 lần thì MSNV đó bị chặn 10 phút. Thiết bị từng đăng nhập đúng và có bật "Ghi nhớ tài khoản" được đếm riêng, nên không bị chặn do người khác nhập sai.
- MSNV dạng số bỏ số 0 đầu: `01234567` và `1234567` là một tài khoản.
- LOG ghi vai trò, trạng thái và quyền trước, sau mỗi lần sửa tài khoản.
- Tài khoản chưa có mật khẩu (trừ Admin, Manager) đăng nhập lần đầu bằng chính MSNV và phải đổi ngay; mật khẩu mới không được trùng MSNV. Quên mật khẩu thì Admin cấp mật khẩu tạm. Ô PASS không phải mã băm (ví dụ số 1) tính là chưa có mật khẩu.
- Import: đọc trang tính đầu tiên của file .xlsx, tối đa 2.000 dòng, bỏ qua dòng trống cột LSX hoặc công việc. Xem trước rồi mới ghi; chỉ dòng hợp lệ được ghi. Mỗi lần import có một dòng LOG.
- Giờ bắt đầu và kết thúc là bắt buộc. Kết thúc nhỏ hơn bắt đầu là làm qua đêm, tính vào ngày bắt đầu. Mỗi dòng tối đa 16 giờ để bắt lỗi gõ ngược. Quy tắc nằm ở `loiGio_` (Code.gs) và `loiGio` (Java.html), sửa thì sửa cả hai.
- Dòng đã có thì bỏ qua, giữ giờ đã lưu. Người dùng chọn ngày 23/12/2026. Vì vậy một người chỉ có một khoảng giờ cho mỗi LSX hoặc công việc theo từng loại giờ trong ngày.
- Chồng giờ chỉ cảnh báo, vẫn ghi. Tổng thời gian trong báo cáo gộp phần chồng nhau của cùng một người trong ngày.
- Phân trang tại trình duyệt, người dùng chọn 25, 50, 100, 200, 500 hoặc 1.000 dòng mỗi trang (người dùng yêu cầu 29/12/2026). Mặc định 25; mỗi bảng nhớ mức riêng trên từng máy; danh sách từ 25 dòng trở xuống không hiện ô chọn. Áp dụng cho mọi bảng, lưới chọn LSX, thẻ Việc cần làm, danh sách tài khoản. Thẻ nhóm ở Dashboard hiện hết, không phân trang.

## 9. Quy tắc khi sửa
- Trình phương án và chờ duyệt trước khi sửa mã.
- Đổi thứ tự cột thì phải sửa Code.gs, gồm cả `setup` và các `getRange` ghi theo số cột. Sao chép Google Sheets trước.
- Thêm quyền mới, sửa đủ các chỗ: hằng `QUYEN_`, hoặc `SAN_` nếu có sẵn theo vai trò; hai danh sách trong `phanquyen` (hiển thị và lưu); nếu là menu thì thêm `MENU`, `shell`, `open_`. Xem lại quyền mặc định trong `setup` và `themNV_`.
- Hàm Code.gs không dành cho trình duyệt phải có tên kết thúc bằng `_`, vì trang /exec gọi được mọi hàm khác khai báo bằng `function`.
- Dữ liệu đưa vào HTML phải qua `esc`.
- Sửa giao diện: màu, cỡ, khoảng cách ở Css.html; chức năng ở Java.html. Giữ nguyên thẻ `<style>`, `<script>` ở đầu và cuối file. Không viết `<?` trong Index.html ngoài hai dòng chèn.
- Thêm action mới: viết hàm `ten_(u, ns, p)`, thêm một dòng vào bảng `VIEC_`; hàm tự kiểm tra quyền bằng các hàm `can…_`.
- Dán mã tay: Ctrl+A rồi mới dán. Dán thêm vào cuối làm file bị chồng hai lần.
- Sửa Css hoặc Java thì cập nhật cả GitHub và Apps Script.
- Sửa Code.gs thì phải triển khai phiên bản mới của Apps Script, giữ nguyên link /exec.
- Giữ ô I1 của NHAN_SU là `DOI_MK`. Nếu khác, `capLaiMatKhauAdmin` báo lỗi và không đổi dữ liệu.
- Sau khi sửa, ghi một dòng vào Nhật ký.

## 10. Giới hạn đã biết
- Người biết MSNV của tài khoản chưa có mật khẩu có thể đăng nhập trước chủ tài khoản. Người dùng đã chấp nhận rủi ro này ngày 23/12/2026. LOG ghi "Đăng nhập lần đầu bằng MSNV"; Admin cấp mật khẩu tạm để lấy lại.
- Thư viện Excel tải từ jsdelivr, dự phòng unpkg, khóa phiên bản và mã `integrity`. Đổi phiên bản thì phải đổi cả mã.
- Mỗi lượt gọi Apps Script mất khoảng 1,1 đến 1,8 giây dù không đọc sheet (đo 23/12/2026), nên ưu tiên giảm số lượt gọi.
- Cột ngày của GIAO_VIEC vẫn được đọc hết mỗi lần; cột ngày của KE_HOACH được đọc hết khi bản nhớ tạm hết hạn. Khi GIAO_VIEC rất lớn, nên chuyển dữ liệu cũ sang file khác.
- Người chưa từng đăng nhập trên thiết bị đó, hoặc tắt "Ghi nhớ tài khoản", vẫn có thể bị chặn 10 phút do người khác nhập sai.

- Tự cập nhật tốn tối đa một lượt gọi mỗi phút cho mỗi trang đang dùng. Cloudflare bản miễn phí giới hạn 100.000 lượt mỗi ngày.
- `onEdit` chưa chạy thử trên Sheet thật, mới thử bằng dữ liệu giả.

### Nhóm và tổ (người dùng yêu cầu, duyệt 30/12/2026)
- NHOM giữ nguyên mọi chức năng, quyền của cột TO trước đây: giao việc, thấy nhân sự, báo vắng, import, kế hoạch. TO mới chỉ để so sánh, tính KPI.
- Trong mã: `to` là NHÓM (tên cũ, giữ để khỏi đổi API), `toBC` là TỔ báo cáo. Không dùng `toBC` để xét quyền.
- Chỉ người toàn quyền hoặc có `xemtatca` thấy số theo tổ; người khác chỉ nhận dữ liệu nhóm mình nên chỉ có Theo nhóm. Người dùng duyệt giữ `xemtatca` cho Leader, User (30/12/2026).
- Dashboard không còn bảng Theo nhân viên (người dùng yêu cầu 30/12/2026); số theo nhân viên vẫn có trong file Excel.
- Chọn Theo tổ thì không hiện nhóm ở KPI, thẻ Chi tiết, Thống kê (người dùng yêu cầu).
- Người chuyển tổ: việc đã giao vẫn tính cho tổ lúc giao; số nhân sự và ngày chưa có việc tính theo tổ hiện tại.
- Thêm nhân sự, đổi nhóm: nếu nhóm chỉ thuộc một tổ thì tổ tự điền theo, sửa được ở Thiết lập phân quyền. Ô Tổ chỉ chọn tổ đã có trong NHAN_SU; tổ mới thì gõ vào cột K trên Sheet.
- File mẫu cũ ghi nhóm ở cột TO vẫn import được.
- Mức mục tiêu KPI: chờ người dùng duyệt mẫu, chưa có trong mã.

## Nhật ký
- 22/12/2026: thêm `doPost` và `functions/api.js` để chạy trên Cloudflare.
- 22/12/2026: chạy thật trên Cloudflare Workers; thêm worker.js, wrangler.jsonc, thẻ viewport cho điện thoại.
- 22/12/2026: sửa 9 vấn đề sau rà soát: chặn gọi `find` từ /exec; bảo vệ `capLaiMatKhauAdmin`, `setup`; hủy phiên khi đăng xuất hoặc đổi mật khẩu; đọc sheet ít hơn; Top 10 gộp theo MSNV; MSNV có số 0 đầu; đếm lần sai theo thiết bị quen; LOG ghi chi tiết. Viết lại bản đồ mã.
- 23/12/2026: tách menu Giao việc thành "Theo LSX" và "Theo công việc" (không gắn LSX); nhớ tạm danh mục, dùng chung dữ liệu báo cáo, lọc công việc trong trang, báo đang tải. Không đổi cột Sheet.
- 23/12/2026 (đợt 2): Theo LSX bỏ chọn công việc, ghi "Sản xuất"; vai trò Leader, cột TO (hàm `nangCap`); file mẫu và import Excel; đăng nhập lần đầu bằng MSNV; đăng nhập trả luôn màn hình đầu; ghi DATA gom một lần.
- 23/12/2026 (đợt 3): giờ bắt đầu, kết thúc cho từng LSX và công việc, cả màn hình và import; ba cột giờ trong DATA (chạy lại `nangCap`); phân trang; thông báo trên trang; tổng thời gian trong báo cáo.
- 23/12/2026 (đợt 4): Leader giao việc, sửa, xóa, import có sheet hướng dẫn; Việc của tôi có nút bắt đầu, kết thúc; vai trò Quản lý; Dashboard theo tổ, phân tích Hành chính, Tăng ca, Làm ca, xuất Excel; sheet GIAO_VIEC và cố định dòng cột (chạy lại `nangCap`); giao diện đầy chiều ngang ở 1366 và 1920 px.
- 23/12/2026 (đợt 5, phần 1): Theo LSX, Theo công việc thành quyền riêng, có loại giờ, lưu vào GIAO_VIEC (cột mới NGUON); ngừng dùng DATA; QUYEN đọc được dấu phẩy, chấm phẩy, khoảng trắng; tài khoản thiếu quyền có lời nhắn thay màn hình trắng. Chạy lại `nangCap`.
- 24/12/2026 (đợt 5, phần 2): quyền có sẵn theo vai trò; User xem cả tổ; Việc của tôi có tiến độ, ghi chú, báo hủy, thao tác hàng loạt, thẻ Tổ của tôi; Leader duyệt hủy; Làm mới nhận quyền mới; bốn cột mới TIEN_DO, GHI_CHU_NV, LY_DO_HUY, CAP_NHAT. Chạy lại `nangCap`.
- 24/12/2026 (đợt 6): hộp Giao việc có Bỏ chọn tất cả cho người và việc; giao diện điện thoại mới (thanh đầu, menu đáy, bảng Thêm, ô lọc nhãn phía trên) theo hình mẫu của người dùng, thay quy định giữ nguyên ở 390 px; Leader bấm giờ giúp nhân viên. Không đổi cột Sheet.
- 24/12/2026 (đợt 7): giữ tiến độ khi kết thúc, dưới 100% phải có ghi chú và xác nhận; import kết thúc việc; sửa trên Google Sheets thì app tự cập nhật (`onEdit`, menu Giao việc); menu Nhân sự tổ (quyền `nhansu`) và Kế hoạch (quyền `kehoach`); Dashboard hiện hết thẻ tổ. Không đổi cột Sheet; nên chạy lại `nangCap` để điền tiến độ, ID còn trống.
- 25/12/2026 (đợt 8): việc đã kết thúc tự ẩn, có nút hiện lại; hiện số lần giao của LSX ở mọi màn hình có LSX và file Excel; cột Việc đã giao ở Kế hoạch không còn đếm việc tự ghi. Không đổi cột Sheet, không cần chạy `nangCap`.
- 25/12/2026 (đợt 9): vá lỗi Leader, User thấy kế hoạch của mọi tổ trong ngày và thấy mô tả của tổ khác khi trùng mã LSX; nay lọc theo tổ. Không đổi cột Sheet, không cần chạy `nangCap`.
- 25/12/2026 (đợt 10): xóa việc thì xóa hẳn dòng ở GIAO_VIEC, vẫn ghi LOG; menu Dọn các dòng Đã xóa cho dòng cũ; đọc lại khi có người xóa dòng cùng lúc. Chỉ đổi Code.gs. Không đổi cột Sheet, không cần chạy `nangCap`.
- 25/12/2026 (đợt 11): Việc của tôi có bộ lọc và sáu chỉ số như Giao việc; lọc theo cột ở các bảng; ô lọc Tổ ở Giao việc; import kết thúc nhận báo hủy kèm nguyên nhân; cột Số giờ đổi thành Thời lượng, hiện đúng số phút đã ghi (trước đó hiện số đã chia cho các việc trùng giờ nên ra 0,0). Không đổi cột Sheet, không cần chạy `nangCap`.
- 25/12/2026 (đợt 12): tách giao diện thành Index, Css, Java; thêm `ghep.mjs`; bỏ mã thừa, gom chỗ lặp, thay chuỗi điều kiện trong `api` bằng bảng `VIEC_`; bỏ action `gio`, `them` chỉ dành cho trang bản rất cũ. Chức năng, giao diện, quyền, dữ liệu không đổi. Không đổi cột Sheet, không cần chạy `nangCap`.
- 25/12/2026 (đợt 13): đổi giao diện theo mẫu THACO Support: thanh đầu xanh, menu trái nền trắng, biểu tượng nét thay emoji, thẻ bo góc, nút chính xanh lục, phông Inter; gom màu về biến ở `:root`. Menu trái trên máy tính, menu đáy trên điện thoại giữ nguyên. Chỉ đổi Css, Java, Index; chức năng, quyền, dữ liệu không đổi. Không cần chạy `nangCap`.
- 26/12/2026 (đợt 14): Leader thêm công việc mới vào danh mục ngay ở Theo công việc. Đổi Code.gs và Java.html. Không đổi cột Sheet, không cần chạy `nangCap`.
- 27/12/2026 (đợt 15): tên app thành Quản trị nhân công (tab, tên khi cài); nền đăng nhập và logo THACO theo hình người dùng gửi; thư mục `anh/` với icon và khai báo cài đặt. Link /exec lấy nền và icon tab từ địa chỉ workers.dev, đổi địa chỉ web thì sửa ở Css.html (`.auth`) và Code.gs (`doGet`). Đổi Code.gs, Css, Java, Index, `ghep.mjs`. Dữ liệu, quyền không đổi, không cần chạy `nangCap`.
- 28/12/2026 (đợt 16): import bắt đầu việc hàng loạt ở Giao việc (action `batdau`); mọi file mẫu import tô màu cột bắt buộc, có dòng ghi chú trên tên cột và trang hướng dẫn. Đổi Code.gs, Css, Java. Không đổi cột Sheet, không cần chạy `nangCap`.
- 28/12/2026 (đợt 17): khóa danh mục công việc trên app, chỉ thêm, sửa, xóa ở sheet CONG_VIEC; tiêu chí hoàn thành theo từng lần giao ở Giao việc, Sửa, import, Việc của tôi, hộp kết thúc, file Excel của Dashboard. Cột mới TIEU_CHI ở cuối GIAO_VIEC: phải chạy `nangCap` trước khi triển khai. Đổi Code.gs, Css, Java.
- 28/12/2026 (đợt 18): chi phí nhân công ở Dashboard, Thống kê và file Excel, chỉ Admin, Quản lý. Sheet mới CAI_DAT: chạy `nangCap` rồi nhập ô B2. Đổi Code.gs, Css, Java.
- 29/12/2026 (đợt 19): giờ còn lại theo tổ và từng người; LSX theo tháng; sheet DINH_MUC và import định mức; bảng LSX theo tổ; Dashboard thêm tổng giờ, đã giao, còn lại, hiệu suất giao việc. Phải chạy `nangCap` (tạo DINH_MUC, thêm dòng DON_GIA_GIO_DM ở CAI_DAT). Đổi Code.gs, Css, Java.
- 29/12/2026 (đợt 20): Dashboard thêm khối chi phí định mức, đã giao, đã hoàn thành và khối chi phí nhân công theo LSX, có chênh lệch, nút ẩn bảng. Không đổi cột Sheet, không cần chạy `nangCap`. Đổi Code.gs, Css, Java.
- 29/12/2026 (đợt 21): nút loại trừ Quản lý, Admin, Leader ở Dashboard và Giờ còn lại; thêm tổng nhân sự, đã giao, chưa giao (chung, từng tổ, Excel). Không đổi cột Sheet, không cần chạy `nangCap`. Đổi Code.gs, Css, Java.
- 29/12/2026 (đợt 22): chọn số dòng mỗi trang (25 đến 1.000) ở mọi danh sách có phân trang. Chỉ đổi Css, Java. Không đổi cột Sheet, không cần chạy `nangCap`.
- 29/12/2026 (đợt 23): Giao việc xem từ ngày đến ngày; bấm dòng tổ trong chi tiết LSX để mở từng việc; so tổng thời gian thực hiện với định mức; thẻ và nhãn đủ, còn lại, vượt định mức tính trên cả app. Action mới `candoict`, `dmuc`. Không đổi cột Sheet, không cần chạy `nangCap`. Đổi Code.gs, Css, Java.
- 29/12/2026 (đợt 24): báo vắng một hoặc nhiều ngày ở Giao việc; người vắng bị chặn giao việc và không tính vào giờ còn lại, định mức, Dashboard. Sheet mới VANG_MAT: phải chạy `nangCap`. Action mới `vang`, `baovang`, `xoavang`. Đổi Code.gs, Css, Java.
- 30/12/2026 (đợt 25): tách nhóm và tổ. NHAN_SU cột J là NHOM (quyền), cột K là TO (báo cáo); GIAO_VIEC thêm cột TO; KE_HOACH, GIAO_VIEC, DINH_MUC, VANG_MAT đổi tiêu đề TO thành NHOM. Dashboard có KPI, Theo tổ, Theo nhóm, lọc Tổ; Excel thêm trang Theo to. Phải chạy `nangCap`, triển khai ngay sau đó. Đổi Code.gs, Css, Java. Đổi nhãn theo người dùng: menu Tổng quan thành Thống kê (mã vẫn là `tongquan`), Nhân sự nhóm thành Thiết lập nhân sự (`nhansu`), Phân quyền thành Thiết lập phân quyền (`phanquyen`), Thu gọn menu thành Ẩn Menu, ô Thời gian tổng (giờ) thành Tổng giờ.
- 30/12/2026 (đợt 26): thẻ tổ, nhóm trên Dashboard xếp một hàng (máy tính), thấp hơn, ba cỡ chữ 12, 14, 16. Thẻ ghi số người, người vắng, việc xong, người đã giao; bỏ số Chưa giao vì suy ra được. Không đổi cột Sheet, không cần `nangCap`. Đổi Css, Java.
- 30/12/2026 (đợt 27): khóa nội dung công việc theo danh mục CONG_VIEC (chọn nhiều, mục Khác ghi rõ) ở Giao việc, Sửa, import; file mẫu giao việc thêm cột NOI_DUNG_KHAC, trang DANH_MUC thêm NHOM_LSX và TINH_TRANG. Không đổi cột Sheet, không cần `nangCap`. Đổi Code.gs, Css, Java.
- 30/12/2026 (đợt 28): Giao việc thêm hai hàng giờ giao, giờ thực hiện, chi phí, chênh lệch và bảng chênh lệch giờ so định mức LSX. Sheet DINH_MUC thêm cột L DINH_MUC_PHUT. Vai trò Quản lý đổi tên thành Manager, thêm Sub-leader quyền như Leader. Phải chạy `nangCap`. Khóa nhớ tạm định mức đổi thành `dm_thang2_`. Đổi Code.gs, Css, Java.
- 30/12/2026 (đợt 29): nội dung công việc thành bắt buộc ở Giao việc, Sửa, import; khung cảnh báo chặn; file mẫu, hướng dẫn trong file đổi theo. Không đổi cột Sheet, không cần `nangCap` nếu đã chạy ở đợt 28. Đổi Code.gs, Css, Java.
- 30/12/2026 (đợt 30): hộp Giao việc có số phút, định mức theo LSX, phút còn lại của nhân sự, giờ bắt đầu và kết thúc tự động, đổi thứ tự ưu tiên; tích công việc thì tự điền vào LSX đang chọn. Không đổi Code.gs, không đổi cột Sheet, không cần `nangCap`. Đổi Css, Java.
- 31/12/2026 (đợt 32): tối ưu tốc độ (kế hoạch tháng lớn nay nhớ tạm được, đọc CAI_DAT một lần, không tính lặp ngày, mã LSX, định dạng số giờ); xóa CSS `hnsu`, `nsu`, biểu tượng `phieu`, tham số `them` của `theTo`. Chức năng, giao diện, cột Sheet không đổi, không cần `nangCap`. Đổi Code.gs, Css, Java.
- 31/12/2026 (đợt 33): chữ trên Dashboard, Giao việc, menu theo mẫu đã duyệt; giờ tự động nối tiếp việc đã giao, tính riêng từng người; công tắc tự động bắt đầu theo giờ giao, hai dòng mới ở CAI_DAT (app tự thêm khi bật, `nangCap` cũng thêm). Cột Đã giao việc ở bảng Chi phí nhân công theo LSX (trước là Đã dùng) chỉ đổi tên, vẫn là thực tế chia định mức. Đổi Code.gs, Css, Java.
- 31/12/2026 (đợt 34): bỏ công tắc chung của đợt 33; công tắc Tự động bắt đầu | kết thúc theo từng lần giao (cần số phút) và theo các dòng đang lọc; tự kết thúc theo giờ giao. NGUON có thêm giá trị `Giao tự động`, không đổi cột, không cần `nangCap`. Đổi Code.gs, Css, Java.
- 31/12/2026 (đợt 35): bố cục hộp Giao việc theo mẫu người dùng duyệt. Thẻ LSX ngày, LSX tháng, Công việc ở cạnh trên khung Việc; Ghi chú cùng hàng với giờ; hai nút chọn ở góc dưới bên phải mỗi khung; mỗi việc một dòng mỏng, kéo thả đổi thứ tự thay hai mũi tên. Bỏ dòng tên người vắng (người vắng vẫn không hiện để chọn), các câu hướng dẫn, câu báo điền việc, câu cạnh công tắc, nút Chép ô đầu vào các ô trống. Logic giao việc không đổi. Không đổi Code.gs, không đổi cột, không cần `nangCap`. Đổi Css, Java.
