/* Xử lý dữ liệu, đăng nhập, phân quyền. Chạy trên Apps Script. Tìm phần cần sửa theo mục 5 của BAN_DO_MA.md. */
const TZ = 'Asia/Ho_Chi_Minh',
  ADMIN = '2208807';
const sh = n => SpreadsheetApp.getActive().getSheetByName(n);
const rows = n => sh(n).getDataRange().getValues().slice(1);
const fmt = (d, f) => Utilities.formatDate(d, TZ, f);
const uid = () => Utilities.getUuid().replace(/-/g, '');
const QUYEN_ = ['dashboard', 'xemtatca', 'import', 'theolsx', 'theoviec', 'nhansu', 'kehoach'],
  SX_ = 'Sản xuất',
  TU_BD_ = 'Giao tự động', // giá trị cột NGUON của việc được giao có bật Tự động bắt đầu, kết thúc
  TU_GHI_ = 'Tự ghi'; // SX_: công việc của dòng có LSX; TU_GHI_: giá trị cột NGUON của việc ngoài việc được giao
const LOAI_ = ['Hành chính', 'Tăng ca', 'Làm ca'],
  TT_ = ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Đã xóa', 'Chờ hủy', 'Đã hủy'];
const LOI_LOAI_ = `Loại giờ phải là ${LOAI_.join(', ')}`;
// Số thứ tự cột GIAO_VIEC khi đọc bằng r[...]: 0 ID, 1 NGAY, 2 MSNV, 3 HO_TEN, 4 NHOM, 5 CONG_VIEC, 6 LSX, 7 LOAI_GIO, 8 DK_BAT_DAU, 9 DK_KET_THUC, 10 GHI_CHU,
// 11 NGUOI_GIAO, 12 LUC_GIAO, 13 BAT_DAU, 14 KET_THUC, 15 SO_PHUT, 16 TRANG_THAI, 17 NGUON, 18 TIEN_DO, 19 GHI_CHU_NV, 20 LY_DO_HUY, 21 CAP_NHAT, 22 TIEU_CHI, 23 TO (tổ lúc giao, chỉ để báo cáo)
// Trong mã, `to` là NHÓM (cột NHOM, quyết định quyền xem, giao việc, báo vắng, kế hoạch); `toBC` là TỔ (cột TO, chỉ để báo cáo, Dashboard, KPI). Không dùng toBC để xét quyền.
const COT_GV_ = [
  'ID',
  'NGAY',
  'MSNV',
  'HO_TEN',
  'NHOM',
  'CONG_VIEC',
  'LSX',
  'LOAI_GIO',
  'DK_BAT_DAU',
  'DK_KET_THUC',
  'GHI_CHU',
  'NGUOI_GIAO',
  'LUC_GIAO',
  'BAT_DAU',
  'KET_THUC',
  'SO_PHUT',
  'TRANG_THAI',
  'NGUON',
  'TIEN_DO',
  'GHI_CHU_NV',
  'LY_DO_HUY',
  'CAP_NHAT',
  'TIEU_CHI',
  'TO'
];
const con_ = r => !!r[0] && r[16] !== TT_[3],
  conLam_ = r => con_(r) && r[16] !== TT_[5]; // con_: dòng chưa xóa; conLam_: chưa xóa và chưa hủy
/* Khung giờ làm việc và giờ nghỉ, dùng để tính giờ còn lại chưa giao. loai: số thứ tự trong LOAI_. Đổi khung giờ, giờ nghỉ thì sửa ở đây.
 * Ca ngắn và ca dài cùng là loại giờ Làm ca, phân biệt bằng giờ kết thúc dự kiến: sau giờ kết thúc ca ngắn là ca dài. */
const KHUNG_ = [
  { ten: 'Hành chính', loai: 0, bd: '07:30', kt: '16:30', nghi: ['11:30', '12:30'] },
  { ten: 'Tăng ca', loai: 1, bd: '17:15', kt: '20:45', nghi: ['16:30', '17:15'] },
  { ten: 'Ca ngắn', loai: 2, bd: '20:45', kt: '05:30', nghi: ['01:00', '02:00'] },
  { ten: 'Ca dài', loai: 2, bd: '20:45', kt: '07:30', nghi: ['01:00', '02:15'] }
];
const HIEU_SUAT_ = 0.93; // phần thời gian một người làm được thật trong khung giờ
const NGHI_TRUA_ = KHUNG_[0].nghi; // trừ khỏi việc Hành chính làm qua trưa
// Sheet DINH_MUC: mỗi dòng một sản phẩm của một LSX trong tháng. Từ A đến J cùng vị trí với Data_Kế hoạch: B là LSX, G số lượng, I định mức một sản phẩm, J tổng định mức của dòng
const COT_DM_ = [
  'THANG',
  'LSX',
  'MA_SP',
  'TEN_SP',
  'KHACH_HANG',
  'DVT',
  'SO_LUONG',
  'NHAN_SU_TNDH',
  'DINH_MUC_SP',
  'TONG_DINH_MUC',
  'NHOM',
  'DINH_MUC_PHUT' // phút định mức của cả dòng, nhập tay; trống thì đổi từ TONG_DINH_MUC
];
// Sheet VANG_MAT: mỗi dòng một đợt vắng của một người, tính cả ngày đầu và ngày cuối
const COT_VANG_ = ['ID', 'TU_NGAY', 'DEN_NGAY', 'MSNV', 'HO_TEN', 'NHOM', 'LY_DO', 'NGUOI_BAO', 'LUC_BAO'];
// So chữ không tính dấu, hoa thường, khoảng trắng thừa: "tang ca" là "Tăng ca"
const tron_ = s =>
  String(s ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/gi, 'd')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
const khop_ = (ds, v) => {
  const i = ds.indexOf(v);
  return i >= 0 ? i : ds.findIndex(x => tron_(x) === tron_(v));
};
const safe = s =>
  String(s)
    .trim()
    .replace(/^[=+\-@]+/, '');
/** Chữ người dùng gửi lên: bỏ ký tự công thức ở đầu, cắt độ dài. */
const chu_ = (v, dai = 200) => safe(v ?? '').slice(0, dai);
/** Tiêu chí hoàn thành: giữ xuống dòng và gạch đầu dòng, chỉ bỏ dấu = ở đầu để không thành công thức. */
const chuTC_ = v =>
  String(v ?? '')
    .trim()
    .replace(/^[=\s]+/, '')
    .slice(0, 500);
const hoa_ = s =>
  String(s ?? '')
    .normalize('NFC')
    .trim()
    .toUpperCase();
const homNay_ = () => fmt(new Date(), 'yyyy-MM-dd');
/** Kể tối đa 20 mục để ghi LOG. */
const ke_ = (ds, ten) => ds.slice(0, 20).map(ten).join(', ') + (ds.length > 20 ? ' và các việc khác' : '');
/* Vai trò: Manager toàn quyền; Leader là tổ trưởng, Sub-leader là nhóm trưởng, hai vai trò này quyền như nhau. Sheet còn ghi 'Quản lý' (tên cũ, trước đợt 28) thì vẫn là Manager. */
const VAI_TRO_ = ['Admin', 'Manager', 'Leader', 'Sub-leader', 'User'];
const QL_CU_ = 'Quản lý';
const docVT_ = v => {
  const s = String(v ?? '').normalize('NFC').trim();
  return s === QL_CU_ ? 'Manager' : VAI_TRO_.includes(s) ? s : 'User';
};
const SAN_ = { User: ['giaoviec', 'tongquan'], Leader: ['giaoviec', 'tongquan', 'dashboard'] }; // quyền có sẵn theo vai trò; cột QUYEN chỉ để cấp thêm các quyền trong QUYEN_
/* Hàm tên kết thúc bằng _ thì trình duyệt không gọi được. Hàm nội bộ mới phải đặt tên như vậy. */
const NGAY_NHO_ = new Map();
function ymd_(v) {
  if (v instanceof Date) {
    const t = v.getTime();
    let d = NGAY_NHO_.get(t); // cột NGAY lặp lại vài trăm giá trị trên cả sheet nên mỗi giá trị chỉ đổi một lần
    if (d === undefined) NGAY_NHO_.set(t, (d = new Date(t + 7 * 36e5).toISOString().slice(0, 10))); // giờ VN
    return d;
  }
  const m = String(v).match(/(\d{1,2})[\/:-](\d{1,2})[\/:-](\d{4})/);
  return m ? `${m[3]}-${('0' + m[2]).slice(-2)}-${('0' + m[1]).slice(-2)}` : '';
}
function hash_(p, salt) {
  salt = salt || uid();
  let h = salt + p;
  for (let i = 0; i < 200; i++)
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  return salt + '$' + h;
}
const log = (msnv, a) => sh('LOG').appendRow([new Date(), msnv, a]);
// MSNV dạng số bỏ số 0 đầu, để 01234567 và 1234567 là một tài khoản
const ma = m => {
  const s = String(m).trim();
  return /^\d+$/.test(s) ? String(Number(s)) : s;
};
// Phiên gắn với mật khẩu: đổi hoặc cấp lại mật khẩu thì phiên cũ hết hiệu lực
const phien = (msnv, pass) => msnv + '|' + pass.slice(-16);
function laChuFile_() {
  const me = Session.getEffectiveUser().getEmail();
  return !!me && Session.getActiveUser().getEmail() === me;
}
/** Chạy lại một lượt đọc, tối đa 3 lần: người khác xóa dòng giữa hai lần đọc thì số dòng bị lệch hoặc vượt cuối sheet. doc(cuoi): cuoi là true ở lần cuối. */
function docLai_(doc) {
  for (let i = 0; ; i++)
    try {
      return doc(i === 2);
    } catch (e) {
      if (i === 2) throw e;
    }
}
/** Xóa hẳn các dòng khỏi sheet, từ dưới lên, dòng liền nhau xóa chung. Gọi trong khoa_. Google không cho xóa hết dòng dưới tiêu đề nên khi đó thêm một dòng trống trước. */
function xoaDong_(s, dong) {
  const ds = [...new Set(dong)].sort((a, b) => b - a),
    cuoi = s.getMaxRows();
  if (ds.length >= cuoi - Math.max(1, s.getFrozenRows())) s.insertRowsAfter(cuoi, 1);
  for (let i = 0; i < ds.length;) {
    let j = i + 1;
    while (j < ds.length && ds[j] === ds[j - 1] - 1) j++;
    s.deleteRows(ds[j - 1], j - i);
    i = j;
  }
}
/** Đọc KE_HOACH hoặc GIAO_VIEC (cột B là ngày) trong khoảng ngày: xem cột ngày trước, rồi chỉ đọc đoạn dòng cần.
 * Sheet chưa đủ cột thì đọc số cột đang có. Mỗi dòng trả về có thêm r.dong là số dòng trong sheet. */
function docNgay_(ten, cot, tu, den) {
  const s = sh(ten),
    trong = v => {
      const d = ymd_(v);
      return d >= tu && d <= den;
    };
  return docLai_(cuoi => {
    const n = s ? s.getLastRow() - 1 : 0;
    if (n < 1) return [];
    const co = s
        .getRange(2, 2, n, 1)
        .getValues()
        .map(r => trong(r[0])),
      a = co.indexOf(true),
      b = co.lastIndexOf(true);
    if (a < 0) return [];
    const v = s.getRange(a + 2, 1, b - a + 1, Math.min(cot, s.getMaxColumns())).getValues();
    if (!cuoi && v.some((r, i) => trong(r[1]) !== co[a + i])) throw new Error('Sheet vừa đổi, đọc lại.');
    return v
      .map((r, i) => {
        r.dong = a + i + 2;
        return r;
      })
      .filter(r => trong(r[1]))
      .map(r => (ten === 'GIAO_VIEC' && cot > 16 ? chuan_(r) : r));
  });
}
/* Số bản của dữ liệu trên Sheet. Đổi mỗi khi có người sửa tay trên Google Sheets hoặc sửa kế hoạch, nhân sự trên app.
 * Trang đang mở hỏi số này theo phút, thấy khác thì tải lại; bản nhớ tạm của danh mục cũng bỏ theo. */
const ban_ = () => CacheService.getScriptCache().get('ban') || '0';
const tangBan_ = () => {
  CacheService.getScriptCache().put('ban', Date.now() + uid().slice(0, 6), 21600);
  quenTBD_();
};
/** Số bản gửi cho trang: thêm phần đổi mỗi khi có việc tự bắt đầu, tự kết thúc, để trang tải lại mà bản nhớ danh mục (theo ban_) vẫn dùng tiếp. */
const banTrang_ = () => ban_() + (CacheService.getScriptCache().get('bantd') || '');
/** Nhớ tạm danh mục 2 phút, dùng chung mọi người. Danh sách trống không nhớ. moi=true: bỏ bản nhớ, đọc lại sheet. */
function nho_(ten, moi, doc) {
  const c = CacheService.getScriptCache(),
    khoa = ten + '|' + ban_(),
    cu = moi ? null : c.get(khoa);
  if (cu) {
    if (cu[0] !== '#') return JSON.parse(cu);
    const k = cu.slice(1).split(','),
      m = c.getAll(k);
    if (k.every(x => m[x])) return JSON.parse(k.map(x => m[x]).join('')); // mất một phần thì đọc lại sheet
  }
  const v = doc();
  if (v.length)
    try {
      const s = JSON.stringify(v),
        D = 3e4; // Google giới hạn 100 KB mỗi khóa, một chữ tiếng Việt tối đa 3 byte
      if (s.length <= D) c.put(khoa, s, 120);
      else {
        const id = uid().slice(0, 12),
          phan = {};
        for (let i = 0; i * D < s.length; i++) phan[id + '_' + i] = s.slice(i * D, (i + 1) * D);
        c.putAll(phan, 150);
        c.put(khoa, '#' + Object.keys(phan).join(','), 120);
      }
    } catch (e) {
      c.remove(khoa);
    }
  else c.remove(khoa);
  return v;
}
const khoaDong_ = (ngay, msnv, viec, lsx) => JSON.stringify([ngay, ma(msnv), String(viec), String(lsx)]);
const gioDung_ = g => /^([01]\d|2[0-3]):[0-5]\d$/.test(g);
// Ô giờ trong sheet: chữ "07:30", hoặc kiểu giờ nếu có người sửa tay
const gioO_ = v => {
  const g =
    v instanceof Date
      ? fmt(v, 'HH:mm')
      : String(v || '')
          .trim()
          .replace(/^(\d):/, '0$1:');
  return gioDung_(g) ? g : '';
};
const phutNgay_ = g => Number(g.slice(0, 2)) * 60 + Number(g.slice(3));
/** Số phút từ bd đến kt. Kết thúc nhỏ hơn bắt đầu là làm qua đêm, tính sang hôm sau. */
const soPhut_ = (bd, kt) => (phutNgay_(kt) - phutNgay_(bd) + 1440) % 1440;
/** Lý do giờ không hợp lệ, hoặc chuỗi rỗng. Quá 16 giờ thường là gõ ngược hai ô. Giao diện có hàm loiGio cùng quy tắc. */
function loiGio_(bd, kt) {
  if (!bd || !kt) return 'Thiếu giờ bắt đầu hoặc kết thúc';
  if (!gioDung_(bd) || !gioDung_(kt)) return 'Giờ không hợp lệ, cần dạng 07:30';
  const n = soPhut_(bd, kt);
  return !n ? 'Giờ kết thúc phải khác giờ bắt đầu' : n > 960 ? 'Dài quá 16 giờ, kiểm tra lại hai giờ' : '';
}
/**
 * So việc tự ghi với GIAO_VIEC, chỉ đọc một lần cho cả khoảng ngày. ds: {ngay,msnv,ten,to,viec,lsx,loai,bd,kt,so}.
 * moi: dòng chưa có. trung: số dòng đã tự ghi, bỏ qua và giữ nguyên trong sheet. khac: tên các dòng trùng nhưng khác giờ.
 * giao: [số dòng, tên] của việc đã được giao, phải ghi giờ ở việc đó. chong: dòng mới chồng giờ với dòng khác của cùng người, chỉ để cảnh báo.
 */
function phanLoai_(ds) {
  const kq = { moi: [], trung: 0, khac: [], giao: [], chong: [] };
  if (!ds.length) return kq;
  const da = new Map(),
    duocGiao = new Set(),
    lich = new Map();
  const khoa = (d, m, viec, lsx, loai) => khoaDong_(d, m, viec, lsx) + loai;
  const them = (ngay, msnv, k, ten, bd, kt) => {
    if (loiGio_(bd, kt)) return;
    const n = ngay + '|' + ma(msnv),
      a = phutNgay_(bd);
    if (!lich.has(n)) lich.set(n, []);
    lich.get(n).push({ k, ten, a, b: a + soPhut_(bd, kt) });
  };
  docCacNgay_(
    'GIAO_VIEC',
    COT_GV_.length,
    ds.map(x => x.ngay)
  )
    .filter(conLam_)
    .forEach(r => {
      const d = ymd_(r[1]),
        k = khoa(d, r[2], r[5], r[6], r[7]),
        bd = gioO_(r[13]),
        kt = gioO_(r[14]);
      if (r[17] === TU_GHI_) da.set(k, bd + '-' + kt);
      else duocGiao.add(k);
      them(d, r[2], String(r[0]), String(r[6] || r[5]), bd, kt);
    });
  ds.forEach(x => {
    const k = khoa(x.ngay, x.msnv, x.viec, x.lsx, x.loai),
      cu = da.has(k) ? k : khoa(x.ngay, x.msnv, x.viec, x.lsx, ''); // dòng chuyển từ DATA không có loại giờ
    if (da.has(cu)) {
      kq.trung++;
      if (da.get(cu) !== x.bd + '-' + x.kt) kq.khac.push(x.lsx || x.viec);
      return;
    }
    if (duocGiao.has(k)) return void kq.giao.push([x.so || 0, x.lsx || x.viec]);
    da.set(k, x.bd + '-' + x.kt);
    kq.moi.push(x);
    them(x.ngay, x.msnv, k, x.lsx || x.viec, x.bd, x.kt);
  });
  kq.moi.forEach(x => {
    const k = khoa(x.ngay, x.msnv, x.viec, x.lsx, x.loai),
      a = phutNgay_(x.bd),
      b = a + soPhut_(x.bd, x.kt);
    const o = lich.get(x.ngay + '|' + ma(x.msnv)).find(y => y.k !== k && y.a < b && a < y.b);
    if (o) kq.chong.push([x.so || 0, `${x.lsx || x.viec} (${x.bd}-${x.kt}) chồng giờ với ${o.ten}`]);
  });
  return kq;
}
/** Thêm dòng vào cuối GIAO_VIEC bằng một lần setValues; cột TO lấy tổ hiện tại của người làm. ns: các dòng NHAN_SU. Gọi trong khoa_. Trả số dòng sheet của dòng đầu tiên vừa thêm. */
function themGV_(s, v, ns = rows('NHAN_SU')) {
  const nv = bangTK_(ns),
    cuoi = s.getLastRow(),
    thieu = cuoi + v.length - s.getMaxRows();
  if (thieu > 0) s.insertRowsAfter(s.getMaxRows(), thieu); // sheet hết dòng trống
  [
    [5, 3],
    [9, 2],
    [14, 2],
    [23, 2]
  ].forEach(([c, k]) => s.getRange(cuoi + 1, c, v.length, k).setNumberFormat('@')); // giữ nhóm, mã LSX, giờ, tiêu chí, tổ dạng chữ
  s.getRange(cuoi + 1, 1, v.length, COT_GV_.length).setValues(
    v.map(r => {
      const d = r.concat(Array(COT_GV_.length - r.length).fill('')); // các cột nhân viên báo để trống
      d[23] = d[23] || nv.get(ma(r[2]))?.toBC || '';
      return d;
    })
  );
  return cuoi + 1;
}
const idGV_ = () => 'G' + uid().slice(0, 12),
  ngayGV_ = d => new Date(d + 'T00:00:00+07:00');
/** Ghi việc ngoài việc được giao vào GIAO_VIEC, trạng thái Hoàn thành, NGUON là Tự ghi. Dòng đã có thì bỏ qua, không đổi giờ đã lưu. */
function ghi_(u, ds, ns) {
  const s = sheetGV_();
  return khoa_(() => {
    const { moi, trung, khac, giao, chong } = phanLoai_(ds),
      luc = new Date();
    if (moi.length)
      themGV_(
        s,
        moi.map(x => [
          idGV_(),
          ngayGV_(x.ngay),
          Number(x.msnv),
          x.ten,
          x.to,
          x.viec,
          x.lsx,
          x.loai,
          '',
          '',
          '',
          Number(u.msnv),
          luc,
          x.bd,
          x.kt,
          phutCong_(x.loai, x.bd, x.kt),
          TT_[2],
          TU_GHI_
        ]),
        ns
      );
    return { luu: moi.length, trung, khac, giao, chong };
  });
}
const viec_ = moi =>
  nho_('dm_viec', moi, () =>
    rows('CONG_VIEC')
      .filter(r => r[1])
      .map(r => ({ ten: String(r[1]), tieuChi: chuTC_(r[2]) }))
  );
/**
 * Nội dung có sẵn của một công việc trong CONG_VIEC, trả hàm tra theo tên: tiêu chí ở cột C, không có thì chính tên công việc.
 * Trống với việc Khác (phải ghi rõ) và việc theo LSX (người giao phải chọn), trừ khi CONG_VIEC có dòng "Sản xuất" kèm tiêu chí.
 */
const tieuChiSan_ = ds => {
  const m = new Map(ds.map(x => [tron_(x.ten), x.tieuChi || (laKhac_(x.ten) || tron_(x.ten) === tron_(SX_) ? '' : x.ten)]));
  return viec => m.get(tron_(viec)) || '';
};
/* Nội dung công việc (cột TIEU_CHI): chỉ nhận tên công việc trong CONG_VIEC, tiêu chí ghi sẵn của chính công việc đó, hoặc "Khác: nội dung ghi rõ". Nhiều nội dung cách nhau dấu ;
   laKhac_, gonND_, mauND_, docND_ cùng quy tắc với laKhac, gonND, mauND, docND trong Java.html: sửa một bên thì sửa cả hai. */
const laKhac_ = ten => /^KHAC( ?\(|$)/.test(tron_(ten));
/** Đưa xuống dòng và dấu ; về một dạng để so. */
const gonND_ = v =>
  String(v ?? '')
    .normalize('NFC')
    .replace(/\s*[;\n]+\s*/g, '; ')
    .replace(/\s+/g, ' ')
    .replace(/^[; ]+|[; ]+$/g, '');
/** Các nội dung được nhận, dài trước để "Giao hàng gấp" không bị hiểu là "Giao hàng". */
const mauND_ = ds => {
  const khac = ds.some(laKhac_);
  return ds
    .concat(khac ? ['Khác'] : [])
    .map(v => ({ v, k: gonND_(v).toLowerCase(), khac: laKhac_(v) }))
    .filter(o => o.k)
    .sort((a, b) => b.k.length - a.k.length);
};
/** Tách chuỗi nội dung. Trả {chon: [nội dung], co: có mục Khác, chu: chữ ghi ở mục Khác, sai: [phần không có trong danh mục]}. Sau "Khác:" là chữ tự do đến hết. */
const docND_ = (v, mau) => {
  const kq = { chon: [], co: false, chu: '', sai: [] };
  let con = gonND_(v);
  while (con) {
    const t = con.toLowerCase(),
      m = mau.find(o => t.startsWith(o.k) && (o.khac ? /^( ?:|;|$)/ : /^(;|$)/).test(t.slice(o.k.length)));
    let du = m ? con.slice(m.k.length) : con.replace(/^[^;]*/, '');
    if (!m) kq.sai.push(con.slice(0, con.length - du.length));
    else if (!m.khac) kq.chon.includes(m.v) || kq.chon.push(m.v);
    else {
      kq.co = true;
      if (/^ ?:/.test(du)) {
        kq.chu = du.replace(/^ ?: ?/, '');
        du = '';
      }
    }
    con = du.replace(/^[; ]+/, '');
  }
  return kq;
};
const THIEU_ND_ = 'Thiếu nội dung công việc. Chọn trong danh sách công việc; trong file Excel thì điền cột TIEU_CHI';
/**
 * Hàm kiểm tra nội dung công việc của một việc giao. danhMuc: viec_(). Trả hàm (viec, tc, khac, cu, cungViec) -> {v} hoặc {loi}.
 * Nội dung là bắt buộc (đợt 29): để trống thì báo lỗi, kể cả việc cũ đang trống. tc null: lấy nội dung có sẵn của công việc, xem tieuChiSan_; khac: ô NOI_DUNG_KHAC của file import; cu: nội dung đang lưu của việc đang sửa, vẫn được chọn lại, kể cả chữ gõ tự do từ trước đợt 27; cungViec: việc đó không đổi nội dung, giữ nguyên thì luôn nhận.
 */
function kiemND_(danhMuc) {
  const san = tieuChiSan_(danhMuc),
    ten = danhMuc.map(x => x.ten),
    nho = new Map();
  return (viec, tc, khac, cu, cungViec) => {
    const o = chu_(khac);
    if (cungViec && cu && !o && (tc == null || gonND_(tc) === gonND_(cu))) return { v: cu };
    if (!nho.has(viec)) nho.set(viec, mauND_(ten.concat(san(viec))));
    let mau = nho.get(viec);
    if (cu && docND_(cu, mau).sai.length) mau = mauND_(ten.concat(san(viec), cu));
    const k = docND_(tc == null ? san(viec) : tc, mau),
      chu = o || chu_(k.chu);
    if (k.sai.length)
      return { loi: 'Nội dung công việc phải đúng danh sách công việc. Nhiều nội dung thì cách nhau dấu ; còn nội dung ngoài danh sách thì chọn Khác và ghi rõ' };
    if (o && !ten.some(laKhac_)) return { loi: 'Danh mục CONG_VIEC không có mục Khác nên không nhận NOI_DUNG_KHAC' };
    if ((k.co || laKhac_(viec)) && !chu) return { loi: 'Chọn Khác thì phải ghi rõ nội dung' };
    const v = k.chon.concat(chu ? 'Khác: ' + chu : []).join('; ');
    if (!v) return { loi: THIEU_ND_ };
    return v.length > 500 ? { loi: 'Nội dung công việc dài quá 500 ký tự, hãy chọn bớt' } : { v: chuTC_(v) };
  };
}
// Bản nhớ tạm dùng chung nên giữ kế hoạch của mọi nhóm, lọc theo người xem sau khi đọc
const keHoach_ = (u, d, moi) =>
  nho_('dm_kh2_' + d, moi, () =>
    docNgay_('KE_HOACH', 8, d, d)
      .filter(r => r[2])
      .map(r => ({
        lsx: String(r[2]),
        moTa: String(r[3]),
        to: String(r[4] || ''),
        loai: [0, 1, 2].filter(i => String(r[5 + i] || '').trim())
      }))
  ).filter(x => thayKH_(u, x.to)); // loai: cột F, G, H có dấu x, theo thứ tự LOAI_

/** Index.html gọi hàm này để ghép Css.html và Java.html vào trang. */
const nhung_ = ten => HtmlService.createHtmlOutputFromFile(ten).getContent();
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Quản trị nhân công')
    .setFaviconUrl('https://quantri-nhancong.thckphongkhovattu.workers.dev/anh/tab-48.png')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Chạy 1 lần trong trình soạn thảo. Mật khẩu tạm của Admin xem ở Nhật ký thực thi. */
function setup() {
  if (!laChuFile_()) return;
  const ns = sh('NHAN_SU');
  if (rows('NHAN_SU').some(r => r[3])) return;
  SpreadsheetApp.getActive().setSpreadsheetTimeZone(TZ);
  const people = new Map();
  rows('NHAN_SU')
    .filter(r => r[1])
    .forEach(r => people.set(String(r[1]), r[2]));
  if (sh('GHC'))
    rows('GHC').forEach(r => {
      if (/^\d{7,8}$/.test(String(r[4]))) people.set(String(r[4]), r[5]);
    });
  if (!people.has(ADMIN)) people.set(ADMIN, 'Nguyễn Sinh Tuấn');
  const temp = uid().slice(0, 8);
  const out = [...people].map(([m, t], i) => [
    i + 1,
    Number(m),
    t,
    m === ADMIN ? hash_(temp) : '',
    new Date(),
    m === ADMIN ? 'Admin' : 'User',
    'Đang dùng',
    m === ADMIN ? 'giaoviec,tongquan,dashboard,xemtatca' : 'giaoviec,tongquan',
    m === ADMIN ? 1 : '',
    '',
    ''
  ]);
  ns.clearContents();
  ns.getRange(1, 1, 1, 11).setValues([['STT', 'MSNV', 'HO_TEN', 'PASS', 'THOIGIAN_TAO', 'VAI_TRO', 'TRANG_THAI', 'QUYEN', 'DOI_MK', 'NHOM', 'TO']]);
  ns.getRange(2, 1, out.length, 11).setValues(out);
  ns.getRange('E:E').setNumberFormat('HH:mm dd/MM/yyyy');
  Logger.log('Mật khẩu tạm của ' + ADMIN + ': ' + temp);
}

/**
 * Nâng cấp Sheet. Chủ file chạy một lần trong trình soạn thảo, chạy lại không sao.
 * NHAN_SU: cột J là NHOM (tên cũ TO được đổi), cột K là TO, thiếu thì thêm. Tiêu đề TO cũ của GIAO_VIEC (E), KE_HOACH (E), DINH_MUC (K), VANG_MAT (F) đổi thành NHOM, dữ liệu giữ nguyên.
 * Cột TO ở cuối GIAO_VIEC: tổ lúc giao; dòng cũ điền theo cột K hiện nay.
 * Thêm sheet GIAO_VIEC hoặc cột còn thiếu của nó, hàng tiêu đề của LOG,
 * VAI_TRO: 'Quản lý' đổi thành Manager; danh sách thả xuống nếu có thì thêm Manager, Leader, Sub-leader; cố định hàng tiêu đề và các cột đầu.
 * Tạo sheet CAI_DAT nếu chưa có, để chủ file nhập chi phí nhân công; thêm dòng DON_GIA_GIO_DM vào sheet đó.
 * Tạo sheet DINH_MUC (kế hoạch và định mức theo tháng) nếu chưa có, đã có thì thêm cột còn thiếu ở cuối (cột L: DINH_MUC_PHUT). Sheet Data_Kế hoạch không bị đụng tới.
 * Chép các dòng của sheet DATA (cách ghi cũ) sang GIAO_VIEC, không sửa DATA. Dòng đã chép thì bỏ qua.
 * Kiểm tra hết rồi mới sửa: nếu có cột vướng dữ liệu khác thì dừng, chưa đổi gì.
 */
function nangCap() {
  if (!laChuFile_()) return;
  const ns = sh('NHAN_SU'),
    dt = sh('DATA');
  if (ns.getRange('I1').getValue() !== 'DOI_MK') throw new Error('Ô I1 của NHAN_SU phải là DOI_MK. Chưa có gì bị đổi.');
  // Trả true nếu cần thêm tiêu đề; báo lỗi nếu cột đang có dữ liệu khác
  const can = (s, cot, ten, cho) => {
    const co = Math.min(ten.length, s.getMaxColumns() - cot + 1);
    if (co < 1) return ten.length > 0;
    const v = s.getRange(1, cot, s.getMaxRows(), co).getValues();
    if (v[0].join() === ten.join()) return false;
    if (v.some(r => r.some(x => x !== '')))
      throw new Error(cho + ' đang có dữ liệu khác. Chuyển sang cột khác rồi chạy lại. Chưa có gì bị đổi.');
    return true;
  };
  // Trước đợt 25, cột nhóm có tiêu đề là TO. Nhận tiêu đề cũ rồi đổi tên sau khi kiểm tra xong mọi sheet
  const doi = [],
    ten = (s, cot, n) => (s && s.getMaxColumns() >= cot + n - 1 ? s.getRange(1, cot, 1, n).getValues()[0] : []),
    cu = (s, cot, chu) => {
      const co = s && ['TO', 'TỔ'].includes(to_(ten(s, cot, 1)[0]));
      if (co) doi.push([s, cot, chu]);
      return !!co;
    },
    canNhom = !cu(ns, 10, 'NHAN_SU') && can(ns, 10, ['NHOM'], 'Cột J của NHAN_SU'),
    canTo = can(ns, 11, ['TO'], 'Cột K của NHAN_SU');
  cu(sh('KE_HOACH'), 5, 'KE_HOACH');
  let gv = sh('GIAO_VIEC');
  cu(gv, 5, 'GIAO_VIEC');
  // Các cột đã có đúng thứ tự thì giữ, chỉ thêm phần còn thiếu ở cuối
  const dauGV = gv ? gv.getRange(1, 1, 1, Math.min(COT_GV_.length, gv.getMaxColumns())).getValues()[0] : [];
  if (doi.some(x => x[2] === 'GIAO_VIEC')) dauGV[4] = 'NHOM';
  let coGV = 0;
  while (coGV < COT_GV_.length && dauGV[coGV] === COT_GV_[coGV]) coGV++;
  const canGV = !gv || (coGV < COT_GV_.length && can(gv, coGV + 1, COT_GV_.slice(coGV), `Sheet GIAO_VIEC, từ cột ${coGV + 1}`));
  const dm = sh('DINH_MUC');
  const dauDM = dm ? dm.getRange(1, 1, 1, Math.min(COT_DM_.length, dm.getMaxColumns())).getValues()[0] : [];
  if (cu(dm, 11, 'DINH_MUC')) dauDM[10] = 'NHOM';
  let coDM = 0;
  while (coDM < COT_DM_.length && dauDM[coDM] === COT_DM_[coDM]) coDM++;
  // Cột L đã được nhập sẵn số phút mà chưa có tiêu đề thì chỉ thêm tiêu đề
  const cotL = COT_DM_.length,
    soSan =
      dm &&
      coDM === cotL - 1 &&
      dm.getMaxColumns() >= cotL &&
      dm
        .getRange(1, cotL, dm.getMaxRows(), 1)
        .getValues()
        .every(([x], i) => x === '' || (i > 0 && docSo_(x) >= 0)),
    canDM = !dm || (coDM < cotL && (soSan || can(dm, coDM + 1, COT_DM_.slice(coDM), `Sheet DINH_MUC, từ cột ${'ABCDEFGHIJKL'[coDM]}`)));
  let vm = sh('VANG_MAT');
  const cuVM = ten(vm, 1, COT_VANG_.length).join() === COT_VANG_.map((x, i) => (i === 5 ? 'TO' : x)).join() && cu(vm, 6, 'VANG_MAT'),
    canVM = !vm || (!cuVM && can(vm, 1, COT_VANG_, 'Sheet VANG_MAT'));
  // Từ đây mới bắt đầu sửa
  doi.forEach(([s, cot]) => s.getRange(1, cot, 1, 1).setValues([['NHOM']]));
  [
    [canNhom, 10, 'NHOM'],
    [canTo, 11, 'TO']
  ].forEach(([them, cot, chu]) => {
    if (!them) return;
    if (ns.getMaxColumns() < cot) ns.insertColumnsAfter(ns.getMaxColumns(), cot - ns.getMaxColumns());
    ns.getRange(1, cot, ns.getMaxRows(), 1).setNumberFormat('@'); // nhóm "1/2" không thành ngày
    ns.getRange(1, cot, 1, 1).setValues([[chu]]);
  });
  const o = ns.getRange('F2').getDataValidation();
  if (o && o.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
    const [ds, hien] = o.getCriteriaValues();
    const thieu = ['Manager', 'Leader', 'Sub-leader'].filter(v => !ds.includes(v));
    if (thieu.length || ds.includes(QL_CU_))
      ns.getRange(2, 6, ns.getMaxRows() - 1, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(ds.filter(v => v !== QL_CU_).concat(thieu), hien).setAllowInvalid(o.getAllowInvalid()).build()
      );
  }
  // Đổi tên vai trò cũ, chỉ ghi đúng các ô đó
  let doiVT = 0;
  rows('NHAN_SU').forEach((r, i) => {
    if (String(r[5]).normalize('NFC').trim() !== QL_CU_) return;
    ns.getRange(i + 2, 6).setValue('Manager');
    doiVT++;
  });
  if (canGV) {
    if (!gv) gv = SpreadsheetApp.getActive().insertSheet('GIAO_VIEC');
    const du = COT_GV_.length - gv.getMaxColumns(),
      n = () => gv.getMaxRows();
    if (du > 0) gv.insertColumnsAfter(gv.getMaxColumns(), du);
    gv.getRange(1, 1, 1, COT_GV_.length).setValues([COT_GV_]).setFontWeight('bold');
    gv.getRange(2, 2, n() - 1, 1).setNumberFormat('dd/MM/yyyy');
    gv.getRange(2, 13, n() - 1, 1).setNumberFormat('HH:mm dd/MM/yyyy');
    [
      [5, 3],
      [9, 2],
      [14, 2],
      [20, 2],
      [23, 2]
    ].forEach(([c, k]) => gv.getRange(2, c, n() - 1, k).setNumberFormat('@')); // nhóm, tên việc, mã LSX, giờ, ghi chú, tiêu chí, tổ giữ dạng chữ
    gv.getRange(2, 19, n() - 1, 1).setNumberFormat('0');
    gv.getRange(2, 22, n() - 1, 1).setNumberFormat('HH:mm dd/MM/yyyy');
    // Theo LSX, Theo công việc nay là quyền riêng: Leader đang dùng được thì giữ. Chỉ làm một lần, cùng lúc thêm cột NGUON.
    if (coGV <= COT_GV_.indexOf('NGUON'))
      rows('NHAN_SU').forEach((r, i) => {
        const x = taiKhoan(r, i + 2),
          moi = ['theolsx', 'theoviec'].filter(q => !x.cap.includes(q));
        if (x.leader && x.cap.includes('giaoviec') && moi.length) ns.getRange(x.row, 8).setValue(x.cap.concat(moi).join(','));
      });
  }
  const canCD = !sh('CAI_DAT');
  if (canCD) {
    const cd = SpreadsheetApp.getActive().insertSheet('CAI_DAT');
    cd.getRange(2, 2).setNumberFormat('@'); // giữ dạng chữ để 123.456 và 123,456 đều đọc đúng
    cd.getRange(1, 1, 2, 3).setValues([
      ['MUC', 'GIA_TRI', 'GHI_CHU'],
      ['CHI_PHI_NGAY_CONG', '', 'Đồng, cho một người một ngày 8 giờ. Chỉ Admin, Manager thấy trên app.']
    ]);
    cd.getRange(1, 1, 1, 3).setFontWeight('bold');
  }
  // Dòng đơn giá giờ của định mức: thêm vào dưới dòng cuối của CAI_DAT, đã có thì giữ
  const canDG = !rows('CAI_DAT').some(r => r[0] === MUC_DG_);
  if (canDG) {
    const cd = sh('CAI_DAT'),
      d = Math.max(2, cd.getLastRow()) + 1;
    if (d > cd.getMaxRows()) cd.insertRowsAfter(cd.getMaxRows(), 1);
    cd.getRange(d, 2).setNumberFormat('@');
    cd.getRange(d, 1, 1, 3).setValues([
      [MUC_DG_, '', 'Đồng một giờ, để đổi định mức ra giờ. Để trống thì lấy CHI_PHI_NGAY_CONG chia 8.']
    ]);
  }
  if (canDM) {
    const s = dm || SpreadsheetApp.getActive().insertSheet('DINH_MUC'),
      C = COT_DM_.length;
    if (s.getMaxColumns() < C) s.insertColumnsAfter(s.getMaxColumns(), C - s.getMaxColumns());
    const n = s.getMaxRows() - 1;
    s.getRange(1, coDM + 1, 1, C - coDM).setValues([COT_DM_.slice(coDM)]).setFontWeight('bold').setBackground('#ff9900').setFontColor('#ffffff');
    s.getRange(1, 12, 1, 1).setBackground('#0b5394');
    if (n > 0) s.getRange(2, 12, n, 1).setNumberFormat('#,##0.##');
    if (!coDM) s.getRange(1, 9, 1, 2).setBackground('#0b5394');
    if (n > 0 && !coDM) {
      s.getRange(2, 1, n, 6).setNumberFormat('@'); // tháng 4.26, mã LSX, mã sản phẩm giữ dạng chữ
      s.getRange(2, 7, n, 1).setNumberFormat('#,##0.##');
      s.getRange(2, 9, n, 2).setNumberFormat('#,##0');
      s.getRange(2, 11, n, 1).setNumberFormat('@');
    }
  }
  if (canVM) {
    if (!vm) vm = SpreadsheetApp.getActive().insertSheet('VANG_MAT');
    const C = COT_VANG_.length,
      n = vm.getMaxRows() - 1;
    if (vm.getMaxColumns() < C) vm.insertColumnsAfter(vm.getMaxColumns(), C - vm.getMaxColumns());
    vm.getRange(1, 1, 1, C).setValues([COT_VANG_]).setFontWeight('bold');
    if (n > 0) {
      vm.getRange(2, 2, n, 2).setNumberFormat('dd/MM/yyyy');
      vm.getRange(2, 6, n, 2).setNumberFormat('@'); // nhóm, lý do giữ dạng chữ
      vm.getRange(2, 9, n, 1).setNumberFormat('HH:mm dd/MM/yyyy');
    }
  }
  const chep = dt ? chepDATA_(dt, gv) : null,
    nGV = gv.getLastRow() - 1;
  const bo = nGV > 0 ? khoa_(() => dongBo_(gv, 2, nGV, () => false)) : { doi: 0, nhac: [] };
  tangBan_();
  const lg = sh('LOG'),
    dau = lg.getRange('A1').getValue(); // dòng 1 đang là dữ liệu thì chèn hàng tiêu đề lên trên
  if (dau === '' || dau instanceof Date) {
    if (dau) lg.insertRowBefore(1);
    lg.getRange(1, 1, 1, 3)
      .setValues([['THOI_GIAN', 'MSNV', 'HANH_DONG']])
      .setFontWeight('bold');
  }
  [
    ['NHAN_SU', 3],
    ['KE_HOACH', 3],
    ['CONG_VIEC', 0],
    ['LOG', 0],
    ['GIAO_VIEC', 4],
    ['CAI_DAT', 0],
    ['DINH_MUC', 2],
    ['VANG_MAT', 0]
  ].forEach(([t, c]) => {
    const s = sh(t);
    s.setFrozenRows(1);
    if (c) s.setFrozenColumns(c);
  });
  const nsMoi = rows('NHAN_SU'),
    nhieu = [...toCuaNhom_(nsMoi).values()].filter(x => x.to.length > 1),
    chua = dsTK_(nsMoi).filter(x => x.active && !x.full && !x.toBC);
  Logger.log(
    `Đã nâng cấp. NHAN_SU: ${canNhom ? 'thêm cột NHOM' : 'đã có cột NHOM'}, ${canTo ? 'thêm cột TO' : 'đã có cột TO'}. ${doi.length ? `Đổi tiêu đề TO thành NHOM ở ${doi.map(x => x[2]).join(', ')}. ` : ''}${nhieu.length ? `Nhóm đang nằm ở nhiều tổ: ${nhieu.map(x => `${x.ten} (${x.to.join(', ')})`).join('; ')}. ` : ''}${chua.length ? `Chưa có tổ: ${ke_(chua, x => `${x.msnv} ${x.ten}`)}. ` : ''}GIAO_VIEC: ${!canGV ? 'đã đủ cột' : coGV ? 'thêm cột ' + COT_GV_.slice(coGV).join(', ') : 'vừa tạo'}. CAI_DAT: ${canCD ? 'vừa tạo, hãy nhập chi phí ngày công vào ô B2' : chiPhi_() ? 'đã có chi phí ngày công' : 'chưa có chi phí ngày công ở ô B2'}${canDG ? `, thêm dòng ${MUC_DG_}` : ''}. ${doiVT ? `Đổi vai trò Quản lý thành Manager cho ${doiVT} người. ` : ''}DINH_MUC: ${!canDM ? 'đã đủ cột' : coDM ? 'thêm cột ' + COT_DM_.slice(coDM).join(', ') : 'vừa tạo'}. VANG_MAT: ${canVM ? 'vừa tạo' : 'đã có'}. ${bo.doi ? `Tính lại ${bo.doi} dòng GIAO_VIEC. ` : ''}${bo.nhac.length ? `Cần xem lại ${bo.nhac.length} chỗ: ${bo.nhac.slice(0, 10).join('; ')}. ` : ''}` +
      (!chep
        ? 'Không có sheet DATA.'
        : `DATA có ${chep.tong} dòng: chép ${chep.moi} dòng sang GIAO_VIEC, ${chep.da} dòng đã có, ${chep.hong} dòng thiếu ngày hoặc MSNV nên không chép. ${chep.hong ? 'Sửa các dòng thiếu rồi chạy lại trước khi xóa DATA.' : 'Có thể xóa sheet DATA.'}`)
  );
}
/** Chép sheet DATA cũ sang GIAO_VIEC thành việc Tự ghi. Loại giờ để trống vì DATA không có; tiêu chí giữ ở ghi chú. */
function chepDATA_(dt, gv) {
  const nguon = dt
      .getDataRange()
      .getValues()
      .slice(1)
      .filter(r => r.some(x => x !== '')),
    tot = nguon.filter(r => ymd_(r[1]) && Number(r[2]) && r[4] !== '');
  const to = new Map(
    rows('NHAN_SU')
      .filter(r => r[1])
      .map(r => [ma(r[1]), String(r[9] || '').trim()])
  );
  return khoa_(() => {
    const n = gv.getLastRow() - 1,
      da = new Set(
        n < 1
          ? []
          : gv
              .getRange(2, 1, n, COT_GV_.length)
              .getValues()
              .filter(r => r[17] === TU_GHI_)
              .map(r => khoaDong_(ymd_(r[1]), r[2], r[5], r[6]))
      );
    const moi = tot.filter(r => !da.has(khoaDong_(ymd_(r[1]), r[2], r[4], r[5])));
    if (moi.length)
      themGV_(
        gv,
        moi.map(r => {
          const bd = gioO_(r[7]),
            kt = gioO_(r[8]),
            du = !loiGio_(bd, kt);
          return [
            idGV_(),
            ngayGV_(ymd_(r[1])),
            Number(r[2]),
            r[3],
            to.get(ma(r[2])) || '',
            r[4],
            r[5],
            '',
            '',
            '',
            r[6] ? 'Tiêu chí: ' + safe(r[6]) : '',
            '',
            r[1] instanceof Date ? r[1] : '',
            du ? bd : '',
            du ? kt : '',
            du ? soPhut_(bd, kt) : '',
            TT_[2],
            TU_GHI_
          ];
        })
      );
    return { tong: nguon.length, moi: moi.length, da: tot.length - moi.length, hong: nguon.length - tot.length };
  });
}

const to_ = s =>
  String(s || '')
    .normalize('NFC')
    .replace(/\s+/g, '')
    .toUpperCase(); // so tên nhóm không tính khoảng trắng và hoa thường: "H.VŨ" và "H. Vũ" là một. Giao diện có hàm chuanTo cùng quy tắc
// Chưa có mật khẩu: đăng nhập lần đầu bằng MSNV và phải đổi ngay. Ô PASS không phải mã băm (ví dụ số 1) tính là chưa có mật khẩu.
// full: toàn quyền, gồm Admin và Manager. cap: quyền ghi ở cột QUYEN. quyen: cap cộng quyền có sẵn theo vai trò
const taiKhoan = (r, row) => {
  const pass = String(r[3]).includes('$') ? String(r[3]) : '',
    vt = docVT_(r[5]),
    admin = vt === 'Admin',
    ql = vt === 'Manager',
    leader = vt === 'Leader' || vt === 'Sub-leader',
    cap = String(r[7])
      .split(/[\s,;]+/)
      .filter(String);
  return {
    row,
    msnv: ma(r[1]),
    ten: r[2],
    pass,
    vt,
    admin,
    full: admin || ql,
    leader, // Leader hoặc Sub-leader
    active: r[6] !== 'Khóa',
    cap,
    quyen: [...new Set([...(leader ? SAN_.Leader : SAN_.User), ...cap])],
    doiMK: !!r[8] || !pass,
    to: String(r[9] || '').trim(), // nhóm
    toBC: String(r[10] || '').trim() // tổ, chỉ để báo cáo
  };
};
/** Mọi tài khoản trong NHAN_SU; bangTK_: tra theo MSNV. ns: các dòng của sheet. */
const dsTK_ = ns => ns.filter(r => r[1]).map(r => taiKhoan(r)),
  bangTK_ = ns => new Map(dsTK_(ns).map(x => [x.msnv, x]));
const vaiTro_ = u => u.vt;
/** Có phải Admin, Manager, Leader, Sub-leader không: để nút loại trừ trên Dashboard và Giờ còn lại lọc ra. */
const laQL_ = u => vaiTro_(u) !== 'User';
const coGiao_ = u => u.full || (u.leader && !!u.to);
const coImport_ = u => u.full || (u.leader && u.quyen.includes('import') && !!u.to);
const coNhanSu_ = u => u.full || (u.leader && u.quyen.includes('nhansu') && !!u.to);
const coKeHoach_ = u => u.full || u.quyen.includes('kehoach');
const cungTo_ = (u, x) => !!u.to && to_(u.to) === to_(x.to);
/** Người x có thuộc phạm vi quản lý của u không: toàn quyền, hoặc cùng nhóm. */
const quanLy_ = (u, x) => u.full || (!!x && cungTo_(u, x));
const canGiao_ = (u, lam = 'giao việc') => {
  if (!coGiao_(u)) throw new Error(`Bạn chưa được ${lam}: cần vai trò Leader hoặc Sub-leader có nhóm, hoặc Manager.`);
};
const canImport_ = u => {
  if (!coImport_(u)) throw new Error('Bạn chưa được cấp quyền import, hoặc chưa được gán nhóm.');
};
const canNhanSu_ = u => {
  if (!coNhanSu_(u)) throw new Error('Bạn chưa được cấp quyền thêm nhân sự, hoặc chưa được gán nhóm.');
};
const canKeHoach_ = u => {
  if (!coKeHoach_(u)) throw new Error('Bạn chưa được cấp quyền Kế hoạch.');
};
/** Lý do không ghi được việc cho người x (MSNV m), hoặc chuỗi rỗng. */
const loiNguoi_ = (u, x, m) =>
  !x ? 'Không có MSNV ' + m : !quanLy_(u, x) ? `MSNV ${m} không thuộc nhóm của bạn` : !x.active ? `Tài khoản ${m} đã khóa` : '';
/** Kế hoạch của nhóm nào chỉ nhóm đó thấy; Admin, Manager thấy tất cả. Dòng KE_HOACH để trống cột NHOM là chưa phân nhóm, nhóm nào cũng thấy. Mọi chỗ trả hoặc nhận LSX theo KE_HOACH phải qua hàm này. */
const thayKH_ = (u, to) => u.full || !to_(to) || cungTo_(u, { to });
const need_ = (u, q) => {
  if (!u.full && !u.quyen.includes(q)) throw new Error('Bạn chưa được cấp quyền này.');
};
/**
 * Chi phí một người một ngày công 8 giờ, lấy ở sheet CAI_DAT, ô B2. Chưa có thì trả 0.
 * Chỉ Admin, Manager được biết: không ghi số này vào mã (mã nằm trên GitHub), chỉ trả về trình duyệt khi u.full.
 */
function chiPhi_(cd = caiDat_()) {
  return cd.length ? docTien_(cd[0][1]) : 0;
}
/** Các dòng của CAI_DAT; chưa có sheet thì trả []. */
const caiDat_ = () => (sh('CAI_DAT') ? rows('CAI_DAT') : []);
/** Số tiền gõ tay ở CAI_DAT: 123.456, 123,456 hoặc 123456 đều đọc đúng. Không đọc được thì trả 0. */
function docTien_(v) {
  const n =
    typeof v === 'number'
      ? v < 1000 // gõ 123,456 trên Sheet tiếng Việt thành số lẻ 123.456
        ? v * 1000
        : v
      : Number(
          String(v)
            .replace(/[.,]\d{1,2}\D*$/, '')
            .replace(/\D/g, '')
        );
  return n > 0 && n < 1e9 ? Math.round(n) : 0;
}
const MUC_DG_ = 'DON_GIA_GIO_DM';
/** Đơn giá một giờ để đổi tổng định mức (đồng) ra giờ: dòng DON_GIA_GIO_DM của CAI_DAT, để trống thì chi phí ngày công chia 8. Chưa có cả hai thì trả 0. Chỉ gửi cho Admin, Manager. */
function donGiaGio_(cd = caiDat_()) {
  const r = cd.find(x => x[0] === MUC_DG_);
  return (r && docTien_(r[1])) || chiPhi_(cd) / 8;
}
/** Báo cáo: Admin, Manager và người có xemtatca xem mọi người, còn lại xem cả nhóm mình; chưa có nhóm thì chỉ xem mình. */
/**
 * Định mức và giờ thực tế của các LSX có việc trong khoảng đang xem. giao: việc trong khoảng; ca: việc của trọn các tháng đó, mọi nhóm.
 * Trả [{k: mã LSX theo tron_, ten, dm: tổng định mức (đồng), sp: số dòng DINH_MUC, co: số dòng đã có định mức, phut: phút của việc đã kết thúc}]. Chỉ gửi cho Admin, Manager.
 */
function chiPhiLSX_(giao, ca, p, ql) {
  const kq = new Map();
  giao.forEach(x => {
    if (x.lsx && x.tt !== 5) kq.set(tron_(x.lsx), { k: tron_(x.lsx), ten: '', dm: 0, sp: 0, co: 0, phut: 0, phutNV: 0 });
  });
  if (!kq.size) return [];
  docDM_(p.tu.slice(0, 7), p.den.slice(0, 7)).forEach(r => {
    const o = kq.get(tron_(r[1])),
      tien = tongDM_(r);
    if (!o) return;
    o.sp++;
    if (tien) o.co++;
    o.dm += tien;
    o.ten = o.ten || String(r[3] ?? '').trim();
  });
  const phut = phutLam_(ca);
  ca.forEach((x, i) => {
    const o = x.lsx && x.tt === 2 && kq.get(tron_(x.lsx));
    if (!o) return;
    o.phut += phut[i];
    if (!ql.has(x.msnv)) o.phutNV += phut[i];
  });
  const tron2 = v => Math.round(v * 100) / 100;
  return [...kq.values()].map(o => ({ ...o, phut: tron2(o.phut), phutNV: tron2(o.phutNV) }));
}
/** Phút làm thật của từng việc, việc trùng giờ của một người chia đều phần trùng. Cùng quy tắc với doanLam, chiaPhut trong Java.html. ds: kết quả gon_. */
function phutLam_(ds) {
  const ngay = d => Math.round(Date.parse(d + 'T00:00:00Z') / 6e4),
    [d0, g0] = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm').split(' '),
    luc = ngay(d0) + phutNgay_(g0),
    nghi = NGHI_TRUA_.map(phutNgay_),
    kq = ds.map(() => 0),
    nguoi = new Map();
  ds.forEach((x, i) => {
    if (x.tt === 5 || !x.bd) return;
    const a = ngay(x.d) + phutNgay_(x.bd),
      n = x.kt ? soPhut_(x.bd, x.kt) : luc - a - (x.dkt < x.dbd && x.bd < x.dkt ? 1440 : 0);
    if (n <= 0 || n > 960) return;
    const [c, e] = nghi.map(g => ngay(x.d) + g);
    (x.loai === 0
      ? [
          [a, Math.min(a + n, c)],
          [Math.max(a, e), a + n]
        ]
      : [[a, a + n]]
    ).forEach(([p, q]) => {
      if (q <= p) return;
      if (!nguoi.has(x.msnv)) nguoi.set(x.msnv, []);
      nguoi.get(x.msnv).push({ a: p, b: q, i });
    });
  });
  nguoi.forEach(l => {
    l.sort((p, q) => p.a - q.a);
    for (let i = 0; i < l.length;) {
      let j = i,
        het = l[i].b;
      while (++j < l.length && l[j].a < het) het = Math.max(het, l[j].b);
      const cum = l.slice(i, j),
        moc = [...new Set(cum.flatMap(o => [o.a, o.b]))].sort((p, q) => p - q);
      for (let k = 1; k < moc.length; k++) {
        const co = cum.filter(o => o.a < moc[k] && o.b > moc[k - 1]);
        co.forEach(o => (kq[o.i] += (moc[k] - moc[k - 1]) / co.length));
      }
      i = j;
    }
  });
  return kq;
}
function baoCao_(u, ns, p) {
  if (!['tongquan', 'dashboard'].includes(p.view)) throw new Error('Yêu cầu không hợp lệ.');
  need_(u, p.view);
  const all = u.full || u.quyen.includes('xemtatca');
  const nhom = dsTK_(ns).filter(x => all || x.msnv === u.msnv || cungTo_(u, x));
  const xem = new Set(nhom.map(x => x.msnv));
  // Dashboard của Admin, Manager: đọc trọn các tháng, vì định mức là của cả LSX trong tháng
  const ca = u.full && p.view === 'dashboard',
    doc = docNgay_('GIAO_VIEC', COT_GV_.length, ca ? p.tu.slice(0, 7) + '-01' : p.tu, ca ? p.den.slice(0, 7) + '-31' : p.den)
      .filter(r => con_(r) && (all || xem.has(ma(r[2]))))
      .map(gon_),
    giao = ca ? doc.filter(x => x.d >= p.tu && x.d <= p.den) : doc;
  tenMoi_(giao, ns);
  const cd = u.full ? caiDat_() : [];
  return {
    giao,
    lan: lanGiao_(giao.map(x => x.lsx)),
    nv: nhom.map(x => ({ msnv: x.msnv, ten: x.ten, to: x.to, toBC: x.toBC, active: x.active, ql: laQL_(x) })),
    tong: nhom.filter(x => x.active).length,
    vang: vangCua_(xem, p.tu, p.den),
    ...(ca ? { gia: donGiaGio_(cd), lsx: chiPhiLSX_(giao, doc, p, new Set(nhom.filter(laQL_).map(x => x.msnv))) } : {}),
    ...(u.full ? { cp: chiPhi_(cd) } : {}) // chỉ Admin, Manager; quyền xemtatca cũng không được nhận
  };
}

/* ---- GIAO_VIEC: mỗi việc một dòng, gồm cả phần giao và kết quả. Việc tự ghi không có giờ dự kiến. ---- */
/** Dòng GIAO_VIEC gửi về trình duyệt. tg: việc tự ghi. dong: số dòng trong sheet, gửi lại khi sửa để khỏi dò cả cột ID. */
const gon_ = r => ({
  tg: r[17] === TU_GHI_,
  ...(r[17] === TU_BD_ ? { tuBD: true } : {}),
  lg: r[17] === TU_GHI_ || r[6] === '' ? '' : luotGiao_(r),
  id: String(r[0]),
  dong: r.dong,
  d: ymd_(r[1]),
  msnv: ma(r[2]),
  ten: String(r[3]),
  to: String(r[4]),
  viec: String(r[5]),
  lsx: String(r[6]),
  loai: LOAI_.includes(r[7]) ? LOAI_.indexOf(r[7]) : r[17] === TU_GHI_ ? 3 : 0, // 3: chưa phân loại

  dbd: gioO_(r[8]),
  dkt: gioO_(r[9]),
  ghiChu: String(r[10]),
  bd: gioO_(r[13]),
  kt: gioO_(r[14]),
  tt: Math.max(0, TT_.indexOf(r[16])),
  td: r[17] === TU_GHI_ ? 100 : tienDo_(r[18]) || 0,
  gn: String(r[19] ?? ''),
  lh: String(r[20] ?? ''),
  tc: String(r[22] ?? ''),
  toBC: String(r[23] ?? '').trim()
}); // tiến độ, ghi chú nhân viên, lý do hủy, tiêu chí hoàn thành, tổ lúc giao
/**
 * Lần giao của LSX. Một lần giao: các dòng cùng LSX, cùng ngày làm, được giao trong một lượt bấm (cùng LUC_GIAO), dù cho nhiều người.
 * Việc đã hủy, đã xóa và việc tự ghi không tính. Tính từ các cột đang có, không lưu thêm cột.
 */
const luotGiao_ = r => ymd_(r[1]) + '|' + (r[12] instanceof Date ? Math.round(r[12].getTime() / 1000) : String(r[12]));
/** Các lần giao của từng LSX, tính trên cả sheet: {LSX theo tron_: [khóa luotGiao_ từ lần đầu đến lần cuối]}. LSX chưa giao có danh sách trống. */
function lanGiao_(lsx) {
  return docLai_(() => {
    const kq = {},
      s = sh('GIAO_VIEC'),
      n = s ? s.getLastRow() - 1 : 0,
      nho = new Map(),
      khoa = v => {
        if (!nho.has(v)) nho.set(v, tron_(v));
        return nho.get(v);
      }; // mã LSX lặp lại nhiều dòng, mỗi mã chỉ chuẩn hóa một lần
    lsx.forEach(x => {
      if (x !== '') kq[khoa(x)] = [];
    });
    if (n < 1 || !Object.keys(kq).length) return kq;
    const co = s
        .getRange(2, 7, n, 1)
        .getValues()
        .map(r => r[0] !== '' && khoa(r[0]) in kq),
      a = co.indexOf(true),
      gap = new Map();
    if (a < 0) return kq;
    s.getRange(a + 2, 1, co.lastIndexOf(true) - a + 1, Math.min(18, s.getMaxColumns()))
      .getValues()
      .forEach(r => {
        if (r[6] === '' || !(khoa(r[6]) in kq) || !r[0] || [3, 5].includes(khop_(TT_, r[16])) || khop_([TU_GHI_], r[17]) === 0) return;
        const lenh = khoa(r[6]),
          k = luotGiao_(r),
          luc = r[12] instanceof Date ? r[12].getTime() : 0;
        if (!gap.has(lenh)) gap.set(lenh, new Map());
        if (!gap.get(lenh).has(k)) gap.get(lenh).set(k, [luc, ymd_(r[1])]);
      });
    gap.forEach((m, lenh) => {
      kq[lenh] = [...m].sort(([, x], [, y]) => x[0] - y[0] || (x[1] < y[1] ? -1 : 1)).map(x => x[0]);
    });
    return kq;
  });
}
/** Đọc tiến độ: 70, "70%", hoặc 0,7 khi ô có định dạng phần trăm. Trống thì trả '', không hiểu thì trả null. */
function tienDo_(v) {
  if (v === '' || v == null) return '';
  const pt = typeof v === 'string' && /%\s*$/.test(v),
    n = Number(String(v).replace('%', '').replace(',', '.').trim());
  if (isNaN(n)) return null;
  const x = Math.round(!pt && n > 0 && n <= 1 ? n * 100 : n);
  return x < 0 || x > 100 ? null : x;
}
/**
 * Đưa một dòng GIAO_VIEC vừa đọc về dạng app hiểu, vì có thể có người sửa tay trên Sheet. Chỉ đổi trong bộ nhớ.
 * Trạng thái tính theo giờ: đủ hai giờ là Hoàn thành, chỉ có giờ bắt đầu là Đang làm. Chờ hủy, Đã hủy, Đã xóa thì giữ.
 */
function chuan_(r) {
  const l = khop_(LOAI_, r[7]),
    t = khop_(TT_, r[16]),
    tg = khop_([TU_GHI_], r[17]) === 0,
    bd = gioO_(r[13]),
    kt = gioO_(r[14]);
  if (l >= 0) r[7] = LOAI_[l];
  if (tg) r[17] = TU_GHI_;
  else if (khop_([TU_BD_], r[17]) === 0) r[17] = TU_BD_;
  r[16] = TT_[t > 2 ? t : tg || (bd && kt) ? 2 : bd ? 1 : 0];
  const td = tienDo_(r[18]);
  if (!tg && td !== null) r[18] = td === '' && r[16] === TT_[2] ? 100 : td; // việc đã xong từ trước khi có cột tiến độ là 100%
  return r;
}
const quaDem_ = (bd, kt) => phutNgay_(kt) < phutNgay_(bd);
/** Việc còn làm sang hôm sau: giờ dự kiến qua đêm, hoặc Làm ca bắt đầu sau 0 giờ (thuộc đêm của ngày giao, xem doanDK_). x: kết quả gon_. */
const sangHomSau_ = x => !!x.dbd && !!x.dkt && (quaDem_(x.dbd, x.dkt) || (x.loai === 2 && phutNgay_(x.dbd) < 720));
/** Số phút tính công: việc Hành chính trừ phần trùng giờ nghỉ trưa. */
function phutCong_(loai, bd, kt) {
  const a = phutNgay_(bd),
    b = a + soPhut_(bd, kt),
    [x, y] = NGHI_TRUA_.map(phutNgay_);
  return b - a - (loai === LOAI_[0] ? Math.max(0, Math.min(b, y) - Math.max(a, x)) : 0);
}
const congNgay_ = (d, n) => new Date(new Date(d + 'T00:00:00Z').getTime() + n * 864e5).toISOString().slice(0, 10),
  homQua_ = d => congNgay_(d, -1);
/** Họ tên hiển thị lấy theo NHAN_SU hiện tại; người không còn trong NHAN_SU thì giữ tên đã ghi. */
function tenMoi_(ds, ns) {
  const ten = new Map(ns.filter(r => r[1] && r[2]).map(r => [ma(r[1]), String(r[2])]));
  ds.forEach(x => {
    if (ten.has(x.msnv)) x.ten = ten.get(x.msnv);
  });
  return ds;
}
const sheetGV_ = () => {
  const s = sh('GIAO_VIEC'),
    n = COT_GV_.length;
  if (!s || s.getMaxColumns() < n || s.getRange(1, n).getValue() !== COT_GV_[n - 1])
    throw new Error('Sheet GIAO_VIEC chưa có hoặc thiếu cột. Chủ file chạy hàm nangCap trong Apps Script trước.');
  return s;
};
function khoa_(viec) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Nhiều người đang lưu cùng lúc. Chờ vài giây rồi lưu lại.');
  try {
    const v = viec();
    SpreadsheetApp.flush();
    return v;
  } finally {
    lock.releaseLock();
  }
}
/** Tìm dòng theo ID. Thử số dòng trình duyệt gửi trước, sai mới dò cả cột. Trả mảng giá trị có thêm r.dong. */
function timGiao_(s, id, dong) {
  id = String(id || '');
  const n = s.getLastRow(),
    doc = k => {
      const r = chuan_(s.getRange(k, 1, 1, COT_GV_.length).getValues()[0]);
      r.dong = k;
      return r;
    };
  if (id && Number.isInteger(dong) && dong > 1 && dong <= n) {
    const r = doc(dong);
    if (String(r[0]) === id) return r;
  }
  const i =
    id && n > 1
      ? s
          .getRange(2, 1, n - 1, 1)
          .getValues()
          .findIndex(r => String(r[0]) === id)
      : -1;
  if (i < 0) throw new Error('Việc này không còn trong sheet. Bấm Làm mới.');
  return doc(i + 2);
}
/** Việc của người đăng nhập trong ngày, kèm việc hôm trước còn dở hoặc làm qua đêm. to: việc trong ngày của người cùng nhóm, chỉ để xem. */
function cuaToi_(u, ns, { ngay }) {
  kiemNgay_({ ngay });
  need_(u, 'giaoviec');
  const ds = docNgay_('GIAO_VIEC', COT_GV_.length, homQua_(ngay), ngay).filter(con_),
    g = a => tenMoi_(a.map(gon_), ns);
  const nv = dsTK_(ns).filter(x => x.active && cungTo_(u, x)),
    co = new Set(nv.map(x => x.msnv));
  const vang = vangCua_(new Set([...co, u.msnv]), ngay, ngay);
  const list = g(ds.filter(r => ma(r[2]) === u.msnv)).filter(
      x => x.d === ngay || x.tt === 1 || (x.tt === 0 && sangHomSau_(x))
    ),
    to = g(ds.filter(r => co.has(ma(r[2])))).filter(x => x.d === ngay);
  return { list, to: { nv: nv.map(x => ({ msnv: x.msnv, ten: x.ten })), list: to }, vang, lan: lanGiao_(list.concat(to).map(x => x.lsx)) };
}
/** Ngày ngoài khoảng đang xem có yêu cầu hủy đang chờ duyệt: [[ngày, số việc]], để Leader không bỏ sót. co: các MSNV được xem. */
function choHuy_(s, co, tu, den) {
  return docLai_(() => {
    const n = s.getLastRow() - 1,
      tt =
        n < 1
          ? []
          : s
              .getRange(2, 17, n, 1)
              .getValues()
              .map(r => r[0] === TT_[4]),
      a = tt.indexOf(true),
      dem = new Map();
    if (a < 0) return [];
    s.getRange(a + 2, 2, tt.lastIndexOf(true) - a + 1, 16)
      .getValues()
      .forEach(r => {
        const d = ymd_(r[0]);
        if (r[15] === TT_[4] && (d < tu || d > den) && co.has(ma(r[1]))) dem.set(d, (dem.get(d) || 0) + 1);
      });
    return [...dem].sort((x, y) => (x[0] < y[0] ? -1 : 1));
  });
}
/** Màn hình Giao việc: việc đã giao từ p.tu đến p.den (không gửi thì chỉ ngày p.ngay), kèm LSX của ngày p.ngay, danh mục và người được giao, trong một lượt gọi. */
function dsGiao_(u, ns, p) {
  kiemNgay_(p);
  const tu = p.tu || p.ngay,
    den = p.den || p.ngay;
  if (!ngayDung_(tu) || !ngayDung_(den) || tu > den || congNgay_(tu, 30) < den) throw new Error('Chọn khoảng ngày hợp lệ, tối đa 31 ngày.');
  canGiao_(u);
  const s = sheetGV_(),
    nv = dsTK_(ns).filter(x => quanLy_(u, x)),
    co = new Set(nv.map(x => x.msnv));
  const list = tenMoi_(
      docNgay_('GIAO_VIEC', COT_GV_.length, tu, den)
        .filter(r => con_(r) && co.has(ma(r[2])))
        .map(gon_),
      ns
    ),
    lsx = keHoach_(u, p.ngay, p.moi),
    thang = lsxThang_(u, p.ngay.slice(0, 7), p.moi).map(({ lsx, moTa, to }) => ({ lsx, moTa, to }));
  return {
    list,
    tu,
    den,
    choHuy: choHuy_(s, co, tu, den),
    vang: vangCua_(co, tu < p.ngay ? tu : p.ngay, den > p.ngay ? den : p.ngay), // người vắng không hiện để giao việc, không tính giờ
    coTuBD: true, // để trang biết máy chủ nhận công tắc Tự động bắt đầu, kết thúc
    lan: lanGiao_(list.concat(lsx, thang).map(x => x.lsx)),
    nv: nv.filter(x => x.active).map(x => ({ msnv: x.msnv, ten: x.ten, to: x.to, ql: laQL_(x) })),
    viec: viec_(p.moi),
    lsx,
    cacTo: cacTo_(ns), // mọi nhóm, để mã viết tắt và màu của nhóm giống nhau ở mọi tài khoản
    thang, // LSX của cả tháng, để giao việc ngoài kế hoạch của ngày
    ...(u.full ? { gia: donGiaGio_() } : {}) // chỉ Admin, Manager
  };
}
/** Dòng của một sheet trong khoảng từ ngày nhỏ nhất đến ngày lớn nhất của ds; ds trống thì không đọc. */
const docCacNgay_ = (ten, cot, ds) => {
  const n = [...ds].sort();
  return n.length ? docNgay_(ten, cot, n[0], n[n.length - 1]) : [];
};
/* Bảng tra không phân biệt hoa thường, trả cách viết đúng trong sheet. bangKH_: "ngày|LSX", chỉ gồm LSX người này được thấy. */
const bangKH_ = (u, ngay) =>
  new Map(
    docCacNgay_('KE_HOACH', 5, ngay)
      .filter(r => r[2] && thayKH_(u, r[4]))
      .map(r => [ymd_(r[1]) + '|' + hoa_(r[2]), String(r[2])])
  );
const bangViec_ = ds => new Map(ds.map(x => [hoa_(x.ten), x.ten])),
  bangLoai_ = () => new Map(LOAI_.map(x => [hoa_(x), x]));
/**
 * Kiểm tra các dòng giao. dong: [[số dòng, ngày, MSNV, LSX, công việc, loại giờ, giờ bắt đầu, giờ kết thúc, ghi chú, tiêu chí, nội dung khác, tự động bắt đầu]].
 * Tiêu chí phải theo danh mục, xem kiemND_. Không gửi (null) thì lấy theo CONG_VIEC, hoặc giữ như cũ nếu đang sửa mà không đổi nội dung việc; không được để trống.
 * Trả {ds, loi}. Dùng chung cho giao tay, import và sửa. giu: LSX hoặc việc đang có của dòng đang sửa, được giữ dù đã rời danh mục.
 */
function kiemGiao_(u, ns, dong, giu) {
  const xa = congNgay_(homNay_(), 60);
  const nv = bangTK_(ns);
  const danhMuc = viec_(),
    kiemND = kiemND_(danhMuc),
    dm = bangViec_(danhMuc),
    kh = bangKH_(
      u,
      dong.filter(r => r[3] && ngayDung_(r[1]) && r[1] <= xa).map(r => r[1])
    ),
    khThang = new Map(),
    nghi = traVang_(),
    loai = bangLoai_();
  // LSX không có trong kế hoạch của ngày thì tìm trong kế hoạch tháng; mỗi tháng chỉ đọc một lần
  const trongThang = (d, lsx) => {
    const th = d.slice(0, 7);
    if (!khThang.has(th)) khThang.set(th, new Map(lsxThang_(u, th).map(x => [hoa_(x.lsx), x.lsx])));
    return khThang.get(th).get(hoa_(lsx));
  };
  if (giu) {
    if (giu.lsx) kh.set(giu.d + '|' + hoa_(giu.lsx), giu.lsx);
    else dm.set(hoa_(giu.viec), giu.viec);
  }
  const ds = [],
    loi = [];
  dong.forEach(([so, d, m, lsx, cv, lg, bd, kt, ghiChu, tc, khac, tuBD]) => {
    const x = nv.get(ma(m)),
      L = loai.get(hoa_(lg)),
      v = lsx
        ? kh.get(d + '|' + hoa_(lsx)) || (ngayDung_(d) && d <= xa ? trongThang(d, lsx) : undefined)
        : dm.get(hoa_(cv));
    const sai = !ngayDung_(d)
      ? 'Ngày không hợp lệ'
      : d > xa
        ? 'Ngày cách hôm nay quá 60 ngày'
        : loiNguoi_(u, x, m) ||
          (giu && giu.d === d && giu.msnv === x.msnv ? '' : loiVang_(nghi, x, d)) || // sửa việc cũ mà không đổi người, ngày thì vẫn cho
          (lsx && cv
            ? 'Chỉ điền LSX hoặc CONG_VIEC, không điền cả hai'
            : !v
              ? lsx
                ? `LSX ${lsx} không có trong kế hoạch ngày này hoặc tháng này${u.full ? '' : ' của nhóm bạn'}`
                : `Không có công việc "${cv || ''}"`
              : !L
                ? LOI_LOAI_
                : giu && giu.tg
                  ? ''
                  : loiGio_(bd, kt)); // việc tự ghi không có giờ dự kiến
    if (sai) return void loi.push([so, sai]);
    const viec = lsx ? SX_ : v,
      maLSX = lsx ? v : '',
      cu = giu && giu.viec === viec && giu.lsx === maLSX,
      nd = giu && giu.tg ? { v: cu ? giu.tc : '' } : kiemND(viec, tc, khac, giu && giu.tc, cu); // việc tự ghi không có tiêu chí
    if (nd.loi) return void loi.push([so, nd.loi]);
    ds.push({
      so,
      d,
      x,
      viec,
      lsx: maLSX,
      loai: L,
      bd,
      kt,
      ghiChu: chu_(ghiChu),
      tieuChi: nd.v,
      tuBD: tuBD === true
    });
  });
  return { ds, loi };
}
/* ---- Báo vắng: sheet VANG_MAT. Leader báo cho người trong nhóm; Manager, Admin báo cho mọi người ---- */
/** Mọi đợt vắng, nhớ tạm 2 phút; báo, sửa, xóa hoặc sửa tay trên Sheet thì bỏ bản nhớ ngay. Chưa có sheet thì coi như không ai vắng. Dòng thiếu MSNV hoặc ngày sai thì bỏ qua. */
const vang_ = moi =>
  nho_('vang', moi, () =>
    !sh('VANG_MAT')
      ? []
      : rows('VANG_MAT')
          .map((r, i) => ({
            id: String(r[0]),
            dong: i + 2,
            tu: ymd_(r[1]),
            den: ymd_(r[2]) || ymd_(r[1]),
            msnv: ma(r[3]),
            ten: String(r[4]),
            to: String(r[5]),
            lyDo: String(r[6] ?? ''),
            nguoi: ma(r[7] ?? '')
          }))
          .filter(x => x.msnv && x.tu && x.tu <= x.den)
  );
/** Trả hàm tra (msnv, ngày) -> đợt vắng, hoặc undefined. */
function traVang_() {
  const m = new Map();
  vang_().forEach(x => (m.has(x.msnv) ? m.get(x.msnv).push(x) : m.set(x.msnv, [x])));
  return (msnv, d) => (m.get(ma(msnv)) || []).find(x => x.tu <= d && d <= x.den);
}
const vnNgay_ = d => d.split('-').reverse().join('/'),
  chuVang_ = x => (x.tu === x.den ? `ngày ${vnNgay_(x.tu)}` : `từ ${vnNgay_(x.tu)} đến ${vnNgay_(x.den)}`);
/** Lý do không giao được việc cho người x ngày d vì đang vắng, hoặc chuỗi rỗng. */
const loiVang_ = (tra, x, d) => {
  const v = tra(x.msnv, d);
  return v ? `${x.ten} (${x.msnv}) vắng ${chuVang_(v)}, không giao việc được` : '';
};
/** Các đợt vắng có ngày nằm trong khoảng, của những người trong Set co. Không gửi lý do: màn hình báo cáo, Nhóm của tôi mở cho cả User. */
const vangCua_ = (co, tu, den) =>
  vang_()
    .filter(x => x.tu <= den && x.den >= tu && co.has(x.msnv))
    .map(({ msnv, tu, den }) => ({ msnv, tu, den }));
/** Việc được giao mà chưa bắt đầu của người vắng: không tính là đã giao khi so định mức. x: kết quả gon_. */
const viecVang_ = (tra, x) => !x.tg && !x.bd && !!tra(x.msnv, x.d);
const sheetVang_ = () => {
  const s = sh('VANG_MAT');
  if (!s || s.getMaxColumns() < COT_VANG_.length || s.getRange(1, 1, 1, COT_VANG_.length).getValues()[0].join() !== COT_VANG_.join())
    throw new Error('Sheet VANG_MAT chưa có hoặc sai cột. Chủ file chạy hàm nangCap trong Apps Script trước.');
  return s;
};
/** Thẻ Báo vắng: các đợt vắng từ p.tu đến p.den của người mình quản lý. nay: MSNV đang vắng hôm nay. */
function dsVang_(u, ns, p) {
  canGiao_(u, 'xem báo vắng');
  if (!ngayDung_(p.tu) || !ngayDung_(p.den) || p.tu > p.den || congNgay_(p.tu, 366) < p.den)
    throw new Error('Chọn khoảng ngày hợp lệ, tối đa một năm.');
  const nv = bangTK_(ns),
    hn = homNay_(),
    cua = vang_(p.moi).filter(x => u.full || quanLy_(u, nv.get(x.msnv)));
  return {
    coSheet: !!sh('VANG_MAT'),
    list: cua
      .filter(x => x.tu <= p.den && x.den >= p.tu)
      .map(x => {
        const n = nv.get(x.msnv);
        return { ...x, ten: String(n ? n.ten : x.ten), to: n ? n.to : x.to, nguoi: String(nv.get(x.nguoi)?.ten || x.nguoi) };
      }),
    nay: [...new Set(cua.filter(x => x.tu <= hn && hn <= x.den && nv.get(x.msnv)?.active).map(x => x.msnv))],
    nv: [...nv.values()].filter(x => x.active && quanLy_(u, x)).map(x => ({ msnv: x.msnv, ten: String(x.ten), to: x.to })),
    cacTo: cacTo_(ns)
  };
}
/** Đợt vắng theo ID, đọc lại từ sheet, kèm kiểm tra người này thuộc phạm vi của u. Gọi trong khoa_ khi sắp ghi. */
function timVang_(u, nv, id) {
  const x = id && vang_(true).find(v => v.id === String(id));
  if (!x) throw new Error('Đợt vắng này không còn trong sheet. Bấm Làm mới.');
  if (!u.full && !quanLy_(u, nv.get(x.msnv))) throw new Error('Người này không thuộc nhóm của bạn.');
  return x;
}
/**
 * Báo vắng cho một hoặc nhiều người, hoặc sửa một đợt (có p.id). p: {nv: [MSNV], tu, den, lyDo, huy, thu, id}.
 * p.thu: chỉ kiểm tra. p.huy: hủy luôn các việc đã giao mà chưa bắt đầu trong những ngày vắng. Người trùng ngày với đợt đã báo thì báo lỗi, không ghi.
 * Trả {luu hoặc moi, loi: [[msnv, lý do]], chua: số việc chưa bắt đầu, lam: số việc đã làm, huy: số việc đã hủy}.
 */
function themVang_(u, ns, p) {
  canGiao_(u, 'báo vắng');
  const s = sheetVang_(),
    gv = sheetGV_(),
    nv = bangTK_(ns),
    { tu, den } = p,
    hn = homNay_(),
    lyDo = chu_(p.lyDo);
  if (!ngayDung_(tu) || !ngayDung_(den)) throw new Error('Ngày không hợp lệ.');
  if (tu > den) throw new Error('Ngày cuối phải bằng hoặc sau ngày đầu.');
  if (tu < congNgay_(hn, -366) || den > congNgay_(hn, 366)) throw new Error('Ngày vắng phải cách hôm nay không quá một năm.');
  const kiem = () => {
    const cu = p.id ? timVang_(u, nv, p.id) : null,
      ds = cu ? [cu.msnv] : [...new Set((Array.isArray(p.nv) ? p.nv : []).map(ma))],
      co = vang_(true),
      loi = [];
    if (!ds.length || ds.length > 500) throw new Error('Chọn từ 1 đến 500 người.');
    const nhan = ds.filter(m => {
      const x = nv.get(m),
        trung = co.find(v => v.msnv === m && v !== cu && v.id !== cu?.id && v.tu <= den && v.den >= tu),
        sai = (cu ? '' : loiNguoi_(u, x, m)) || (trung ? `${x ? x.ten : m} đã được báo vắng ${chuVang_(trung)}` : '');
      if (sai) loi.push([m, sai]);
      return !sai;
    });
    const nguoi = new Set(nhan),
      viec = nhan.length
        ? docNgay_('GIAO_VIEC', COT_GV_.length, tu, den).filter(r => conLam_(r) && r[17] !== TU_GHI_ && nguoi.has(ma(r[2])))
        : [],
      chua = viec.filter(r => !gioO_(r[13]) && r[16] !== TT_[2]);
    return { cu, nhan, loi, chua, lam: viec.length - chua.length };
  };
  if (p.thu) {
    const k = kiem();
    return { moi: k.nhan.length, loi: k.loi, chua: k.chua.length, lam: k.lam };
  }
  const kq = khoa_(() => {
    const k = kiem(),
      { cu, nhan, chua } = k;
    if (!nhan.length) throw new Error(k.loi[0][1] + '.');
    if (cu) {
      s.getRange(cu.dong, 7).setNumberFormat('@');
      s.getRange(cu.dong, 2, 1, 2).setValues([[ngayGV_(tu), ngayGV_(den)]]);
      s.getRange(cu.dong, 7, 1, 3).setValues([[lyDo, Number(u.msnv), new Date()]]);
    } else {
      const dau = dongTrong_(s, 4, nhan.length);
      s.getRange(dau, 2, nhan.length, 2).setNumberFormat('dd/MM/yyyy');
      s.getRange(dau, 6, nhan.length, 2).setNumberFormat('@');
      s.getRange(dau, 1, nhan.length, COT_VANG_.length).setValues(
        nhan.map(m => {
          const x = nv.get(m);
          return ['V' + uid().slice(0, 12), ngayGV_(tu), ngayGV_(den), Number(m), x.ten, x.to, lyDo, Number(u.msnv), new Date()];
        })
      );
    }
    if (p.huy === true && chua.length) {
      chua.forEach(r => {
        r[16] = TT_[5];
        r[20] = 'Nhân viên vắng' + (lyDo ? ': ' + lyDo : '');
        r[21] = new Date();
      });
      ghiKQ_(gv, chua);
      k.huy = chua.map(gon_);
    }
    return k;
  });
  tangBan_();
  const huy = kq.huy || [];
  log(
    u.msnv,
    `${kq.cu ? `Sửa báo vắng, trước là ${chuVang_(kq.cu)}` : 'Báo vắng'}: ${ke_(kq.nhan, m => `${m} ${nv.get(m)?.ten || ''}`)} ${chuVang_({ tu, den })}${lyDo ? `, lý do: ${lyDo}` : ''}${huy.length ? ` | hủy ${huy.length} việc chưa bắt đầu: ${tenViec_(huy)}` : ''}`
  );
  return { luu: kq.nhan.length, loi: kq.loi, chua: kq.chua.length, lam: kq.lam, huy: huy.length, ban: ban_(), lan: lanGiao_(huy.map(x => x.lsx)) };
}
/** Xóa một đợt báo vắng (báo nhầm hoặc đi làm lại). Việc đã hủy khi báo vắng không tự khôi phục. */
function xoaVang_(u, ns, p) {
  canGiao_(u, 'xóa báo vắng');
  const s = sheetVang_(),
    nv = bangTK_(ns),
    x = khoa_(() => {
      const v = timVang_(u, nv, p.id);
      xoaDong_(s, [v.dong]);
      return v;
    });
  tangBan_();
  log(u.msnv, `Xóa báo vắng: ${x.msnv} ${x.ten} ${chuVang_(x)}${x.lyDo ? `, lý do: ${x.lyDo}` : ''}`);
  return { xoa: 1, ban: ban_() };
}
/** Bổ sung n dòng VANG_MAT sửa tay từ dòng dau: ID, ngày cuối còn trống, họ tên và nhóm theo MSNV. Gọi trong khoa_. Trả các chỗ cần xem lại. */
function dienVang_(s, dau, n) {
  const v = s.getRange(dau, 1, n, 6).getValues(),
    nv = bangTK_(rows('NHAN_SU')),
    dem = new Map(),
    nhac = [];
  rows('VANG_MAT').forEach(r => r[0] && dem.set(String(r[0]), (dem.get(String(r[0])) || 0) + 1));
  v.forEach((r, i) => {
    if (r[1] === '' && r[3] === '') return;
    const x = nv.get(ma(r[3])),
      moi = [...r],
      id = String(r[0]),
      a = ymd_(r[1]),
      b = ymd_(r[2]);
    if (!id || dem.get(id) > 1) {
      moi[0] = 'V' + uid().slice(0, 12);
      if (id) dem.set(id, dem.get(id) - 1); // dòng chép: các dòng trùng ID lần lượt có ID mới, dòng còn lại giữ ID
    }
    if (a && r[2] === '') moi[2] = r[1];
    if (x) {
      moi[4] = x.ten;
      moi[5] = x.to;
    }
    if (!x) nhac.push(`Dòng ${dau + i}: không có MSNV ${r[3]}`);
    else if (!a || (r[2] !== '' && !b)) nhac.push(`Dòng ${dau + i}: ngày không hợp lệ, cần dạng 31/12/2026`);
    else if (b && b < a) nhac.push(`Dòng ${dau + i}: DEN_NGAY trước TU_NGAY nên chưa tính là vắng`);
    if (moi.some((o, j) => o !== r[j])) s.getRange(dau + i, 1, 1, 6).setValues([moi]);
  });
  return nhac;
}
const khoaGiao_ = (d, m, viec, lsx, loai, bd) => JSON.stringify([d, ma(m), String(viec), String(lsx), loai, bd]);
/** Giao nhiều việc một lần. p.thu: chỉ kiểm tra. Trùng người, ngày, việc, loại giờ và giờ bắt đầu dự kiến thì bỏ qua. */
function giao_(u, ns, p) {
  canGiao_(u);
  if (p.tep) canImport_(u);
  if (!Array.isArray(p.dong) || !p.dong.length) throw new Error('Chưa có việc nào để giao.');
  if (p.dong.length > 2000) throw new Error('Mỗi lần giao tối đa 2.000 dòng. Hãy chia nhỏ.');
  const s = sheetGV_(),
    { ds, loi } = kiemGiao_(u, ns, p.dong);
  const loc = () => {
    // so với việc đã giao và trong chính danh sách này
    const da = new Set(
      docCacNgay_(
        'GIAO_VIEC',
        COT_GV_.length,
        ds.map(x => x.d)
      )
        .filter(conLam_)
        .map(r => khoaGiao_(ymd_(r[1]), r[2], r[5], r[6], r[7], gioO_(r[8])))
    );
    return ds.filter(x => {
      const k = khoaGiao_(x.d, x.x.msnv, x.viec, x.lsx, x.loai, x.bd);
      return !da.has(k) && !!da.add(k);
    });
  };
  if (p.thu) {
    const moi = loc();
    return { moi: moi.length, trung: ds.length - moi.length, loi };
  }
  let batDau = 0,
    ketThuc = 0;
  const kq = khoa_(() => {
    const moi = loc(),
      luc = new Date();
    luc.setMilliseconds(0); // tròn giây: LUC_GIAO là khóa của lần giao
    if (!moi.length) return [];
    const v = moi.map(x => [
        idGV_(),
        ngayGV_(x.d),
        Number(x.x.msnv),
        x.x.ten,
        x.x.to,
        x.viec,
        x.lsx,
        x.loai,
        x.bd,
        x.kt,
        x.ghiChu,
        Number(u.msnv),
        luc,
        '',
        '',
        '',
        TT_[0],
        x.tuBD ? TU_BD_ : 'Giao',
        '',
        '',
        '',
        '',
        x.tieuChi,
        x.x.toBC
      ]);
    v.forEach(r => {
      if (r[17] !== TU_BD_ || !toiGio_(r, luc.getTime())) return;
      const [b, k] = ghiTuDong_(r, luc.getTime()); // giao sau giờ bắt đầu, kết thúc: tính theo giờ giao
      batDau += b;
      ketThuc += k;
    });
    const dau = themGV_(s, v, ns);
    return v.map((r, i) => {
      r.dong = dau + i;
      return gon_(r);
    });
  });
  log(
    u.msnv,
    `${p.tep ? 'Import giao việc' : 'Giao việc'}: thêm ${kq.length}, trùng ${ds.length - kq.length}, lỗi ${loi.length}, cho ${new Set(ds.map(x => x.x.msnv)).size} người`
  );
  if (batDau) log('Tự động', `Bắt đầu ${batDau}, kết thúc ${ketThuc} việc vừa giao, theo giờ giao`);
  quenTBD_();
  boDM_();
  return { luu: kq.length, batDau, ketThuc, trung: ds.length - kq.length, loi, list: kq, lan: lanGiao_(kq.map(x => x.lsx)) };
}
/* ---- Tự động bắt đầu, kết thúc theo giờ giao. Người giao bật ở hộp Giao việc cho từng lần giao (chỉ việc có nhập số phút), hoặc ở bảng Giao việc cho các dòng đang lọc; việc đó có NGUON là TU_BD_ ----
 * Tới giờ bắt đầu dự kiến mà chưa bắt đầu thì BAT_DAU lấy đúng giờ đó; tới giờ kết thúc dự kiến mà chưa kết thúc thì KET_THUC lấy đúng giờ đó.
 * Tiến độ khi tự kết thúc: 100%; người làm đã báo dưới 100% thì giữ số đã báo, kèm ghi chú. Bấm tay trước thì giữ giờ bấm. Việc khác: tự bấm như cũ.
 * Không cần trigger: mỗi lượt gọi của trang xem đã tới giờ của việc gần nhất chưa. Không ai mở app thì lượt gọi kế tiếp ghi bù, trong NGAY_BU_ ngày. */
const NGAY_BU_ = 7;
/** Bỏ mốc đã nhớ, lượt gọi sau xem lại sheet. */
const quenTBD_ = () => CacheService.getScriptCache().remove('tubd');
/** Thời điểm phút thứ p của ngày d, giờ Việt Nam. */
const lucVN_ = (d, p) => Date.parse(d + 'T00:00:00+07:00') + p * 6e4;
/** Thời điểm bắt đầu dự kiến của một dòng GIAO_VIEC; NaN nếu thiếu giờ. Làm ca bắt đầu sau 0 giờ là thuộc đêm của ngày giao. */
function lucGiao_(r) {
  const bd = gioO_(r[8]);
  if (!bd || !gioO_(r[9])) return NaN;
  const p = phutNgay_(bd);
  return lucVN_(ymd_(r[1]), r[7] === LOAI_[2] && p < 720 ? p + 1440 : p);
}
/** Việc đã tới giờ bắt đầu dự kiến, và không quá NGAY_BU_ ngày trước. */
const toiGio_ = (r, luc) => {
  const den = lucGiao_(r);
  return den <= luc && den >= lucVN_(congNgay_(homNay_(), -NGAY_BU_), 0);
};
/** Thời điểm kết thúc dự kiến của một dòng GIAO_VIEC. */
const lucKetThuc_ = r => lucGiao_(r) + soPhut_(gioO_(r[8]), gioO_(r[9])) * 6e4;
/**
 * Việc đang làm, chưa có giờ kết thúc, tự kết thúc được theo giờ dự kiến. Bắt đầu trễ hơn cả giờ kết thúc dự kiến thì không: khoảng giờ sẽ
 * thành gần một ngày, nên bỏ qua khi dài hơn dự kiến quá 4 giờ, để người làm tự bấm.
 */
const choKT_ = r => {
  const bd = gioO_(r[13]);
  if (r[16] !== TT_[1] || !bd || r[14] !== '' || !(lucKetThuc_(r) > 0)) return false;
  const n = soPhut_(bd, gioO_(r[9]));
  return n > 0 && n <= soPhut_(gioO_(r[8]), gioO_(r[9])) + 240;
};
/** Ghi giờ bắt đầu, rồi giờ kết thúc nếu cũng đã tới. Trả về [số bắt đầu, số kết thúc]. */
function ghiTuDong_(r, luc) {
  let b = 0;
  if (r[16] === TT_[0]) {
    if (dienGio_(r, gioO_(r[8]), '')) return [0, 0];
    b = 1;
  }
  if (!choKT_(r) || lucKetThuc_(r) > luc) return [b, 0];
  const t = tienDo_(r[18]) || 100;
  return [b, dienGio_(r, gioO_(r[13]), gioO_(r[9]), t, t < 100 && !chu_(r[19]) ? 'Tự động kết thúc theo giờ giao' : undefined) ? 0 : 1];
}
/** Ghi giờ bắt đầu, kết thúc cho các việc bật tự động đã tới giờ giao. Lỗi thì bỏ qua, không chặn việc người dùng đang làm. */
function tuDong_() {
  const c = CacheService.getScriptCache();
  if (Date.now() < Number(c.get('tubd') || 0)) return; // 'tubd': thời điểm cần xem lại
  try {
    if (!sh('GIAO_VIEC')) return;
    const nay = homNay_();
    const xem = () => {
      const nghi = traVang_(),
        luc = Date.now(),
        k = { ds: [], sau: luc + 6e5 };
      docNgay_('GIAO_VIEC', COT_GV_.length, congNgay_(nay, -NGAY_BU_ - 1), nay).forEach(r => {
        if (!r[0] || r[17] !== TU_BD_) return;
        const chua = r[16] === TT_[0] && r[13] === '' && r[14] === '' && !nghi(r[2], ymd_(r[1]));
        if (!chua && !choKT_(r)) return;
        const bd = lucGiao_(r),
          kt = lucKetThuc_(r);
        if (chua ? toiGio_(r, luc) : toiGio_(r, luc) && kt <= luc) k.ds.push(r);
        [chua ? bd : NaN, kt].forEach(x => x > luc && (k.sau = Math.min(k.sau, x)));
      });
      return k;
    };
    let k = xem();
    if (k.ds.length) {
      const s = sheetGV_(),
        lock = LockService.getScriptLock();
      if (!lock.tryLock(2000)) return; // có người đang lưu: lượt gọi sau làm tiếp
      let xong,
        b = 0,
        kt = 0;
      try {
        k = xem(); // đọc lại trong khóa, tránh ghi đè người vừa bấm
        xong = k.ds.filter(r => {
          const [x, y] = ghiTuDong_(r, Date.now());
          b += x;
          kt += y;
          return x || y;
        });
        ghiKQ_(s, xong);
        SpreadsheetApp.flush();
      } finally {
        lock.releaseLock();
      }
      if (xong.length) {
        log('Tự động', `Bắt đầu ${b}, kết thúc ${kt} việc theo giờ giao: ${tenViec_(xong.map(gon_))}`);
        c.put('bantd', uid().slice(0, 6), 21600);
        boDM_();
      }
    }
    c.put('tubd', String(k.sau), 600);
  } catch (e) {
    console.error('Tự động bắt đầu, kết thúc: ' + e.message);
    c.put('tubd', String(Date.now() + 6e4), 60);
  }
}
/**
 * Bật, tắt tự động bắt đầu, kết thúc cho các việc đang lọc ở bảng Giao việc. p.viec: [{id,dong}], p.bat: true là On.
 * Bật: chỉ việc chưa kết thúc của hôm nay, ngày sau, hoặc ca đêm hôm qua; đã tới giờ thì ghi ngay. Tắt: giữ giờ đã ghi.
 */
function datTuDong_(u, ns, p) {
  canGiao_(u);
  if (typeof p.bat !== 'boolean') throw new Error('Yêu cầu không hợp lệ.');
  const nv = bangTK_(ns),
    nay = homNay_(),
    kq = doiNhieu_(sheetGV_(), p.viec, r => {
      const x = gon_(r);
      if (!quanLy_(u, nv.get(x.msnv))) return 'Việc này không thuộc nhóm của bạn.';
      if (x.tg) return 'Việc tự ghi không có giờ giao.';
      if (!!x.tuBD === p.bat) return null;
      if (p.bat) {
        if (x.tt > 1) return 'Việc đã hoàn thành, đã hủy hoặc đang chờ hủy.';
        if (!x.dbd || !x.dkt) return 'Việc chưa có giờ dự kiến.';
        if (x.d < nay && !(x.d === homQua_(nay) && sangHomSau_(x))) return 'Đã qua ngày làm việc.';
      }
      r[17] = p.bat ? TU_BD_ : 'Giao';
      return '';
    });
  if (kq.list.length) {
    log(u.msnv, `${p.bat ? 'Bật' : 'Tắt'} tự động bắt đầu, kết thúc ${kq.list.length} việc: ${tenViec_(kq.list)}`);
    CacheService.getScriptCache().put('bantd', uid().slice(0, 6), 21600); // trang đang mở của người khác tải lại
  }
  quenTBD_();
  tuDong_();
  return { doi: kq.list.length, loi: kq.loi };
}
/** Kiểm tra chung của import bắt đầu và kết thúc: quyền, số dòng. */
function kiemTep_(u, dong, trong) {
  canImport_(u); // có quyền import thì cũng có quyền giao việc
  if (!Array.isArray(dong) || !dong.length) throw new Error(trong);
  if (dong.length > 2000) throw new Error('Mỗi lần import tối đa 2.000 dòng. Hãy tách file.');
}
/**
 * Tìm việc đã giao cho các dòng của một file import. Đọc GIAO_VIEC theo các ngày trong ngay, trả hàm tìm từng dòng:
 * tim({so, id, d, m, lsx, cv, lg, dk}) -> dòng GIAO_VIEC, hoặc chuỗi là lý do không nhận.
 * Có ID thì tìm theo ID và so lại ngày, MSNV, nội dung; không có ID thì tìm theo các cột đó. Hai dòng trỏ cùng một việc thì dòng sau bị báo lỗi.
 */
function timViecTep_(u, nv, ngay) {
  const khoa = (d, m, viec, lsx, loai) => [d, ma(m), lsx ? 'L' + tron_(lsx) : 'V' + tron_(viec), tron_(loai)].join('|'),
    co = docCacNgay_('GIAO_VIEC', COT_GV_.length, ngay.filter(ngayDung_)).filter(con_),
    theoID = new Map(co.map(r => [String(r[0]), r])),
    theoKhoa = new Map(),
    gap = new Map();
  co.filter(r => conLam_(r) && r[17] !== TU_GHI_).forEach(r => {
    const k = khoa(ymd_(r[1]), r[2], r[5], r[6], r[7]);
    if (!theoKhoa.has(k)) theoKhoa.set(k, []);
    theoKhoa.get(k).push(r);
  });
  return ({ so, id, d, m, lsx, cv, lg, dk }) => {
    if (!ngayDung_(d)) return 'Ngày không hợp lệ';
    const x = nv.get(ma(m));
    if (!x) return 'Không có MSNV ' + m;
    if (!quanLy_(u, x)) return `MSNV ${m} không thuộc nhóm của bạn`;
    const k = khoa(d, m, cv, lsx, lg),
      tim = id ? [theoID.get(String(id))].filter(Boolean) : (theoKhoa.get(k) || []).filter(r => !dk || gioO_(r[8]) === dk),
      r = tim[0];
    if (!r) return id ? 'Không còn việc có ID này trong ngày' : 'Không có việc đã giao khớp ngày, MSNV, nội dung, loại giờ';
    if (tim.length > 1) return `Có ${tim.length} việc giống nhau, điền ID hoặc DK_BAT_DAU để phân biệt`;
    if (id && khoa(ymd_(r[1]), r[2], r[5], r[6], r[7]) !== k) return 'ID không khớp ngày, MSNV, nội dung hoặc loại giờ. Tải lại file mẫu';
    if (gap.has(String(r[0]))) return 'Trùng việc với dòng ' + gap.get(String(r[0]));
    gap.set(String(r[0]), so);
    return r;
  };
}
/**
 * Import bắt đầu việc. p.dong: [[số dòng, ID, ngày, MSNV, LSX, công việc, loại giờ, dự kiến bắt đầu, bắt đầu]]. p.thu: chỉ kiểm tra.
 * Việc thành Đang làm. Việc đã có giờ bắt đầu thì bỏ qua, giữ giờ đã lưu.
 */
function batDau_(u, ns, p) {
  kiemTep_(u, p.dong, 'File không có dòng nào điền BAT_DAU.');
  const s = sheetGV_(),
    nv = bangTK_(ns);
  const lam = () => {
    const tim = timViecTep_(
        u,
        nv,
        p.dong.map(r => r[2])
      ),
      ghi = [],
      loi = [];
    let trung = 0;
    p.dong.forEach(([so, id, d, m, lsx, cv, lg, dk, bd]) => {
      const sai = x => void loi.push([so, x]);
      if (!bd) return sai('Thiếu BAT_DAU');
      const r = tim({ so, id, d, m, lsx, cv, lg, dk });
      if (typeof r === 'string') return sai(r);
      if (r[17] === TU_GHI_) return sai('Việc tự ghi đã có kết quả');
      if (r[16] === TT_[4]) return sai('Việc đang chờ hủy, duyệt hoặc không duyệt trước');
      if (r[16] === TT_[5]) return sai('Việc đã hủy');
      if (gioO_(r[13])) return void trung++;
      if (gioO_(r[14])) return sai('Việc đã có KET_THUC trên Sheet nhưng thiếu giờ bắt đầu, dùng file Kết thúc việc');
      const l = dienGio_(r, bd, '');
      if (l) return sai(l);
      ghi.push(r);
    });
    return { ghi, loi, trung };
  };
  if (p.thu) {
    const k = lam();
    return { moi: k.ghi.length, trung: k.trung, loi: k.loi };
  }
  const kq = khoa_(() => {
      const k = lam();
      ghiKQ_(s, k.ghi);
      return k;
    }),
    list = tenMoi_(kq.ghi.map(gon_), ns);
  log(u.msnv, `Import bắt đầu: ${list.length} việc, đã bắt đầu trước đó ${kq.trung}, lỗi ${kq.loi.length}: ${tenViec_(list)}`);
  return { luu: list.length, trung: kq.trung, loi: kq.loi, list };
}
/**
 * Import kết thúc việc và báo hủy. p.dong: [[số dòng, ID, ngày, MSNV, LSX, công việc, loại giờ, dự kiến bắt đầu, bắt đầu, kết thúc, tiến độ, ghi chú kết quả, báo hủy, nguyên nhân hủy]]. p.thu: chỉ kiểm tra.
 * Dòng đánh dấu báo hủy thành Chờ hủy kèm nguyên nhân, như nhân viên báo; duyệt ở Giao việc thì việc mới hủy. Các ô giờ của dòng đó không được ghi.
 * Cách tìm việc: timViecTep_. Việc đã kết thúc thì bỏ qua, giữ kết quả đã lưu.
 */
function ketThuc_(u, ns, p) {
  kiemTep_(u, p.dong, 'File không có dòng nào điền KET_THUC hoặc BAO_HUY.');
  const s = sheetGV_(),
    nv = bangTK_(ns);
  const lam = () => {
    const tim = timViecTep_(
        u,
        nv,
        p.dong.map(r => r[2])
      ),
      ghi = [],
      loi = [];
    let trung = 0,
      huy = 0;
    p.dong.forEach(([so, id, d, m, lsx, cv, lg, dk, bd, kt, td, gc, bh, nn]) => {
      const sai = x => void loi.push([so, x]);
      const xin = danhDau_(bh),
        lyDo = chu_(nn);
      if (xin === null) return sai('BAO_HUY chỉ điền x, hoặc để trống');
      if (xin && kt) return sai('Chỉ điền KET_THUC hoặc BAO_HUY, không điền cả hai');
      if (xin && !lyDo) return sai('Báo hủy thì cần điền NGUYEN_NHAN_HUY');
      if (!xin && lyDo) return sai('Có NGUYEN_NHAN_HUY nhưng chưa điền x ở BAO_HUY');
      if (!xin && !kt) return sai('Thiếu KET_THUC');
      const r = tim({ so, id, d, m, lsx, cv, lg, dk });
      if (typeof r === 'string') return sai(r);
      if (r[17] === TU_GHI_) return sai(xin ? 'Việc tự ghi thì xóa ở Giao việc, không báo hủy' : 'Việc tự ghi đã có kết quả');
      if (xin) {
        if (r[16] === TT_[2]) return sai('Việc đã hoàn thành, không báo hủy được');
        if (r[16] === TT_[4] || r[16] === TT_[5]) return void trung++; // đã báo hủy hoặc đã hủy: giữ lý do cũ
        r[16] = TT_[4];
        r[20] = lyDo;
        r[21] = new Date();
        huy++;
        return void ghi.push(r);
      }
      if (r[16] === TT_[4]) return sai('Việc đang chờ hủy, duyệt hoặc không duyệt trước');
      if (r[16] === TT_[5]) return sai('Việc đã hủy');
      if (r[16] === TT_[2]) return void trung++;
      const t = tienDo_(td);
      if (t === '' || t === null) return sai('Điền TIEN_DO từ 0 đến 100');
      const l = dienGio_(r, bd || gioO_(r[13]), kt, t, chu_(gc) || undefined);
      if (l) return sai(l);
      ghi.push(r);
    });
    return { ghi, loi, trung, huy };
  };
  if (p.thu) {
    const k = lam();
    return {
      moi: k.ghi.length - k.huy,
      huy: k.huy,
      trung: k.trung,
      loi: k.loi,
      duoi: k.ghi.filter(r => r[16] === TT_[2] && r[18] < 100).length
    };
  }
  const kq = khoa_(() => {
      const k = lam();
      ghiKQ_(s, k.ghi);
      return k;
    }),
    list = tenMoi_(kq.ghi.map(gon_), ns),
    xong = list.filter(x => x.tt === 2),
    huy = list.filter(x => x.tt === 4);
  log(u.msnv, `Import kết thúc: ${xong.length} việc, đã có kết quả trước đó ${kq.trung}, lỗi ${kq.loi.length}: ${tenViec_(xong)}`);
  if (huy.length) log(u.msnv, `Import báo hủy ${huy.length} việc: ${ke_(huy, x => `${x.id} (${x.msnv} ${x.lsx || x.viec}, ${x.lh})`)}`);
  return { luu: xong.length, huy: huy.length, trung: kq.trung, loi: kq.loi, list };
}
/** Ô đánh dấu trong Excel: true nếu là x, có, 1; false nếu trống, không, 0; null nếu không hiểu. */
function danhDau_(v) {
  const t = tron_(v === true ? 'X' : v === false ? '' : v);
  return ['X', 'CO', '1', 'TRUE', 'YES', 'HUY', 'BAO HUY'].includes(t)
    ? true
    : ['', 'KHONG', '0', 'FALSE', 'NO'].includes(t)
      ? false
      : null;
}
/** Người đăng nhập có được đổi việc này không: đúng nhóm, và việc giao đã xong thì chỉ Manager, Admin. Việc tự ghi thì Leader sửa được. */
function suaDuoc_(u, ns, r) {
  const x = find_(r[2], ns);
  if (!coGiao_(u) || !quanLy_(u, x)) throw new Error('Việc này không thuộc nhóm của bạn.');
  if (r[16] === TT_[3]) throw new Error('Việc này đã bị xóa. Bấm Làm mới.');
  if (!u.full && r[16] === TT_[2] && r[17] !== TU_GHI_) throw new Error('Việc đã hoàn thành. Chỉ Manager hoặc Admin sửa, xóa được.');
}
/**
 * Điền kết quả vào dòng r và trả chuỗi lỗi, hoặc rỗng. Trống cả hai giờ là chưa bắt đầu, chỉ có giờ bắt đầu là đang làm.
 * td, gc: tiến độ và ghi chú nhân viên đi kèm; bỏ trống (undefined) thì giữ như đang có. Kết thúc khi tiến độ dưới 100% bắt buộc có ghi chú.
 */
function dienGio_(r, bd, kt, td, gc) {
  if (r[17] === TU_GHI_ && !(bd && kt)) return 'Việc tự ghi cần đủ giờ bắt đầu và kết thúc';
  if (kt && !bd) return 'Nhập giờ bắt đầu trước';
  if (bd && !gioDung_(bd)) return 'Giờ không hợp lệ, cần dạng 07:30';
  if (kt) {
    const l = loiGio_(bd, kt);
    if (l) return l;
  }
  // Giờ chưa tới thì chưa nhận. Cho lệch 5 phút vì đồng hồ máy người dùng có thể nhanh hơn.
  const d = ymd_(r[1]),
    luc = new Date(Date.now() + 3e5),
    nay = fmt(luc, 'yyyy-MM-dd') + ' ' + fmt(luc, 'HH:mm');
  if (bd && `${d} ${bd}` > nay) return 'Giờ bắt đầu chưa tới';
  if (kt && `${quaDem_(bd, kt) ? congNgay_(d, 1) : d} ${kt}` > nay) return 'Giờ kết thúc chưa tới';
  const tg = r[17] === TU_GHI_,
    t = td === undefined ? tienDo_(r[18]) || 0 : td,
    g = gc === undefined ? String(r[19] ?? '') : gc;
  if (kt && !tg && t < 100 && !g) return `Tiến độ mới ${t}%. Kết thúc khi chưa đủ 100% thì cần ghi chú lý do và xác nhận`;
  r[13] = bd;
  r[14] = kt;
  r[15] = kt ? phutCong_(r[7], bd, kt) : '';
  r[16] = TT_[kt ? 2 : bd ? 1 : 0];
  r[18] = tg ? '' : bd ? t : '';
  r[19] = g;
  r[21] = new Date(); // giữ tiến độ đã báo, chưa bắt đầu thì chưa có tiến độ
  return '';
}
const ghiGiao_ = (s, r) => {
  s.getRange(r.dong, 14, 1, 2).setNumberFormat('@');
  s.getRange(r.dong, 1, 1, COT_GV_.length).setValues([r.slice(0, COT_GV_.length)]);
  return gon_(r);
};
/** Tiến độ gửi kèm: undefined nếu không gửi, để giữ tiến độ đang có. */
function tdGui_(p) {
  if (p.td === undefined || p.td === null || p.td === '') return undefined;
  const n = Number(p.td);
  if (!(Number.isInteger(n) && n >= 0 && n <= 100)) throw new Error('Tiến độ từ 0 đến 100%.');
  return n;
}
/** Leader sửa một việc. p.moi: như một dòng của giao_; p.bd, p.kt, p.td, p.gcnv: kết quả. */
function suaGiao_(u, ns, p) {
  const s = sheetGV_();
  const [r, truoc] = khoa_(() => {
    const r = timGiao_(s, p.id, p.dong);
    suaDuoc_(u, ns, r);
    if (r[16] === TT_[4]) throw new Error('Việc đang chờ hủy. Duyệt hoặc không duyệt trước khi sửa.');
    if (r[16] === TT_[5]) throw new Error('Việc đã hủy nên không sửa được. Hãy giao việc mới.');
    const cu = gon_(r),
      {
        ds: [x],
        loi
      } = kiemGiao_(u, ns, [p.moi], cu);
    if (loi.length) throw new Error(loi[0][1] + '.');
    if (cu.tt && (x.d !== cu.d || x.x.msnv !== cu.msnv || x.viec !== cu.viec || x.lsx !== cu.lsx))
      throw new Error('Việc đã bắt đầu nên không đổi được ngày, người hoặc nội dung. Xóa rồi giao việc mới.');
    if (x.d !== cu.d) r[1] = ngayGV_(x.d);
    if (x.x.msnv !== cu.msnv) {
      r[2] = Number(x.x.msnv);
      r[3] = x.x.ten;
      r[4] = x.x.to;
      r[23] = x.x.toBC;
    }
    r[5] = x.viec;
    r[6] = x.lsx;
    r[7] = x.loai;
    r[8] = x.bd;
    r[9] = x.kt;
    r[10] = x.ghiChu;
    r[22] = x.tieuChi;
    const l = dienGio_(r, p.bd || '', p.kt || '', tdGui_(p), p.gcnv === undefined ? undefined : chu_(p.gcnv));
    if (l) throw new Error(l + '.');
    s.getRange(r.dong, 5, 1, 3).setNumberFormat('@');
    s.getRange(r.dong, 9, 1, 2).setNumberFormat('@');
    s.getRange(r.dong, 23, 1, 2).setNumberFormat('@');
    return [ghiGiao_(s, r), cu];
  });
  const ta = x =>
    `${x.msnv} ${x.lsx || x.viec} ${LOAI_[x.loai] || 'chưa phân loại'} ${x.tg ? TU_GHI_ : x.dbd + '-' + x.dkt}, làm ${x.bd || '?'}-${x.kt || '?'}, ${x.td}%${x.tc ? `, tiêu chí: ${x.tc.slice(0, 80)}` : ''}`;
  quenTBD_();
  log(u.msnv, `Sửa việc ${r.id} | trước: ${ta(truoc)} | sau: ${ta(r)}`);
  boDM_();
  return Object.assign(r, { lan: lanGiao_([truoc.lsx, r.lsx]) });
}
/** Các dòng GIAO_VIEC có ID trong Set can, bằng hai lượt đọc: cột ID, rồi đoạn dòng cần. Mỗi dòng có thêm r.dong. */
function docTheoID_(s, can) {
  const n = s.getLastRow() - 1,
    co =
      n < 1
        ? []
        : s
            .getRange(2, 1, n, 1)
            .getValues()
            .map(r => can.has(String(r[0]))),
    a = co.indexOf(true);
  if (a < 0) return [];
  return s
    .getRange(a + 2, 1, co.lastIndexOf(true) - a + 1, COT_GV_.length)
    .getValues()
    .map((r, i) => {
      r.dong = a + i + 2;
      return r;
    })
    .filter((r, i) => co[a + i])
    .map(chuan_);
}
/** Xóa một hoặc nhiều việc: xóa hẳn dòng trong sheet, LOG ghi việc đã xóa. Không đủ quyền với một việc thì không xóa việc nào. */
function xoaGiao_(u, ns, p) {
  const s = sheetGV_(),
    can = new Set((p.ids || []).map(String));
  if (!can.size || can.size > 2000) throw new Error('Chọn từ 1 đến 2.000 việc để xóa.');
  const xong = khoa_(() => {
    const co = docTheoID_(s, can),
      chon = co.filter(r => r[16] !== TT_[3]);
    if (!co.length) throw new Error('Các việc này không còn trong sheet. Bấm Làm mới.');
    if (!chon.length) throw new Error('Các việc này đã bị xóa. Bấm Làm mới.');
    chon.forEach(r => suaDuoc_(u, ns, r));
    xoaDong_(
      s,
      chon.map(r => r.dong)
    );
    return chon;
  });
  log(u.msnv, `Xóa ${xong.length} việc đã giao: ${ke_(xong, r => `${r[0]} (${r[2]} ${r[6] || r[5]})`)}`);
  boDM_();
  return { xoa: xong.length, lan: lanGiao_(xong.map(r => r[6])) };
}
/** Tìm các việc theo ID. viec: [{id,dong}]. Trả Map id -> dòng có r.dong; ID không còn trong sheet thì không có trong Map. */
function timNhieu_(s, viec) {
  const kq = new Map(),
    can = new Set(viec.map(x => String(x.id || '')));
  can.delete('');
  if (!can.size || can.size > 500) throw new Error('Chọn từ 1 đến 500 việc mỗi lần.');
  if (viec.length === 1) {
    try {
      const r = timGiao_(s, viec[0].id, viec[0].dong);
      kq.set(String(r[0]), r);
    } catch (e) {
      /* không còn: báo theo từng việc */
    }
    return kq;
  }
  docTheoID_(s, can).forEach(r => kq.set(String(r[0]), r));
  return kq;
}
/** Ghi phần kết quả (từ cột BAT_DAU đến CAP_NHAT) của các dòng đã đổi. Dòng liền nhau ghi chung; không đụng dòng của việc khác. */
function ghiKQ_(s, ds) {
  const gio = v => gioO_(v) || (v instanceof Date ? '' : v); // ô giờ có người sửa tay thành kiểu giờ thì đổi lại dạng chữ
  ds.sort((a, b) => a.dong - b.dong);
  for (let i = 0; i < ds.length;) {
    let j = i + 1;
    while (j < ds.length && ds[j].dong === ds[j - 1].dong + 1) j++;
    [
      [14, 2],
      [20, 2]
    ].forEach(([c, k]) => s.getRange(ds[i].dong, c, j - i, k).setNumberFormat('@'));
    s.getRange(ds[i].dong, 14, j - i, 9).setValues(ds.slice(i, j).map(r => [gio(r[13]), gio(r[14]), ...r.slice(15, 22)]));
    i = j;
  }
}
/** Chạy doi(r) cho từng việc, ghi các dòng đổi được trong một lần khóa. doi trả lý do nếu không làm được, null nếu không có gì đổi. */
function doiNhieu_(s, viec, doi) {
  if (!Array.isArray(viec)) throw new Error('Yêu cầu không hợp lệ.');
  return khoa_(() => {
    const co = timNhieu_(s, viec),
      xong = [],
      ghi = [],
      loi = [];
    new Set(viec.map(x => String(x.id))).forEach(id => {
      const r = co.get(id),
        l = r ? doi(r) : 'Việc này không còn trong sheet. Bấm Làm mới.';
      if (l) return void loi.push([id, l]);
      xong.push(r);
      if (l !== null) {
        r[21] = new Date();
        ghi.push(r);
      }
    });
    ghiKQ_(s, ghi);
    return { list: xong.map(gon_), loi };
  });
}
/**
 * Nhân viên cập nhật việc của mình, một hoặc nhiều việc. p.viec: [{id,dong}]. p.lam:
 * 'bd', 'kt' lấy giờ máy chủ; 'gio' dùng p.bd, p.kt nhập tay; 'td' tiến độ p.td; 'gc' ghi chú p.gc; 'huy' báo hủy với p.lyDo; 'rut' rút yêu cầu hủy.
 * 'kt', 'gio', 'td' nhận kèm p.td, p.gc. Kết thúc khi tiến độ dưới 100% bắt buộc có ghi chú; ghi chú gửi kèm chỉ áp cho việc dưới 100% khi làm hàng loạt.
 * p.giup: Leader, Manager bấm 'bd' hoặc 'kt' giúp người trong nhóm, cùng quy tắc ngày và giờ; có ghi LOG.
 * Trả {list: các việc làm được, loi: [[id, lý do]]}.
 */
function capNhat_(u, ns, p) {
  need_(u, 'giaoviec');
  const giup = p.giup === true,
    nv = giup ? bangTK_(ns) : new Map();
  if (giup) canGiao_(u, 'bấm giờ giúp');
  if (giup && !['bd', 'kt'].includes(p.lam)) throw new Error('Yêu cầu không hợp lệ.');
  const s = sheetGV_(),
    luc = new Date(),
    nay = fmt(luc, 'yyyy-MM-dd'),
    g = fmt(luc, 'HH:mm');
  const lyDo = chu_(p.lyDo),
    td = tdGui_(p),
    le = Array.isArray(p.viec) && p.viec.length === 1,
    nhatKy = [];
  const gcKem = t => (p.gc === undefined || (t < 100 ? !chu_(p.gc) : !le) ? undefined : chu_(p.gc));
  if (!['bd', 'kt', 'gio', 'td', 'gc', 'huy', 'rut'].includes(p.lam)) throw new Error('Yêu cầu không hợp lệ.');
  if (p.lam === 'huy' && !lyDo) throw new Error('Nhập lý do hủy.');
  if (p.lam === 'td' && td === undefined) throw new Error('Tiến độ từ 0 đến 100%.');
  const kq = doiNhieu_(s, p.viec, r => {
    const x = gon_(r),
      tg = x.tg;
    if (x.tt === 3 || (!giup && x.msnv !== u.msnv)) return 'Việc này không còn giao cho bạn. Bấm Làm mới.';
    if (giup && !quanLy_(u, nv.get(x.msnv))) return 'Việc này không thuộc nhóm của bạn.';
    if (x.tt === 5) return 'Việc đã hủy.';
    if (p.lam === 'gc') {
      const c = chu_(p.gc);
      if (c === x.gn) return null;
      if (!c && x.tt === 2 && x.td < 100) return `Việc kết thúc ở ${x.td}% phải có ghi chú.`;
      r[19] = c;
      return '';
    }
    if (p.lam === 'rut') {
      if (x.tt !== 4) return 'Việc này không chờ hủy.';
      r[16] = TT_[x.bd ? 1 : 0];
      r[20] = '';
      return '';
    }
    if (p.lam === 'huy') {
      if (tg) return 'Việc tự ghi thì nhờ Leader, Sub-leader xóa.';
      if (x.tt === 2) return 'Việc đã hoàn thành, không báo hủy được.';
      if (x.tt === 4 && x.lh === lyDo) return null;
      r[16] = TT_[4];
      r[20] = lyDo;
      return '';
    }
    if (x.tt === 4) return 'Việc đang chờ hủy. ' + (giup ? 'Duyệt hoặc không duyệt trước.' : 'Rút lại yêu cầu hủy trước.');
    if (x.d > nay) return 'Việc của ngày sau, chưa bắt đầu được.';
    // Hôm trước: chỉ nhận việc làm sang hôm sau, hoặc trước 6 giờ sáng
    if (x.d < homQua_(nay) || (x.d < nay && !sangHomSau_(x) && g >= '06:00'))
      return 'Đã qua ngày làm việc. ' + (giup ? 'Bấm Sửa để nhập giờ.' : 'Nhờ Leader, Sub-leader nhập giờ giúp.');
    if (p.lam === 'td') {
      if (tg) return td === 100 ? null : 'Việc tự ghi không có tiến độ.';
      if (!x.bd) return td ? 'Bấm bắt đầu trước khi báo tiến độ.' : null;
      const g = gcKem(td) ?? x.gn;
      if (x.tt === 2 && td < 100 && !g) return 'Việc đã kết thúc: tiến độ dưới 100% cần ghi chú lý do.';
      if (td === x.td && g === x.gn) return null;
      nhatKy.push(`${x.id} ${x.td}% → ${td}%`);
      r[18] = td;
      r[19] = g;
      return '';
    }
    let { bd, kt } = x;
    if (p.lam === 'bd') {
      if (bd) return null;
      bd = g;
    } // bấm hai lần: giữ lần đầu
    else if (p.lam === 'kt') {
      if (kt) return null;
      if (!bd) return 'Bấm bắt đầu trước.';
      if (bd === g) return 'Vừa bắt đầu chưa đủ một phút.';
      kt = g;
    } else {
      bd = String(p.bd || '');
      kt = String(p.kt || '');
    }
    const t = kt ? (td ?? x.td) : x.td,
      l = dienGio_(r, bd, kt, tg ? undefined : t, kt && !tg ? gcKem(t) : undefined);
    if (!l && kt && !tg && t < 100) nhatKy.push(`${x.id} kết thúc ở ${t}%`);
    return l ? l + '.' : '';
  });
  if (p.lam === 'rut' || p.lam === 'gio') quenTBD_(); // việc có thể trở lại chưa bắt đầu
  if (giup && kq.list.length)
    log(u.msnv, `Bấm ${p.lam === 'bd' ? 'bắt đầu' : 'kết thúc'} giúp ${kq.list.length} việc lúc ${g}: ${tenViec_(kq.list)}`);
  if (nhatKy.length) log(u.msnv, `Tiến độ ${nhatKy.length} việc: ${ke_(nhatKy, x => x)}`);
  if (kq.list.length && (p.lam === 'huy' || p.lam === 'rut'))
    log(
      u.msnv,
      `${p.lam === 'huy' ? 'Báo hủy' : 'Rút yêu cầu hủy'} ${kq.list.length} việc: ${tenViec_(kq.list)}${lyDo ? ` | lý do: ${lyDo}` : ''}`
    );
  return kq;
}
const tenViec_ = ds => ke_(ds, x => `${x.id} (${x.msnv} ${x.lsx || x.viec})`);
/** Leader trả lời yêu cầu hủy, một hoặc nhiều việc. p.duyet: true là hủy, false là giữ việc, kèm p.lyDo để nhân viên biết. */
function duyetHuy_(u, ns, p) {
  canGiao_(u, 'duyệt hủy');
  const s = sheetGV_(),
    nv = bangTK_(ns),
    lyDo = chu_(p.lyDo);
  const kq = doiNhieu_(s, p.viec, r => {
    if (!quanLy_(u, nv.get(ma(r[2])))) return 'Việc này không thuộc nhóm của bạn.';
    if (r[16] !== TT_[4]) return 'Việc này không còn chờ hủy. Bấm Làm mới.';
    if (p.duyet === true) r[16] = TT_[5];
    else {
      r[16] = TT_[gioO_(r[13]) ? 1 : 0];
      r[20] = 'Không duyệt hủy' + (lyDo ? ': ' + lyDo : '');
    }
    return '';
  });
  quenTBD_();
  if (kq.list.length)
    log(
      u.msnv,
      `${p.duyet === true ? 'Duyệt hủy' : 'Không duyệt hủy'} ${kq.list.length} việc: ${tenViec_(kq.list)}${lyDo ? ` | lý do: ${lyDo}` : ''}`
    );
  boDM_();
  return Object.assign(kq, { lan: lanGiao_(kq.list.map(x => x.lsx)) });
}
/** Theo LSX, Theo công việc: ghi việc ngoài việc được giao. Mỗi mục một quyền, kieu là 'lsx' hoặc 'viec'; bỏ trống thì có một trong hai là được. */
const nhapKQ_ = (u, kieu) => {
  if (!u.full && !(kieu ? ['theo' + kieu] : ['theolsx', 'theoviec']).some(q => u.quyen.includes(q)))
    throw new Error('Bạn chưa được cấp quyền ghi việc ngoài việc được giao.');
};
/** xong: tên LSX, công việc mà người đăng nhập đã kết thúc trong ngày và không còn việc dở, để trang ẩn bớt. */
function form_(u, ns, p) {
  kiemNgay_(p);
  nhapKQ_(u);
  const lsx = keHoach_(u, p.ngay, p.moi),
    cua = docNgay_('GIAO_VIEC', COT_GV_.length, p.ngay, p.ngay)
      .filter(r => conLam_(r) && ma(r[2]) === u.msnv)
      .map(gon_);
  const ten = k => {
    const ds = cua.filter(x => (k === 'lsx' ? x.lsx : !x.lsx)),
      mo = new Set(ds.filter(x => x.tt !== 2).map(x => x[k]));
    return [...new Set(ds.map(x => x[k]))].filter(x => !mo.has(x));
  };
  return { viec: viec_(p.moi), lsx, lan: lanGiao_(lsx.map(x => x.lsx)), xong: { lsx: ten('lsx'), viec: ten('viec') } };
}
/** Dữ liệu màn hình đầu tiên, trả kèm lúc đăng nhập để bớt một lượt gọi. Lỗi thì bỏ qua, trang tự gọi lại. */
function manDau_(u, ns) {
  try {
    const ngay = homNay_(),
      view = ['dashboard', 'tongquan'].find(q => u.full || u.quyen.includes(q));
    tuDong_();
    if (!u.full && !u.leader) return { loai: 'cuatoi', ngay, v: cuaToi_(u, ns, { ngay }) };
    return { loai: 'data', ngay, v: baoCao_(u, ns, { view, tu: ngay, den: ngay }) };
  } catch (e) {
    return null;
  }
}
const ngayDung_ = d => /^\d{4}-\d{2}-\d{2}$/.test(d) && !isNaN(new Date(d)) && new Date(d).toISOString().slice(0, 10) === d;
const kiemNgay_ = p => {
  if (!ngayDung_(p.ngay)) throw new Error('Ngày không hợp lệ.');
};
/** Lưu việc tự ghi. p.dong: [{ten,bd,kt,loai}], ten là LSX (kieu 'lsx', công việc ghi SX_) hoặc công việc (kieu 'viec', LSX trống). */
function luu_(u, ns, p) {
  nhapKQ_(u, p.kieu);
  kiemNgay_(p);
  if (p.ngay > homNay_()) throw new Error('Không nhập cho ngày tương lai.');
  if (!Array.isArray(p.dong) || !['lsx', 'viec'].includes(p.kieu) || p.dong.some(x => !LOAI_.includes(x.loai)))
    throw new Error('Ứng dụng đã có bản mới. Tải lại trang bằng Ctrl+F5 rồi nhập lại.');
  if (!p.dong.length || p.dong.length > 2000) throw new Error('Chọn từ 1 đến 2.000 mục mỗi lần lưu.');
  const theoLSX = p.kieu === 'lsx',
    xin = [...new Map(p.dong.map(x => [String(x.ten), { ...x, ten: String(x.ten) }])).values()];
  xin.forEach(x => {
    const l = loiGio_(x.bd, x.kt);
    if (l) throw new Error(`${x.ten}: ${l}.`);
  });
  const doc = moi => new Set(theoLSX ? keHoach_(u, p.ngay, moi).map(x => x.lsx) : viec_(moi).map(x => x.ten));
  let dm = doc(false);
  if (xin.some(x => !dm.has(x.ten))) dm = doc(true); // bản nhớ tạm thiếu thì đọc lại sheet một lần rồi mới kết luận
  const co = xin.filter(x => dm.has(x.ten)),
    thieu = xin.filter(x => !dm.has(x.ten)).map(x => x.ten);
  if (!co.length) throw new Error('Các mục đã chọn không còn trong sheet. Bấm Làm mới rồi chọn lại.');
  const kq = ghi_(
    u,
    co.map(({ ten, bd, kt, loai }) => ({
      ngay: p.ngay,
      msnv: u.msnv,
      ten: u.ten,
      to: u.to,
      bd,
      kt,
      loai,
      viec: theoLSX ? SX_ : ten,
      lsx: theoLSX ? ten : ''
    })),
    ns
  );
  kq.giao = kq.giao.map(x => x[1]);
  log(u.msnv, `Tự ghi ngày ${p.ngay}, ${theoLSX ? 'theo LSX' : 'theo công việc'}: thêm ${kq.luu}, trùng ${kq.trung}`);
  return Object.assign(kq, { thieu });
}
/**
 * Import hàng loạt. p.dong: [[số dòng Excel, ngày, MSNV, LSX hoặc công việc, giờ bắt đầu, giờ kết thúc, loại giờ]]. p.thu: chỉ kiểm tra, không ghi.
 * Mọi điều kiện, gồm nhóm của từng nhân viên, đều kiểm tra lại ở đây.
 */
function nhap_(u, ns, p) {
  nhapKQ_(u, p.kieu);
  canImport_(u);
  if (!['lsx', 'viec'].includes(p.kieu) || !Array.isArray(p.dong) || !p.dong.length) throw new Error('File không có dòng dữ liệu nào.');
  if (p.dong.length > 2000) throw new Error('Mỗi lần import tối đa 2.000 dòng. Hãy tách file.');
  const homNay = homNay_(),
    theoLSX = p.kieu === 'lsx';
  const nv = bangTK_(ns);
  const dm = bangViec_(viec_(true)),
    loai = bangLoai_(),
    kh = bangKH_(u, theoLSX ? p.dong.map(r => r[1]).filter(d => ngayDung_(d) && d <= homNay) : []);
  const ds = [],
    loi = [],
    gap = new Map();
  p.dong.forEach(([so, d, m, gt, bd, kt, lg]) => {
    const x = nv.get(ma(m)),
      L = loai.get(hoa_(lg || '')),
      v = theoLSX ? kh.get(d + '|' + hoa_(gt)) : dm.get(hoa_(gt));
    const sai = !ngayDung_(d)
      ? 'Ngày không hợp lệ'
      : d > homNay
        ? 'Ngày tương lai'
        : loiNguoi_(u, x, m) ||
          (!v
            ? theoLSX
              ? `LSX ${gt} không có trong kế hoạch ngày này${u.full ? '' : ' của nhóm bạn'}`
              : `Không có công việc "${gt}"`
            : !L
              ? LOI_LOAI_
              : loiGio_(bd, kt));
    if (sai) return void loi.push([so, sai]);
    // Hai dòng cùng người, ngày, LSX hoặc công việc, loại giờ mà khác giờ: giữ dòng đầu, báo lỗi dòng sau
    const k = [d, x.msnv, hoa_(gt), L].join('|'),
      truoc = gap.get(k);
    if (truoc && truoc.gio !== bd + kt) return void loi.push([so, `Trùng với dòng ${truoc.so} nhưng khác giờ`]);
    if (!truoc) gap.set(k, { so, gio: bd + kt });
    ds.push({ so, bd, kt, ngay: d, msnv: x.msnv, ten: x.ten, to: x.to, viec: theoLSX ? SX_ : v, lsx: theoLSX ? v : '', loai: L });
  });
  const daGiao = k =>
    loi.concat(k.giao.map(([so, ten]) => [so, `${ten} đã được giao cho người này, ghi giờ ở việc đã giao`])).sort((a, b) => a[0] - b[0]);
  if (p.thu) {
    sheetGV_();
    const k = phanLoai_(ds);
    return { moi: k.moi.length, trung: k.trung, khac: k.khac.length, chong: k.chong, loi: daGiao(k) };
  }
  const kq = ds.length ? ghi_(u, ds, ns) : { luu: 0, trung: 0, khac: [], giao: [], chong: [] };
  log(
    u.msnv,
    `Import ${theoLSX ? 'theo LSX' : 'theo công việc'}: thêm ${kq.luu}, trùng ${kq.trung}, lỗi ${loi.length + kq.giao.length}, cho ${new Set(ds.map(x => x.msnv)).size} người`
  );
  return { luu: kq.luu, trung: kq.trung, khac: kq.khac.length, chong: kq.chong, loi: daGiao(kq) };
}
/** Danh sách nhân viên cho file mẫu. */
function nhom_(u, ns) {
  canImport_(u);
  return dsTK_(ns)
    .filter(x => x.active && quanLy_(u, x))
    .map(x => ({ msnv: x.msnv, ten: x.ten }));
}
/* ---- Nhân sự trong nhóm: Leader có quyền nhansu thêm người vào nhóm mình; Admin, Manager thêm vào nhóm bất kỳ ---- */
/** Tên nhóm đang dùng, mỗi nhóm một cách viết (cách viết gặp trước). */
const cacTo_ = ns =>
  [
    ...ns
      .filter(r => r[1])
      .map(r => String(r[9] || '').trim())
      .filter(String)
      .reduce((m, t) => (m.has(to_(t)) ? m : m.set(to_(t), t)), new Map())
      .values()
  ].sort();
/** Tên tổ đang có ở cột TO của NHAN_SU. App chỉ ghi các tên này, vì cột đó là danh sách thả xuống. */
const cacToBC_ = ns => [...new Set(dsTK_(ns).map(x => x.toBC).filter(String))].sort();
/** Các tổ của từng nhóm: khóa to_ -> {ten: tên nhóm, to: [tổ]}. Nhóm chỉ có một tổ thì người mới vào nhóm nhận tổ đó. */
const toCuaNhom_ = ns => {
  const m = new Map();
  dsTK_(ns).forEach(x => {
    if (!x.to || !x.toBC) return;
    const k = to_(x.to);
    if (!m.has(k)) m.set(k, { ten: x.to, to: [] });
    if (!m.get(k).to.includes(x.toBC)) m.get(k).to.push(x.toBC);
  });
  return m;
};
const motTo_ = (m, nhom) => {
  const x = m.get(to_(nhom));
  return x && x.to.length === 1 ? x.to[0] : '';
};
function nhanSu_(u, ns) {
  canNhanSu_(u);
  return {
    cacTo: cacTo_(ns),
    cacToBC: cacToBC_(ns),
    nv: dsTK_(ns)
      .filter(x => quanLy_(u, x))
      .map(x => ({ msnv: x.msnv, ten: String(x.ten), to: x.to, toBC: x.toBC, vaiTro: vaiTro_(x), active: x.active, coMK: !!x.pass }))
  };
}
const coNhom_ = s => ['NHOM', 'TO'].includes(s.getRange('J1').getValue()), // TO: tiêu đề trước đợt 25
  THIEU_TO_ = 'Cột J của NHAN_SU chưa có tiêu đề NHOM. Chủ file chạy hàm nangCap trong Apps Script trước.';
/** Thêm một người. MSNV đã có mà chưa có nhóm thì đưa vào nhóm, giữ nguyên tên và mật khẩu. Nhóm chỉ thuộc một tổ thì người mới nhận tổ đó. Tài khoản mới luôn là User. */
function themNV_(u, _ns, p) {
  canNhanSu_(u);
  const m = String(p.msnv || '').trim(),
    ten = safe(p.ten || '')
      .replace(/\s+/g, ' ')
      .slice(0, 80),
    xin = u.full ? safe(p.to || '') : u.to;
  if (!/^\d{7,8}$/.test(m) || !ten) throw new Error('MSNV gồm 7–8 số, họ tên không để trống.');
  const s = sh('NHAN_SU');
  if (xin && !coNhom_(s)) throw new Error(THIEU_TO_);
  const kq = khoa_(() => {
    const ns = rows('NHAN_SU'),
      x = find_(m, ns),
      to = cacTo_(ns).find(t => to_(t) === to_(xin)) || xin, // nhóm đã có thì viết đúng như trong sheet
      toBC = motTo_(toCuaNhom_(ns), to),
      coTo = s.getRange('K1').getValue() === 'TO';
    if (x) {
      if (u.full || x.to)
        throw new Error(
          !x.to
            ? 'MSNV đã có. Tìm tài khoản này để gán nhóm.'
            : to_(x.to) === to_(to)
              ? `${x.ten} đã ở trong nhóm này.`
              : `MSNV đã có, đang ở nhóm ${x.to}. Nhờ Admin hoặc Manager chuyển nhóm.`
        );
      if (x.full || x.leader || !x.active)
        throw new Error('MSNV đã có nhưng không phải tài khoản User đang hoạt động. Nhờ Admin hoặc Manager gán nhóm.');
      s.getRange(x.row, 10).setValue(to);
      if (coTo && toBC && !x.toBC) s.getRange(x.row, 11).setValue(toBC);
      return { msnv: x.msnv, ten: String(x.ten), to, chuyen: true };
    }
    // Dòng ngay dưới người cuối cùng, không theo getLastRow vì các cột khác có thể có công thức kéo sẵn
    const dong = dongTrong_(s, 2);
    s.getRange(dong, 10).setNumberFormat('@');
    s.getRange(dong, 1, 1, 10).setValues([[dong - 1, Number(m), ten, '', new Date(), 'User', 'Đang dùng', SAN_.User.join(','), '', to]]);
    if (coTo && toBC) s.getRange(dong, 11).setValue(toBC);
    return { msnv: ma(m), ten, to, chuyen: false };
  });
  tangBan_();
  log(u.msnv, kq.chuyen ? `Đưa ${kq.msnv} vào nhóm ${kq.to}` : `Thêm ${kq.msnv} ${kq.ten}, nhóm: ${kq.to || 'không'}`);
  return kq;
}
/** Dòng trống đầu tiên sau ô cuối cùng có chữ của cột, thêm dòng cho sheet nếu hết. n: số dòng cần. */
function dongTrong_(s, cot, n = 1) {
  const v = s.getRange(1, cot, s.getMaxRows(), 1).getValues();
  let i = v.length;
  while (i > 1 && String(v[i - 1][0]).trim() === '') i--;
  const thieu = i + n - s.getMaxRows();
  if (thieu > 0) s.insertRowsAfter(s.getMaxRows(), thieu);
  return i + 1;
}
/* ---- Kế hoạch: lệnh sản xuất theo ngày (KE_HOACH). Quyền kehoach. Danh mục công việc (CONG_VIEC) chỉ đọc: thêm, sửa, xóa trên Google Sheets ---- */
const KHOA_CV_ = 'Danh mục công việc chỉ thêm, sửa, xóa ở sheet CONG_VIEC trên Google Sheets';
const gonKH_ = r => ({
  dong: r.dong,
  d: ymd_(r[1]),
  lsx: String(r[2]),
  moTa: String(r[3] ?? ''),
  to: String(r[4] ?? ''),
  loai: [0, 1, 2].filter(i => String(r[5 + i] ?? '').trim())
});
/** Số việc đã giao (chưa hủy, chưa xóa, không tính việc tự ghi) theo ngày và LSX: Map "ngày|LSX" -> số việc. */
function demGiao_(tu, den) {
  const m = new Map();
  docNgay_('GIAO_VIEC', COT_GV_.length, tu, den)
    .filter(r => conLam_(r) && r[17] !== TU_GHI_ && r[6] !== '')
    .forEach(r => {
      const k = ymd_(r[1]) + '|' + tron_(r[6]);
      m.set(k, (m.get(k) || 0) + 1);
    });
  return m;
}
function dsKeHoach_(u, ns, p) {
  canKeHoach_(u);
  if (!ngayDung_(p.tu) || !ngayDung_(p.den) || p.tu > p.den || congNgay_(p.tu, 92) < p.den)
    throw new Error('Chọn khoảng ngày hợp lệ, tối đa 92 ngày.');
  const dem = demGiao_(p.tu, p.den);
  const lsx = docNgay_('KE_HOACH', 8, p.tu, p.den)
    .filter(r => r[2] !== '' && thayKH_(u, r[4]))
    .map(gonKH_)
    .map(x => Object.assign(x, { giao: dem.get(x.d + '|' + tron_(x.lsx)) || 0 }));
  return { lsx, lan: lanGiao_(lsx.map(x => x.lsx)), viec: viec_(true), cacTo: cacTo_(ns) };
}
/** Kiểm tra một LSX: {ngay,lsx,moTa,to,loai:[0..2]}. Trả chuỗi lỗi, hoặc dòng đã chuẩn hóa. Nhóm phải có trong NHAN_SU vì cột NHOM của KE_HOACH là danh sách thả xuống. */
function kiemLSX_(x, cacTo) {
  const lsx = chu_(x.lsx, 100),
    t = String(x.to ?? '').trim(),
    to = t ? cacTo.find(y => to_(y) === to_(t)) : '';
  if (!ngayDung_(x.ngay)) return 'Ngày không hợp lệ';
  if (Math.abs(Date.parse(x.ngay) - Date.now()) > 366 * 864e5) return 'Ngày cách hôm nay quá một năm';
  if (!lsx) return 'Thiếu LSX';
  if (to === undefined) return `Không có nhóm "${t}" trong NHAN_SU`;
  return { ngay: x.ngay, lsx, moTa: chu_(x.moTa, 300), to, loai: [0, 1, 2].filter(i => (x.loai || []).includes(i)) };
}
const khoaKH_ = (d, lsx, to) => [d, tron_(lsx), to_(to)].join('|'),
  oKH_ = x => [ngayGV_(x.ngay), x.lsx, x.moTa, x.to, ...[0, 1, 2].map(i => (x.loai.includes(i) ? 'x' : ''))];
/**
 * Thêm tay hoặc import. p.lsx: [{so,ngay,lsx,moTa,to,loai}]. p.thu: chỉ kiểm tra. Dòng đã có thì bỏ qua.
 * p.viec: dòng công việc từ file mẫu cũ hoặc trang chưa tải lại, luôn bị báo lỗi vì danh mục đã khóa (KHOA_CV_).
 */
function themKeHoach_(u, ns, p) {
  canKeHoach_(u);
  const L = p.lsx || [],
    V = p.viec || [];
  if (!Array.isArray(L) || !Array.isArray(V) || !(L.length + V.length)) throw new Error('Chưa có dòng nào để thêm.');
  if (L.length + V.length > 2000) throw new Error('Mỗi lần thêm tối đa 2.000 dòng. Hãy chia nhỏ.');
  const cacTo = cacTo_(ns),
    loi = [],
    ds = [];
  L.forEach(x => {
    const k = kiemLSX_(x, cacTo);
    typeof k === 'string' ? loi.push([x.so, k]) : ds.push(k);
  });
  V.forEach(x => loi.push([x.so, KHOA_CV_]));
  const loc = () => {
    const co = new Set(
      docCacNgay_(
        'KE_HOACH',
        8,
        ds.map(x => x.ngay)
      ).map(r => khoaKH_(ymd_(r[1]), r[2], r[4]))
    );
    return ds.filter(x => {
      const k = khoaKH_(x.ngay, x.lsx, x.to);
      return !co.has(k) && !!co.add(k);
    });
  };
  // viec luôn là 0, giữ lại cho trang mở từ trước đợt 17
  const tra = n => ({ lsx: n, viec: 0, trung: ds.length - n, loi });
  if (p.thu) return tra(loc().length);
  const moi = khoa_(() => {
    const a = loc();
    if (a.length) {
      const s = sh('KE_HOACH'),
        d = dongTrong_(s, 3, a.length);
      s.getRange(d, 2, a.length, 1).setNumberFormat('dd/MM/yyyy');
      s.getRange(d, 3, a.length, 3).setNumberFormat('@'); // mã LSX như 1/12 không thành ngày
      s.getRange(d, 2, a.length, 7).setValues(a.map(oKH_));
      danhSTT_(s, d, a.length);
    }
    return a;
  });
  if (moi.length) tangBan_();
  log(
    u.msnv,
    `${p.tep ? 'Import kế hoạch' : 'Thêm kế hoạch'}: ${moi.length} LSX, trùng ${ds.length - moi.length}, lỗi ${loi.length}` +
      (moi.length
        ? ` | ${moi
            .slice(0, 20)
            .map(x => x.ngay + ' ' + x.lsx)
            .join(', ')}`
        : '')
  );
  return tra(moi.length);
}
/** Điền số thứ tự nối tiếp vào cột A cho các dòng vừa thêm; ô đã có số hoặc công thức kéo sẵn thì giữ. */
function danhSTT_(s, d, n) {
  if (tron_(s.getRange(1, 1).getValue()) !== 'STT') return;
  const o = s.getRange(d, 1, n, 1),
    cu = o.getValues(),
    ct = o.getFormulas(),
    truoc = Number(s.getRange(d - 1, 1).getValue()) || 0;
  cu.forEach((r, i) => {
    if (r[0] === '' && !ct[i][0]) s.getRange(d + i, 1).setValue(truoc + i + 1);
  });
}
/**
 * Sửa hoặc xóa một LSX. p.dong, p.cu: số dòng và nội dung trang đang thấy, để không sửa nhầm khi sheet đã đổi;
 * p.moi: nội dung mới, hoặc p.xoa. LSX đang có việc được giao thì trả {dung: số việc}, chờ gửi lại với p.chac; đổi mã thì đổi theo ở các việc đó.
 */
function suaKeHoach_(u, ns, p) {
  canKeHoach_(u);
  if (p.kieu === 'viec') throw new Error(KHOA_CV_ + '.');
  if (p.kieu !== 'lsx') throw new Error('Yêu cầu không hợp lệ.');
  const cu = p.cu || {},
    s = sh('KE_HOACH'),
    moi = p.xoa ? null : kiemLSX_(p.moi || {}, cacTo_(ns));
  if (typeof moi === 'string') throw new Error(moi + '.');
  const kq = khoa_(() => {
    const ds = ngayDung_(cu.d) ? docNgay_('KE_HOACH', 8, cu.d, cu.d).map(gonKH_) : [];
    const giong = x => x.lsx === cu.lsx && x.to === cu.to && x.moTa === cu.moTa && x.loai.join() === (cu.loai || []).join();
    const x = ds.find(y => y.dong === p.dong && giong(y)) || (k => k.length === 1 && k[0])(ds.filter(giong));
    if (x && !thayKH_(u, x.to)) throw new Error('LSX này thuộc kế hoạch của nhóm khác.');
    if (!x) throw new Error('Dòng này vừa được đổi trên sheet. Bấm Làm mới rồi làm lại.');
    const conMa = ds.some(y => y.dong !== x.dong && tron_(y.lsx) === tron_(x.lsx)),
      doiMa = !moi || moi.lsx !== x.lsx,
      doiNgay = !!moi && moi.ngay !== x.d;
    const viec =
      (doiMa || doiNgay) && !conMa
        ? docNgay_('GIAO_VIEC', COT_GV_.length, x.d, x.d).filter(r => con_(r) && tron_(r[6]) === tron_(x.lsx))
        : [];
    const dung = viec.filter(conLam_).length;
    if (dung && doiNgay)
      throw new Error(
        `LSX này đang có ${dung} việc được giao trong ngày ${x.d.split('-').reverse().join('/')} nên không đổi ngày được. Hãy thêm LSX cho ngày mới.`
      );
    if (dung && !p.chac) return { dung };
    if (moi) {
      if (
        khoaKH_(moi.ngay, moi.lsx, moi.to) !== khoaKH_(x.d, x.lsx, x.to) &&
        docNgay_('KE_HOACH', 8, moi.ngay, moi.ngay).some(
          r => r.dong !== x.dong && khoaKH_(ymd_(r[1]), r[2], r[4]) === khoaKH_(moi.ngay, moi.lsx, moi.to)
        )
      )
        throw new Error('Ngày này đã có LSX đó cho nhóm đó.');
      s.getRange(x.dong, 3, 1, 3).setNumberFormat('@');
      s.getRange(x.dong, 2, 1, 7).setValues([oKH_(moi)]);
      if (doiMa && viec.length) {
        const g = sheetGV_();
        viec.forEach(r => g.getRange(r.dong, 7).setNumberFormat('@').setValue(moi.lsx));
      }
      return { x, doi: doiMa ? viec.length : 0 };
    }
    xoaDong_(s, [x.dong]);
    if (x.dong <= s.getMaxRows() && /#REF!/.test(s.getRange(x.dong, 1).getFormula() + s.getRange(x.dong, 1).getValue()))
      // STT dạng =1+A5 mất ô tham chiếu khi xóa dòng
      x.dong === 2 ? s.getRange(2, 1).setValue(1) : s.getRange(x.dong, 1).setFormula('=1+A' + (x.dong - 1));
    return { x, doi: 0 };
  });
  if (kq.dung) return kq;
  tangBan_();
  const ta = x => [x.d || x.ngay, x.lsx, x.to, x.moTa, x.loai.map(i => LOAI_[i]).join('+')].filter(Boolean).join(' ');
  log(
    u.msnv,
    `${p.xoa ? 'Xóa' : 'Sửa'} LSX trong kế hoạch | ${ta(kq.x)}${moi ? ` | sau: ${ta(moi)}` : ''}${kq.doi ? ` | đổi mã ở ${kq.doi} việc đã giao` : ''}`
  );
  return { xong: true, doi: kq.doi };
}

/* ---- Kế hoạch tháng và định mức (DINH_MUC): so định mức với giờ đã giao để biết LSX nào chưa giao đủ ---- */
/** Tháng của một dòng DINH_MUC, dạng 2026-04. Nhận 4.26, T1-4.26, 04/2026, 2026-04, 2026-04-01 hoặc ô kiểu ngày. Không hiểu thì trả ''. */
function docThang_(v) {
  if (v instanceof Date) return ymd_(v).slice(0, 7);
  const s = String(v ?? '').trim(),
    a = s.match(/^(20\d{2})[-\/.](\d{1,2})(?:-\d{2})?$/),
    b = a ? null : s.match(/(?:^|\D)(\d{1,2})\s*[-\/.]\s*(20\d{2}|\d{2})$/),
    [nam, thang] = a ? [a[1], a[2]] : b ? [b[2].length === 2 ? '20' + b[2] : b[2], b[1]] : ['', 0];
  return thang >= 1 && thang <= 12 ? `${nam}-${('0' + Number(thang)).slice(-2)}` : '';
}
/** Số lượng, định mức: ô số giữ nguyên; chữ 1.134.624 hoặc 1,134,624 là 1134624, chữ 0,5 là 0.5. Trống thì trả 0, không hiểu thì trả NaN. */
function docSo_(v) {
  if (typeof v === 'number') return v;
  const s = String(v ?? '').replace(/\s/g, '');
  if (!s) return 0;
  return Number(/^[1-9]\d{0,2}([.,]\d{3})+$/.test(s) ? s.replace(/[.,]/g, '') : s.replace(',', '.'));
}
const tongDM_ = r => docSo_(r[9]) || docSo_(r[6]) * docSo_(r[8]) || 0; // cột J, để trống thì lấy số lượng nhân định mức một sản phẩm
const cacToDM_ = v =>
  String(v ?? '')
    .split(/[,;\n]+/)
    .map(x => x.trim())
    .filter(String);
/** Các dòng DINH_MUC của các tháng từ th đến den (để trống den: chỉ tháng th): đọc cột THANG trước, rồi chỉ đọc đoạn dòng cần. Chưa có sheet thì trả []. */
function docDM_(th, den = th) {
  const s = sh('DINH_MUC'),
    n = s ? s.getLastRow() - 1 : 0;
  if (n < 1) return [];
  const co = s
      .getRange(2, 1, n, 1)
      .getValues()
      .map(r => {
        const t = docThang_(r[0]);
        return t !== '' && t >= th && t <= den;
      }),
    a = co.indexOf(true);
  if (a < 0) return [];
  return s
    .getRange(a + 2, 1, co.lastIndexOf(true) - a + 1, Math.min(COT_DM_.length, s.getMaxColumns()))
    .getValues()
    .filter((r, i) => co[a + i] && String(r[1]).trim() !== '');
}
/**
 * LSX của cả tháng: gộp KE_HOACH các ngày trong tháng với DINH_MUC của tháng, mỗi LSX một dòng. khThang_: mọi LSX, chỉ dùng trong máy chủ; lsxThang_: các LSX người này được thấy:
 * {lsx, moTa, to: các nhóm có trong kế hoạch, cách nhau dấu phẩy; ngay: số ngày có kế hoạch, sp: số dòng sản phẩm, sl: tổng số lượng, tien: tổng định mức (đồng)}.
 * tien chỉ dùng trong máy chủ, chỉ gửi về trình duyệt khi u.full.
 */
function khThang_(th, moi) {
  return nho_('dm_thang2_' + th, moi, () => {
    const m = new Map(),
      lay = ma => {
        const k = tron_(ma);
        if (!m.has(k)) m.set(k, { lsx: String(ma).trim(), kh: [], sp: 0, sl: 0, tien: 0, pdm: 0, tienD: 0, ten: '', to: [] });
        return m.get(k);
      };
    docNgay_('KE_HOACH', 5, th + '-01', th + '-31')
      .filter(r => r[2] !== '')
      .forEach(r => lay(r[2]).kh.push([ymd_(r[1]), String(r[4] ?? '').trim(), String(r[3] ?? '')]));
    docDM_(th).forEach(r => {
      const x = lay(r[1]);
      x.sp++;
      x.sl += docSo_(r[6]) || 0;
      x.tien += tongDM_(r);
      const phut = docSo_(r[11]);
      phut > 0 ? (x.pdm += phut) : (x.tienD += tongDM_(r)); // pdm: phút nhập tay; tienD: tiền của các dòng chưa nhập phút
      x.ten = x.ten || String(r[3] ?? '').trim();
      x.to.push(...cacToDM_(r[10]));
    });
    return [...m.values()].map(x => {
      const theo = new Map(); // mỗi nhóm một dòng kế hoạch: các ngày, mô tả đầu tiên
      x.kh.forEach(([d, to, moTa]) => {
        const k = to_(to);
        if (!theo.has(k)) theo.set(k, { to, ngay: [], moTa: '' });
        const t = theo.get(k);
        if (!t.ngay.includes(d)) t.ngay.push(d);
        t.moTa = t.moTa || moTa;
      });
      return { ...x, kh: [...theo.values()], to: [...new Map(x.to.map(t => [to_(t), t])).values()] };
    });
  });
}
function lsxThang_(u, th, moi, kh = khThang_(th, moi)) {
  return kh
    .map(x => {
      const cua = x.kh.filter(t => thayKH_(u, t.to)),
        coDM = x.sp > 0 && (u.full || (x.to.length ? x.to.some(t => cungTo_(u, { to: t })) : !x.kh.length)); // DINH_MUC để trống cột NHOM: theo nhóm ghi ở KE_HOACH, cả hai không ghi thì nhóm nào cũng thấy
      if (!cua.length && !coDM) return null;
      // Định mức là của cả LSX, nên nhóm nào thấy LSX thì thấy giờ định mức của LSX đó
      const to = new Map([...cua.map(t => t.to), ...x.to.filter(t => u.full || cungTo_(u, { to: t }))].filter(String).map(t => [to_(t), t]));
      return {
        lsx: x.lsx,
        moTa: cua.map(t => t.moTa).find(String) || (x.ten ? x.ten + (x.sp > 1 ? ` và ${x.sp - 1} sản phẩm khác` : '') : ''),
        to: [...to.values()].join(', '),
        ngay: new Set(cua.flatMap(t => t.ngay)).size,
        sp: x.sp,
        sl: x.sl,
        tien: x.tien
      };
    })
    .filter(Boolean);
}
/** Các đoạn [từ, đến] theo dự kiến của một việc, tính bằng phút từ 0 giờ của ngày giao, đã bỏ giờ nghỉ. Giao diện có hàm doanDK cùng quy tắc. */
function doanDK_(loai, bd, kt) {
  let a = phutNgay_(bd);
  if (loai === 2 && a < 720) a += 1440; // Làm ca bắt đầu sau 0 giờ là thuộc đêm của ngày giao
  const b = a + soPhut_(bd, kt),
    dai = b > phutNgay_(KHUNG_[2].kt) + 1440,
    nghi = loai === 2 ? [KHUNG_[dai ? 3 : 2].nghi.map(g => phutNgay_(g) + 1440)] : KHUNG_.slice(0, loai + 1).map(k => k.nghi.map(phutNgay_));
  let ds = [[a, b]];
  nghi.forEach(([x, y]) => {
    ds = ds
      .flatMap(([p, q]) => [
        [p, Math.min(q, x)],
        [Math.max(p, y), q]
      ])
      .filter(([p, q]) => q > p);
  });
  return ds;
}
/** Phút dự kiến của từng việc: các việc trùng giờ của cùng một người trong ngày chia đều phần trùng, nên tổng không vượt giờ của người đó. ds: kết quả gon_. Trả Map id -> phút. */
function phutDK_(ds) {
  const nguoi = new Map(),
    kq = new Map();
  ds.forEach(x => {
    kq.set(x.id, 0);
    if (!x.dbd || !x.dkt) return;
    const k = x.d + '|' + x.msnv;
    if (!nguoi.has(k)) nguoi.set(k, []);
    doanDK_(Math.min(x.loai, 2), x.dbd, x.dkt).forEach(([a, b]) => nguoi.get(k).push({ a, b, id: x.id }));
  });
  nguoi.forEach(l => {
    const moc = [...new Set(l.flatMap(o => [o.a, o.b]))].sort((p, q) => p - q);
    for (let i = 1; i < moc.length; i++) {
      const co = l.filter(o => o.a < moc[i] && o.b > moc[i - 1]);
      co.forEach(o => kq.set(o.id, kq.get(o.id) + (moc[i] - moc[i - 1]) / co.length));
    }
  });
  return kq;
}
/**
 * Giờ giao, giờ thực hiện của mọi LSX trong tháng so với định mức, tính trên cả app, không theo quyền người xem.
 * kh: kết quả khThang_. theo: mã LSX -> các việc (gon_), thêm toNay (nhóm hiện tại), pd (phút dự kiến), pl (phút làm thật, gồm việc đang làm và việc tự ghi).
 * ds: [[mã LSX theo tron_, dm, giao, lam, tt]] bằng phút; dm null nếu chưa có định mức hoặc chưa có đơn giá giờ.
 * tt: 0 chưa giao, 1 chưa đủ, 2 đủ (mọi nhóm trong kế hoạch có việc và giờ giao từ HIEU_SUAT_ đến 100% định mức), 3 vượt định mức.
 */
function tinhLSX_(ns, th, kh, gia) {
  const nv = bangTK_(ns),
    nghi = traVang_(),
    viec = docNgay_('GIAO_VIEC', COT_GV_.length, th + '-01', th + '-31')
      .filter(conLam_)
      .map(gon_)
      .filter(x => !viecVang_(nghi, x)),
    dk = phutDK_(viec.filter(x => !x.tg)), // chia theo mọi việc trong ngày của người đó, gồm cả việc không gắn LSX
    lam = phutLam_(viec),
    theo = new Map();
  viec.forEach((x, i) => {
    x.toNay = nv.get(x.msnv)?.to || x.to;
    x.pd = dk.get(x.id) || 0;
    x.pl = lam[i];
    if (!x.lsx) return;
    const k = tron_(x.lsx);
    if (!theo.has(k)) theo.set(k, []);
    theo.get(k).push(x);
  });
  const cong = (a, k) => Math.round(a.reduce((t, x) => t + x[k], 0)),
    ds = kh.map(x => {
      const k = tron_(x.lsx),
        cua = theo.get(k) || [],
        giaoViec = cua.filter(y => !y.tg),
        da = new Set(giaoViec.map(y => to_(y.toNay))),
        thieuTo = [...x.kh.map(t => t.to), ...x.to].some(t => t && !da.has(to_(t))),
        dm = Math.round(x.pdm + (gia ? (x.tienD / gia) * 60 : 0)) || null,
        giao = cong(giaoViec, 'pd'),
        tt = dm && giao > dm ? 3 : !giaoViec.length ? 0 : thieuTo || (dm && giao < dm * HIEU_SUAT_) ? 1 : 2;
      return [k, dm, giao, cong(cua, 'pl'), tt];
    });
  return { theo, ds };
}
/**
 * Nhãn định mức của các LSX đang hiện trên trang. Ai đăng nhập cũng xem được số giờ của LSX mình đưa mã, không có số tiền.
 * p: {thang, lsx: [mã]}. Trả {thang, dm: {mã theo tron_: [dm, giao, lam, tt]}}, chỉ gồm LSX đã có định mức. Nhớ tạm 2 phút, bỏ ngay khi giao, sửa, xóa, duyệt hủy.
 */
function dinhMucLSX_(u, ns, p) {
  const th = kiemThang_(p.thang);
  if (!Array.isArray(p.lsx) || p.lsx.length > 3000) throw new Error('Yêu cầu không hợp lệ.');
  const xin = new Set(p.lsx.map(tron_)),
    dm = {};
  nho_('dmuc_' + th + '_' + (CacheService.getScriptCache().get('gv') || ''), false, () =>
    tinhLSX_(ns, th, khThang_(th), donGiaGio_())
      .ds.filter(x => x[1] !== null)
      .concat([['']]) // tháng chưa có định mức cũng nhớ, để khỏi đọc lại sheet
  ).forEach(([k, ...x]) => {
    if (k && xin.has(k)) dm[k] = x;
  });
  return { thang: th, dm };
}
/** Bỏ bản nhớ của dinhMucLSX_ sau khi giờ đã giao thay đổi. */
const boDM_ = () => CacheService.getScriptCache().put('gv', uid().slice(0, 8), 21600);
const kiemThang_ = t => {
  const th = String(t || '');
  if (!/^20\d{2}-(0[1-9]|1[0-2])$/.test(th)) throw new Error('Tháng không hợp lệ.');
  return th;
};
const canCanDoi_ = u => {
  if (!coGiao_(u) && !coKeHoach_(u)) throw new Error('Bạn chưa được cấp quyền này.');
};
/**
 * Cân đối giao việc theo LSX của một tháng. p.thang: 2026-12. Giờ đã giao tính theo giờ dự kiến của các việc trong tháng, không gồm việc hủy và việc tự ghi.
 * list: như lsxThang_, thêm dm, phut (đã giao), lam (thực hiện), tt như tinhLSX_, tính mọi nhóm; giao [{to, viec, nguoi, phut, xong, lam}] theo nhóm; ghi [{to, lam}]: nhóm chỉ có việc tự ghi.
 * chung: số tổng của cả app, ai mở được màn hình này cũng thấy như nhau: n (số LSX theo tt), con (phút còn phải giao), vuot (phút vượt); dm, giao, lam, co chỉ cộng LSX đã có định mức; lamTat: giờ thực hiện của mọi LSX.
 * Người không toàn quyền chỉ nhận phần theo nhóm của nhóm mình, và không nhận số tiền hay đơn giá.
 */
function canDoi_(u, ns, p) {
  canCanDoi_(u);
  const th = kiemThang_(p.thang),
    gia = donGiaGio_(),
    kh = khThang_(th, p.moi),
    lsx = lsxThang_(u, th, false, kh),
    { theo, ds } = tinhLSX_(ns, th, kh, gia),
    so = new Map(ds.map(([k, ...x]) => [k, x])),
    chung = { n: [0, 0, 0, 0], con: 0, vuot: 0, co: 0, dm: 0, giao: 0, lam: 0, lamTat: 0 };
  ds.forEach(([, dm, giao, lam, tt]) => {
    chung.n[tt]++;
    chung.lamTat += lam;
    if (dm === null) return;
    chung.co++;
    chung.dm += dm;
    chung.giao += giao;
    chung.lam += lam;
    if (tt < 2) chung.con += Math.max(0, dm - giao);
    if (tt === 3) chung.vuot += giao - dm;
  });
  return {
    thang: th,
    chung,
    list: lsx.map(({ tien, ...x }) => {
      const k = tron_(x.lsx),
        [dm, phut, lam, tt] = so.get(k),
        m = new Map();
      (theo.get(k) || []).forEach(y => {
        const t = to_(y.toNay);
        if (!m.has(t)) m.set(t, { to: y.toNay, viec: 0, nguoi: new Set(), phut: 0, xong: 0, lam: 0 });
        const o = m.get(t);
        o.lam += y.pl;
        if (y.tg) return;
        o.viec++;
        o.nguoi.add(y.msnv);
        o.phut += y.pd;
        if (y.tt === 2) o.xong++;
      });
      const g = [...m.values()]
        .filter(o => u.full || cungTo_(u, o))
        .map(o => ({ ...o, nguoi: o.nguoi.size, phut: Math.round(o.phut), lam: Math.round(o.lam) }));
      return {
        ...x,
        dm,
        phut,
        lam,
        tt,
        giao: g.filter(o => o.viec),
        ghi: g.filter(o => !o.viec).map(o => ({ to: o.to, lam: o.lam })),
        ...(u.full ? { tien } : {})
      };
    }),
    cacTo: cacTo_(ns),
    lan: lanGiao_(lsx.map(x => x.lsx)),
    ...(u.full ? { gia, coSheet: !!sh('DINH_MUC') } : {})
  };
}
/** Từng việc của một LSX trong tháng, để mở dưới dòng nhóm. p: {thang, lsx}. Người không toàn quyền chỉ nhận việc của nhóm mình. Mỗi việc như gon_, thêm toNay, pd, pl. */
function chiTietLSX_(u, ns, p) {
  canCanDoi_(u);
  const th = kiemThang_(p.thang),
    k = tron_(p.lsx),
    kh = khThang_(th).filter(x => tron_(x.lsx) === k);
  if (!lsxThang_(u, th, false, kh).some(x => tron_(x.lsx) === k)) throw new Error('Không tìm thấy LSX này trong tháng.');
  const list = (tinhLSX_(ns, th, kh, 0).theo.get(k) || []).filter(x => u.full || cungTo_(u, { to: x.toNay }));
  return { list: tenMoi_(list, ns), lan: lanGiao_([p.lsx]) };
}
/**
 * Import kế hoạch tháng và định mức vào DINH_MUC. Chỉ Admin, Manager. p.dong: [[số dòng, ...các cột COT_DM_]]. p.thu: chỉ kiểm tra.
 * Dòng giống hệt dòng đã có thì bỏ qua (so theo số lần, vì một LSX có thể có hai dòng giống nhau thật).
 * Cùng tháng, LSX, mã và tên sản phẩm nhưng khác số lượng hoặc định mức thì báo lỗi, để không cộng hai lần.
 */
function themDinhMuc_(u, ns, p) {
  if (!u.full) throw new Error('Chỉ Admin, Manager nhập được định mức.');
  if (!Array.isArray(p.dong) || !p.dong.length) throw new Error('File không có dòng dữ liệu nào.');
  if (p.dong.length > 2000) throw new Error('Mỗi lần import tối đa 2.000 dòng. Hãy tách file.');
  const s = sh('DINH_MUC');
  if (!s || s.getMaxColumns() < COT_DM_.length || s.getRange(1, 1, 1, COT_DM_.length).getValues()[0].join() !== COT_DM_.join())
    throw new Error('Sheet DINH_MUC chưa có hoặc sai cột. Chủ file chạy hàm nangCap trong Apps Script trước.');
  const cacTo = cacTo_(ns),
    ds = [],
    loi = [];
  p.dong.forEach(([so, ...r]) => {
    const th = docThang_(r[0]),
      [sl, dg, tong, phut] = [6, 8, 9, 11].map(i => docSo_(r[i])),
      to = cacToDM_(r[10]).map(t => [t, cacTo.find(y => to_(y) === to_(t))]),
      la = to.find(x => !x[1]);
    const sai = !th
      ? 'THANG không hợp lệ, cần dạng 12/2026'
      : !chu_(r[1], 100)
        ? 'Thiếu LSX'
        : ![sl, dg, tong, phut].every(x => x >= 0 && x < 1e12)
          ? 'SO_LUONG, DINH_MUC_SP, TONG_DINH_MUC, DINH_MUC_PHUT phải là số không âm'
          : !sl
            ? 'Thiếu SO_LUONG'
            : !tong && !dg && !phut
              ? 'Cần DINH_MUC_SP, TONG_DINH_MUC hoặc DINH_MUC_PHUT'
              : la
                ? `Không có nhóm "${la[0]}" trong NHAN_SU`
                : '';
    if (sai) return void loi.push([so, sai]);
    const c = i => chu_(r[i], 200);
    ds.push({
      so,
      th,
      v: [
        `${th.slice(5)}/${th.slice(0, 4)}`,
        chu_(r[1], 100),
        c(2),
        c(3),
        c(4),
        c(5),
        sl,
        c(7),
        dg || Math.round((tong / sl) * 100) / 100 || '',
        tong || Math.round(sl * dg) || '',
        to.map(x => x[1]).join(', '),
        phut || ''
      ]
    });
  });
  const khoa = (th, r) => [th, tron_(r[1]), tron_(r[2]), tron_(r[3])].join('|');
  const loc = () => {
    const co = new Map(); // tháng, LSX, sản phẩm -> {"số lượng|tổng định mức|phút": số dòng đang có}
    new Set(ds.map(x => x.th)).forEach(th =>
      docDM_(th).forEach(r => {
        const k = khoa(th, r),
          g = [docSo_(r[6]), Math.round(tongDM_(r)), docSo_(r[11]) || 0].join('|');
        if (!co.has(k)) co.set(k, new Map());
        co.get(k).set(g, (co.get(k).get(g) || 0) + 1);
      })
    );
    const moi = [],
      lech = [];
    let trung = 0;
    ds.forEach(x => {
      const m = co.get(khoa(x.th, x.v)),
        dau = `${x.v[6]}|${Math.round(x.v[9])}|`,
        hop = x.v[11] || !m ? [dau + (x.v[11] || 0)] : [...m.keys()].filter(k => k.startsWith(dau)), // file không ghi phút thì không so phút
        g = hop.find(k => m?.get(k)) ?? hop[0],
        n = m?.get(g);
      if (n) {
        m.set(g, n - 1);
        trung++;
      } else if (m && n === undefined) lech.push([x.so, `${x.v[1]} ${x.v[2]} đã có với số lượng, định mức hoặc số phút khác, sửa trực tiếp ở sheet DINH_MUC`]);
      else moi.push(x.v);
    });
    return { moi, trung, loi: loi.concat(lech) };
  };
  if (p.thu) {
    const k = loc();
    return { moi: k.moi.length, trung: k.trung, loi: k.loi };
  }
  const kq = khoa_(() => {
    const k = loc();
    if (k.moi.length) {
      const d = dongTrong_(s, 2, k.moi.length);
      [
        [1, 6],
        [11, 1]
      ].forEach(([c, n]) => s.getRange(d, c, k.moi.length, n).setNumberFormat('@'));
      s.getRange(d, 1, k.moi.length, COT_DM_.length).setValues(k.moi);
    }
    return k;
  });
  if (kq.moi.length) tangBan_();
  log(u.msnv, `Import định mức: thêm ${kq.moi.length} dòng, trùng ${kq.trung}, lỗi ${kq.loi.length}`);
  return { luu: kq.moi.length, trung: kq.trung, loi: kq.loi };
}

/* ---- Sửa tay trên Google Sheets ---- */
/** Google tự gọi khi có người sửa ô. GIAO_VIEC: bổ sung và tính lại dòng vừa sửa; mọi sheet dữ liệu: báo cho trang đang mở tải lại. */
function onEdit(e) {
  if (!e || !e.range || typeof e.range.getSheet !== 'function') return; // gọi từ trình duyệt thì không có range thật
  const s = e.range.getSheet(),
    ten = s.getName();
  if (!['GIAO_VIEC', 'KE_HOACH', 'CONG_VIEC', 'NHAN_SU', 'CAI_DAT', 'DINH_MUC', 'VANG_MAT'].includes(ten)) return;
  try {
    if (ten === 'GIAO_VIEC') {
      const dau = Math.max(2, e.range.getRow()),
        n = Math.min(e.range.getLastRow(), s.getLastRow()) - dau + 1,
        a = e.range.getColumn(),
        b = e.range.getLastColumn();
      const nhac = n > 0 ? khoa_(() => dongBo_(s, dau, n, c => c >= a && c <= b)).nhac : [];
      if (nhac.length) SpreadsheetApp.getActive().toast(nhac.slice(0, 4).join('\n'), 'Giao việc', 10);
    }
    if (ten === 'VANG_MAT') {
      const dau = Math.max(2, e.range.getRow()),
        n = Math.min(e.range.getLastRow(), s.getLastRow()) - dau + 1,
        nhac = n > 0 ? khoa_(() => dienVang_(s, dau, n)) : [];
      if (nhac.length) SpreadsheetApp.getActive().toast(nhac.slice(0, 4).join('\n'), 'Báo vắng', 10);
    }
  } catch (x) {
    SpreadsheetApp.getActive().toast(
      'Chưa tính lại được dòng vừa sửa: ' + x.message + ' Chọn menu Giao việc, Đồng bộ lại dữ liệu.',
      'Giao việc',
      10
    );
  } finally {
    tangBan_();
  }
}
/** Menu trên Google Sheets. */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Giao việc')
    .addItem('Đồng bộ lại dữ liệu', 'dongBoLai')
    .addItem('Dọn các dòng Đã xóa', 'donDaXoa')
    .addToUi();
}
/** Menu: xóa hẳn các dòng GIAO_VIEC có trạng thái Đã xóa (cách xóa cũ chỉ đổi trạng thái). Hỏi lại trước khi xóa; dòng Đã hủy giữ nguyên. */
function donDaXoa() {
  if (!laChuFile_()) return;
  const s = sheetGV_(),
    ui = SpreadsheetApp.getUi(),
    tim = () => {
      const n = s.getLastRow() - 1;
      return n < 1
        ? []
        : s
            .getRange(2, 17, n, 1)
            .getValues()
            .map((r, i) => (khop_(TT_, r[0]) === 3 ? i + 2 : 0))
            .filter(Boolean);
    };
  const co = tim().length;
  if (!co) return void ui.alert('Không có dòng Đã xóa nào trong GIAO_VIEC.');
  if (
    ui.alert(
      'Dọn các dòng Đã xóa',
      `Xóa hẳn ${co} dòng có trạng thái Đã xóa khỏi GIAO_VIEC? Các dòng khác giữ nguyên.`,
      ui.ButtonSet.YES_NO
    ) !== ui.Button.YES
  )
    return;
  const xong = khoa_(() => {
    const ds = tim();
    if (ds.length) xoaDong_(s, ds);
    return ds.length;
  }); // tìm lại trong khóa: số dòng có thể đã đổi lúc chờ trả lời
  log('Chủ file', `Dọn ${xong} dòng Đã xóa khỏi GIAO_VIEC`);
  ui.alert(`Đã xóa ${xong} dòng.`);
}
/** Tính lại cả sheet GIAO_VIEC: dùng sau khi xóa dòng, dán nhiều dòng hoặc nhập dữ liệu bằng công cụ khác. Chạy lại không sao. */
function dongBoLai() {
  if (!laChuFile_()) return;
  const s = sheetGV_(),
    n = s.getLastRow() - 1,
    k = n > 0 ? khoa_(() => dongBo_(s, 2, n, () => false)) : { doi: 0, nhac: [] };
  tangBan_();
  const chu = `Đã đồng bộ, ${k.doi} dòng được bổ sung hoặc tính lại.${k.nhac.length ? ` Cần xem lại ${k.nhac.length} chỗ: ${k.nhac.slice(0, 4).join('; ')}` : ''}`;
  Logger.log(chu);
  SpreadsheetApp.getActive().toast(chu, 'Giao việc', 10);
}
/**
 * Bổ sung và tính lại n dòng GIAO_VIEC từ dòng dau. sua(cột): cột đó vừa được sửa tay.
 * Điền ID (dòng mới hoặc dòng chép có ID trùng), họ tên, nhóm và tổ theo MSNV, công việc của dòng LSX, tiêu chí còn trống theo CONG_VIEC; đưa giờ, loại giờ, tiến độ về đúng dạng; tính số phút, trạng thái.
 * Chỉ ghi các cột có đổi. Gọi trong khoa_. Trả {doi: số dòng đổi, nhac: các chỗ cần người sửa xem lại}.
 */
function dongBo_(s, dau, n, sua) {
  const C = COT_GV_.length,
    cu = s.getRange(dau, 1, n, C).getValues(),
    nv = new Map(
      rows('NHAN_SU')
        .filter(r => r[1])
        .map(r => [ma(r[1]), r])
    ),
    nhac = [],
    luc = new Date();
  const toNhom = toCuaNhom_([...nv.values()]);
  let san = null; // chỉ đọc CONG_VIEC khi có dòng cần điền tiêu chí
  const coDL = r => [1, 2, 5, 6].some(i => r[i] !== ''),
    soLan = new Map();
  s.getRange(2, 1, Math.max(1, s.getLastRow() - 1), 1)
    .getValues()
    .forEach(r => {
      const k = String(r[0]);
      if (k) soLan.set(k, (soLan.get(k) || 0) + 1);
    });
  let doi = 0;
  const moi = cu.map((r0, i) => {
    const r = r0.slice(),
      so = dau + i,
      bo = [3, 5].includes(khop_(TT_, r[16])),
      nhacDong = x => {
        if (!bo) nhac.push(`Dòng ${so}: ${x}`);
      }; // bo: đã xóa hoặc đã hủy, không cần nhắc
    if (!coDL(r)) return r;
    const id = String(r[0]),
      day = !!ymd_(r[1]) && !!r[2] && (r[5] !== '' || r[6] !== ''),
      vuaGiao = !id || sua(5) || sua(6); // dòng mới thêm tay, hoặc vừa đổi nội dung
    if (r[6] !== '' && r[5] === '') r[5] = SX_;
    if (day && (!id || soLan.get(id) > 1)) {
      if (id) soLan.set(id, soLan.get(id) - 1);
      else {
        if (!r[17]) r[17] = 'Giao';
        if (!r[12]) r[12] = luc;
      }
      r[0] = idGV_();
    }
    if (!day) nhacDong('cần đủ NGAY, MSNV và CONG_VIEC hoặc LSX thì app mới hiện');
    const x = nv.get(ma(r[2]));
    if (r[2] !== '' && !x) nhacDong(`không có MSNV ${r[2]} trong NHAN_SU`);
    if (x && (sua(3) || r[3] === '')) r[3] = x[2];
    if (x && (sua(3) || r[4] === '')) r[4] = String(x[9] || '').trim();
    // Tổ lúc giao: đã có thì giữ, trừ khi đổi MSNV. Người không còn trong NHAN_SU thì theo tổ của nhóm
    if (r[2] !== '' && (sua(3) || r[23] === '')) r[23] = x ? String(x[10] || '').trim() : motTo_(toNhom, r[4]);
    [8, 9, 13, 14].forEach(c => {
      const g = gioO_(r[c]);
      if (g) r[c] = g;
      else if (r[c] !== '') nhacDong(`giờ ở cột ${COT_GV_[c]} cần dạng 07:30`);
    });
    const viet = String(r[16]);
    chuan_(r);
    if (sua(17) && khop_(TT_, viet) !== TT_.indexOf(r[16]))
      nhacDong(`trạng thái tính theo giờ nên là ${r[16]}. Muốn đổi thì sửa BAT_DAU, KET_THUC`);
    if (r[7] !== '' && !LOAI_.includes(r[7])) nhacDong('LOAI_GIO phải là ' + LOAI_.join(', '));
    const bd = gioO_(r[13]),
      kt = gioO_(r[14]),
      tg = r[17] === TU_GHI_;
    if (kt && !bd) nhacDong('có KET_THUC nhưng thiếu BAT_DAU');
    if (bd && kt) {
      const l = loiGio_(bd, kt);
      if (l) nhacDong(l);
    }
    if (day && vuaGiao && !tg && !bo && r[22] === '') r[22] = (san = san || tieuChiSan_(viec_(true)))(r[5]);
    if (day && vuaGiao && !tg && !bo && r[22] === '') nhacDong('thiếu TIEU_CHI, cần ghi nội dung công việc');
    r[15] = bd && kt ? phutCong_(r[7], bd, kt) : '';
    if (tienDo_(r[18]) === null) nhacDong('TIEN_DO cần từ 0 đến 100');
    else if (!tg && r[16] === TT_[2] && r[18] < 100 && !String(r[19]).trim()) nhacDong(`kết thúc ở ${r[18]}% thì cần GHI_CHU_NV`);
    if (sua(14) || sua(15) || sua(17) || sua(19) || sua(20)) r[21] = luc;
    return r;
  });
  const khac = (a, b) => (a instanceof Date && b instanceof Date ? a.getTime() !== b.getTime() : a !== b);
  moi.forEach((r, i) => {
    if (r.some((v, c) => khac(v, cu[i][c]))) doi++;
  });
  for (let c = 0; c < C; c++)
    for (let i = 0; i < n;) {
      // ghi từng đoạn ô liền nhau có đổi, không đụng ô khác
      if (!khac(moi[i][c], cu[i][c])) {
        i++;
        continue;
      }
      let j = i + 1;
      while (j < n && khac(moi[j][c], cu[j][c])) j++;
      const o = s.getRange(dau + i, c + 1, j - i, 1);
      if ([4, 5, 6, 8, 9, 13, 14, 22, 23].includes(c)) o.setNumberFormat('@');
      if (c === 18) o.setNumberFormat('0');
      if (c === 21 || c === 12) o.setNumberFormat('HH:mm dd/MM/yyyy');
      o.setValues(moi.slice(i, j).map(r => [r[c]]));
      i = j;
    }
  return { doi, nhac };
}
function find_(msnv, all = rows('NHAN_SU')) {
  const i = all.findIndex(r => ma(r[1]) === ma(msnv));
  return i < 0 ? null : taiKhoan(all[i], i + 2);
}
const pub = u => ({
  msnv: u.msnv,
  ten: u.ten,
  admin: u.admin,
  toanQuyen: u.full,
  vaiTro: vaiTro_(u),
  to: u.to,
  coImport: coImport_(u),
  coGiao: coGiao_(u),
  coNhanSu: coNhanSu_(u),
  coKeHoach: coKeHoach_(u),
  ban: banTrang_(),
  nghi: NGHI_TRUA_,
  khung: KHUNG_,
  hieuSuat: HIEU_SUAT_,
  luc: Date.now(),
  quyen: u.quyen,
  doiMK: u.doiMK,
  homNay: homNay_()
});

/** tb: mã thiết bị đã từng đăng nhập đúng. Thiết bị quen đếm lần sai riêng, nên người khác nhập sai không chặn được nó. */
function login(msnv, pass, tb) {
  const c = CacheService.getScriptCache(),
    ns = rows('NHAN_SU'),
    u = find_(msnv, ns),
    muoi = String(tb || '').split('$')[0];
  const quen = !!(u && u.pass && muoi && hash_(u.pass, muoi) === tb);
  const k = 'fail' + ma(msnv) + (quen ? '_' + muoi : ''),
    n = Number(c.get(k) || 0);
  if (n >= 5) throw new Error('Sai quá 5 lần. Thử lại sau 10 phút.');
  // Chưa có mật khẩu: nhận chính MSNV. Không áp dụng cho Admin và Manager, để tài khoản toàn quyền không bị bỏ ngỏ.
  const dung = u && u.active && (u.pass ? hash_(pass, u.pass.split('$')[0]) === u.pass : !u.full && ma(pass) === u.msnv);
  if (!dung) {
    c.put(k, String(n + 1), 600);
    throw new Error('Sai MSNV, mật khẩu hoặc tài khoản đã khóa.');
  }
  const token = uid();
  c.put(token, phien(u.msnv, u.pass), 21600);
  c.remove(k);
  log(u.msnv, u.pass ? 'Đăng nhập' : 'Đăng nhập lần đầu bằng MSNV');
  return { token, user: pub(u), tb: quen ? tb : u.pass ? hash_(u.pass, uid()) : '', dau: u.doiMK ? null : manDau_(u, ns) };
}

/** Việc trang gọi được sau khi đăng nhập: tên -> hàm (u: người gọi, ns: các dòng NHAN_SU, p: tham số). Mỗi hàm tự kiểm tra quyền. */
const VIEC_ = {
  toi: u => pub(u), // Làm mới: nhận vai trò, nhóm, quyền vừa đổi
  data: baoCao_,
  cuatoi: cuaToi_,
  capnhat: capNhat_,
  form: form_,
  luu: luu_,
  nhap: nhap_,
  nhom: nhom_,
  dsgiao: dsGiao_,
  giao: giao_,
  suagiao: suaGiao_,
  xoagiao: xoaGiao_,
  duyethuy: duyetHuy_,
  tudong: datTuDong_,
  batdau: batDau_,
  ketthuc: ketThuc_,
  kehoach: dsKeHoach_,
  kehoachthem: themKeHoach_,
  kehoachsua: suaKeHoach_,
  candoi: canDoi_,
  candoict: chiTietLSX_,
  dmuc: dinhMucLSX_,
  dinhmuc: themDinhMuc_,
  nhansu: nhanSu_,
  themnv: themNV_,
  users: dsTaiKhoan_,
  sua: suaTK_,
  capMK: capMK_,
  vang: dsVang_,
  baovang: themVang_,
  xoavang: xoaVang_
};
function api(token, action, p) {
  const c = CacheService.getScriptCache(),
    id = c.get(token),
    laPhien = !!id && id.includes('|'); // khóa khác trong cache, như bộ đếm nhập sai, không có dấu |
  if (action === 'thoat') {
    if (laPhien) c.remove(token);
    return true;
  }
  if (action === 'ban' && laPhien) {
    tuDong_(); // chỉ đọc sheet khi có việc tới giờ, hoặc 10 phút một lần
    return banTrang_();
  }
  const ns = id ? rows('NHAN_SU') : [],
    u = id && find_(id.split('|')[0], ns); // đọc NHAN_SU một lần cho cả yêu cầu
  if (!u || !u.active || (!u.pass && u.full) || phien(u.msnv, u.pass) !== id) throw new Error('Phiên đã hết. Tải lại trang để đăng nhập.');
  if (action === 'doiMK') return doiMK_(u, p, token);
  if (u.doiMK) throw new Error('Cần đổi mật khẩu tạm trước.');
  if (!Object.keys(VIEC_).includes(action)) throw new Error('Yêu cầu không hợp lệ.');
  if (['data', 'cuatoi', 'capnhat', 'dsgiao', 'ketthuc'].includes(action)) tuDong_();
  return VIEC_[action](u, ns, p);
}
function doiMK_(u, p, token) {
  if (String(p.moi).length < 6) throw new Error('Mật khẩu cần ít nhất 6 ký tự.');
  if (ma(p.moi) === u.msnv) throw new Error('Mật khẩu mới không được trùng MSNV.');
  if (u.pass ? hash_(p.cu, u.pass.split('$')[0]) !== u.pass : ma(p.cu) !== u.msnv) throw new Error('Mật khẩu cũ không đúng.');
  const moi = hash_(p.moi);
  sh('NHAN_SU').getRange(u.row, 4).setValue(moi);
  sh('NHAN_SU').getRange(u.row, 9).setValue('');
  CacheService.getScriptCache().put(token, phien(u.msnv, moi), 21600); // giữ phiên đang dùng, các phiên khác hết hiệu lực
  log(u.msnv, 'Đổi mật khẩu');
  return true;
}

/* ---- Phân quyền: chỉ Admin, Manager ---- */
const canQuyen_ = u => {
  if (!u.full) throw new Error('Chỉ Admin và Manager được phân quyền.');
};
function dsTaiKhoan_(u, ns) {
  canQuyen_(u);
  return dsTK_(ns).map(x => ({
    msnv: x.msnv,
    ten: x.ten,
    admin: x.admin,
    active: x.active,
    quyen: x.cap,
    vaiTro: vaiTro_(x),
    to: x.to,
    toBC: x.toBC,
    coMK: !!x.pass
  }));
}
/** Tài khoản sắp bị đổi, sau khi kiểm tra quyền của người đổi. */
function timTK_(u, ns, msnv) {
  canQuyen_(u);
  const t = find_(msnv, ns);
  if (!t) throw new Error('Không tìm thấy tài khoản.');
  if (t.msnv === u.msnv) throw new Error('Không tự sửa tài khoản của mình ở đây.');
  if (t.admin && !u.admin) throw new Error('Manager không đổi được tài khoản Admin.');
  return t;
}
function capMK_(u, ns, p) {
  const t = timTK_(u, ns, p.msnv),
    s = sh('NHAN_SU'),
    temp = uid().slice(0, 8);
  s.getRange(t.row, 4).setValue(hash_(temp));
  s.getRange(t.row, 9).setValue(1);
  log(u.msnv, 'capMK ' + t.msnv);
  return { temp };
}
function suaTK_(u, ns, p) {
  const t = timTK_(u, ns, p.msnv),
    s = sh('NHAN_SU'),
    to = p.to === undefined ? t.to : safe(p.to),
    toBC = p.toBC === undefined ? t.toBC : String(p.toBC).trim();
  const quyen = SAN_.User.concat(p.quyen.filter(q => QUYEN_.includes(q))),
    vt = p.vaiTro === QL_CU_ ? 'Manager' : VAI_TRO_.includes(p.vaiTro) ? p.vaiTro : vaiTro_(t);
  if (to !== t.to && !coNhom_(s)) throw new Error(THIEU_TO_);
  if (toBC !== t.toBC) {
    if (s.getRange('K1').getValue() !== 'TO') throw new Error('Cột K của NHAN_SU chưa có tiêu đề TO. Chủ file chạy hàm nangCap trong Apps Script trước.');
    if (toBC && !cacToBC_(ns).includes(toBC)) throw new Error(`Không có tổ "${toBC}" trong NHAN_SU. Thêm tên tổ ở cột TO trên Google Sheets trước.`);
  }
  if (vt === 'Admin' && !u.admin) throw new Error('Chỉ Admin cấp được vai trò Admin.');
  s.getRange(t.row, 6, 1, 3).setValues([[vt, p.active ? 'Đang dùng' : 'Khóa', quyen.join(',')]]);
  if (to !== t.to) s.getRange(t.row, 10).setValue(to);
  if (toBC !== t.toBC) s.getRange(t.row, 11).setValue(toBC);
  tangBan_();
  const ta = (v, active, q, o, b) => `${v}, ${active ? 'Đang dùng' : 'Khóa'}, quyền: ${q.join(',') || 'không'}, nhóm: ${o || 'không'}, tổ: ${b || 'không'}`;
  log(u.msnv, `sua ${t.msnv} | trước: ${ta(vaiTro_(t), t.active, t.cap, t.to, t.toBC)} | sau: ${ta(vt, p.active, quyen, to, toBC)}`);
  return { temp: '' };
}
function capLaiMatKhauAdmin() {
  if (!laChuFile_()) return; // chỉ chủ file chạy được, người dùng web không gọi được
  const ns = sh('NHAN_SU');
  if (ns.getRange('I1').getValue() !== 'DOI_MK') {
    if (rows('NHAN_SU').some(r => r[3]))
      throw new Error('Ô I1 của NHAN_SU phải là DOI_MK. Sửa lại tiêu đề rồi chạy lại. Chưa có dữ liệu nào bị đổi.');
    setup();
    return; // chưa có mật khẩu nào: setup chưa chạy
  }
  const u = find_(ADMIN);
  if (!u) {
    Logger.log('Không thấy MSNV ' + ADMIN + ' trong NHAN_SU');
    return;
  }
  const temp = uid().slice(0, 8);
  ns.getRange(u.row, 4).setValue(hash_(temp));
  ns.getRange(u.row, 6, 1, 2).setValues([['Admin', 'Đang dùng']]);
  ns.getRange(u.row, 9).setValue(1);
  CacheService.getScriptCache().remove('fail' + ADMIN);
  Logger.log('Mật khẩu tạm của ' + ADMIN + ': ' + temp);
}

/** Cổng cho Cloudflare. Chỉ cho gọi đúng 2 hàm login và api. */
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    if (q.fn !== 'login' && q.fn !== 'api') throw new Error('Yêu cầu không hợp lệ.');
    out = { data: (q.fn === 'login' ? login : api)(...q.a) };
  } catch (x) {
    out = { error: x.message };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
