const TZ='Asia/Ho_Chi_Minh', ADMIN='2208807';
const sh=n=>SpreadsheetApp.getActive().getSheetByName(n);
const rows=n=>sh(n).getDataRange().getValues().slice(1);
const fmt=(d,f)=>Utilities.formatDate(d,TZ,f);
const uid=()=>Utilities.getUuid().replace(/-/g,'');
const QUYEN_=['dashboard','xemtatca','import','theolsx','theoviec'], SX_='Sản xuất', TU_GHI_='Tự ghi'; // SX_: công việc của dòng có LSX; TU_GHI_: giá trị cột NGUON của việc ngoài việc được giao
const LOAI_=['Hành chính','Tăng ca','Làm ca'], TT_=['Chưa bắt đầu','Đang làm','Hoàn thành','Đã xóa','Chờ hủy','Đã hủy'];
const COT_GV_=['ID','NGAY','MSNV','HO_TEN','TO','CONG_VIEC','LSX','LOAI_GIO','DK_BAT_DAU','DK_KET_THUC','GHI_CHU','NGUOI_GIAO','LUC_GIAO','BAT_DAU','KET_THUC','SO_PHUT','TRANG_THAI','NGUON','TIEN_DO','GHI_CHU_NV','LY_DO_HUY','CAP_NHAT'];
const con_=r=>!!r[0]&&r[16]!==TT_[3], conLam_=r=>con_(r)&&r[16]!==TT_[5]; // con_: dòng chưa xóa; conLam_: chưa xóa và chưa hủy
const NGHI_TRUA_=['11:30','12:30']; // trừ khỏi việc Hành chính làm qua trưa. Đổi giờ nghỉ thì sửa ở đây
const safe=s=>String(s).trim().replace(/^[=+\-@]+/,'');
const SAN_={User:['giaoviec','tongquan'],Leader:['giaoviec','tongquan','dashboard']}; // quyền có sẵn theo vai trò; cột QUYEN chỉ để cấp thêm các quyền trong QUYEN_
/* Hàm tên kết thúc bằng _ thì trình duyệt không gọi được. Hàm nội bộ mới phải đặt tên như vậy. */
function ymd_(v){
  if(v instanceof Date) return new Date(v.getTime()+7*36e5).toISOString().slice(0,10); // giờ VN, nhanh hơn formatDate
  const m=String(v).match(/(\d{1,2})[\/:-](\d{1,2})[\/:-](\d{4})/);
  return m?`${m[3]}-${('0'+m[2]).slice(-2)}-${('0'+m[1]).slice(-2)}`:'';
}
function hash_(p,salt){
  salt=salt||uid(); let h=salt+p;
  for(let i=0;i<200;i++) h=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,h+salt,Utilities.Charset.UTF_8));
  return salt+'$'+h;
}
const log=(msnv,a)=>sh('LOG').appendRow([new Date(),msnv,a]);
// MSNV dạng số bỏ số 0 đầu, để 01234567 và 1234567 là một tài khoản
const ma=m=>{const s=String(m).trim();return /^\d+$/.test(s)?String(Number(s)):s;};
// Phiên gắn với mật khẩu: đổi hoặc cấp lại mật khẩu thì phiên cũ hết hiệu lực
const phien=(msnv,pass)=>msnv+'|'+pass.slice(-16);
function laChuFile_(){
  const me=Session.getEffectiveUser().getEmail();
  return !!me&&Session.getActiveUser().getEmail()===me;
}
/** Đọc KE_HOACH hoặc GIAO_VIEC (cột B là ngày) trong khoảng ngày: xem cột ngày trước, rồi chỉ đọc đoạn dòng cần.
 * Sheet chưa đủ cột thì đọc số cột đang có. Mỗi dòng trả về có thêm r.dong là số dòng trong sheet. */
function docNgay_(ten,cot,tu,den){
  const s=sh(ten), n=s?s.getLastRow()-1:0;
  if(n<1) return [];
  const co=s.getRange(2,2,n,1).getValues().map(r=>{const d=ymd_(r[0]);return d>=tu&&d<=den;});
  const a=co.indexOf(true), b=co.lastIndexOf(true);
  return a<0?[]:s.getRange(a+2,1,b-a+1,Math.min(cot,s.getMaxColumns())).getValues()
    .map((r,i)=>{r.dong=a+i+2;return r;}).filter((r,i)=>co[a+i]);
}
/** Nhớ tạm danh mục 2 phút, dùng chung mọi người. Danh sách trống không nhớ. moi=true: bỏ bản nhớ, đọc lại sheet. */
function nho_(khoa,moi,doc){
  const c=CacheService.getScriptCache(), cu=moi?null:c.get(khoa);
  if(cu) return JSON.parse(cu);
  const v=doc();
  if(v.length) try{ c.put(khoa,JSON.stringify(v),120); }catch(e){ c.remove(khoa); } // quá 100 KB thì không nhớ
  else c.remove(khoa);
  return v;
}
const khoaDong_=(ngay,msnv,viec,lsx)=>JSON.stringify([ngay,ma(msnv),String(viec),String(lsx)]);
const gioDung_=g=>/^([01]\d|2[0-3]):[0-5]\d$/.test(g);
// Ô giờ trong sheet: chữ "07:30", hoặc kiểu giờ nếu có người sửa tay
const gioO_=v=>{const g=v instanceof Date?fmt(v,'HH:mm'):String(v||'').trim().replace(/^(\d):/,'0$1:');return gioDung_(g)?g:'';};
const phutNgay_=g=>Number(g.slice(0,2))*60+Number(g.slice(3));
/** Số phút từ bd đến kt. Kết thúc nhỏ hơn bắt đầu là làm qua đêm, tính sang hôm sau. */
const soPhut_=(bd,kt)=>(phutNgay_(kt)-phutNgay_(bd)+1440)%1440;
/** Lý do giờ không hợp lệ, hoặc chuỗi rỗng. Quá 16 giờ thường là gõ ngược hai ô. Giao diện có hàm loiGio cùng quy tắc. */
function loiGio_(bd,kt){
  if(!bd||!kt) return 'Thiếu giờ bắt đầu hoặc kết thúc';
  if(!gioDung_(bd)||!gioDung_(kt)) return 'Giờ không hợp lệ, cần dạng 07:30';
  const n=soPhut_(bd,kt);
  return !n?'Giờ kết thúc phải khác giờ bắt đầu':n>960?'Dài quá 16 giờ, kiểm tra lại hai giờ':'';
}
/**
 * So việc tự ghi với GIAO_VIEC, chỉ đọc một lần cho cả khoảng ngày. ds: {ngay,msnv,ten,to,viec,lsx,loai,bd,kt,so}.
 * moi: dòng chưa có. trung: số dòng đã tự ghi, bỏ qua và giữ nguyên trong sheet. khac: tên các dòng trùng nhưng khác giờ.
 * giao: [số dòng, tên] của việc đã được giao, phải ghi giờ ở việc đó. chong: dòng mới chồng giờ với dòng khác của cùng người, chỉ để cảnh báo.
 */
function phanLoai_(ds){
  const kq={moi:[],trung:0,khac:[],giao:[],chong:[]};
  if(!ds.length) return kq;
  const ngay=ds.map(x=>x.ngay).sort(), da=new Map(), duocGiao=new Set(), lich=new Map();
  const khoa=(d,m,viec,lsx,loai)=>khoaDong_(d,m,viec,lsx)+loai;
  const them=(ngay,msnv,k,ten,bd,kt)=>{ if(loiGio_(bd,kt)) return;
    const n=ngay+'|'+ma(msnv), a=phutNgay_(bd); if(!lich.has(n)) lich.set(n,[]); lich.get(n).push({k,ten,a,b:a+soPhut_(bd,kt)}); };
  docNgay_('GIAO_VIEC',COT_GV_.length,ngay[0],ngay[ngay.length-1]).filter(conLam_).forEach(r=>{
    const d=ymd_(r[1]), k=khoa(d,r[2],r[5],r[6],r[7]), bd=gioO_(r[13]), kt=gioO_(r[14]);
    if(r[17]===TU_GHI_) da.set(k,bd+'-'+kt); else duocGiao.add(k);
    them(d,r[2],String(r[0]),String(r[6]||r[5]),bd,kt);});
  ds.forEach(x=>{const k=khoa(x.ngay,x.msnv,x.viec,x.lsx,x.loai), cu=da.has(k)?k:khoa(x.ngay,x.msnv,x.viec,x.lsx,''); // dòng chuyển từ DATA không có loại giờ
    if(da.has(cu)){ kq.trung++; if(da.get(cu)!==x.bd+'-'+x.kt) kq.khac.push(x.lsx||x.viec); return; }
    if(duocGiao.has(k)) return void kq.giao.push([x.so||0,x.lsx||x.viec]);
    da.set(k,x.bd+'-'+x.kt); kq.moi.push(x); them(x.ngay,x.msnv,k,x.lsx||x.viec,x.bd,x.kt); });
  kq.moi.forEach(x=>{const k=khoa(x.ngay,x.msnv,x.viec,x.lsx,x.loai), a=phutNgay_(x.bd), b=a+soPhut_(x.bd,x.kt);
    const o=lich.get(x.ngay+'|'+ma(x.msnv)).find(y=>y.k!==k&&y.a<b&&a<y.b);
    if(o) kq.chong.push([x.so||0,`${x.lsx||x.viec} (${x.bd}-${x.kt}) chồng giờ với ${o.ten}`]);});
  return kq;
}
/** Thêm dòng vào cuối GIAO_VIEC bằng một lần setValues. Gọi trong khoa_. Trả số dòng sheet của dòng đầu tiên vừa thêm. */
function themGV_(s,v){
  const cuoi=s.getLastRow(), thieu=cuoi+v.length-s.getMaxRows();
  if(thieu>0) s.insertRowsAfter(s.getMaxRows(),thieu); // sheet hết dòng trống
  [[5,3],[9,2],[14,2]].forEach(([c,k])=>s.getRange(cuoi+1,c,v.length,k).setNumberFormat('@')); // giữ tổ, mã LSX, giờ dạng chữ
  s.getRange(cuoi+1,1,v.length,COT_GV_.length).setValues(v.map(r=>r.concat(Array(COT_GV_.length-r.length).fill('')))); // các cột nhân viên báo để trống
  return cuoi+1;
}
const idGV_=()=>'G'+uid().slice(0,12), ngayGV_=d=>new Date(d+'T00:00:00+07:00');
/** Ghi việc ngoài việc được giao vào GIAO_VIEC, trạng thái Hoàn thành, NGUON là Tự ghi. Dòng đã có thì bỏ qua, không đổi giờ đã lưu. */
function ghi_(u,ds){
  const s=sheetGV_();
  return khoa_(()=>{
    const {moi,trung,khac,giao,chong}=phanLoai_(ds), luc=new Date();
    if(moi.length) themGV_(s,moi.map(x=>[idGV_(),ngayGV_(x.ngay),Number(x.msnv),x.ten,x.to,x.viec,x.lsx,x.loai,'','','',Number(u.msnv),luc,x.bd,x.kt,phutCong_(x.loai,x.bd,x.kt),TT_[2],TU_GHI_]));
    return {luu:moi.length,trung,khac,giao,chong};
  });
}
const viec_=moi=>nho_('dm_viec',moi,()=>rows('CONG_VIEC').filter(r=>r[1]).map(r=>({ten:String(r[1]),tieuChi:String(r[2])})));
const keHoach_=(d,moi)=>nho_('dm_kh2_'+d,moi,()=>docNgay_('KE_HOACH',8,d,d).filter(r=>r[2]).map(r=>
  ({lsx:String(r[2]),moTa:String(r[3]),to:String(r[4]||''),loai:[0,1,2].filter(i=>String(r[5+i]||'').trim())}))); // loai: cột F, G, H có dấu x, theo thứ tự LOAI_

function doGet(){
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Hệ thống giao việc')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

/** Chạy 1 lần trong trình soạn thảo. Mật khẩu tạm của Admin xem ở Nhật ký thực thi. */
function setup(){
  if(!laChuFile_()) return;
  const ns=sh('NHAN_SU');
  if(rows('NHAN_SU').some(r=>r[3])) return;
  SpreadsheetApp.getActive().setSpreadsheetTimeZone(TZ);
  const people=new Map();
  rows('NHAN_SU').filter(r=>r[1]).forEach(r=>people.set(String(r[1]),r[2]));
  if(sh('GHC')) rows('GHC').forEach(r=>{if(/^\d{7,8}$/.test(String(r[4]))) people.set(String(r[4]),r[5]);});
  if(!people.has(ADMIN)) people.set(ADMIN,'Nguyễn Sinh Tuấn');
  const temp=uid().slice(0,8);
  const out=[...people].map(([m,t],i)=>[i+1,Number(m),t,m===ADMIN?hash_(temp):'',new Date(),
    m===ADMIN?'Admin':'User','Đang dùng',m===ADMIN?'giaoviec,tongquan,dashboard,xemtatca':'giaoviec,tongquan',m===ADMIN?1:'','']);
  ns.clearContents();
  ns.getRange(1,1,1,10).setValues([['STT','MSNV','HO_TEN','PASS','THOIGIAN_TAO','VAI_TRO','TRANG_THAI','QUYEN','DOI_MK','TO']]);
  ns.getRange(2,1,out.length,10).setValues(out);
  ns.getRange('E:E').setNumberFormat('HH:mm dd/MM/yyyy');
  Logger.log('Mật khẩu tạm của '+ADMIN+': '+temp);
}

/**
 * Nâng cấp Sheet. Chủ file chạy một lần trong trình soạn thảo, chạy lại không sao.
 * Thêm cột J (TO) của NHAN_SU, sheet GIAO_VIEC hoặc cột còn thiếu của nó, hàng tiêu đề của LOG,
 * Leader và Quản lý trong danh sách thả xuống của VAI_TRO nếu có; cố định hàng tiêu đề và các cột đầu.
 * Chép các dòng của sheet DATA (cách ghi cũ) sang GIAO_VIEC, không sửa DATA. Dòng đã chép thì bỏ qua.
 * Kiểm tra hết rồi mới sửa: nếu có cột vướng dữ liệu khác thì dừng, chưa đổi gì.
 */
function nangCap(){
  if(!laChuFile_()) return;
  const ns=sh('NHAN_SU'), dt=sh('DATA');
  if(ns.getRange('I1').getValue()!=='DOI_MK') throw new Error('Ô I1 của NHAN_SU phải là DOI_MK. Chưa có gì bị đổi.');
  // Trả true nếu cần thêm tiêu đề; báo lỗi nếu cột đang có dữ liệu khác
  const can=(s,cot,ten,cho)=>{
    const co=Math.min(ten.length,s.getMaxColumns()-cot+1);
    if(co<1) return ten.length>0;
    const v=s.getRange(1,cot,s.getMaxRows(),co).getValues();
    if(v[0].join()===ten.join()) return false;
    if(v.some(r=>r.some(x=>x!==''))) throw new Error(cho+' đang có dữ liệu khác. Chuyển sang cột khác rồi chạy lại. Chưa có gì bị đổi.');
    return true;
  };
  const canTo=can(ns,10,['TO'],'Cột J của NHAN_SU');
  let gv=sh('GIAO_VIEC');
  // Các cột đã có đúng thứ tự thì giữ, chỉ thêm phần còn thiếu ở cuối
  const dauGV=gv?gv.getRange(1,1,1,Math.min(COT_GV_.length,gv.getMaxColumns())).getValues()[0]:[];
  let coGV=0; while(coGV<COT_GV_.length&&dauGV[coGV]===COT_GV_[coGV]) coGV++;
  const canGV=!gv||(coGV<COT_GV_.length&&can(gv,coGV+1,COT_GV_.slice(coGV),`Sheet GIAO_VIEC, từ cột ${coGV+1}`));
  if(canTo){
    if(ns.getMaxColumns()<10) ns.insertColumnsAfter(ns.getMaxColumns(),10-ns.getMaxColumns());
    ns.getRange(1,10,ns.getMaxRows(),1).setNumberFormat('@'); // tổ "1/2" không thành ngày
    ns.getRange(1,10,1,1).setValues([['TO']]);
  }
  const o=ns.getRange('F2').getDataValidation();
  if(o&&o.getCriteriaType()===SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST){
    const [ds,hien]=o.getCriteriaValues();
    const thieu=['Leader','Quản lý'].filter(v=>!ds.includes(v));
    if(thieu.length) ns.getRange(2,6,ns.getMaxRows()-1,1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(ds.concat(thieu),hien).setAllowInvalid(o.getAllowInvalid()).build());
  }
  if(canGV){
    if(!gv) gv=SpreadsheetApp.getActive().insertSheet('GIAO_VIEC');
    const du=COT_GV_.length-gv.getMaxColumns(), n=()=>gv.getMaxRows();
    if(du>0) gv.insertColumnsAfter(gv.getMaxColumns(),du);
    gv.getRange(1,1,1,COT_GV_.length).setValues([COT_GV_]).setFontWeight('bold');
    gv.getRange(2,2,n()-1,1).setNumberFormat('dd/MM/yyyy'); gv.getRange(2,13,n()-1,1).setNumberFormat('HH:mm dd/MM/yyyy');
    [[5,3],[9,2],[14,2],[20,2]].forEach(([c,k])=>gv.getRange(2,c,n()-1,k).setNumberFormat('@')); // tổ, tên việc, mã LSX, giờ, ghi chú giữ dạng chữ
    gv.getRange(2,19,n()-1,1).setNumberFormat('0'); gv.getRange(2,22,n()-1,1).setNumberFormat('HH:mm dd/MM/yyyy');
    // Theo LSX, Theo công việc nay là quyền riêng: Leader đang dùng được thì giữ. Chỉ làm một lần, cùng lúc thêm cột NGUON.
    if(coGV<=COT_GV_.indexOf('NGUON')) rows('NHAN_SU').forEach((r,i)=>{const x=taiKhoan(r,i+2), moi=['theolsx','theoviec'].filter(q=>!x.cap.includes(q));
      if(x.leader&&x.cap.includes('giaoviec')&&moi.length) ns.getRange(x.row,8).setValue(x.cap.concat(moi).join(','));});
  }
  const chep=dt?chepDATA_(dt,gv):null;
  const lg=sh('LOG'), dau=lg.getRange('A1').getValue(); // dòng 1 đang là dữ liệu thì chèn hàng tiêu đề lên trên
  if(dau===''||dau instanceof Date){
    if(dau) lg.insertRowBefore(1);
    lg.getRange(1,1,1,3).setValues([['THOI_GIAN','MSNV','HANH_DONG']]).setFontWeight('bold');
  }
  [['NHAN_SU',3],['KE_HOACH',3],['CONG_VIEC',0],['LOG',0],['GIAO_VIEC',4]].forEach(([t,c])=>{const s=sh(t); s.setFrozenRows(1); if(c) s.setFrozenColumns(c);});
  Logger.log(`Đã nâng cấp. NHAN_SU: ${canTo?'thêm cột TO':'đã có cột TO'}. GIAO_VIEC: ${!canGV?'đã đủ cột':coGV?'thêm cột '+COT_GV_.slice(coGV).join(', '):'vừa tạo'}. `
    +(!chep?'Không có sheet DATA.':`DATA có ${chep.tong} dòng: chép ${chep.moi} dòng sang GIAO_VIEC, ${chep.da} dòng đã có, ${chep.hong} dòng thiếu ngày hoặc MSNV nên không chép. ${chep.hong?'Sửa các dòng thiếu rồi chạy lại trước khi xóa DATA.':'Có thể xóa sheet DATA.'}`));
}
/** Chép sheet DATA cũ sang GIAO_VIEC thành việc Tự ghi. Loại giờ để trống vì DATA không có; tiêu chí giữ ở ghi chú. */
function chepDATA_(dt,gv){
  const nguon=dt.getDataRange().getValues().slice(1).filter(r=>r.some(x=>x!=='')), tot=nguon.filter(r=>ymd_(r[1])&&Number(r[2])&&r[4]!=='');
  const to=new Map(rows('NHAN_SU').filter(r=>r[1]).map(r=>[ma(r[1]),String(r[9]||'').trim()]));
  return khoa_(()=>{
    const n=gv.getLastRow()-1, da=new Set(n<1?[]:gv.getRange(2,1,n,COT_GV_.length).getValues().filter(r=>r[17]===TU_GHI_).map(r=>khoaDong_(ymd_(r[1]),r[2],r[5],r[6])));
    const moi=tot.filter(r=>!da.has(khoaDong_(ymd_(r[1]),r[2],r[4],r[5])));
    if(moi.length) themGV_(gv,moi.map(r=>{const bd=gioO_(r[7]), kt=gioO_(r[8]), du=!loiGio_(bd,kt);
      return [idGV_(),ngayGV_(ymd_(r[1])),Number(r[2]),r[3],to.get(ma(r[2]))||'',r[4],r[5],'','','',r[6]?'Tiêu chí: '+safe(r[6]):'','',r[1] instanceof Date?r[1]:'',du?bd:'',du?kt:'',du?soPhut_(bd,kt):'',TT_[2],TU_GHI_];}));
    return {tong:nguon.length,moi:moi.length,da:tot.length-moi.length,hong:nguon.length-tot.length};
  });
}

const to_=s=>String(s||'').normalize('NFC').replace(/\s+/g,'').toUpperCase(); // so tên tổ không tính khoảng trắng và hoa thường: "H.VŨ" và "H. Vũ" là một. Giao diện có hàm chuanTo cùng quy tắc
// Chưa có mật khẩu: đăng nhập lần đầu bằng MSNV và phải đổi ngay. Ô PASS không phải mã băm (ví dụ số 1) tính là chưa có mật khẩu.
// full: toàn quyền, gồm Admin và Quản lý. cap: quyền ghi ở cột QUYEN. quyen: cap cộng quyền có sẵn theo vai trò
const taiKhoan=(r,row)=>{const pass=String(r[3]).includes('$')?String(r[3]):'', admin=r[5]==='Admin', ql=r[5]==='Quản lý', cap=String(r[7]).split(/[\s,;]+/).filter(String);
  return {row,msnv:ma(r[1]),ten:r[2],pass,admin,ql,full:admin||ql,leader:r[5]==='Leader',active:r[6]!=='Khóa',
    cap,quyen:[...new Set([...(SAN_[r[5]]||SAN_.User),...cap])],doiMK:!!r[8]||!pass,to:String(r[9]||'').trim()};};
const vaiTro_=u=>u.admin?'Admin':u.ql?'Quản lý':u.leader?'Leader':'User';
const coGiao_=u=>u.full||(u.leader&&!!u.to);
const coImport_=u=>u.full||(u.leader&&u.quyen.includes('import')&&!!u.to);
const cungTo_=(u,x)=>!!u.to&&to_(u.to)===to_(x.to);
const need_=(u,q)=>{if(!u.full&&!u.quyen.includes(q)) throw new Error('Bạn chưa được cấp quyền này.');};
/** Báo cáo: Admin, Quản lý và người có xemtatca xem mọi người, còn lại xem cả tổ mình; chưa có tổ thì chỉ xem mình. */
function baoCao_(u,ns,p){
  if(!['tongquan','dashboard'].includes(p.view)) throw new Error('Yêu cầu không hợp lệ.');
  need_(u,p.view);
  const all=u.full||u.quyen.includes('xemtatca');
  const nhom=ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>all||x.msnv===u.msnv||cungTo_(u,x));
  const xem=new Set(nhom.map(x=>x.msnv));
  const giao=docNgay_('GIAO_VIEC',COT_GV_.length,p.tu,p.den).filter(r=>con_(r)&&(all||xem.has(ma(r[2])))).map(gon_);
  return {list:[],giao,nv:nhom.map(x=>({msnv:x.msnv,ten:x.ten,to:x.to,active:x.active})),tong:nhom.filter(x=>x.active).length};
}

/* ---- GIAO_VIEC: mỗi việc một dòng, gồm cả phần giao và kết quả. Việc tự ghi không có giờ dự kiến. ---- */
/** Dòng GIAO_VIEC gửi về trình duyệt. tg: việc tự ghi. dong: số dòng trong sheet, gửi lại khi sửa để khỏi dò cả cột ID. */
const gon_=r=>({tg:r[17]===TU_GHI_,id:String(r[0]),dong:r.dong,d:ymd_(r[1]),msnv:ma(r[2]),ten:String(r[3]),to:String(r[4]),viec:String(r[5]),lsx:String(r[6]),loai:LOAI_.includes(r[7])?LOAI_.indexOf(r[7]):r[17]===TU_GHI_?3:0, // 3: chưa phân loại
  
  dbd:gioO_(r[8]),dkt:gioO_(r[9]),ghiChu:String(r[10]),bd:gioO_(r[13]),kt:gioO_(r[14]),tt:Math.max(0,TT_.indexOf(r[16])),
  td:r[16]===TT_[2]?100:Math.min(100,Math.max(0,Number(r[18])||0)),gn:String(r[19]??''),lh:String(r[20]??'')}); // tiến độ, ghi chú nhân viên, lý do hủy
const quaDem_=(bd,kt)=>phutNgay_(kt)<phutNgay_(bd);
/** Số phút tính công: việc Hành chính trừ phần trùng giờ nghỉ trưa. */
function phutCong_(loai,bd,kt){
  const a=phutNgay_(bd), b=a+soPhut_(bd,kt), [x,y]=NGHI_TRUA_.map(phutNgay_);
  return b-a-(loai===LOAI_[0]?Math.max(0,Math.min(b,y)-Math.max(a,x)):0);
}
const congNgay_=(d,n)=>new Date(new Date(d+'T00:00:00Z').getTime()+n*864e5).toISOString().slice(0,10), homQua_=d=>congNgay_(d,-1);
const sheetGV_=()=>{const s=sh('GIAO_VIEC'), n=COT_GV_.length;
  if(!s||s.getMaxColumns()<n||s.getRange(1,n).getValue()!==COT_GV_[n-1]) throw new Error('Sheet GIAO_VIEC chưa có hoặc thiếu cột. Chủ file chạy hàm nangCap trong Apps Script trước.'); return s;};
function khoa_(viec){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000)) throw new Error('Nhiều người đang lưu cùng lúc. Chờ vài giây rồi lưu lại.');
  try{ const v=viec(); SpreadsheetApp.flush(); return v; } finally { lock.releaseLock(); }
}
/** Tìm dòng theo ID. Thử số dòng trình duyệt gửi trước, sai mới dò cả cột. Trả mảng giá trị có thêm r.dong. */
function timGiao_(s,id,dong){
  id=String(id||'');
  const n=s.getLastRow(), doc=k=>{const r=s.getRange(k,1,1,COT_GV_.length).getValues()[0]; r.dong=k; return r;};
  if(id&&Number.isInteger(dong)&&dong>1&&dong<=n){ const r=doc(dong); if(String(r[0])===id) return r; }
  const i=id&&n>1?s.getRange(2,1,n-1,1).getValues().findIndex(r=>String(r[0])===id):-1;
  if(i<0) throw new Error('Việc này không còn trong sheet. Bấm Làm mới.');
  return doc(i+2);
}
/** Việc của người đăng nhập trong ngày, kèm việc hôm trước còn dở hoặc làm qua đêm. to: việc trong ngày của người cùng tổ, chỉ để xem. */
function cuaToi_(u,ns,ngay){
  need_(u,'giaoviec');
  const ds=docNgay_('GIAO_VIEC',COT_GV_.length,homQua_(ngay),ngay).filter(con_);
  const nv=ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>x.active&&cungTo_(u,x)), co=new Set(nv.map(x=>x.msnv));
  return {list:ds.filter(r=>ma(r[2])===u.msnv).map(gon_)
      .filter(x=>x.d===ngay||x.tt===1||(x.tt===0&&x.dbd&&x.dkt&&quaDem_(x.dbd,x.dkt))),
    to:{nv:nv.map(x=>({msnv:x.msnv,ten:x.ten})),list:ds.filter(r=>co.has(ma(r[2]))).map(gon_).filter(x=>x.d===ngay)}};
}
/** Ngày khác có yêu cầu hủy đang chờ duyệt: [[ngày, số việc]], để Leader không bỏ sót. co: các MSNV được xem. */
function choHuy_(s,co,ngay){
  const n=s.getLastRow()-1, tt=n<1?[]:s.getRange(2,17,n,1).getValues().map(r=>r[0]===TT_[4]), a=tt.indexOf(true), dem=new Map();
  if(a<0) return [];
  s.getRange(a+2,2,tt.lastIndexOf(true)-a+1,2).getValues().forEach((r,i)=>{const d=ymd_(r[0]); if(tt[a+i]&&d!==ngay&&co.has(ma(r[1]))) dem.set(d,(dem.get(d)||0)+1);});
  return [...dem].sort((x,y)=>x[0]<y[0]?-1:1);
}
/** Màn hình Giao việc của một ngày: việc đã giao, danh mục và người được giao, trong một lượt gọi. */
function dsGiao_(u,ns,p){
  if(!coGiao_(u)) throw new Error('Bạn chưa được giao việc: cần vai trò Leader có tổ, hoặc Quản lý.');
  const s=sheetGV_(), nv=ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>u.full||cungTo_(u,x)), co=new Set(nv.map(x=>x.msnv));
  return {list:docNgay_('GIAO_VIEC',COT_GV_.length,p.ngay,p.ngay).filter(r=>con_(r)&&co.has(ma(r[2]))).map(gon_),choHuy:choHuy_(s,co,p.ngay),
    nv:nv.filter(x=>x.active).map(x=>({msnv:x.msnv,ten:x.ten,to:x.to})),viec:viec_(p.moi),lsx:keHoach_(p.ngay,p.moi)};
}
/**
 * Kiểm tra các dòng giao. dong: [[số dòng, ngày, MSNV, LSX, công việc, loại giờ, giờ bắt đầu, giờ kết thúc, ghi chú]].
 * Trả {ds, loi}. Dùng chung cho giao tay, import và sửa. giu: LSX hoặc việc đang có của dòng đang sửa, được giữ dù đã rời danh mục.
 */
function kiemGiao_(u,ns,dong,giu){
  const hoa=s=>String(s??'').normalize('NFC').trim().toUpperCase(), xa=congNgay_(fmt(new Date(),'yyyy-MM-dd'),60);
  const nv=new Map(ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);return [x.msnv,x];}));
  const viec=viec_(), dm=new Map(viec.map(x=>[hoa(x.ten),x.ten])), kh=new Map(), loai=new Map(LOAI_.map(x=>[hoa(x),x]));
  const ngay=dong.filter(r=>r[3]&&ngayDung_(r[1])&&r[1]<=xa).map(r=>r[1]).sort();
  if(ngay.length) docNgay_('KE_HOACH',3,ngay[0],ngay[ngay.length-1]).filter(r=>r[2]).forEach(r=>kh.set(ymd_(r[1])+'|'+hoa(r[2]),String(r[2])));
  if(giu){ if(giu.lsx) kh.set(giu.d+'|'+hoa(giu.lsx),giu.lsx); else dm.set(hoa(giu.viec),giu.viec); }
  const ds=[], loi=[];
  dong.forEach(([so,d,m,lsx,cv,lg,bd,kt,ghiChu])=>{
    const x=nv.get(ma(m)), L=loai.get(hoa(lg)), v=lsx?kh.get(d+'|'+hoa(lsx)):dm.get(hoa(cv));
    const sai=!ngayDung_(d)?'Ngày không hợp lệ':d>xa?'Ngày cách hôm nay quá 60 ngày':!x?'Không có MSNV '+m:!u.full&&!cungTo_(u,x)?`MSNV ${m} không thuộc tổ của bạn`
      :!x.active?`Tài khoản ${m} đã khóa`:lsx&&cv?'Chỉ điền LSX hoặc CONG_VIEC, không điền cả hai':!v?(lsx?`LSX ${lsx} không có trong kế hoạch ngày này`:`Không có công việc "${cv||''}"`)
      :!L?`Loại giờ phải là ${LOAI_.join(', ')}`:giu&&giu.tg?'':loiGio_(bd,kt); // việc tự ghi không có giờ dự kiến
    if(sai) loi.push([so,sai]);
    else ds.push({so,d,x,viec:lsx?SX_:v,lsx:lsx?v:'',loai:L,bd,kt,ghiChu:safe(ghiChu??'').slice(0,200)});
  });
  return {ds,loi};
}
const khoaGiao_=(d,m,viec,lsx,loai,bd)=>JSON.stringify([d,ma(m),String(viec),String(lsx),loai,bd]);
/** Giao nhiều việc một lần. p.thu: chỉ kiểm tra. Trùng người, ngày, việc, loại giờ và giờ bắt đầu dự kiến thì bỏ qua. */
function giao_(u,ns,p){
  if(!coGiao_(u)) throw new Error('Bạn chưa được giao việc: cần vai trò Leader có tổ, hoặc Quản lý.');
  if(p.tep&&!coImport_(u)) throw new Error('Bạn chưa được cấp quyền import, hoặc chưa được gán tổ.');
  if(!Array.isArray(p.dong)||!p.dong.length) throw new Error('Chưa có việc nào để giao.');
  if(p.dong.length>2000) throw new Error('Mỗi lần giao tối đa 2.000 dòng. Hãy chia nhỏ.');
  const s=sheetGV_(), {ds,loi}=kiemGiao_(u,ns,p.dong), ngay=ds.map(x=>x.d).sort();
  const loc=()=>{ // so với việc đã giao và trong chính danh sách này
    const da=new Set(!ds.length?[]:docNgay_('GIAO_VIEC',COT_GV_.length,ngay[0],ngay[ngay.length-1]).filter(conLam_).map(r=>khoaGiao_(ymd_(r[1]),r[2],r[5],r[6],r[7],gioO_(r[8]))));
    return ds.filter(x=>{const k=khoaGiao_(x.d,x.x.msnv,x.viec,x.lsx,x.loai,x.bd); return !da.has(k)&&!!da.add(k);});
  };
  if(p.thu){ const moi=loc(); return {moi:moi.length,trung:ds.length-moi.length,loi}; }
  const kq=khoa_(()=>{
    const moi=loc(), luc=new Date();
    if(!moi.length) return [];
    const v=moi.map(x=>[idGV_(),ngayGV_(x.d),Number(x.x.msnv),x.x.ten,x.x.to,x.viec,x.lsx,x.loai,x.bd,x.kt,x.ghiChu,Number(u.msnv),luc,'','','',TT_[0],'Giao']), dau=themGV_(s,v);
    return v.map((r,i)=>{r.dong=dau+i; return gon_(r);});
  });
  log(u.msnv,`${p.tep?'Import giao việc':'Giao việc'}: thêm ${kq.length}, trùng ${ds.length-kq.length}, lỗi ${loi.length}, cho ${new Set(ds.map(x=>x.x.msnv)).size} người`);
  return {luu:kq.length,trung:ds.length-kq.length,loi,list:kq};
}
/** Người đăng nhập có được đổi việc này không: đúng tổ, và việc giao đã xong thì chỉ Quản lý, Admin. Việc tự ghi thì Leader sửa được. */
function suaDuoc_(u,ns,r){
  const x=find_(r[2],ns);
  if(!coGiao_(u)||(!u.full&&!(x&&cungTo_(u,x)))) throw new Error('Việc này không thuộc tổ của bạn.');
  if(r[16]===TT_[3]) throw new Error('Việc này đã bị xóa. Bấm Làm mới.');
  if(!u.full&&r[16]===TT_[2]&&r[17]!==TU_GHI_) throw new Error('Việc đã hoàn thành. Chỉ Quản lý hoặc Admin sửa, xóa được.');
}
/** Điền kết quả vào dòng r và trả chuỗi lỗi, hoặc rỗng. Trống cả hai giờ là chưa bắt đầu, chỉ có giờ bắt đầu là đang làm. */
function dienGio_(r,bd,kt){
  if(r[17]===TU_GHI_&&!(bd&&kt)) return 'Việc tự ghi cần đủ giờ bắt đầu và kết thúc';
  if(kt&&!bd) return 'Nhập giờ bắt đầu trước';
  if(bd&&!gioDung_(bd)) return 'Giờ không hợp lệ, cần dạng 07:30';
  if(kt){ const l=loiGio_(bd,kt); if(l) return l; }
  // Giờ chưa tới thì chưa nhận. Cho lệch 5 phút vì đồng hồ máy người dùng có thể nhanh hơn.
  const d=ymd_(r[1]), luc=new Date(Date.now()+3e5), nay=fmt(luc,'yyyy-MM-dd')+' '+fmt(luc,'HH:mm');
  if(bd&&`${d} ${bd}`>nay) return 'Giờ bắt đầu chưa tới';
  if(kt&&`${quaDem_(bd,kt)?congNgay_(d,1):d} ${kt}`>nay) return 'Giờ kết thúc chưa tới';
  r[13]=bd; r[14]=kt; r[15]=kt?phutCong_(r[7],bd,kt):''; r[16]=TT_[kt?2:bd?1:0];
  r[18]=r[17]===TU_GHI_?'':kt?100:bd?r[18]:''; r[21]=new Date(); // xong là 100%, chưa bắt đầu thì chưa có tiến độ
  return '';
}
const ghiGiao_=(s,r)=>{ s.getRange(r.dong,14,1,2).setNumberFormat('@'); s.getRange(r.dong,1,1,COT_GV_.length).setValues([r.slice(0,COT_GV_.length)]); return gon_(r); };
/** Leader sửa một việc. p.moi: như một dòng của giao_; p.bd, p.kt: kết quả. */
function suaGiao_(u,ns,p){
  const s=sheetGV_();
  const [r,truoc]=khoa_(()=>{
    const r=timGiao_(s,p.id,p.dong); suaDuoc_(u,ns,r);
    if(r[16]===TT_[4]) throw new Error('Việc đang chờ hủy. Duyệt hoặc không duyệt trước khi sửa.');
    if(r[16]===TT_[5]) throw new Error('Việc đã hủy nên không sửa được. Hãy giao việc mới.');
    const cu=gon_(r), {ds:[x],loi}=kiemGiao_(u,ns,[p.moi],cu);
    if(loi.length) throw new Error(loi[0][1]+'.');
    if(cu.tt&&(x.d!==cu.d||x.x.msnv!==cu.msnv||x.viec!==cu.viec||x.lsx!==cu.lsx)) throw new Error('Việc đã bắt đầu nên không đổi được ngày, người hoặc nội dung. Xóa rồi giao việc mới.');
    if(x.d!==cu.d) r[1]=ngayGV_(x.d);
    if(x.x.msnv!==cu.msnv){ r[2]=Number(x.x.msnv); r[3]=x.x.ten; r[4]=x.x.to; }
    r[5]=x.viec; r[6]=x.lsx; r[7]=x.loai; r[8]=x.bd; r[9]=x.kt; r[10]=x.ghiChu;
    const l=dienGio_(r,p.bd||'',p.kt||''); if(l) throw new Error(l+'.');
    s.getRange(r.dong,5,1,3).setNumberFormat('@'); s.getRange(r.dong,9,1,2).setNumberFormat('@');
    return [ghiGiao_(s,r),cu];
  });
  const ta=x=>`${x.msnv} ${x.lsx||x.viec} ${LOAI_[x.loai]||'chưa phân loại'} ${x.tg?TU_GHI_:x.dbd+'-'+x.dkt}, làm ${x.bd||'?'}-${x.kt||'?'}`;
  log(u.msnv,`Sửa việc ${r.id} | trước: ${ta(truoc)} | sau: ${ta(r)}`);
  return r;
}
/** Xóa một hoặc nhiều việc: chỉ đổi trạng thái thành Đã xóa, giữ dòng trong sheet. */
function xoaGiao_(u,ns,p){
  const s=sheetGV_(), can=new Set((p.ids||[]).map(String));
  if(!can.size||can.size>2000) throw new Error('Chọn từ 1 đến 2.000 việc để xóa.');
  const xong=khoa_(()=>{
    const n=s.getLastRow()-1, id=n>0?s.getRange(2,1,n,1).getValues().map(r=>can.has(String(r[0]))):[], a=id.indexOf(true), b=id.lastIndexOf(true);
    if(a<0) throw new Error('Các việc này không còn trong sheet. Bấm Làm mới.');
    const v=s.getRange(a+2,1,b-a+1,COT_GV_.length).getValues(), chon=v.filter((r,i)=>id[a+i]&&r[16]!==TT_[3]);
    chon.forEach(r=>suaDuoc_(u,ns,r));
    s.getRange(a+2,17,v.length,1).setValues(v.map((r,i)=>[id[a+i]?TT_[3]:r[16]]));
    return chon.map(r=>`${r[0]} (${r[2]} ${r[6]||r[5]})`);
  });
  log(u.msnv,`Xóa ${xong.length} việc đã giao: ${xong.slice(0,20).join(', ')}${xong.length>20?' và các việc khác':''}`);
  return {xoa:xong.length};
}
/** Đọc nhiều dòng theo ID bằng hai lượt đọc. viec: [{id,dong}]. Trả Map id -> dòng có r.dong; ID không còn trong sheet thì không có trong Map. */
function timNhieu_(s,viec){
  const kq=new Map(), can=new Set(viec.map(x=>String(x.id||''))); can.delete('');
  if(!can.size||can.size>500) throw new Error('Chọn từ 1 đến 500 việc mỗi lần.');
  if(viec.length===1){ try{ const r=timGiao_(s,viec[0].id,viec[0].dong); kq.set(String(r[0]),r); }catch(e){ /* không còn: báo theo từng việc */ } return kq; }
  const n=s.getLastRow()-1, id=n<1?[]:s.getRange(2,1,n,1).getValues().map(r=>can.has(String(r[0]))), a=id.indexOf(true);
  if(a>=0) s.getRange(a+2,1,id.lastIndexOf(true)-a+1,COT_GV_.length).getValues().forEach((r,i)=>{if(id[a+i]){ r.dong=a+i+2; kq.set(String(r[0]),r); }});
  return kq;
}
/** Ghi phần kết quả (từ cột BAT_DAU đến hết) của các dòng đã đổi. Dòng liền nhau ghi chung; không đụng dòng của việc khác. */
function ghiKQ_(s,ds){
  const gio=v=>gioO_(v)||(v instanceof Date?'':v); // ô giờ có người sửa tay thành kiểu giờ thì đổi lại dạng chữ
  ds.sort((a,b)=>a.dong-b.dong);
  for(let i=0;i<ds.length;){
    let j=i+1; while(j<ds.length&&ds[j].dong===ds[j-1].dong+1) j++;
    [[14,2],[20,2]].forEach(([c,k])=>s.getRange(ds[i].dong,c,j-i,k).setNumberFormat('@'));
    s.getRange(ds[i].dong,14,j-i,COT_GV_.length-13).setValues(ds.slice(i,j).map(r=>[gio(r[13]),gio(r[14]),...r.slice(15,COT_GV_.length)]));
    i=j;
  }
}
/** Chạy doi(r) cho từng việc, ghi các dòng đổi được trong một lần khóa. doi trả lý do nếu không làm được, null nếu không có gì đổi. */
function doiNhieu_(s,viec,doi){
  if(!Array.isArray(viec)) throw new Error('Yêu cầu không hợp lệ.');
  return khoa_(()=>{
    const co=timNhieu_(s,viec), xong=[], ghi=[], loi=[];
    new Set(viec.map(x=>String(x.id))).forEach(id=>{
      const r=co.get(id), l=r?doi(r):'Việc này không còn trong sheet. Bấm Làm mới.';
      if(l) return void loi.push([id,l]);
      xong.push(r); if(l!==null){ r[21]=new Date(); ghi.push(r); }
    });
    ghiKQ_(s,ghi);
    return {list:xong.map(gon_),loi};
  });
}
/**
 * Nhân viên cập nhật việc của mình, một hoặc nhiều việc. p.viec: [{id,dong}]. p.lam:
 * 'bd', 'kt' lấy giờ máy chủ; 'gio' dùng p.bd, p.kt nhập tay; 'td' tiến độ p.td; 'gc' ghi chú p.gc; 'huy' báo hủy với p.lyDo; 'rut' rút yêu cầu hủy.
 * p.giup: Leader, Quản lý bấm 'bd' hoặc 'kt' giúp người trong tổ, cùng quy tắc ngày và giờ; có ghi LOG.
 * Trả {list: các việc làm được, loi: [[id, lý do]]}.
 */
function capNhat_(u,ns,p){
  need_(u,'giaoviec');
  const giup=p.giup===true, nv=new Map(!giup?[]:ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);return [x.msnv,x];}));
  if(giup&&!coGiao_(u)) throw new Error('Bạn chưa được bấm giờ giúp: cần vai trò Leader có tổ, hoặc Quản lý.');
  if(giup&&!['bd','kt'].includes(p.lam)) throw new Error('Yêu cầu không hợp lệ.');
  const s=sheetGV_(), luc=new Date(), nay=fmt(luc,'yyyy-MM-dd'), g=fmt(luc,'HH:mm');
  const chu=v=>safe(v??'').slice(0,200), lyDo=chu(p.lyDo), td=Number(p.td);
  if(!['bd','kt','gio','td','gc','huy','rut'].includes(p.lam)) throw new Error('Yêu cầu không hợp lệ.');
  if(p.lam==='huy'&&!lyDo) throw new Error('Nhập lý do hủy.');
  if(p.lam==='td'&&!(Number.isInteger(td)&&td>=0&&td<=100)) throw new Error('Tiến độ từ 0 đến 100%.');
  const kq=doiNhieu_(s,p.viec,r=>{
    const x=gon_(r), tg=x.tg;
    if(x.tt===3||(!giup&&x.msnv!==u.msnv)) return 'Việc này không còn giao cho bạn. Bấm Làm mới.';
    if(giup&&!u.full&&!(nv.has(x.msnv)&&cungTo_(u,nv.get(x.msnv)))) return 'Việc này không thuộc tổ của bạn.';
    if(x.tt===5) return 'Việc đã hủy.';
    if(p.lam==='gc'){ const c=chu(p.gc); if(c===x.gn) return null; r[19]=c; return ''; }
    if(p.lam==='rut'){ if(x.tt!==4) return 'Việc này không chờ hủy.'; r[16]=TT_[x.bd?1:0]; r[20]=''; return ''; }
    if(p.lam==='huy'){
      if(tg) return 'Việc tự ghi thì nhờ Leader xóa.';
      if(x.tt===2) return 'Việc đã hoàn thành, không báo hủy được.';
      if(x.tt===4&&x.lh===lyDo) return null;
      r[16]=TT_[4]; r[20]=lyDo; return '';
    }
    if(x.tt===4) return 'Việc đang chờ hủy. '+(giup?'Duyệt hoặc không duyệt trước.':'Rút lại yêu cầu hủy trước.');
    if(x.d>nay) return 'Việc của ngày sau, chưa bắt đầu được.';
    // Hôm trước: chỉ nhận việc dự kiến qua đêm, hoặc trước 6 giờ sáng
    if(x.d<homQua_(nay)||(x.d<nay&&!quaDem_(x.dbd,x.dkt)&&g>='06:00')) return 'Đã qua ngày làm việc. '+(giup?'Bấm Sửa để nhập giờ.':'Nhờ Leader nhập giờ giúp.');
    if(p.lam==='td'){
      if(tg||x.tt===2) return td===100?null:'Việc đã hoàn thành, tiến độ là 100%.';
      if(!x.bd) return td?'Bấm bắt đầu trước khi báo tiến độ.':null;
      if(td===x.td) return null;
      r[18]=td; return '';
    }
    let {bd,kt}=x;
    if(p.lam==='bd'){ if(bd) return null; bd=g; }              // bấm hai lần: giữ lần đầu
    else if(p.lam==='kt'){
      if(kt) return null;
      if(!bd) return 'Bấm bắt đầu trước.';
      if(bd===g) return 'Vừa bắt đầu chưa đủ một phút.';
      kt=g;
    } else { bd=String(p.bd||''); kt=String(p.kt||''); }
    const l=dienGio_(r,bd,kt); return l?l+'.':'';
  });
  if(giup&&kq.list.length) log(u.msnv,`Bấm ${p.lam==='bd'?'bắt đầu':'kết thúc'} giúp ${kq.list.length} việc lúc ${g}: ${tenViec_(kq.list)}`);
  if(kq.list.length&&(p.lam==='huy'||p.lam==='rut')) log(u.msnv,`${p.lam==='huy'?'Báo hủy':'Rút yêu cầu hủy'} ${kq.list.length} việc: ${tenViec_(kq.list)}${lyDo?` | lý do: ${lyDo}`:''}`);
  return kq;
}
const tenViec_=ds=>ds.slice(0,20).map(x=>`${x.id} (${x.msnv} ${x.lsx||x.viec})`).join(', ')+(ds.length>20?' và các việc khác':'');
/** Trang mở từ bản cũ: ghi giờ một việc. */
function gio_(u,ns,p){
  const {list,loi}=capNhat_(u,ns,{lam:p.nut||'gio',viec:[p],bd:p.bd,kt:p.kt});
  if(loi.length) throw new Error(loi[0][1]);
  return list[0];
}
/** Leader trả lời yêu cầu hủy, một hoặc nhiều việc. p.duyet: true là hủy, false là giữ việc, kèm p.lyDo để nhân viên biết. */
function duyetHuy_(u,ns,p){
  if(!coGiao_(u)) throw new Error('Bạn chưa được duyệt hủy: cần vai trò Leader có tổ, hoặc Quản lý.');
  const s=sheetGV_(), nv=new Map(ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);return [x.msnv,x];})), lyDo=safe(p.lyDo??'').slice(0,200);
  const kq=doiNhieu_(s,p.viec,r=>{
    const x=nv.get(ma(r[2]));
    if(!u.full&&!(x&&cungTo_(u,x))) return 'Việc này không thuộc tổ của bạn.';
    if(r[16]!==TT_[4]) return 'Việc này không còn chờ hủy. Bấm Làm mới.';
    if(p.duyet===true) r[16]=TT_[5];
    else { r[16]=TT_[gioO_(r[13])?1:0]; r[20]='Không duyệt hủy'+(lyDo?': '+lyDo:''); }
    return '';
  });
  if(kq.list.length) log(u.msnv,`${p.duyet===true?'Duyệt hủy':'Không duyệt hủy'} ${kq.list.length} việc: ${tenViec_(kq.list)}${lyDo?` | lý do: ${lyDo}`:''}`);
  return kq;
}
/** Theo LSX, Theo công việc: ghi việc ngoài việc được giao. Mỗi mục một quyền, kieu là 'lsx' hoặc 'viec'; bỏ trống thì có một trong hai là được. */
const nhapKQ_=(u,kieu)=>{if(!u.full&&!(kieu?['theo'+kieu]:['theolsx','theoviec']).some(q=>u.quyen.includes(q))) throw new Error('Bạn chưa được cấp quyền ghi việc ngoài việc được giao.');};
const form_=(u,p)=>{nhapKQ_(u);return {viec:viec_(p.moi),lsx:keHoach_(p.ngay,p.moi)};};
/** Dữ liệu màn hình đầu tiên, trả kèm lúc đăng nhập để bớt một lượt gọi. Lỗi thì bỏ qua, trang tự gọi lại. */
function manDau_(u,ns){
  try{
    const ngay=fmt(new Date(),'yyyy-MM-dd'), view=['dashboard','tongquan'].find(q=>u.full||u.quyen.includes(q));
    if(!u.full&&!u.leader) return {loai:'cuatoi',ngay,v:cuaToi_(u,ns,ngay)};
    return {loai:'data',ngay,v:baoCao_(u,ns,{view,tu:ngay,den:ngay})};
  }catch(e){ return null; }
}
const ngayDung_=d=>/^\d{4}-\d{2}-\d{2}$/.test(d)&&!isNaN(new Date(d))&&new Date(d).toISOString().slice(0,10)===d;
/**
 * Import hàng loạt. p.dong: [[số dòng Excel, ngày, MSNV, LSX hoặc công việc, giờ bắt đầu, giờ kết thúc, loại giờ]]. p.thu: chỉ kiểm tra, không ghi.
 * Mọi điều kiện, gồm tổ của từng nhân viên, đều kiểm tra lại ở đây.
 */
function nhap_(u,ns,p){
  nhapKQ_(u,p.kieu);
  if(!coImport_(u)) throw new Error('Bạn chưa được cấp quyền import, hoặc chưa được gán tổ.');
  if(!['lsx','viec'].includes(p.kieu)||!Array.isArray(p.dong)||!p.dong.length) throw new Error('File không có dòng dữ liệu nào.');
  if(p.dong.length>2000) throw new Error('Mỗi lần import tối đa 2.000 dòng. Hãy tách file.');
  const homNay=fmt(new Date(),'yyyy-MM-dd'), theoLSX=p.kieu==='lsx', hoa=s=>String(s).normalize('NFC').trim().toUpperCase();
  const nv=new Map(ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);return [x.msnv,x];}));
  const viec=viec_(true), dm=new Map(viec.map(x=>[hoa(x.ten),x.ten])), loai=new Map(LOAI_.map(x=>[hoa(x),x]));
  const kh=new Map(), ngay=p.dong.map(r=>r[1]).filter(d=>ngayDung_(d)&&d<=homNay).sort();
  if(theoLSX&&ngay.length) docNgay_('KE_HOACH',4,ngay[0],ngay[ngay.length-1]).filter(r=>r[2]).forEach(r=>kh.set(ymd_(r[1])+'|'+hoa(r[2]),String(r[2])));
  const ds=[], loi=[], gap=new Map();
  p.dong.forEach(([so,d,m,gt,bd,kt,lg])=>{
    const x=nv.get(ma(m)), L=loai.get(hoa(lg||'')), v=theoLSX?kh.get(d+'|'+hoa(gt)):dm.get(hoa(gt));
    const sai=!ngayDung_(d)?'Ngày không hợp lệ':d>homNay?'Ngày tương lai':!x?'Không có MSNV '+m:!u.full&&!cungTo_(u,x)?`MSNV ${m} không thuộc tổ của bạn`
      :!x.active?`Tài khoản ${m} đã khóa`:!v?(theoLSX?`LSX ${gt} không có trong kế hoạch ngày này`:`Không có công việc "${gt}"`):!L?`Loại giờ phải là ${LOAI_.join(', ')}`:loiGio_(bd,kt);
    if(sai) return void loi.push([so,sai]);
    // Hai dòng cùng người, ngày, LSX hoặc công việc, loại giờ mà khác giờ: giữ dòng đầu, báo lỗi dòng sau
    const k=[d,x.msnv,hoa(gt),L].join('|'), truoc=gap.get(k);
    if(truoc&&truoc.gio!==bd+kt) return void loi.push([so,`Trùng với dòng ${truoc.so} nhưng khác giờ`]);
    if(!truoc) gap.set(k,{so,gio:bd+kt});
    ds.push({so,bd,kt,ngay:d,msnv:x.msnv,ten:x.ten,to:x.to,viec:theoLSX?SX_:v,lsx:theoLSX?v:'',loai:L});
  });
  const daGiao=k=>loi.concat(k.giao.map(([so,ten])=>[so,`${ten} đã được giao cho người này, ghi giờ ở việc đã giao`])).sort((a,b)=>a[0]-b[0]);
  if(p.thu){ sheetGV_(); const k=phanLoai_(ds); return {moi:k.moi.length,trung:k.trung,khac:k.khac.length,chong:k.chong,loi:daGiao(k)}; }
  const kq=ds.length?ghi_(u,ds):{luu:0,trung:0,khac:[],giao:[],chong:[]};
  log(u.msnv,`Import ${theoLSX?'theo LSX':'theo công việc'}: thêm ${kq.luu}, trùng ${kq.trung}, lỗi ${loi.length+kq.giao.length}, cho ${new Set(ds.map(x=>x.msnv)).size} người`);
  return {luu:kq.luu,trung:kq.trung,khac:kq.khac.length,chong:kq.chong,loi:daGiao(kq)};
}
function find_(msnv,all=rows('NHAN_SU')){
  const i=all.findIndex(r=>ma(r[1])===ma(msnv));
  return i<0?null:taiKhoan(all[i],i+2);
}
const pub=u=>({msnv:u.msnv,ten:u.ten,admin:u.admin,toanQuyen:u.full,vaiTro:vaiTro_(u),to:u.to,coImport:coImport_(u),coGiao:coGiao_(u),nghi:NGHI_TRUA_,luc:Date.now(),quyen:u.quyen,doiMK:u.doiMK,homNay:fmt(new Date(),'yyyy-MM-dd')});

/** tb: mã thiết bị đã từng đăng nhập đúng. Thiết bị quen đếm lần sai riêng, nên người khác nhập sai không chặn được nó. */
function login(msnv,pass,tb){
  const c=CacheService.getScriptCache(), ns=rows('NHAN_SU'), u=find_(msnv,ns), muoi=String(tb||'').split('$')[0];
  const quen=!!(u&&u.pass&&muoi&&hash_(u.pass,muoi)===tb);
  const k='fail'+ma(msnv)+(quen?'_'+muoi:''), n=Number(c.get(k)||0);
  if(n>=5) throw new Error('Sai quá 5 lần. Thử lại sau 10 phút.');
  // Chưa có mật khẩu: nhận chính MSNV. Không áp dụng cho Admin và Quản lý, để tài khoản toàn quyền không bị bỏ ngỏ.
  const dung=u&&u.active&&(u.pass?hash_(pass,u.pass.split('$')[0])===u.pass:!u.full&&ma(pass)===u.msnv);
  if(!dung){
    c.put(k,String(n+1),600); throw new Error('Sai MSNV, mật khẩu hoặc tài khoản đã khóa.');
  }
  const token=uid(); c.put(token,phien(u.msnv,u.pass),21600); c.remove(k); log(u.msnv,u.pass?'Đăng nhập':'Đăng nhập lần đầu bằng MSNV');
  return {token,user:pub(u),tb:quen?tb:u.pass?hash_(u.pass,uid()):'',dau:u.doiMK?null:manDau_(u,ns)};
}

function api(token,action,p){
  const c=CacheService.getScriptCache(), id=c.get(token);
  if(action==='thoat'){ if(id&&id.includes('|')) c.remove(token); return true; } // chỉ xóa phiên, không xóa bộ đếm nhập sai
  const ns=id?rows('NHAN_SU'):[], u=id&&find_(id.split('|')[0],ns); // đọc NHAN_SU một lần cho cả yêu cầu
  if(!u||!u.active||(!u.pass&&u.full)||phien(u.msnv,u.pass)!==id) throw new Error('Phiên đã hết. Tải lại trang để đăng nhập.');
  if(action==='doiMK'){
    if(String(p.moi).length<6) throw new Error('Mật khẩu cần ít nhất 6 ký tự.');
    if(ma(p.moi)===u.msnv) throw new Error('Mật khẩu mới không được trùng MSNV.');
    if(u.pass?hash_(p.cu,u.pass.split('$')[0])!==u.pass:ma(p.cu)!==u.msnv) throw new Error('Mật khẩu cũ không đúng.');
    const moi=hash_(p.moi);
    sh('NHAN_SU').getRange(u.row,4).setValue(moi);
    sh('NHAN_SU').getRange(u.row,9).setValue('');
    c.put(token,phien(u.msnv,moi),21600); // giữ phiên đang dùng, các phiên khác hết hiệu lực
    log(u.msnv,'Đổi mật khẩu'); return true;
  }
  if(u.doiMK) throw new Error('Cần đổi mật khẩu tạm trước.');
  const ngayDung=()=>{if(!ngayDung_(p.ngay)) throw new Error('Ngày không hợp lệ.');};

  if(action==='form'){ ngayDung(); return form_(u,p); }
  if(action==='luu'){
    // p.dong: [{ten,bd,kt,loai}], ten là LSX (kieu 'lsx', công việc ghi SX_) hoặc công việc (kieu 'viec', LSX trống)
    nhapKQ_(u,p.kieu); ngayDung();
    if(p.ngay>fmt(new Date(),'yyyy-MM-dd')) throw new Error('Không nhập cho ngày tương lai.');
    if(!Array.isArray(p.dong)||!['lsx','viec'].includes(p.kieu)||p.dong.some(x=>!LOAI_.includes(x.loai))) throw new Error('Ứng dụng đã có bản mới. Tải lại trang bằng Ctrl+F5 rồi nhập lại.');
    if(!p.dong.length||p.dong.length>2000) throw new Error('Chọn từ 1 đến 2.000 mục mỗi lần lưu.');
    const theoLSX=p.kieu==='lsx', xin=[...new Map(p.dong.map(x=>[String(x.ten),x])).values()];
    xin.forEach(x=>{const l=loiGio_(x.bd,x.kt); if(l) throw new Error(`${x.ten}: ${l}.`);});
    const doc=moi=>new Map(theoLSX?keHoach_(p.ngay,moi).map(x=>[x.lsx,x]):viec_(moi).map(x=>[x.ten,x]));
    let dm=doc(false); if(xin.some(x=>!dm.has(String(x.ten)))) dm=doc(true); // bản nhớ tạm thiếu thì đọc lại sheet một lần rồi mới kết luận
    const co=xin.filter(x=>dm.has(String(x.ten))), thieu=xin.filter(x=>!dm.has(String(x.ten))).map(x=>String(x.ten));
    if(!co.length) throw new Error('Các mục đã chọn không còn trong sheet. Bấm Làm mới rồi chọn lại.');
    const kq=ghi_(u,co.map(x=>{const t=String(x.ten);return {ngay:p.ngay,msnv:u.msnv,ten:u.ten,to:u.to,bd:x.bd,kt:x.kt,loai:x.loai,viec:theoLSX?SX_:t,lsx:theoLSX?t:''};}));
    kq.giao=kq.giao.map(x=>x[1]);
    log(u.msnv,`Tự ghi ngày ${p.ngay}, ${theoLSX?'theo LSX':'theo công việc'}: thêm ${kq.luu}, trùng ${kq.trung}`);
    return Object.assign(kq,{thieu});
  }
  if(action==='data') return baoCao_(u,ns,p);
  if(action==='nhap') return nhap_(u,ns,p);
  if(action==='cuatoi'){ ngayDung(); return cuaToi_(u,ns,p.ngay); }
  if(action==='toi') return pub(u); // Làm mới: nhận vai trò, tổ, quyền vừa đổi
  if(action==='capnhat') return capNhat_(u,ns,p);
  if(action==='duyethuy') return duyetHuy_(u,ns,p);
  if(action==='gio') return gio_(u,ns,p);
  if(action==='dsgiao'){ ngayDung(); return dsGiao_(u,ns,p); }
  if(action==='giao') return giao_(u,ns,p);
  if(action==='suagiao') return suaGiao_(u,ns,p);
  if(action==='xoagiao') return xoaGiao_(u,ns,p);
  if(action==='nhom'){ // danh sách nhân viên cho file mẫu
    if(!coImport_(u)) throw new Error('Bạn chưa được cấp quyền import, hoặc chưa được gán tổ.');
    return ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>x.active&&(u.full||cungTo_(u,x))).map(x=>({msnv:x.msnv,ten:x.ten}));
  }
  if(!u.full) throw new Error('Chỉ Admin và Quản lý được phân quyền.');
  if(action==='users') return ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);
    return {msnv:x.msnv,ten:x.ten,admin:x.admin,active:x.active,quyen:x.cap,vaiTro:vaiTro_(x),to:x.to,coMK:!!x.pass};});
  const s=sh('NHAN_SU');
  if(action==='them'){
    if(!/^\d{7,8}$/.test(p.msnv)||!safe(p.ten)) throw new Error('MSNV gồm 7–8 số, họ tên không để trống.');
    if(find_(p.msnv,ns)) throw new Error('MSNV đã có.');
    s.appendRow([s.getLastRow(),Number(p.msnv),safe(p.ten),'',new Date(),'User','Đang dùng','giaoviec,tongquan','']);
    log(u.msnv,'Thêm '+ma(p.msnv)); return {msnv:ma(p.msnv)};
  }
  const t=find_(p.msnv,ns); if(!t) throw new Error('Không tìm thấy tài khoản.');
  if(t.msnv===u.msnv) throw new Error('Không tự sửa tài khoản của mình ở đây.');
  if(t.admin&&!u.admin) throw new Error('Quản lý không đổi được tài khoản Admin.');
  let temp='', ghi=action+' '+t.msnv;
  if(action==='capMK'){ temp=uid().slice(0,8); s.getRange(t.row,4).setValue(hash_(temp)); s.getRange(t.row,9).setValue(1); }
  if(action==='sua'){
    const quyen=SAN_.User.concat(p.quyen.filter(q=>QUYEN_.includes(q))), to=p.to===undefined?t.to:safe(p.to);
    const vt=['Admin','Quản lý','Leader','User'].includes(p.vaiTro)?p.vaiTro:p.admin?'Admin':vaiTro_(t); // trang mở từ bản cũ chỉ gửi admin
    if(to!==t.to&&s.getRange('J1').getValue()!=='TO') throw new Error('Chưa có cột TO. Chủ file chạy hàm nangCap trong Apps Script trước.');
    if(vt==='Admin'&&!u.admin) throw new Error('Chỉ Admin cấp được vai trò Admin.');
    const ta=(v,active,q,o)=>`${v}, ${active?'Đang dùng':'Khóa'}, quyền: ${q.join(',')||'không'}, tổ: ${o||'không'}`;
    s.getRange(t.row,6,1,3).setValues([[vt,p.active?'Đang dùng':'Khóa',quyen.join(',')]]);
    if(to!==t.to) s.getRange(t.row,10).setValue(to);
    ghi+=` | trước: ${ta(vaiTro_(t),t.active,t.cap,t.to)} | sau: ${ta(vt,p.active,quyen,to)}`;
  }
  log(u.msnv,ghi); return {temp};
}
function capLaiMatKhauAdmin(){
  if(!laChuFile_()) return;   // Chỉ chủ file chạy được, người dùng web không gọi được
  const ns=sh('NHAN_SU');
  if(ns.getRange('I1').getValue()!=='DOI_MK'){
    if(rows('NHAN_SU').some(r=>r[3])) throw new Error('Ô I1 của NHAN_SU phải là DOI_MK. Sửa lại tiêu đề rồi chạy lại. Chưa có dữ liệu nào bị đổi.');
    setup(); return;   // chưa có mật khẩu nào: setup chưa chạy
  }
  const u=find_(ADMIN);
  if(!u){ Logger.log('Không thấy MSNV '+ADMIN+' trong NHAN_SU'); return; }
  const temp=uid().slice(0,8);
  ns.getRange(u.row,4).setValue(hash_(temp));
  ns.getRange(u.row,6,1,2).setValues([['Admin','Đang dùng']]);
  ns.getRange(u.row,9).setValue(1);
  CacheService.getScriptCache().remove('fail'+ADMIN);
  Logger.log('Mật khẩu tạm của '+ADMIN+': '+temp);
}

/** Cổng cho Cloudflare. Chỉ cho gọi đúng 2 hàm login và api. */
function doPost(e){
  let out;
  try{
    const q=JSON.parse(e.postData.contents), f={login,api}[q.fn];
    if(q.fn!=='login'&&q.fn!=='api') throw new Error('Yêu cầu không hợp lệ.');
    out={data:f(...q.a)};
  }catch(x){ out={error:x.message}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
