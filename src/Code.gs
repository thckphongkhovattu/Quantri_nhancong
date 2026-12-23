const TZ='Asia/Ho_Chi_Minh', ADMIN='2208807';
const sh=n=>SpreadsheetApp.getActive().getSheetByName(n);
const rows=n=>sh(n).getDataRange().getValues().slice(1);
const fmt=(d,f)=>Utilities.formatDate(d,TZ,f);
const uid=()=>Utilities.getUuid().replace(/-/g,'');
const QUYEN_=['giaoviec','tongquan','dashboard','xemtatca','import'], SX_='Sản xuất', COT_GIO_=['BAT_DAU','KET_THUC','SO_PHUT']; // SX_: công việc ghi cho dòng Theo LSX; COT_GIO_: cột H, I, J của DATA
const LOAI_=['Hành chính','Tăng ca','Làm ca'], TT_=['Chưa bắt đầu','Đang làm','Hoàn thành','Đã xóa'];
const COT_GV_=['ID','NGAY','MSNV','HO_TEN','TO','CONG_VIEC','LSX','LOAI_GIO','DK_BAT_DAU','DK_KET_THUC','GHI_CHU','NGUOI_GIAO','LUC_GIAO','BAT_DAU','KET_THUC','SO_PHUT','TRANG_THAI'];
const NGHI_TRUA_=['11:30','12:30']; // trừ khỏi việc Hành chính làm qua trưa. Đổi giờ nghỉ thì sửa ở đây
const safe=s=>String(s).trim().replace(/^[=+\-@]+/,'');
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
/** Đọc DATA, KE_HOACH hoặc GIAO_VIEC (cột B là ngày) trong khoảng ngày: xem cột ngày trước, rồi chỉ đọc đoạn dòng cần.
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
// Ô giờ trong DATA: chữ "07:30", hoặc kiểu giờ nếu có người sửa tay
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
 * So ds với DATA, chỉ đọc DATA một lần cho cả khoảng ngày. ds: {ngay,msnv,ten,viec,lsx,tieuChi,bd,kt}.
 * moi: dòng chưa có. trung: số dòng đã có, bỏ qua và giữ nguyên trong sheet. khac: tên các dòng trùng nhưng khác giờ.
 * chong: dòng mới chồng giờ với dòng khác của cùng người, chỉ để cảnh báo.
 */
function phanLoai_(ds){
  const kq={moi:[],trung:0,khac:[],chong:[]};
  if(!ds.length) return kq;
  const ngay=ds.map(x=>x.ngay).sort(), da=new Map(), lich=new Map();
  const them=(ngay,msnv,k,ten,bd,kt)=>{ if(loiGio_(bd,kt)) return;
    const n=ngay+'|'+ma(msnv), a=phutNgay_(bd); if(!lich.has(n)) lich.set(n,[]); lich.get(n).push({k,ten,a,b:a+soPhut_(bd,kt)}); };
  docNgay_('DATA',10,ngay[0],ngay[ngay.length-1]).forEach(r=>{const d=ymd_(r[1]), k=khoaDong_(d,r[2],r[4],r[5]), bd=gioO_(r[7]), kt=gioO_(r[8]);
    da.set(k,bd+'-'+kt); them(d,r[2],k,String(r[5]||r[4]),bd,kt);});
  ds.forEach(x=>{const k=khoaDong_(x.ngay,x.msnv,x.viec,x.lsx), gio=x.bd+'-'+x.kt;
    if(da.has(k)){ kq.trung++; if(da.get(k)!==gio) kq.khac.push(x.lsx||x.viec); return; }
    da.set(k,gio); kq.moi.push(x); them(x.ngay,x.msnv,k,x.lsx||x.viec,x.bd,x.kt); });
  kq.moi.forEach(x=>{const k=khoaDong_(x.ngay,x.msnv,x.viec,x.lsx), a=phutNgay_(x.bd), b=a+soPhut_(x.bd,x.kt);
    const o=lich.get(x.ngay+'|'+ma(x.msnv)).find(y=>y.k!==k&&y.a<b&&a<y.b);
    if(o) kq.chong.push([x.so||0,`${x.lsx||x.viec} (${x.bd}-${x.kt}) chồng giờ với ${o.ten}`]);});
  return kq;
}
/** Thêm dòng mới bằng một lần setValues. Dòng đã có thì bỏ qua, không đổi giờ đã lưu. */
function ghi_(ds){
  const lock=LockService.getScriptLock(), gio=fmt(new Date(),'HH:mm');
  if(!lock.tryLock(20000)) throw new Error('Nhiều người đang lưu cùng lúc. Chờ vài giây rồi lưu lại.');
  try{
    const s=sh('DATA');
    if(s.getMaxColumns()<10||s.getRange(1,8,1,3).getValues()[0].join()!==COT_GIO_.join()) throw new Error('Sheet DATA chưa có cột giờ. Chủ file chạy hàm nangCap trong Apps Script trước.');
    const {moi,trung,khac,chong}=phanLoai_(ds), cuoi=s.getLastRow(), thieu=cuoi+moi.length-s.getMaxRows();
    if(moi.length){
      if(thieu>0) s.insertRowsAfter(s.getMaxRows(),thieu); // sheet hết dòng trống
      s.getRange(cuoi+1,8,moi.length,2).setNumberFormat('@'); // giữ giờ dạng chữ
      s.getRange(cuoi+1,1,moi.length,10).setValues(moi.map((x,i)=>
        [cuoi+i,new Date(`${x.ngay}T${gio}:00+07:00`),Number(x.msnv),x.ten,x.viec,x.lsx,x.tieuChi,x.bd,x.kt,soPhut_(x.bd,x.kt)]));
      SpreadsheetApp.flush(); // ghi xong mới mở khóa cho người kế tiếp
    }
    return {luu:moi.length,trung,khac,chong};
  } finally { lock.releaseLock(); }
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
  const d=sh('DATA');
  if(!rows('DATA').some(r=>r[2]) && d.getLastRow()>1) d.getRange(2,1,d.getLastRow()-1,d.getMaxColumns()).clearContent();
  if(d.getMaxColumns()<10) d.insertColumnsAfter(d.getMaxColumns(),10-d.getMaxColumns());
  d.getRange(1,7,1,4).setValues([['TIEU_CHI',...COT_GIO_]]);
  d.getRange(1,8,d.getMaxRows(),2).setNumberFormat('@');
  d.getRange('B:B').setNumberFormat('HH:mm dd/MM/yyyy');
  Logger.log('Mật khẩu tạm của '+ADMIN+': '+temp);
}

/**
 * Nâng cấp Sheet. Chủ file chạy một lần trong trình soạn thảo, chạy lại không sao.
 * Thêm cột J (TO) của NHAN_SU, cột H, I, J (giờ) của DATA, sheet GIAO_VIEC, hàng tiêu đề của LOG,
 * Leader và Quản lý trong danh sách thả xuống của VAI_TRO nếu có; cố định hàng tiêu đề và các cột đầu.
 * Kiểm tra hết rồi mới sửa: nếu có cột vướng dữ liệu khác thì dừng, chưa đổi gì.
 */
function nangCap(){
  if(!laChuFile_()) return;
  const ns=sh('NHAN_SU'), dt=sh('DATA');
  if(ns.getRange('I1').getValue()!=='DOI_MK') throw new Error('Ô I1 của NHAN_SU phải là DOI_MK. Chưa có gì bị đổi.');
  // Trả true nếu cần thêm tiêu đề; báo lỗi nếu cột đang có dữ liệu khác
  const can=(s,cot,ten,cho)=>{
    const co=Math.min(ten.length,s.getMaxColumns()-cot+1);
    if(co<1) return true;
    const v=s.getRange(1,cot,s.getMaxRows(),co).getValues();
    if(v[0].join()===ten.join()) return false;
    if(v.some(r=>r.some(x=>x!==''))) throw new Error(cho+' đang có dữ liệu khác. Chuyển sang cột khác rồi chạy lại. Chưa có gì bị đổi.');
    return true;
  };
  const canTo=can(ns,10,['TO'],'Cột J của NHAN_SU'), canGio=can(dt,8,COT_GIO_,'Cột H, I hoặc J của DATA');
  let gv=sh('GIAO_VIEC');
  const canGV=!gv||can(gv,1,COT_GV_,'Sheet GIAO_VIEC');
  const them=(s,cot,ten,chu)=>{
    const du=cot+ten.length-1-s.getMaxColumns();
    if(du>0) s.insertColumnsAfter(s.getMaxColumns(),du);
    s.getRange(1,cot,s.getMaxRows(),chu).setNumberFormat('@'); // giữ dạng chữ: tổ "1/2" không thành ngày, giờ "07:30" không bị đổi kiểu
    s.getRange(1,cot,1,ten.length).setValues([ten]);
  };
  if(canTo) them(ns,10,['TO'],1);
  if(canGio) them(dt,8,COT_GIO_,2);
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
    [[5,3],[9,2],[14,2]].forEach(([c,k])=>gv.getRange(2,c,n()-1,k).setNumberFormat('@')); // tổ, tên việc, mã LSX và giờ giữ dạng chữ
  }
  const lg=sh('LOG'), dau=lg.getRange('A1').getValue(); // dòng 1 đang là dữ liệu thì chèn hàng tiêu đề lên trên
  if(dau===''||dau instanceof Date){
    if(dau) lg.insertRowBefore(1);
    lg.getRange(1,1,1,3).setValues([['THOI_GIAN','MSNV','HANH_DONG']]).setFontWeight('bold');
  }
  [['NHAN_SU',3],['KE_HOACH',3],['CONG_VIEC',0],['DATA',4],['LOG',0],['GIAO_VIEC',4]].forEach(([t,c])=>{const s=sh(t); s.setFrozenRows(1); if(c) s.setFrozenColumns(c);});
  Logger.log(`Đã nâng cấp. NHAN_SU: ${canTo?'thêm cột TO':'đã có cột TO'}. DATA: ${canGio?'thêm cột giờ':'đã có cột giờ'}. GIAO_VIEC: ${canGV?'vừa tạo':'đã có'}.`);
}

const to_=s=>String(s||'').normalize('NFC').trim().toUpperCase(); // so tên tổ không phân biệt hoa thường
// Chưa có mật khẩu: đăng nhập lần đầu bằng MSNV và phải đổi ngay. Ô PASS không phải mã băm (ví dụ số 1) tính là chưa có mật khẩu.
// full: toàn quyền, gồm Admin và Quản lý
const taiKhoan=(r,row)=>{const pass=String(r[3]).includes('$')?String(r[3]):'', admin=r[5]==='Admin', ql=r[5]==='Quản lý';
  return {row,msnv:ma(r[1]),ten:r[2],pass,admin,ql,full:admin||ql,leader:r[5]==='Leader',active:r[6]!=='Khóa',
    quyen:String(r[7]).split(',').filter(String),doiMK:!!r[8]||!pass,to:String(r[9]||'').trim()};};
const vaiTro_=u=>u.admin?'Admin':u.ql?'Quản lý':u.leader?'Leader':'User';
const coGiao_=u=>u.full||(u.leader&&!!u.to&&u.quyen.includes('giaoviec'));
const coImport_=u=>u.full||(u.leader&&u.quyen.includes('import')&&!!u.to);
const cungTo_=(u,x)=>!!u.to&&to_(u.to)===to_(x.to);
const need_=(u,q)=>{if(!u.full&&!u.quyen.includes(q)) throw new Error('Bạn chưa được cấp quyền này.');};
/** Báo cáo: Admin, Quản lý và người có xemtatca xem mọi người, Leader xem tổ mình, còn lại xem chính mình. */
function baoCao_(u,ns,p){
  if(!['tongquan','dashboard'].includes(p.view)) throw new Error('Yêu cầu không hợp lệ.');
  need_(u,p.view);
  const all=u.full||u.quyen.includes('xemtatca');
  const nhom=ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>all||x.msnv===u.msnv||(u.leader&&cungTo_(u,x)));
  const xem=new Set(nhom.map(x=>x.msnv));
  const list=docNgay_('DATA',10,p.tu,p.den).filter(r=>r[2]&&(all||xem.has(ma(r[2]))))
    .map(r=>({d:ymd_(r[1]),msnv:ma(r[2]),ten:r[3],viec:String(r[4]),lsx:String(r[5]),bd:gioO_(r[7]),kt:gioO_(r[8])}));
  const giao=docNgay_('GIAO_VIEC',17,p.tu,p.den).filter(r=>r[0]&&r[16]!==TT_[3]&&(all||xem.has(ma(r[2])))).map(gon_);
  return {list,giao,nv:nhom.map(x=>({msnv:x.msnv,ten:x.ten,to:x.to,active:x.active})),tong:nhom.filter(x=>x.active).length};
}

/* ---- Giao việc: mỗi việc một dòng GIAO_VIEC, gồm cả phần giao và kết quả ---- */
/** Dòng GIAO_VIEC gửi về trình duyệt. dong: số dòng trong sheet, gửi lại khi sửa để khỏi dò cả cột ID. */
const gon_=r=>({id:String(r[0]),dong:r.dong,d:ymd_(r[1]),msnv:ma(r[2]),ten:String(r[3]),to:String(r[4]),viec:String(r[5]),lsx:String(r[6]),loai:Math.max(0,LOAI_.indexOf(r[7])),
  dbd:gioO_(r[8]),dkt:gioO_(r[9]),ghiChu:String(r[10]),bd:gioO_(r[13]),kt:gioO_(r[14]),tt:Math.max(0,TT_.indexOf(r[16]))});
const quaDem_=(bd,kt)=>phutNgay_(kt)<phutNgay_(bd);
/** Số phút tính công: việc Hành chính trừ phần trùng giờ nghỉ trưa. */
function phutCong_(loai,bd,kt){
  const a=phutNgay_(bd), b=a+soPhut_(bd,kt), [x,y]=NGHI_TRUA_.map(phutNgay_);
  return b-a-(loai===LOAI_[0]?Math.max(0,Math.min(b,y)-Math.max(a,x)):0);
}
const congNgay_=(d,n)=>new Date(new Date(d+'T00:00:00Z').getTime()+n*864e5).toISOString().slice(0,10), homQua_=d=>congNgay_(d,-1);
const sheetGV_=()=>{const s=sh('GIAO_VIEC'); if(!s) throw new Error('Chưa có sheet GIAO_VIEC. Chủ file chạy hàm nangCap trong Apps Script trước.'); return s;};
function khoa_(viec){
  const lock=LockService.getScriptLock();
  if(!lock.tryLock(20000)) throw new Error('Nhiều người đang lưu cùng lúc. Chờ vài giây rồi lưu lại.');
  try{ const v=viec(); SpreadsheetApp.flush(); return v; } finally { lock.releaseLock(); }
}
/** Tìm dòng theo ID. Thử số dòng trình duyệt gửi trước, sai mới dò cả cột. Trả mảng giá trị có thêm r.dong. */
function timGiao_(s,id,dong){
  id=String(id||'');
  const n=s.getLastRow(), doc=k=>{const r=s.getRange(k,1,1,17).getValues()[0]; r.dong=k; return r;};
  if(id&&Number.isInteger(dong)&&dong>1&&dong<=n){ const r=doc(dong); if(String(r[0])===id) return r; }
  const i=id&&n>1?s.getRange(2,1,n-1,1).getValues().findIndex(r=>String(r[0])===id):-1;
  if(i<0) throw new Error('Việc này không còn trong sheet. Bấm Làm mới.');
  return doc(i+2);
}
/** Việc của chính người đăng nhập trong ngày, kèm việc hôm trước còn dở hoặc làm qua đêm. */
function cuaToi_(u,ngay){
  need_(u,'giaoviec');
  return {list:docNgay_('GIAO_VIEC',17,homQua_(ngay),ngay).filter(r=>r[0]&&r[16]!==TT_[3]&&ma(r[2])===u.msnv).map(gon_)
    .filter(x=>x.d===ngay||x.tt===1||(x.tt===0&&x.dbd&&x.dkt&&quaDem_(x.dbd,x.dkt)))};
}
/** Màn hình Giao việc của một ngày: việc đã giao, danh mục và người được giao, trong một lượt gọi. */
function dsGiao_(u,ns,p){
  if(!coGiao_(u)) throw new Error('Bạn chưa được giao việc: cần vai trò Leader có tổ, hoặc Quản lý.');
  sheetGV_();
  const nv=ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>u.full||cungTo_(u,x)), co=new Set(nv.map(x=>x.msnv));
  return {list:docNgay_('GIAO_VIEC',17,p.ngay,p.ngay).filter(r=>r[0]&&r[16]!==TT_[3]&&co.has(ma(r[2]))).map(gon_),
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
      :!L?`Loại giờ phải là ${LOAI_.join(', ')}`:loiGio_(bd,kt);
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
    const da=new Set(!ds.length?[]:docNgay_('GIAO_VIEC',17,ngay[0],ngay[ngay.length-1]).filter(r=>r[0]&&r[16]!==TT_[3]).map(r=>khoaGiao_(ymd_(r[1]),r[2],r[5],r[6],r[7],gioO_(r[8]))));
    return ds.filter(x=>{const k=khoaGiao_(x.d,x.x.msnv,x.viec,x.lsx,x.loai,x.bd); return !da.has(k)&&!!da.add(k);});
  };
  if(p.thu){ const moi=loc(); return {moi:moi.length,trung:ds.length-moi.length,loi}; }
  const kq=khoa_(()=>{
    const moi=loc(), cuoi=s.getLastRow(), luc=new Date(), thieu=cuoi+moi.length-s.getMaxRows();
    if(!moi.length) return [];
    if(thieu>0) s.insertRowsAfter(s.getMaxRows(),thieu);
    [[5,3],[9,2],[14,2]].forEach(([c,k])=>s.getRange(cuoi+1,c,moi.length,k).setNumberFormat('@'));
    const v=moi.map(x=>['G'+uid().slice(0,12),new Date(x.d+'T00:00:00+07:00'),Number(x.x.msnv),x.x.ten,x.x.to,x.viec,x.lsx,x.loai,x.bd,x.kt,x.ghiChu,Number(u.msnv),luc,'','','',TT_[0]]);
    s.getRange(cuoi+1,1,v.length,17).setValues(v);
    return v.map((r,i)=>{r.dong=cuoi+1+i; return gon_(r);});
  });
  log(u.msnv,`${p.tep?'Import giao việc':'Giao việc'}: thêm ${kq.length}, trùng ${ds.length-kq.length}, lỗi ${loi.length}, cho ${new Set(ds.map(x=>x.x.msnv)).size} người`);
  return {luu:kq.length,trung:ds.length-kq.length,loi,list:kq};
}
/** Người đăng nhập có được đổi việc này không: đúng tổ, và việc đã xong thì chỉ Quản lý, Admin. */
function suaDuoc_(u,ns,r){
  const x=find_(r[2],ns);
  if(!coGiao_(u)||(!u.full&&!(x&&cungTo_(u,x)))) throw new Error('Việc này không thuộc tổ của bạn.');
  if(r[16]===TT_[3]) throw new Error('Việc này đã bị xóa. Bấm Làm mới.');
  if(!u.full&&r[16]===TT_[2]) throw new Error('Việc đã hoàn thành. Chỉ Quản lý hoặc Admin sửa, xóa được.');
}
/** Điền kết quả vào dòng r và trả chuỗi lỗi, hoặc rỗng. Trống cả hai giờ là chưa bắt đầu, chỉ có giờ bắt đầu là đang làm. */
function dienGio_(r,bd,kt){
  if(kt&&!bd) return 'Nhập giờ bắt đầu trước';
  if(bd&&!gioDung_(bd)) return 'Giờ không hợp lệ, cần dạng 07:30';
  if(kt){ const l=loiGio_(bd,kt); if(l) return l; }
  // Giờ chưa tới thì chưa nhận. Cho lệch 5 phút vì đồng hồ máy người dùng có thể nhanh hơn.
  const d=ymd_(r[1]), luc=new Date(Date.now()+3e5), nay=fmt(luc,'yyyy-MM-dd')+' '+fmt(luc,'HH:mm');
  if(bd&&`${d} ${bd}`>nay) return 'Giờ bắt đầu chưa tới';
  if(kt&&`${quaDem_(bd,kt)?congNgay_(d,1):d} ${kt}`>nay) return 'Giờ kết thúc chưa tới';
  r[13]=bd; r[14]=kt; r[15]=kt?phutCong_(r[7],bd,kt):''; r[16]=TT_[kt?2:bd?1:0];
  return '';
}
const ghiGiao_=(s,r)=>{ s.getRange(r.dong,14,1,2).setNumberFormat('@'); s.getRange(r.dong,1,1,17).setValues([r.slice(0,17)]); return gon_(r); };
/** Leader sửa một việc. p.moi: như một dòng của giao_; p.bd, p.kt: kết quả. */
function suaGiao_(u,ns,p){
  const s=sheetGV_();
  const [r,truoc]=khoa_(()=>{
    const r=timGiao_(s,p.id,p.dong); suaDuoc_(u,ns,r);
    const cu=gon_(r), {ds:[x],loi}=kiemGiao_(u,ns,[p.moi],cu);
    if(loi.length) throw new Error(loi[0][1]+'.');
    if(cu.tt&&(x.d!==cu.d||x.x.msnv!==cu.msnv||x.viec!==cu.viec||x.lsx!==cu.lsx)) throw new Error('Việc đã bắt đầu nên không đổi được ngày, người hoặc nội dung. Xóa rồi giao việc mới.');
    if(x.d!==cu.d) r[1]=new Date(x.d+'T00:00:00+07:00');
    if(x.x.msnv!==cu.msnv){ r[2]=Number(x.x.msnv); r[3]=x.x.ten; r[4]=x.x.to; }
    r[5]=x.viec; r[6]=x.lsx; r[7]=x.loai; r[8]=x.bd; r[9]=x.kt; r[10]=x.ghiChu;
    const l=dienGio_(r,p.bd||'',p.kt||''); if(l) throw new Error(l+'.');
    s.getRange(r.dong,5,1,3).setNumberFormat('@'); s.getRange(r.dong,9,1,2).setNumberFormat('@');
    return [ghiGiao_(s,r),cu];
  });
  const ta=x=>`${x.msnv} ${x.lsx||x.viec} ${LOAI_[x.loai]} ${x.dbd}-${x.dkt}, làm ${x.bd||'?'}-${x.kt||'?'}`;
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
    const v=s.getRange(a+2,1,b-a+1,17).getValues(), chon=v.filter((r,i)=>id[a+i]&&r[16]!==TT_[3]);
    chon.forEach(r=>suaDuoc_(u,ns,r));
    s.getRange(a+2,17,v.length,1).setValues(v.map((r,i)=>[id[a+i]?TT_[3]:r[16]]));
    return chon.map(r=>`${r[0]} (${r[2]} ${r[6]||r[5]})`);
  });
  log(u.msnv,`Xóa ${xong.length} việc đã giao: ${xong.slice(0,20).join(', ')}${xong.length>20?' và các việc khác':''}`);
  return {xoa:xong.length};
}
/** Nhân viên ghi giờ việc của mình. p.nut: 'bd' hoặc 'kt' lấy giờ máy chủ; không có nut thì dùng p.bd, p.kt nhập tay. */
function gio_(u,p){
  need_(u,'giaoviec'); const s=sheetGV_();
  return khoa_(()=>{
    const r=timGiao_(s,p.id,p.dong), x=gon_(r), luc=new Date(), nay=fmt(luc,'yyyy-MM-dd'), g=fmt(luc,'HH:mm');
    if(x.msnv!==u.msnv||r[16]===TT_[3]) throw new Error('Việc này không còn giao cho bạn. Bấm Làm mới.');
    if(x.d>nay) throw new Error('Việc của ngày sau, chưa bắt đầu được.');
    // Hôm trước: chỉ nhận việc dự kiến qua đêm, hoặc trước 6 giờ sáng
    if(x.d<homQua_(nay)||(x.d<nay&&!quaDem_(x.dbd,x.dkt)&&g>='06:00')) throw new Error('Đã qua ngày làm việc. Nhờ Leader nhập giờ giúp.');
    let {bd,kt}=x;
    if(p.nut==='bd'){ if(bd) return x; bd=g; }              // bấm hai lần: giữ lần đầu
    else if(p.nut==='kt'){
      if(kt) return x;
      if(!bd) throw new Error('Bấm bắt đầu trước.');
      if(bd===g) throw new Error('Vừa bắt đầu chưa đủ một phút.');
      kt=g;
    } else { bd=String(p.bd||''); kt=String(p.kt||''); }
    const l=dienGio_(r,bd,kt); if(l) throw new Error(l+'.');
    return ghiGiao_(s,r);
  });
}
/** Theo LSX, Theo công việc: chỉ Leader, Quản lý, Admin. User chỉ làm việc được giao. */
const nhapKQ_=u=>{need_(u,'giaoviec'); if(!u.full&&!u.leader) throw new Error('Bạn chỉ nhập giờ cho việc được giao, ở mục Việc của tôi.');};
const form_=(u,p)=>{nhapKQ_(u);return {viec:viec_(p.moi),lsx:keHoach_(p.ngay,p.moi)};};
/** Dữ liệu màn hình đầu tiên, trả kèm lúc đăng nhập để bớt một lượt gọi. Lỗi thì bỏ qua, trang tự gọi lại. */
function manDau_(u,ns){
  try{
    const ngay=fmt(new Date(),'yyyy-MM-dd'), view=['dashboard','tongquan'].find(q=>u.full||u.quyen.includes(q));
    if(!u.full&&!u.leader&&u.quyen.includes('giaoviec')) return {loai:'cuatoi',ngay,v:cuaToi_(u,ngay)};
    if(view) return {loai:'data',ngay,v:baoCao_(u,ns,{view,tu:ngay,den:ngay})};
    return u.quyen.includes('giaoviec')?{loai:'form',ngay,v:form_(u,{ngay})}:null;
  }catch(e){ return null; }
}
const ngayDung_=d=>/^\d{4}-\d{2}-\d{2}$/.test(d)&&!isNaN(new Date(d))&&new Date(d).toISOString().slice(0,10)===d;
/**
 * Import hàng loạt. p.dong: [[số dòng Excel, ngày, MSNV, LSX hoặc công việc, giờ bắt đầu, giờ kết thúc]]. p.thu: chỉ kiểm tra, không ghi.
 * Mọi điều kiện, gồm tổ của từng nhân viên, đều kiểm tra lại ở đây.
 */
function nhap_(u,ns,p){
  nhapKQ_(u);
  if(!coImport_(u)) throw new Error('Bạn chưa được cấp quyền import, hoặc chưa được gán tổ.');
  if(!['lsx','viec'].includes(p.kieu)||!Array.isArray(p.dong)||!p.dong.length) throw new Error('File không có dòng dữ liệu nào.');
  if(p.dong.length>2000) throw new Error('Mỗi lần import tối đa 2.000 dòng. Hãy tách file.');
  const homNay=fmt(new Date(),'yyyy-MM-dd'), theoLSX=p.kieu==='lsx', hoa=s=>String(s).normalize('NFC').trim().toUpperCase();
  const nv=new Map(ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);return [x.msnv,x];}));
  const viec=viec_(true), dm=new Map(viec.map(x=>[hoa(x.ten),x])), sx=viec.find(x=>x.ten===SX_);
  const kh=new Map(), ngay=p.dong.map(r=>r[1]).filter(d=>ngayDung_(d)&&d<=homNay).sort();
  if(theoLSX&&ngay.length) docNgay_('KE_HOACH',4,ngay[0],ngay[ngay.length-1]).filter(r=>r[2]).forEach(r=>kh.set(ymd_(r[1])+'|'+hoa(r[2]),String(r[2])));
  const ds=[], loi=[], gap=new Map();
  p.dong.forEach(([so,d,m,gt,bd,kt])=>{
    const x=nv.get(ma(m)), v=theoLSX?kh.get(d+'|'+hoa(gt)):dm.get(hoa(gt));
    const sai=!ngayDung_(d)?'Ngày không hợp lệ':d>homNay?'Ngày tương lai':!x?'Không có MSNV '+m:!u.full&&!cungTo_(u,x)?`MSNV ${m} không thuộc tổ của bạn`
      :!x.active?`Tài khoản ${m} đã khóa`:!v?(theoLSX?`LSX ${gt} không có trong kế hoạch ngày này`:`Không có công việc "${gt}"`):loiGio_(bd,kt);
    if(sai) return void loi.push([so,sai]);
    // Hai dòng cùng người, ngày, LSX hoặc công việc mà khác giờ: giữ dòng đầu, báo lỗi dòng sau
    const k=[d,x.msnv,hoa(gt)].join('|'), truoc=gap.get(k);
    if(truoc&&truoc.gio!==bd+kt) return void loi.push([so,`Trùng với dòng ${truoc.so} nhưng khác giờ`]);
    if(!truoc) gap.set(k,{so,gio:bd+kt});
    ds.push({so,bd,kt,ngay:d,msnv:x.msnv,ten:x.ten,viec:theoLSX?SX_:v.ten,lsx:theoLSX?v:'',tieuChi:theoLSX?(sx?sx.tieuChi:''):v.tieuChi});
  });
  if(p.thu){ const k=phanLoai_(ds); return {moi:k.moi.length,trung:k.trung,khac:k.khac.length,chong:k.chong,loi}; }
  const kq=ds.length?ghi_(ds):{luu:0,trung:0,khac:[],chong:[]};
  log(u.msnv,`Import ${theoLSX?'theo LSX':'theo công việc'}: thêm ${kq.luu}, trùng ${kq.trung}, lỗi ${loi.length}, cho ${new Set(ds.map(x=>x.msnv)).size} người`);
  return {luu:kq.luu,trung:kq.trung,khac:kq.khac.length,chong:kq.chong,loi};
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
    // p.dong: [{ten,bd,kt}], ten là LSX (kieu 'lsx', công việc ghi SX_) hoặc công việc (kieu 'viec', LSX trống)
    nhapKQ_(u); ngayDung();
    if(p.ngay>fmt(new Date(),'yyyy-MM-dd')) throw new Error('Không nhập cho ngày tương lai.');
    if(!Array.isArray(p.dong)||!['lsx','viec'].includes(p.kieu)) throw new Error('Ứng dụng đã có bản mới. Tải lại trang bằng Ctrl+F5 rồi nhập lại.');
    if(!p.dong.length||p.dong.length>2000) throw new Error('Chọn từ 1 đến 2.000 mục mỗi lần lưu.');
    const theoLSX=p.kieu==='lsx', xin=[...new Map(p.dong.map(x=>[String(x.ten),x])).values()];
    xin.forEach(x=>{const l=loiGio_(x.bd,x.kt); if(l) throw new Error(`${x.ten}: ${l}.`);});
    const doc=moi=>new Map(theoLSX?keHoach_(p.ngay,moi).map(x=>[x.lsx,x]):viec_(moi).map(x=>[x.ten,x]));
    let dm=doc(false); if(xin.some(x=>!dm.has(String(x.ten)))) dm=doc(true); // bản nhớ tạm thiếu thì đọc lại sheet một lần rồi mới kết luận
    const co=xin.filter(x=>dm.has(String(x.ten))), thieu=xin.filter(x=>!dm.has(String(x.ten))).map(x=>String(x.ten));
    if(!co.length) throw new Error('Các mục đã chọn không còn trong sheet. Bấm Làm mới rồi chọn lại.');
    const sx=theoLSX&&viec_().find(x=>x.ten===SX_);
    const kq=ghi_(co.map(x=>{const t=String(x.ten);return {ngay:p.ngay,msnv:u.msnv,ten:u.ten,bd:x.bd,kt:x.kt,viec:theoLSX?SX_:t,lsx:theoLSX?t:'',tieuChi:theoLSX?(sx?sx.tieuChi:''):dm.get(t).tieuChi};}));
    log(u.msnv,`Lưu ngày ${p.ngay}, ${theoLSX?'theo LSX':'theo công việc'}: thêm ${kq.luu}, trùng ${kq.trung}`);
    return Object.assign(kq,{thieu});
  }
  if(action==='data') return baoCao_(u,ns,p);
  if(action==='nhap') return nhap_(u,ns,p);
  if(action==='cuatoi'){ ngayDung(); return cuaToi_(u,p.ngay); }
  if(action==='gio') return gio_(u,p);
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
    return {msnv:x.msnv,ten:x.ten,admin:x.admin,active:x.active,quyen:x.quyen,vaiTro:vaiTro_(x),to:x.to,coMK:!!x.pass};});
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
    const quyen=p.quyen.filter(q=>QUYEN_.includes(q)), to=p.to===undefined?t.to:safe(p.to);
    const vt=['Admin','Quản lý','Leader','User'].includes(p.vaiTro)?p.vaiTro:p.admin?'Admin':vaiTro_(t); // trang mở từ bản cũ chỉ gửi admin
    if(to!==t.to&&s.getRange('J1').getValue()!=='TO') throw new Error('Chưa có cột TO. Chủ file chạy hàm nangCap trong Apps Script trước.');
    if(vt==='Admin'&&!u.admin) throw new Error('Chỉ Admin cấp được vai trò Admin.');
    const ta=(v,active,q,o)=>`${v}, ${active?'Đang dùng':'Khóa'}, quyền: ${q.join(',')||'không'}, tổ: ${o||'không'}`;
    s.getRange(t.row,6,1,3).setValues([[vt,p.active?'Đang dùng':'Khóa',quyen.join(',')]]);
    if(to!==t.to) s.getRange(t.row,10).setValue(to);
    ghi+=` | trước: ${ta(vaiTro_(t),t.active,t.quyen,t.to)} | sau: ${ta(vt,p.active,quyen,to)}`;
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
