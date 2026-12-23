const TZ='Asia/Ho_Chi_Minh', ADMIN='2208807';
const sh=n=>SpreadsheetApp.getActive().getSheetByName(n);
const rows=n=>sh(n).getDataRange().getValues().slice(1);
const fmt=(d,f)=>Utilities.formatDate(d,TZ,f);
const uid=()=>Utilities.getUuid().replace(/-/g,'');
const QUYEN_=['giaoviec','tongquan','dashboard','xemtatca','import'], SX_='Sản xuất', COT_GIO_=['BAT_DAU','KET_THUC','SO_PHUT']; // SX_: công việc ghi cho dòng Theo LSX; COT_GIO_: cột H, I, J của DATA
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
/** Đọc DATA hoặc KE_HOACH (cột B là ngày) trong khoảng ngày: xem cột ngày trước, rồi chỉ đọc đoạn dòng cần.
 * Sheet chưa đủ cột thì đọc số cột đang có. */
function docNgay_(ten,cot,tu,den){
  const s=sh(ten), n=s.getLastRow()-1;
  if(n<1) return [];
  const co=s.getRange(2,2,n,1).getValues().map(r=>{const d=ymd_(r[0]);return d>=tu&&d<=den;});
  const a=co.indexOf(true), b=co.lastIndexOf(true);
  return a<0?[]:s.getRange(a+2,1,b-a+1,Math.min(cot,s.getMaxColumns())).getValues().filter((r,i)=>co[a+i]);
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
const keHoach_=(d,moi)=>nho_('dm_kh_'+d,moi,()=>docNgay_('KE_HOACH',4,d,d).filter(r=>r[2]).map(r=>({lsx:String(r[2]),moTa:String(r[3])})));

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
 * Thêm cột J (TO) của NHAN_SU, cột H, I, J (giờ) của DATA, và Leader trong danh sách thả xuống của VAI_TRO nếu có.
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
    if(!ds.includes('Leader')) ns.getRange(2,6,ns.getMaxRows()-1,1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(ds.concat('Leader'),hien).setAllowInvalid(o.getAllowInvalid()).build());
  }
  Logger.log(`Đã nâng cấp. NHAN_SU: ${canTo?'thêm cột TO':'đã có cột TO'}. DATA: ${canGio?'thêm cột giờ':'đã có cột giờ'}.`);
}

const to_=s=>String(s||'').normalize('NFC').trim().toUpperCase(); // so tên tổ không phân biệt hoa thường
// Chưa có mật khẩu: đăng nhập lần đầu bằng MSNV và phải đổi ngay
const taiKhoan=(r,row)=>({row,msnv:ma(r[1]),ten:r[2],pass:String(r[3]),admin:r[5]==='Admin',leader:r[5]==='Leader',active:r[6]!=='Khóa',
  quyen:String(r[7]).split(',').filter(String),doiMK:!!r[8]||!r[3],to:String(r[9]||'').trim()});
const vaiTro_=u=>u.admin?'Admin':u.leader?'Leader':'User';
const coImport_=u=>u.admin||(u.leader&&u.quyen.includes('import')&&!!u.to);
const cungTo_=(u,x)=>!!u.to&&to_(u.to)===to_(x.to);
const need_=(u,q)=>{if(!u.admin&&!u.quyen.includes(q)) throw new Error('Bạn chưa được cấp quyền này.');};
/** Báo cáo: Admin và người có xemtatca xem mọi người, Leader xem tổ mình, còn lại xem chính mình. */
function baoCao_(u,ns,p){
  if(!['tongquan','dashboard'].includes(p.view)) throw new Error('Yêu cầu không hợp lệ.');
  need_(u,p.view);
  const all=u.admin||u.quyen.includes('xemtatca');
  const nhom=ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>all||x.msnv===u.msnv||(u.leader&&cungTo_(u,x)));
  const xem=new Set(nhom.map(x=>x.msnv));
  const list=docNgay_('DATA',10,p.tu,p.den).filter(r=>r[2]&&(all||xem.has(ma(r[2]))))
    .map(r=>({d:ymd_(r[1]),msnv:ma(r[2]),ten:r[3],viec:String(r[4]),lsx:String(r[5]),bd:gioO_(r[7]),kt:gioO_(r[8])}));
  return {list,tong:nhom.filter(x=>x.active).length};
}
const form_=(u,p)=>{need_(u,'giaoviec');return {viec:viec_(p.moi),lsx:keHoach_(p.ngay,p.moi)};};
/** Dữ liệu màn hình đầu tiên, trả kèm lúc đăng nhập để bớt một lượt gọi. Lỗi thì bỏ qua, trang tự gọi lại. */
function manDau_(u,ns){
  try{
    const ngay=fmt(new Date(),'yyyy-MM-dd'), view=['dashboard','tongquan'].find(q=>u.admin||u.quyen.includes(q));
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
  need_(u,'giaoviec');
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
    const sai=!ngayDung_(d)?'Ngày không hợp lệ':d>homNay?'Ngày tương lai':!x?'Không có MSNV '+m:!u.admin&&!cungTo_(u,x)?`MSNV ${m} không thuộc tổ của bạn`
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
const pub=u=>({msnv:u.msnv,ten:u.ten,admin:u.admin,vaiTro:vaiTro_(u),to:u.to,coImport:coImport_(u),quyen:u.quyen,doiMK:u.doiMK,homNay:fmt(new Date(),'yyyy-MM-dd')});

/** tb: mã thiết bị đã từng đăng nhập đúng. Thiết bị quen đếm lần sai riêng, nên người khác nhập sai không chặn được nó. */
function login(msnv,pass,tb){
  const c=CacheService.getScriptCache(), ns=rows('NHAN_SU'), u=find_(msnv,ns), muoi=String(tb||'').split('$')[0];
  const quen=!!(u&&u.pass&&muoi&&hash_(u.pass,muoi)===tb);
  const k='fail'+ma(msnv)+(quen?'_'+muoi:''), n=Number(c.get(k)||0);
  if(n>=5) throw new Error('Sai quá 5 lần. Thử lại sau 10 phút.');
  // Chưa có mật khẩu: nhận chính MSNV. Không áp dụng cho Admin, để tài khoản quản trị không bị bỏ ngỏ.
  const dung=u&&u.active&&(u.pass?hash_(pass,u.pass.split('$')[0])===u.pass:!u.admin&&ma(pass)===u.msnv);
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
  if(!u||!u.active||(!u.pass&&u.admin)||phien(u.msnv,u.pass)!==id) throw new Error('Phiên đã hết. Tải lại trang để đăng nhập.');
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
    need_(u,'giaoviec'); ngayDung();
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
  if(action==='nhom'){ // danh sách nhân viên cho file mẫu
    if(!coImport_(u)) throw new Error('Bạn chưa được cấp quyền import, hoặc chưa được gán tổ.');
    return ns.filter(r=>r[1]).map(r=>taiKhoan(r)).filter(x=>x.active&&(u.admin||cungTo_(u,x))).map(x=>({msnv:x.msnv,ten:x.ten}));
  }
  if(!u.admin) throw new Error('Chỉ Admin được phân quyền.');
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
  let temp='', ghi=action+' '+t.msnv;
  if(action==='capMK'){ temp=uid().slice(0,8); s.getRange(t.row,4).setValue(hash_(temp)); s.getRange(t.row,9).setValue(1); }
  if(action==='sua'){
    const quyen=p.quyen.filter(q=>QUYEN_.includes(q)), to=p.to===undefined?t.to:safe(p.to);
    const vt=['Admin','Leader','User'].includes(p.vaiTro)?p.vaiTro:p.admin?'Admin':t.leader?'Leader':'User'; // trang mở từ bản cũ chỉ gửi admin
    if(to!==t.to&&s.getRange('J1').getValue()!=='TO') throw new Error('Chưa có cột TO. Chủ file chạy hàm nangCap trong Apps Script trước.');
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
