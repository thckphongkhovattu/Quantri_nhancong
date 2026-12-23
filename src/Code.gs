const TZ='Asia/Ho_Chi_Minh', ADMIN='2208807';
const sh=n=>SpreadsheetApp.getActive().getSheetByName(n);
const rows=n=>sh(n).getDataRange().getValues().slice(1);
const fmt=(d,f)=>Utilities.formatDate(d,TZ,f);
const uid=()=>Utilities.getUuid().replace(/-/g,'');
const QUYEN_=['giaoviec','tongquan','dashboard','xemtatca','import'], SX_='Sản xuất'; // SX_: công việc ghi cho dòng Theo LSX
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
/** Đọc DATA hoặc KE_HOACH (cột B là ngày) trong khoảng ngày: xem cột ngày trước, rồi chỉ đọc đoạn dòng cần. */
function docNgay_(ten,cot,tu,den){
  const s=sh(ten), n=s.getLastRow()-1;
  if(n<1) return [];
  const co=s.getRange(2,2,n,1).getValues().map(r=>{const d=ymd_(r[0]);return d>=tu&&d<=den;});
  const a=co.indexOf(true), b=co.lastIndexOf(true);
  return a<0?[]:s.getRange(a+2,1,b-a+1,cot).getValues().filter((r,i)=>co[a+i]);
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
/** Bỏ dòng đã có trong DATA và dòng lặp trong ds. Chỉ đọc DATA một lần cho cả khoảng ngày. */
function locTrung_(ds){
  if(!ds.length) return [];
  const ngay=ds.map(x=>x.ngay).sort();
  const da=new Set(docNgay_('DATA',7,ngay[0],ngay[ngay.length-1]).map(r=>khoaDong_(ymd_(r[1]),r[2],r[4],r[5])));
  return ds.filter(x=>{const k=khoaDong_(x.ngay,x.msnv,x.viec,x.lsx);return !da.has(k)&&!!da.add(k);});
}
/** Ghi mọi dòng bằng một lần setValues. ds: {ngay,msnv,ten,viec,lsx,tieuChi}. Trả số dòng đã ghi. */
function ghi_(ds){
  const lock=LockService.getScriptLock(), gio=fmt(new Date(),'HH:mm'); lock.waitLock(20000);
  try{
    const s=sh('DATA'), moi=locTrung_(ds), cuoi=s.getLastRow();
    if(moi.length) s.getRange(cuoi+1,1,moi.length,7).setValues(moi.map((x,i)=>
      [cuoi+i,new Date(`${x.ngay}T${gio}:00+07:00`),Number(x.msnv),x.ten,x.viec,x.lsx,x.tieuChi]));
    SpreadsheetApp.flush(); // ghi xong mới mở khóa cho người kế tiếp
    return moi.length;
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
  d.getRange('G1').setValue('TIEU_CHI');
  d.getRange('B:B').setNumberFormat('HH:mm dd/MM/yyyy');
  Logger.log('Mật khẩu tạm của '+ADMIN+': '+temp);
}

/**
 * Nâng cấp Sheet cho vai trò Leader. Chủ file chạy một lần trong trình soạn thảo, chạy lại không sao.
 * Chỉ thêm tiêu đề cột J (TO) của NHAN_SU, và thêm Leader vào danh sách thả xuống của VAI_TRO nếu có.
 */
function nangCap(){
  if(!laChuFile_()) return;
  const ns=sh('NHAN_SU');
  if(ns.getRange('I1').getValue()!=='DOI_MK') throw new Error('Ô I1 của NHAN_SU phải là DOI_MK. Chưa có gì bị đổi.');
  if(ns.getMaxColumns()<10) ns.insertColumnAfter(9);
  if(ns.getRange('J1').getValue()!=='TO'){
    if(ns.getRange(1,10,ns.getMaxRows(),1).getValues().some(r=>r[0]!=='')) throw new Error('Cột J của NHAN_SU đang có dữ liệu khác. Chuyển sang cột khác rồi chạy lại. Chưa có gì bị đổi.');
    ns.getRange(1,10,ns.getMaxRows(),1).setNumberFormat('@'); // giữ tên tổ dạng chữ, "1/2" không thành ngày
    ns.getRange('J1').setValue('TO');
  }
  const o=ns.getRange('F2').getDataValidation();
  if(o&&o.getCriteriaType()===SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST){
    const [ds,hien]=o.getCriteriaValues();
    if(!ds.includes('Leader')) ns.getRange(2,6,ns.getMaxRows()-1,1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(ds.concat('Leader'),hien).setAllowInvalid(o.getAllowInvalid()).build());
  }
  Logger.log('Đã nâng cấp. Điền tên tổ vào cột J (TO) của NHAN_SU.');
}

const to_=s=>String(s||'').trim().toUpperCase(); // so tên tổ không phân biệt hoa thường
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
  const list=docNgay_('DATA',7,p.tu,p.den).filter(r=>r[2]&&(all||xem.has(ma(r[2]))))
    .map(r=>({d:ymd_(r[1]),msnv:ma(r[2]),ten:r[3],viec:r[4],lsx:String(r[5])}));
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
 * Import hàng loạt. p.dong: [[số dòng Excel, ngày, MSNV, LSX hoặc công việc]]. p.thu: chỉ kiểm tra, không ghi.
 * Mọi điều kiện, gồm tổ của từng nhân viên, đều kiểm tra lại ở đây.
 */
function nhap_(u,ns,p){
  need_(u,'giaoviec');
  if(!coImport_(u)) throw new Error('Bạn chưa được cấp quyền import, hoặc chưa được gán tổ.');
  if(!['lsx','viec'].includes(p.kieu)||!Array.isArray(p.dong)||!p.dong.length) throw new Error('File không có dòng dữ liệu nào.');
  if(p.dong.length>2000) throw new Error('Mỗi lần import tối đa 2.000 dòng. Hãy tách file.');
  const homNay=fmt(new Date(),'yyyy-MM-dd'), theoLSX=p.kieu==='lsx', hoa=s=>String(s).trim().toUpperCase();
  const nv=new Map(ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);return [x.msnv,x];}));
  const viec=viec_(true), dm=new Map(viec.map(x=>[hoa(x.ten),x])), sx=viec.find(x=>x.ten===SX_);
  const kh=new Map(), ngay=p.dong.map(r=>r[1]).filter(d=>ngayDung_(d)&&d<=homNay).sort();
  if(theoLSX&&ngay.length) docNgay_('KE_HOACH',4,ngay[0],ngay[ngay.length-1]).filter(r=>r[2]).forEach(r=>kh.set(ymd_(r[1])+'|'+hoa(r[2]),String(r[2])));
  const ds=[], loi=[];
  p.dong.forEach(([so,d,m,gt])=>{
    const x=nv.get(ma(m)), v=theoLSX?kh.get(d+'|'+hoa(gt)):dm.get(hoa(gt));
    const sai=!ngayDung_(d)?'Ngày không hợp lệ':d>homNay?'Ngày tương lai':!x?'Không có MSNV '+m:!u.admin&&!cungTo_(u,x)?`MSNV ${m} không thuộc tổ của bạn`
      :!x.active?`Tài khoản ${m} đã khóa`:!v?(theoLSX?`LSX ${gt} không có trong kế hoạch ngày này`:`Không có công việc "${gt}"`):'';
    if(sai) loi.push([so,sai]);
    else ds.push({ngay:d,msnv:x.msnv,ten:x.ten,viec:theoLSX?SX_:v.ten,lsx:theoLSX?v:'',tieuChi:theoLSX?(sx?sx.tieuChi:''):v.tieuChi});
  });
  if(p.thu){ const moi=locTrung_(ds).length; return {moi,trung:ds.length-moi,loi}; }
  const luu=ds.length?ghi_(ds):0;
  log(u.msnv,`Import ${theoLSX?'theo LSX':'theo công việc'}: ${luu} dòng, ${new Set(ds.map(x=>x.msnv)).size} người, trùng ${ds.length-luu}, lỗi ${loi.length}`);
  return {luu,trung:ds.length-luu,loi};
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
    // kieu 'viec': mỗi công việc một dòng, LSX trống. kieu 'lsx': mỗi LSX một dòng, công việc là SX_.
    // Có cả viec lẫn lsx: trang mở từ bản cũ, ghi mỗi công việc với từng LSX như trước.
    need_(u,'giaoviec'); ngayDung();
    if(p.ngay>fmt(new Date(),'yyyy-MM-dd')) throw new Error('Không nhập cho ngày tương lai.');
    // Có mục không nằm trong bản nhớ tạm thì đọc lại sheet một lần rồi mới kết luận
    const loc=(xin,doc,ten)=>{const ds=[...new Set([].concat(xin||[]))], tim=moi=>{const m=new Map(doc(moi).map(x=>[x[ten],x]));return ds.filter(x=>m.has(x)).map(x=>m.get(x));};
      const co=tim(false); return co.length<ds.length?tim(true):co;};
    const khongLSX=p.kieu==='viec', chiLSX=p.kieu==='lsx'&&!p.viec;
    const viec=chiLSX?[viec_().find(x=>x.ten===SX_)||{ten:SX_,tieuChi:''}]:loc(p.viec,viec_,'ten');
    const lsx=khongLSX?['']:loc(p.lsx,moi=>keHoach_(p.ngay,moi),'lsx').map(x=>x.lsx);
    if(!viec.length||!lsx.length) throw new Error(khongLSX?'Chọn ít nhất một công việc.':chiLSX?'Chọn ít nhất một LSX.':'Chọn ít nhất một công việc và một LSX.');
    const thieu=[].concat(p.viec||[],khongLSX?[]:p.lsx||[]).filter(x=>!viec.some(v=>v.ten===x)&&!lsx.includes(x)); // đã bị xóa khỏi sheet
    const chon=viec.flatMap(v=>lsx.map(x=>({ngay:p.ngay,msnv:u.msnv,ten:u.ten,viec:v.ten,lsx:x,tieuChi:v.tieuChi})));
    const luu=ghi_(chon);
    log(u.msnv,`Lưu ${luu} dòng ngày ${p.ngay}`+(khongLSX?' (không LSX)':''));
    return {luu,trung:chon.length-luu,thieu};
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
