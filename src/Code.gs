const TZ='Asia/Ho_Chi_Minh', ADMIN='2208807';
const sh=n=>SpreadsheetApp.getActive().getSheetByName(n);
const rows=n=>sh(n).getDataRange().getValues().slice(1);
const fmt=(d,f)=>Utilities.formatDate(d,TZ,f);
const uid=()=>Utilities.getUuid().replace(/-/g,'');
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
    m===ADMIN?'Admin':'User','Đang dùng',m===ADMIN?'giaoviec,tongquan,dashboard,xemtatca':'giaoviec,tongquan',m===ADMIN?1:'']);
  ns.clearContents();
  ns.getRange(1,1,1,9).setValues([['STT','MSNV','HO_TEN','PASS','THOIGIAN_TAO','VAI_TRO','TRANG_THAI','QUYEN','DOI_MK']]);
  ns.getRange(2,1,out.length,9).setValues(out);
  ns.getRange('E:E').setNumberFormat('HH:mm dd/MM/yyyy');
  const d=sh('DATA');
  if(!rows('DATA').some(r=>r[2]) && d.getLastRow()>1) d.getRange(2,1,d.getLastRow()-1,d.getMaxColumns()).clearContent();
  d.getRange('G1').setValue('TIEU_CHI');
  d.getRange('B:B').setNumberFormat('HH:mm dd/MM/yyyy');
  Logger.log('Mật khẩu tạm của '+ADMIN+': '+temp);
}

const taiKhoan=(r,row)=>({row,msnv:ma(r[1]),ten:r[2],pass:String(r[3]),admin:r[5]==='Admin',active:r[6]!=='Khóa',
  quyen:String(r[7]).split(',').filter(String),doiMK:!!r[8]});
function find_(msnv,all=rows('NHAN_SU')){
  const i=all.findIndex(r=>ma(r[1])===ma(msnv));
  return i<0?null:taiKhoan(all[i],i+2);
}
const pub=u=>({msnv:u.msnv,ten:u.ten,admin:u.admin,quyen:u.quyen,doiMK:u.doiMK,homNay:fmt(new Date(),'yyyy-MM-dd')});

/** tb: mã thiết bị đã từng đăng nhập đúng. Thiết bị quen đếm lần sai riêng, nên người khác nhập sai không chặn được nó. */
function login(msnv,pass,tb){
  const c=CacheService.getScriptCache(), u=find_(msnv), muoi=String(tb||'').split('$')[0];
  const quen=!!(u&&u.pass&&muoi&&hash_(u.pass,muoi)===tb);
  const k='fail'+ma(msnv)+(quen?'_'+muoi:''), n=Number(c.get(k)||0);
  if(n>=5) throw new Error('Sai quá 5 lần. Thử lại sau 10 phút.');
  if(!u||!u.active||!u.pass||hash_(pass,u.pass.split('$')[0])!==u.pass){
    c.put(k,String(n+1),600); throw new Error('Sai MSNV, mật khẩu hoặc tài khoản đã khóa.');
  }
  const token=uid(); c.put(token,phien(u.msnv,u.pass),21600); c.remove(k); log(u.msnv,'Đăng nhập');
  return {token,user:pub(u),tb:quen?tb:hash_(u.pass,uid())};
}

function api(token,action,p){
  const c=CacheService.getScriptCache(), id=c.get(token);
  if(action==='thoat'){ if(id&&id.includes('|')) c.remove(token); return true; } // chỉ xóa phiên, không xóa bộ đếm nhập sai
  const ns=id?rows('NHAN_SU'):[], u=id&&find_(id.split('|')[0],ns); // đọc NHAN_SU một lần cho cả yêu cầu
  if(!u||!u.active||!u.pass||phien(u.msnv,u.pass)!==id) throw new Error('Phiên đã hết. Tải lại trang để đăng nhập.');
  if(action==='doiMK'){
    if(String(p.moi).length<6) throw new Error('Mật khẩu cần ít nhất 6 ký tự.');
    if(hash_(p.cu,u.pass.split('$')[0])!==u.pass) throw new Error('Mật khẩu cũ không đúng.');
    const moi=hash_(p.moi);
    sh('NHAN_SU').getRange(u.row,4).setValue(moi);
    sh('NHAN_SU').getRange(u.row,9).setValue('');
    c.put(token,phien(u.msnv,moi),21600); // giữ phiên đang dùng, các phiên khác hết hiệu lực
    log(u.msnv,'Đổi mật khẩu'); return true;
  }
  if(u.doiMK) throw new Error('Cần đổi mật khẩu tạm trước.');
  const need=q=>{if(!u.admin&&!u.quyen.includes(q)) throw new Error('Bạn chưa được cấp quyền này.');};
  const ngayDung=()=>{if(!/^\d{4}-\d{2}-\d{2}$/.test(p.ngay)||isNaN(new Date(p.ngay))||new Date(p.ngay).toISOString().slice(0,10)!==p.ngay) throw new Error('Ngày không hợp lệ.');};

  if(action==='form'){ need('giaoviec'); ngayDung(); return {viec:viec_(p.moi),lsx:keHoach_(p.ngay,p.moi)}; }
  if(action==='luu'){
    // kieu 'viec': chỉ ghi công việc, cột LSX để trống. Còn lại: mỗi công việc đã chọn ghi với từng LSX đã chọn.
    need('giaoviec'); ngayDung();
    if(p.ngay>fmt(new Date(),'yyyy-MM-dd')) throw new Error('Không nhập cho ngày tương lai.');
    // Có mục không nằm trong bản nhớ tạm thì đọc lại sheet một lần rồi mới kết luận
    const loc=(xin,doc,ten)=>{const ds=[...new Set([].concat(xin||[]))], tim=moi=>{const m=new Map(doc(moi).map(x=>[x[ten],x]));return ds.filter(x=>m.has(x)).map(x=>m.get(x));};
      const co=tim(false); return co.length<ds.length?tim(true):co;};
    const viec=loc(p.viec,viec_,'ten'), khongLSX=p.kieu==='viec';
    const lsx=khongLSX?['']:loc(p.lsx,moi=>keHoach_(p.ngay,moi),'lsx').map(x=>x.lsx);
    if(!viec.length||!lsx.length) throw new Error(khongLSX?'Chọn ít nhất một công việc.':'Chọn ít nhất một công việc và một LSX.');
    const thieu=[].concat(p.viec||[],khongLSX?[]:p.lsx||[]).filter(x=>!viec.some(v=>v.ten===x)&&!lsx.includes(x)); // đã bị xóa khỏi sheet
    const chon=viec.flatMap(v=>lsx.map(x=>({v,x}))), khoa=(v,x)=>JSON.stringify([v,x]);
    let luu;
    const lock=LockService.getScriptLock(); lock.waitLock(20000);
    try{
      const s=sh('DATA'), cuoi=s.getLastRow();
      const da=new Set(docNgay_('DATA',7,p.ngay,p.ngay).filter(r=>ma(r[2])===u.msnv).map(r=>khoa(String(r[4]),String(r[5]))));
      const when=Utilities.parseDate(p.ngay+' '+fmt(new Date(),'HH:mm'),TZ,'yyyy-MM-dd HH:mm');
      const moi=chon.filter(({v,x})=>!da.has(khoa(v.ten,x)))
        .map(({v,x},i)=>[cuoi+i,when,Number(u.msnv),u.ten,v.ten,x,v.tieuChi]);
      if(moi.length) s.getRange(cuoi+1,1,moi.length,7).setValues(moi);
      SpreadsheetApp.flush(); // ghi xong mới mở khóa cho người kế tiếp
      luu=moi.length;
    } finally { lock.releaseLock(); }
    log(u.msnv,`Lưu ${luu} dòng ngày ${p.ngay}`+(khongLSX?' (không LSX)':''));
    return {luu,trung:chon.length-luu,thieu};
  }
  if(action==='data'){
    need(p.view);
    const all=u.admin||u.quyen.includes('xemtatca');
    const list=docNgay_('DATA',7,p.tu,p.den).filter(r=>r[2]&&(all||ma(r[2])===u.msnv))
      .map(r=>({d:ymd_(r[1]),msnv:ma(r[2]),ten:r[3],viec:r[4],lsx:String(r[5])}));
    const tong=all?ns.filter(r=>r[1]&&r[6]!=='Khóa').length:1;
    return {list,tong};
  }
  if(!u.admin) throw new Error('Chỉ Admin được phân quyền.');
  if(action==='users') return ns.filter(r=>r[1]).map(r=>{const x=taiKhoan(r);
    return {msnv:x.msnv,ten:x.ten,admin:x.admin,active:x.active,quyen:x.quyen};});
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
    const quyen=p.quyen.filter(q=>['giaoviec','tongquan','dashboard','xemtatca'].includes(q));
    const ta=(admin,active,q)=>`${admin?'Admin':'User'}, ${active?'Đang dùng':'Khóa'}, quyền: ${q.join(',')||'không'}`;
    s.getRange(t.row,6,1,3).setValues([[p.admin?'Admin':'User',p.active?'Đang dùng':'Khóa',quyen.join(',')]]);
    ghi+=` | trước: ${ta(t.admin,t.active,t.quyen)} | sau: ${ta(p.admin,p.active,quyen)}`;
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
