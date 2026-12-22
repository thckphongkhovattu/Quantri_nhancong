const TZ='Asia/Ho_Chi_Minh', ADMIN='2208807';
const sh=n=>SpreadsheetApp.getActive().getSheetByName(n);
const rows=n=>sh(n).getDataRange().getValues().slice(1);
const fmt=(d,f)=>Utilities.formatDate(d,TZ,f);
const uid=()=>Utilities.getUuid().replace(/-/g,'');
const safe=s=>String(s).trim().replace(/^[=+\-@]+/,'');
function ymd(v){
  if(v instanceof Date) return fmt(v,'yyyy-MM-dd');
  const m=String(v).match(/(\d{1,2})[\/:-](\d{1,2})[\/:-](\d{4})/);
  return m?`${m[3]}-${('0'+m[2]).slice(-2)}-${('0'+m[1]).slice(-2)}`:'';
}
function hash(p,salt){
  salt=salt||uid(); let h=salt+p;
  for(let i=0;i<200;i++) h=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,h+salt,Utilities.Charset.UTF_8));
  return salt+'$'+h;
}
const log=(msnv,a)=>sh('LOG').appendRow([new Date(),msnv,a]);

function doGet(){
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Hệ thống giao việc')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

/** Chạy 1 lần trong trình soạn thảo. Mật khẩu tạm của Admin xem ở Nhật ký thực thi. */
function setup(){
  const ns=sh('NHAN_SU');
  if(rows('NHAN_SU').some(r=>r[3])) return;
  SpreadsheetApp.getActive().setSpreadsheetTimeZone(TZ);
  const people=new Map();
  rows('NHAN_SU').filter(r=>r[1]).forEach(r=>people.set(String(r[1]),r[2]));
  if(sh('GHC')) rows('GHC').forEach(r=>{if(/^\d{7,8}$/.test(String(r[4]))) people.set(String(r[4]),r[5]);});
  if(!people.has(ADMIN)) people.set(ADMIN,'Nguyễn Sinh Tuấn');
  const temp=uid().slice(0,8);
  const out=[...people].map(([m,t],i)=>[i+1,Number(m),t,m===ADMIN?hash(temp):'',new Date(),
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

function find(msnv){
  const i=rows('NHAN_SU').findIndex(r=>String(r[1])===String(msnv));
  if(i<0) return null;
  const r=sh('NHAN_SU').getRange(i+2,1,1,9).getValues()[0];
  return {row:i+2,msnv:String(r[1]),ten:r[2],pass:r[3],admin:r[5]==='Admin',active:r[6]!=='Khóa',
    quyen:String(r[7]).split(',').filter(String),doiMK:!!r[8]};
}
const pub=u=>({msnv:u.msnv,ten:u.ten,admin:u.admin,quyen:u.quyen,doiMK:u.doiMK,homNay:fmt(new Date(),'yyyy-MM-dd')});

function login(msnv,pass){
  const c=CacheService.getScriptCache(), k='fail'+msnv, n=Number(c.get(k)||0);
  if(n>=5) throw new Error('Sai quá 5 lần. Thử lại sau 10 phút.');
  const u=find(msnv);
  if(!u||!u.active||!u.pass||hash(pass,u.pass.split('$')[0])!==u.pass){
    c.put(k,String(n+1),600); throw new Error('Sai MSNV, mật khẩu hoặc tài khoản đã khóa.');
  }
  const token=uid(); c.put(token,u.msnv,21600); c.remove(k); log(u.msnv,'Đăng nhập');
  return {token,user:pub(u)};
}

function api(token,action,p){
  const id=CacheService.getScriptCache().get(token), u=id&&find(id);
  if(!u||!u.active) throw new Error('Phiên đã hết. Tải lại trang để đăng nhập.');
  if(action==='doiMK'){
    if(String(p.moi).length<6) throw new Error('Mật khẩu cần ít nhất 6 ký tự.');
    if(hash(p.cu,u.pass.split('$')[0])!==u.pass) throw new Error('Mật khẩu cũ không đúng.');
    sh('NHAN_SU').getRange(u.row,4).setValue(hash(p.moi));
    sh('NHAN_SU').getRange(u.row,9).setValue('');
    log(u.msnv,'Đổi mật khẩu'); return true;
  }
  if(u.doiMK) throw new Error('Cần đổi mật khẩu tạm trước.');
  const need=q=>{if(!u.admin&&!u.quyen.includes(q)) throw new Error('Bạn chưa được cấp quyền này.');};
  const viec=()=>rows('CONG_VIEC').filter(r=>r[1]).map(r=>({ten:String(r[1]),tieuChi:String(r[2])}));
  const keHoach=d=>rows('KE_HOACH').filter(r=>r[2]&&ymd(r[1])===d).map(r=>({lsx:String(r[2]),moTa:String(r[3])}));

  if(action==='form'){ need('giaoviec'); return {viec:viec(),lsx:keHoach(p.ngay)}; }
  if(action==='luu'){
    need('giaoviec');
    if(p.ngay>fmt(new Date(),'yyyy-MM-dd')) throw new Error('Không nhập cho ngày tương lai.');
    const v=viec().find(x=>x.ten===p.viec), co=keHoach(p.ngay).map(x=>x.lsx);
    const chon=[...new Set(p.lsx)].filter(x=>co.includes(x));
    if(!v||!chon.length) throw new Error('Chọn công việc và ít nhất một LSX.');
    const lock=LockService.getScriptLock(); lock.waitLock(20000);
    try{
      const s=sh('DATA'), cu=rows('DATA');
      const da=cu.filter(r=>String(r[2])===u.msnv&&r[4]===v.ten&&ymd(r[1])===p.ngay).map(r=>String(r[5]));
      const when=Utilities.parseDate(p.ngay+' '+fmt(new Date(),'HH:mm'),TZ,'yyyy-MM-dd HH:mm');
      const moi=chon.filter(x=>!da.includes(x))
        .map((x,i)=>[s.getLastRow()+i,when,Number(u.msnv),u.ten,v.ten,x,v.tieuChi]);
      if(moi.length) s.getRange(s.getLastRow()+1,1,moi.length,7).setValues(moi);
      log(u.msnv,`Lưu ${moi.length} LSX ngày ${p.ngay}`);
      return {luu:moi.length,trung:chon.length-moi.length};
    } finally { lock.releaseLock(); }
  }
  if(action==='data'){
    need(p.view);
    const all=u.admin||u.quyen.includes('xemtatca');
    const list=rows('DATA').filter(r=>r[2]&&(all||String(r[2])===u.msnv))
      .map(r=>({d:ymd(r[1]),msnv:String(r[2]),ten:r[3],viec:r[4],lsx:String(r[5])}))
      .filter(x=>x.d>=p.tu&&x.d<=p.den);
    const tong=all?rows('NHAN_SU').filter(r=>r[1]&&r[6]!=='Khóa').length:1;
    return {list,tong};
  }
  if(!u.admin) throw new Error('Chỉ Admin được phân quyền.');
  if(action==='users') return rows('NHAN_SU').filter(r=>r[1]).map(r=>{const x=find(r[1]);
    return {msnv:x.msnv,ten:x.ten,admin:x.admin,active:x.active,quyen:x.quyen};});
  const s=sh('NHAN_SU');
  if(action==='them'){
    if(!/^\d{7,8}$/.test(p.msnv)||!safe(p.ten)) throw new Error('MSNV gồm 7–8 số, họ tên không để trống.');
    if(find(p.msnv)) throw new Error('MSNV đã có.');
    s.appendRow([s.getLastRow(),Number(p.msnv),safe(p.ten),'',new Date(),'User','Đang dùng','giaoviec,tongquan','']);
    log(u.msnv,'Thêm '+p.msnv); return true;
  }
  const t=find(p.msnv); if(!t) throw new Error('Không tìm thấy tài khoản.');
  if(t.msnv===u.msnv) throw new Error('Không tự sửa tài khoản của mình ở đây.');
  let temp='';
  if(action==='capMK'){ temp=uid().slice(0,8); s.getRange(t.row,4).setValue(hash(temp)); s.getRange(t.row,9).setValue(1); }
  if(action==='sua'){
    s.getRange(t.row,6,1,3).setValues([[p.admin?'Admin':'User',p.active?'Đang dùng':'Khóa',
      p.quyen.filter(q=>['giaoviec','tongquan','dashboard','xemtatca'].includes(q)).join(',')]]);
  }
  log(u.msnv,action+' '+t.msnv); return {temp};
}
function capLaiMatKhauAdmin(){
  // Chỉ chủ file chạy được, người dùng web không gọi được
  const me=Session.getEffectiveUser().getEmail();
  if(Session.getActiveUser().getEmail()!==me) return;

  const ns=sh('NHAN_SU');
  if(ns.getRange('I1').getValue()!=='DOI_MK'){   // setup chưa chạy xong
    if(ns.getLastRow()>1) ns.getRange(2,4,ns.getLastRow()-1,1).clearContent();
    setup();
    return;
  }
  const u=find(ADMIN);
  if(!u){ Logger.log('Không thấy MSNV '+ADMIN+' trong NHAN_SU'); return; }
  const temp=uid().slice(0,8);
  ns.getRange(u.row,4).setValue(hash(temp));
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
