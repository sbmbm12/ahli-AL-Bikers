// AL BIKERS Membership System - backend
// URL GitHub Pages anda, mesti berakhir dengan /
const SITE='https://NAMA-ANDA.github.io/albikers/';
const P = PropertiesService.getScriptProperties();
const DEF = {
  org:'Geng Bikers Anggun Lumayan', tagline:'SATU KOMUNITI, SATU KELUARGA, SATU SEMANGAT.',
  autoApprove:false, prefix:'ALBIKERS', adminContact:'',
  subject:'TAHNIAH! PENDAFTARAN KEAHLIAN GENG BIKERS ANGGUN LUMAYAN BERJAYA',
  email:'Assalamualaikum dan Salam Geng Bikers!\n\nTahniah! Pendaftaran anda telah berjaya.\n\nNama: {nama}\nNo. Keahlian: {no}\nStatus: AKTIF\n\nSelamat datang ke keluarga besar kami.',
  // kedudukan dalam % saiz kad
  card:{photo:{x:6.6,y:41.3,w:21.4,h:42.8}, name:{x:51,y:50.3,w:44,h:9.3}, no:{x:51,y:64.6,w:44,h:9.4}, font:13, color:'#000000'},
  fields:[
    {key:'rumah',label:'No. Rumah',type:'text',req:true},
    {key:'telefon',label:'No. Telefon',type:'tel',req:true},
    {key:'jantina',label:'Jantina',type:'select',options:'Lelaki,Perempuan',req:true},
    {key:'saiz',label:'Saiz baju',type:'select',options:'XS,S,M,L,XL,2XL,3XL,4XL,5XL',req:true},
    {key:'waris',label:'Nama waris',type:'text',req:true}]
};

// Jalankan SEKALI dari editor. Tukar e-mel dan kata laluan dahulu.
function setup(){
  if(P.getProperty('SS')) throw new Error('Setup sudah dibuat');
  const email='admin@contoh.com', pass='TukarSaya#2026';
  const root=DriveApp.createFolder('AL_BIKERS_SYSTEM');
  P.setProperty('PHOTOS',root.createFolder('01_MEMBER_PHOTOS').getId());
  P.setProperty('CARDS',root.createFolder('02_MEMBERSHIP_CARDS').getId());
  P.setProperty('TPLDIR',root.createFolder('03_CARD_TEMPLATES').getId());
  const ss=SpreadsheetApp.create('AL_BIKERS_DB');
  DriveApp.getFileById(ss.getId()).moveTo(root);
  ss.getSheets()[0].setName('MEMBERS').appendRow(['id','no','name','email','status','date','photo','card','data']);
  ss.insertSheet('USERS').appendRow(['email','name','salt','hash','role','status']);
  ss.insertSheet('AUDIT_LOG').appendRow(['time','user','action']);
  P.setProperty('SS',ss.getId());
  const sl=SlidesApp.create('TEMPLATE_KAD');
  DriveApp.getFileById(sl.getId()).moveTo(root);
  P.setProperty('SLIDE',sl.getId());
  addUser_(email,'Superadmin',pass,'SUPERADMIN');
}

function doPost(e){
  let out;
  try{const q=JSON.parse(e.postData.contents); out={result:api(q.action,q.token,q.data)};}
  catch(err){out={error:err.message};}
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
const cfg_=()=>Object.assign({},DEF,JSON.parse(P.getProperty('CFG')||'{}'));
const sh_=n=>SpreadsheetApp.openById(P.getProperty('SS')).getSheetByName(n);
const safe_=v=>typeof v==='string'?"'"+v:v;
function rows_(n){
  const [h,...r]=sh_(n).getDataRange().getValues();
  return r.map((x,i)=>Object.assign({_row:i+2},Object.fromEntries(h.map((k,j)=>[k,x[j]]))));
}
function set_(n,row,key,val){
  const s=sh_(n), h=s.getRange(1,1,1,s.getLastColumn()).getValues()[0];
  s.getRange(row,h.indexOf(key)+1).setValue(safe_(val));
}
function hash_(pass,salt){
  let h=salt+pass;
  for(let i=0;i<500;i++) h=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,h+salt));
  return h;
}
function addUser_(email,name,pass,role){
  email=String(email).trim().toLowerCase();
  if(!/^\S+@\S+\.\S+$/.test(email)) throw new Error('E-mel tidak sah');
  if(String(pass).length<8) throw new Error('Kata laluan minimum 8 aksara');
  if(rows_('USERS').some(u=>u.email===email)) throw new Error('E-mel sudah berdaftar');
  const salt=Utilities.getUuid();
  sh_('USERS').appendRow([email,name,salt,hash_(pass,salt),role,'AKTIF'].map(safe_));
}
function auth_(token,roles){
  const e=token&&CacheService.getScriptCache().get(token);
  const u=e&&rows_('USERS').find(x=>x.email===e&&x.status==='AKTIF');
  if(!u) throw new Error('Sesi tamat. Sila log masuk semula.');
  if(roles&&!roles.includes(u.role)) throw new Error('Tiada kebenaran');
  return u;
}
const log_=(user,action)=>sh_('AUDIT_LOG').appendRow([new Date(),user,action].map(safe_));
const member_=id=>{const m=rows_('MEMBERS').find(x=>x.id===id); if(!m) throw new Error('Rekod tiada'); return m;};

// Satu-satunya pintu masuk dari browser
function api(action,token,d){
  d=d||{};
  const STAFF=['SUPERADMIN','ADMIN'], SUPER=['SUPERADMIN'];
  if(action==='config'){
    const c=cfg_(); return {org:c.org,tagline:c.tagline,fields:c.fields};
  }
  if(action==='register') return register_(d);
  if(action==='login'){
    const email=String(d.email).trim().toLowerCase(), cache=CacheService.getScriptCache();
    const tries=Number(cache.get('try'+email)||0);
    if(tries>=5) throw new Error('Terlalu banyak cubaan. Cuba lagi selepas 15 minit.');
    const u=rows_('USERS').find(x=>x.email===email&&x.status==='AKTIF');
    if(!u||hash_(d.pass,u.salt)!==u.hash){cache.put('try'+email,String(tries+1),900); throw new Error('E-mel atau kata laluan salah');}
    const t=Utilities.getUuid(); cache.put(t,email,21600);
    return {token:t,role:u.role,name:u.name};
  }
  if(action==='logout'){CacheService.getScriptCache().remove(token); return true;}
  const u=auth_(token);
  if(action==='members'){
    const all=rows_('MEMBERS');
    return (STAFF.includes(u.role)?all:all.filter(m=>m.email===u.email))
      .map(m=>({id:m.id,no:m.no,name:m.name,email:m.email,status:m.status,date:String(m.date),data:JSON.parse(m.data||'{}')}));
  }
  if(action==='card'){
    const m=member_(d.id);
    if(!STAFF.includes(u.role)&&m.email!==u.email) throw new Error('Tiada kebenaran');
    if(m.status!=='AKTIF') throw new Error('Keahlian belum aktif');
    const f=m.card?DriveApp.getFileById(m.card):makeCard_(m);
    return {name:m.no+'.pdf',b64:Utilities.base64Encode(f.getBlob().getBytes())};
  }
  auth_(token,STAFF);
  if(action==='status'){
    if(!['AKTIF','DITOLAK','TIDAK AKTIF'].includes(d.status)) throw new Error('Status tidak sah');
    const m=member_(d.id);
    set_('MEMBERS',m._row,'status',d.status); log_(u.email,d.status+' '+m.no);
    if(d.status==='AKTIF') send_(member_(d.id));
    return true;
  }
  if(action==='resend'){
    const m=member_(d.id);
    if(m.status!=='AKTIF') throw new Error('Keahlian belum aktif');
    makeCard_(m); send_(member_(d.id)); return true;
  }
  auth_(token,SUPER);
  if(action==='getSettings') return cfg_();
  if(action==='saveSettings'){
    P.setProperty('CFG',JSON.stringify(d)); log_(u.email,'Kemas kini tetapan'); return true;
  }
  if(action==='template'){
    const f=DriveApp.getFolderById(P.getProperty('TPLDIR')).createFile(blob_(d.image,'template'));
    P.setProperty('TPL',f.getId()); return true;
  }
  if(action==='addAdmin'){addUser_(d.email,d.name,d.pass,'ADMIN'); log_(u.email,'Tambah admin '+d.email); return true;}
  if(action==='disableAdmin'){
    const a=rows_('USERS').find(x=>x.email===String(d.email).trim().toLowerCase()&&x.role==='ADMIN');
    if(!a) throw new Error('Admin tiada');
    set_('USERS',a._row,'status','TIDAK AKTIF'); return true;
  }
  throw new Error('Tindakan tidak dikenali');
}

function blob_(url,name){
  const m=String(url).match(/^data:(image\/(?:jpeg|png|webp));base64,(.+)$/);
  if(!m) throw new Error('Gambar JPG/PNG/WEBP sahaja');
  const bytes=Utilities.base64Decode(m[2]);
  if(bytes.length>5*1024*1024) throw new Error('Gambar melebihi 5MB');
  return Utilities.newBlob(bytes,m[1],name);
}

function register_(d){
  const c=cfg_(), data={};
  if(!String(d.name||'').trim()) throw new Error('Nama wajib diisi');
  if(!d.consent) throw new Error('Sila beri persetujuan');
  c.fields.forEach(f=>{
    const v=String((d.data||{})[f.key]||'').trim().slice(0,200);
    if(f.req&&!v) throw new Error(f.label+' wajib diisi');
    if(v&&f.type==='tel'&&!/^\+?[\d\s-]{9,15}$/.test(v)) throw new Error('No. telefon tidak sah');
    if(v&&f.type==='select'&&!f.options.split(',').map(s=>s.trim()).includes(v)) throw new Error(f.label+' tidak sah');
    data[f.key]=v;
  });
  const photo=blob_(d.photo,'foto');
  const lock=LockService.getScriptLock(); lock.waitLock(30000);
  let id,email=String(d.email).trim().toLowerCase();
  try{
    addUser_(email,d.name.trim(),d.pass,'AHLI');
    const n=Number(P.getProperty('LAST')||0)+1; P.setProperty('LAST',String(n));
    const no=c.prefix+' '+String(n).padStart(6,'0');
    id=Utilities.getUuid();
    const file=DriveApp.getFolderById(P.getProperty('PHOTOS')).createFile(photo.setName(no));
    sh_('MEMBERS').appendRow([id,no,d.name.trim().slice(0,100),email,c.autoApprove?'AKTIF':'BAHARU',new Date(),file.getId(),'',JSON.stringify(data)].map(safe_));
    SpreadsheetApp.flush();
  } finally {lock.releaseLock();}
  const m=member_(id);
  if(c.autoApprove){try{send_(m);}catch(e){log_(email,'E-mel gagal: '+e.message);}}
  return {no:m.no,status:m.status};
}

function makeCard_(m){
  const c=cfg_().card, tpl=P.getProperty('TPL');
  if(!tpl) throw new Error('Muat naik design kad di Tetapan dahulu');
  const copy=DriveApp.getFileById(P.getProperty('SLIDE')).makeCopy(m.no);
  const p=SlidesApp.openById(copy.getId()), s=p.getSlides()[0];
  const W=p.getPageWidth(), H=p.getPageHeight();
  s.getPageElements().forEach(e=>e.remove());
  s.insertImage(DriveApp.getFileById(tpl).getBlob(),0,0,W,H);
  const box=b=>[W*b.x/100,H*b.y/100,W*b.w/100,H*b.h/100];
  s.insertImage(DriveApp.getFileById(m.photo).getBlob(),...box(c.photo));
  [[m.name.toUpperCase(),c.name],[m.no,c.no]].forEach(([text,b])=>{
    const sb=s.insertTextBox(text,...box(b));
    sb.setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
    const size=text.length>26?c.font*26/text.length:c.font;
    sb.getText().getTextStyle().setFontSize(size).setBold(true).setForegroundColor(c.color).setFontFamily('Montserrat');
  });
  p.saveAndClose();
  const pdf=DriveApp.getFolderById(P.getProperty('CARDS')).createFile(copy.getAs('application/pdf').setName(m.no+'.pdf'));
  copy.setTrashed(true);
  set_('MEMBERS',m._row,'card',pdf.getId());
  return pdf;
}

function send_(m){
  const c=cfg_(), f=m.card?DriveApp.getFileById(m.card):makeCard_(m);
  const body=c.email.replace(/\{nama\}/g,m.name).replace(/\{no\}/g,m.no)
    +'\n\nPortal ahli: '+SITE+'\nHubungi admin: '+c.adminContact+'\n\n'+c.org;
  MailApp.sendEmail(m.email,c.subject,body,{attachments:[f.getBlob()],name:c.org,
    htmlBody:'<img src="'+SITE+'logo.png" width="300"><br>'+body.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/\n/g,'<br>')});
}
