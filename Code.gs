const APP = {
  NAME: 'Desa Pegandekan',
  SESSION_HOURS: 6,
  SHEETS: {
    SETTINGS:['key','value'],
    ADMINS:['id','username','name','role','passwordHash','active','createdAt','updatedAt'],
    NEWS:['id','title','category','excerpt','content','imageId','date','author','status','createdAt'],
    ANNOUNCEMENTS:['id','title','content','date','priority','status','createdAt'],
    AGENDA:['id','title','date','time','location','description','status'],
    STATS:['key','label','value','icon'],
    BUDGET:['id','year','item','budget','realization','source','status'],
    DEVELOPMENT:['id','title','location','budget','progress','imageId','source','description','status'],
    POTENTIAL:['id','name','category','description','imageId','contact','status'],
    GALLERY:['id','title','imageId','date','category','status'],
    REPORTS:['id','ticket','name','category','description','location','imageId','status','createdAt','updatedAt','adminNote'],
    SERVICES:['id','ticket','name','nik','service','description','fileId','status','createdAt','updatedAt','adminNote'],
    CONTACTS:['key','label','value','icon'],
    AUDIT:['id','username','action','target','timestamp','detail']
  }
};

function doGet(e){
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle(APP.NAME+' - Website Resmi')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function include(name){ return HtmlService.createHtmlOutputFromFile(name).getContent(); }

function setupApp(){
  const p=PropertiesService.getScriptProperties();
  let sid=p.getProperty('SPREADSHEET_ID');
  if(!sid){ const ss=SpreadsheetApp.create(APP.NAME+' - Database'); sid=ss.getId(); p.setProperty('SPREADSHEET_ID',sid); }
  let folderId=p.getProperty('DRIVE_FOLDER_ID');
  if(!folderId){ const f=DriveApp.createFolder(APP.NAME+' - Database Files'); folderId=f.getId(); p.setProperty('DRIVE_FOLDER_ID',folderId); }
  const ss=SpreadsheetApp.openById(sid);
  Object.keys(APP.SHEETS).forEach(n=>ensureSheet_(ss,n,APP.SHEETS[n]));
  seedSettings_(); seedStats_(); seedContacts_();
  return {spreadsheetId:sid,folderId:folderId,message:'Setup selesai. Jalankan createFirstAdmin() untuk akun pertama.'};
}
function createFirstAdmin(username,password,name){
  if(!username||!password) throw new Error('Username dan password wajib diisi.');
  const sh=getSheet_('ADMINS');
  if(sh.getLastRow()>1) throw new Error('Admin sudah ada. Buat admin baru dari Dashboard Admin.');
  const now=new Date();
  sh.appendRow([Utilities.getUuid(),username.trim(),name||username,'superadmin',hash_(password),true,now,now]);
  return 'Admin pertama berhasil dibuat: '+username;
}
function ensureSheet_(ss,name,headers){
  let sh=ss.getSheetByName(name); if(!sh) sh=ss.insertSheet(name);
  if(sh.getLastRow()===0) sh.appendRow(headers);
  return sh;
}
function getSheet_(name){ const id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'); if(!id) throw new Error('Jalankan setupApp() terlebih dahulu.'); return SpreadsheetApp.openById(id).getSheetByName(name); }
function rows_(name){ const sh=getSheet_(name), v=sh.getDataRange().getValues(); if(v.length<2)return []; const h=v[0]; return v.slice(1).filter(r=>r.some(x=>x!=='')).map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]]))); }
function append_(name,obj){ const h=APP.SHEETS[name]; getSheet_(name).appendRow(h.map(k=>obj[k]??'')); return obj; }
function findRow_(name,key,value){ const sh=getSheet_(name), vals=sh.getDataRange().getValues(), h=vals[0], idx=h.indexOf(key); for(let i=1;i<vals.length;i++) if(String(vals[i][idx])===String(value)) return {sh,row:i+1,h,vals:vals[i]}; return null; }
function update_(name,key,value,obj){ const x=findRow_(name,key,value); if(!x) throw new Error('Data tidak ditemukan.'); x.h.forEach((k,i)=>{if(Object.prototype.hasOwnProperty.call(obj,k)) x.sh.getRange(x.row,i+1).setValue(obj[k]);}); return true; }
function delete_(name,key,value){ const x=findRow_(name,key,value); if(!x) return false; x.sh.deleteRow(x.row); return true; }
function hash_(s){ const b=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s),Utilities.Charset.UTF_8); return b.map(x=>(x<0?x+256:x).toString(16).padStart(2,'0')).join(''); }

function seedSettings_(){ const sh=getSheet_('SETTINGS'); if(sh.getLastRow()>1)return; [['VILLAGE_NAME','DESA PEGANDEKAN'],['SUBDISTRICT','KECAMATAN KEMANGKON'],['REGENCY','KABUPATEN PURBALINGGA'],['PROVINCE','JAWA TENGAH'],['TAGLINE','Transparan • Melayani • Membangun • Bersama Masyarakat'],['LOGO_DESA_FILE_ID','1ERzqKtHNdojYe03s4j_ZfUEShIh7g_Hm'],['LOGO_URL','https://i.ibb.co.com/yBhBWHPw/pemdes-removebg-preview.png'],['HERO_IMAGE_FILE_ID',''],['ADDRESS','Kantor Desa Pegandekan, Kecamatan Kemangkon, Kabupaten Purbalingga, Jawa Tengah'],['PHONE',''],['WHATSAPP',''],['EMAIL',''],['MAP_URL','']].forEach(r=>sh.appendRow(r)); }
function seedStats_(){ if(getSheet_('STATS').getLastRow()>1)return; [['population','Jumlah Penduduk','0','users'],['kk','Kepala Keluarga','0','home'],['dusun','Dusun','4','map-pin'],['rt','RT','0','users'],['rw','RW','0','users']].forEach(r=>getSheet_('STATS').appendRow(r)); }
function seedContacts_(){ if(getSheet_('CONTACTS').getLastRow()>1)return; [['address','Alamat','','map-pin'],['phone','Telepon','','phone'],['whatsapp','WhatsApp','','message-circle'],['email','Email','','mail'],['map','Google Maps','','map']].forEach(r=>getSheet_('CONTACTS').appendRow(r)); }

function publicData(){
  return {settings:Object.fromEntries(rows_('SETTINGS').map(x=>[x.key,x.value])),stats:rows_('STATS'),news:rows_('NEWS').filter(x=>String(x.status||'').toLowerCase()!=='draft').slice(-6).reverse(),announcements:rows_('ANNOUNCEMENTS').slice(-6).reverse(),agenda:rows_('AGENDA').slice(-6).reverse(),budget:rows_('BUDGET').slice(-10).reverse(),development:rows_('DEVELOPMENT').slice(-6).reverse(),potential:rows_('POTENTIAL').slice(-8).reverse(),gallery:rows_('GALLERY').slice(-9).reverse(),contacts:rows_('CONTACTS')};
}
function login(username,password){
  const a=rows_('ADMINS').find(x=>String(x.username).toLowerCase()===String(username).toLowerCase() && x.active===true);
  if(!a||a.passwordHash!==hash_(password)) throw new Error('Username atau password salah.');
  const token=Utilities.getUuid()+'_'+Utilities.getUuid(); CacheService.getScriptCache().put('sess_'+token,JSON.stringify({id:a.id,username:a.username,name:a.name,role:a.role}),APP.SESSION_HOURS*3600); audit_(a.username,'LOGIN','AUTH','Login berhasil');
  return {token,user:{id:a.id,username:a.username,name:a.name,role:a.role}};
}
function session_(token){ if(!token) throw new Error('Sesi tidak ditemukan.'); const s=CacheService.getScriptCache().get('sess_'+token); if(!s) throw new Error('Sesi berakhir. Silakan login kembali.'); return JSON.parse(s); }
function logout(token){ if(token){ const s=CacheService.getScriptCache().get('sess_'+token); if(s){audit_(JSON.parse(s).username,'LOGOUT','AUTH','Logout');} CacheService.getScriptCache().remove('sess_'+token);} return true; }
function adminData(token){ const u=session_(token); if(!['superadmin','admin','operator'].includes(u.role)) throw new Error('Akses ditolak.'); return {user:u,public:publicData(),admins:u.role==='superadmin'?rows_('ADMINS').map(x=>{delete x.passwordHash;return x;}):[]}; }
function registerAdmin(token,data){ const u=session_(token); if(u.role!=='superadmin') throw new Error('Hanya superadmin yang boleh membuat akun admin.'); if(!data.username||!data.password) throw new Error('Username dan password wajib.'); if(rows_('ADMINS').some(x=>String(x.username).toLowerCase()===String(data.username).toLowerCase())) throw new Error('Username sudah digunakan.'); const id=Utilities.getUuid(); append_('ADMINS',{id,username:data.username.trim(),name:data.name||data.username,role:data.role||'operator',passwordHash:hash_(data.password),active:true,createdAt:new Date(),updatedAt:new Date()}); audit_(u.username,'CREATE','ADMIN',data.username); return true; }
function toggleAdmin(token,id,active){ const u=session_(token); if(u.role!=='superadmin')throw new Error('Akses ditolak.'); update_('ADMINS','id',id,{active:!!active,updatedAt:new Date()}); audit_(u.username,'UPDATE','ADMIN',id); return true; }

function saveContent(token,section,data){ const u=session_(token); if(!['superadmin','admin','operator'].includes(u.role))throw new Error('Akses ditolak.'); const map={news:'NEWS',announcements:'ANNOUNCEMENTS',agenda:'AGENDA',budget:'BUDGET',development:'DEVELOPMENT',potential:'POTENTIAL',gallery:'GALLERY',reports:'REPORTS',services:'SERVICES',stats:'STATS',contacts:'CONTACTS',settings:'SETTINGS'}; const sheet=map[section]; if(!sheet)throw new Error('Section tidak dikenal.');
  const now=new Date(); if(section==='settings'){ update_('SETTINGS','key',data.key,{value:data.value}); }
  else if(data.id && findRow_(sheet,'id',data.id)) update_(sheet,'id',data.id,{...data,updatedAt:now});
  else { if(!data.id)data.id=Utilities.getUuid(); if(sheet==='NEWS')data.createdAt=now; append_(sheet,data); }
  audit_(u.username,'SAVE',sheet,data.id||data.key||''); return true;
}
function removeContent(token,section,id){ const u=session_(token); if(!['superadmin','admin'].includes(u.role))throw new Error('Hanya admin yang boleh menghapus.'); const map={news:'NEWS',announcements:'ANNOUNCEMENTS',agenda:'AGENDA',budget:'BUDGET',development:'DEVELOPMENT',potential:'POTENTIAL',gallery:'GALLERY'}; if(!map[section])throw new Error('Section tidak valid.'); delete_(map[section],'id',id); audit_(u.username,'DELETE',map[section],id); return true; }
function uploadFile(token,base64,fileName,mime){ const u=session_(token); if(!['superadmin','admin','operator'].includes(u.role))throw new Error('Akses ditolak.'); const folder=DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('DRIVE_FOLDER_ID')); const bytes=Utilities.base64Decode(String(base64).split(',').pop()); const file=folder.createFile(Utilities.newBlob(bytes,mime||'application/octet-stream',fileName||('upload_'+Date.now()))); audit_(u.username,'UPLOAD','DRIVE',file.getId()); return {id:file.getId(),name:file.getName()}; }
function fileData(token,fileId){ session_(token); const f=DriveApp.getFileById(fileId); const b=f.getBlob(); return {name:f.getName(),mime:b.getContentType(),data:Utilities.base64Encode(b.getBytes())}; }
function submitReport(data){ const ticket='LP-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd-HHmmss')+'-'+Math.floor(Math.random()*900+100); append_('REPORTS',{id:Utilities.getUuid(),ticket,name:data.name||'Anonim',category:data.category||'Umum',description:data.description||'',location:data.location||'',imageId:data.imageId||'',status:'Diterima',createdAt:new Date(),updatedAt:new Date(),adminNote:''}); return ticket; }
function submitService(data){ const ticket='PGD-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd-HHmmss')+'-'+Math.floor(Math.random()*900+100); append_('SERVICES',{id:Utilities.getUuid(),ticket,name:data.name||'',nik:data.nik||'',service:data.service||'',description:data.description||'',fileId:data.fileId||'',status:'Menunggu',createdAt:new Date(),updatedAt:new Date(),adminNote:''}); return ticket; }
function trackTicket(type,ticket){ const sheet=type==='service'?'SERVICES':'REPORTS'; const x=rows_(sheet).find(r=>String(r.ticket).toUpperCase()===String(ticket).toUpperCase()); if(!x) return null; if(type==='service') return {ticket:x.ticket,name:x.name,service:x.service,status:x.status,createdAt:x.createdAt,updatedAt:x.updatedAt,adminNote:x.adminNote}; return {ticket:x.ticket,name:x.name,category:x.category,location:x.location,status:x.status,createdAt:x.createdAt,updatedAt:x.updatedAt,adminNote:x.adminNote}; }
function getAdminItems(token,section){ const u=session_(token); if(!['superadmin','admin','operator'].includes(u.role))throw new Error('Akses ditolak.'); const map={news:'NEWS',announcements:'ANNOUNCEMENTS',agenda:'AGENDA',budget:'BUDGET',development:'DEVELOPMENT',potential:'POTENTIAL',gallery:'GALLERY',reports:'REPORTS',services:'SERVICES',audit:'AUDIT'}; if(section==='admins'){if(u.role!=='superadmin')throw new Error('Akses ditolak.');return rows_('ADMINS').map(x=>{delete x.passwordHash;return x;});} return rows_(map[section]||'NEWS').slice(-100).reverse(); }
function updateTicket(token,type,id,status,note){ const u=session_(token); if(!['superadmin','admin','operator'].includes(u.role))throw new Error('Akses ditolak.'); const sheet=type==='service'?'SERVICES':'REPORTS'; update_(sheet,'id',id,{status,adminNote:note||'',updatedAt:new Date()}); audit_(u.username,'UPDATE',sheet,id+' -> '+status); return true; }
function audit_(username,action,target,detail){ append_('AUDIT',{id:Utilities.getUuid(),username,action,target,timestamp:new Date(),detail}); }
function publicFileData(fileId){
  if(!fileId) return null;
  const d=publicData();
  const allowed=new Set([d.settings.LOGO_DESA_FILE_ID,d.settings.LOGO_PEMDA_FILE_ID,d.settings.HERO_IMAGE_FILE_ID]);
  ['news','development','potential','gallery'].forEach(k=>(d[k]||[]).forEach(x=>{if(x.imageId)allowed.add(String(x.imageId));}));
  if(!allowed.has(String(fileId))) throw new Error('File publik tidak terdaftar.');
  const f=DriveApp.getFileById(fileId), b=f.getBlob(); return {mime:b.getContentType(),data:Utilities.base64Encode(b.getBytes())};
}

function updateSettings(token,data){ const u=session_(token); if(!['superadmin','admin'].includes(u.role)) throw new Error('Hanya admin yang boleh mengubah pengaturan.'); const sh=getSheet_('SETTINGS'); Object.keys(data||{}).forEach(k=>{const x=findRow_('SETTINGS','key',k); if(x) x.sh.getRange(x.row,2).setValue(data[k]);}); audit_(u.username,'UPDATE','SETTINGS','Website settings'); return publicData().settings; }
