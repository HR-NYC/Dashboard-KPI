// Backend Google Apps Script. Database = Google Sheet (share HANYA ke HR).
const DASHBOARD_URL = 'https://hr-nyc.github.io/KPI/'; // sesuaikan dengan link dashboard
const H = {
 Karyawan:['uid','nama','posisi','email','role','tim','password_baru','salt','hash'],
 Target:['id','periode','uid','kode','indikator','tipe','arah','target','bobot','oleh'],
 Pekerjaan:['id','uid','mulai','selesai','jobdesc','hasil','waktu','oleh','status','catatan_review'],
 Output:['id','uid','tanggal','kode','realisasi','total','evidence','catatan','waktu','oleh','status','catatan_review'],
 Evidence:['id','uid','tanggal','kode','judul','link','catatan','waktu','oleh','status','catatan_review'],
 Review:['id','periode','uid','status','komentar','oleh','waktu']};

function setup(){
 const ss=SpreadsheetApp.getActive();
 Object.keys(H).forEach(n=>{const s=ss.getSheetByName(n)||ss.insertSheet(n);
  s.getRange(1,1,s.getMaxRows(),H[n].length).setNumberFormat('@');
  s.getRange(1,1,1,H[n].length).setValues([H[n]]).setFontWeight('bold');});
 const k=ss.getSheetByName('Karyawan');
 if(k.getLastRow()<2){const r=[['cs','CS Input Order Jubelio','karyawan'],['smc','Social Media Coordinator','karyawan'],['gd','Graphic Designer','karyawan'],['pd1','Product Designer 1','karyawan'],['pd2','Product Designer 2','karyawan'],['prd','Production & Restock','karyawan'],['qc','Quality Control','karyawan'],['tarissa','Tarissa (Atasan)','atasan'],['debora','Debora (HR)','hr']].map(x=>[x[0],x[1],x[1],'',x[2]]);
  const tim={cs:'CS',smc:'Marketing',gd:'Marketing',pd1:'Design',pd2:'Design',prd:'Produksi',qc:'QC'};
  k.getRange(2,1,r.length,6).setValues(r.map(x=>[...x,tim[x[0]]||'']));}
}
function read(n){const v=SpreadsheetApp.getActive().getSheetByName(n).getDataRange().getDisplayValues();
 return v.slice(1).map(r=>Object.fromEntries(H[n].map((h,i)=>[h,r[i]])));}
function save(n,o){const s=SpreadsheetApp.getActive().getSheetByName(n);
 const i=read(n).findIndex(x=>x.id===o.id), row=i<0?s.getLastRow()+1:i+2;
 s.getRange(row,1,1,H[n].length).setNumberFormat('@').setValues([H[n].map(h=>String(o[h]??'').replace(/^([=+\-@])/,"'$1"))]);}

// HR: ketik password di kolom password_baru (min. 8 karakter), lalu jalankan fungsi ini.
function kunciPassword(){
 read('Karyawan').filter(u=>u.password_baru.length>=8).forEach(u=>setPw(u,u.password_baru));
}
function hash(pw,salt){let h=salt+pw;
 for(let i=0;i<1000;i++)h=Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,h+salt,Utilities.Charset.UTF_8));
 return 'h'+h;}
function setPw(u,pw){const salt='s'+Utilities.getUuid();
 const s=SpreadsheetApp.getActive().getSheetByName('Karyawan'), row=read('Karyawan').findIndex(x=>x.uid===u.uid)+2;
 s.getRange(row,7,1,3).setValues([['',salt,hash(pw,salt)]]);}
function login(p){
 const c=CacheService.getScriptCache(), key='gagal_'+String(p.uid).toLowerCase(), n=Number(c.get(key)||0);
 if(n>=5) throw Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
 const u=read('Karyawan').find(x=>x.uid===String(p.uid).toLowerCase());
 if(!u||!u.hash||hash(p.password,u.salt)!==u.hash){c.put(key,String(n+1),900);throw Error('Username atau password salah');}
 const token=Utilities.getUuid(); c.put(token,u.uid+'|'+u.salt,21600); return token;
}
function session(token){
 const v=CacheService.getScriptCache().get(String(token));
 const u=v&&read('Karyawan').find(x=>x.uid+'|'+x.salt===v);
 if(!u) throw Error('Sesi berakhir, silakan login ulang');
 return u;
}
function doPost(e){
 const lock=LockService.getScriptLock();
 try{
  const q=JSON.parse(e.postData.contents), p=q.data||{};
  const token=q.action==='login'?login(p):q.token, me=session(token);
  const boss=['atasan','hr'].includes(me.role), need=c=>{if(!c)throw Error('Tidak punya akses');};
  lock.waitLock(20000);
  const now=new Date().toISOString(), id=Utilities.getUuid();
  if(q.action==='simpan'||q.action==='hapus'){
   const j=p.jenis; need(['Pekerjaan','Output','Evidence'].includes(j));
   const all=read(j), old=all.find(x=>x.id===p.id); need(!p.id||old);
   const uid=old?old.uid:(p.uid||me.uid); need(uid===me.uid||boss);
   if(q.action==='simpan'){
    if(j==='Pekerjaan') need(p.mulai&&p.jobdesc&&(!p.selesai||p.selesai>=p.mulai));
    if(j==='Output') need(p.tanggal&&p.kode&&Number(p.realisasi)>=0);
    if(j==='Evidence') need(p.tanggal&&p.judul&&/^https:\/\//.test(p.link));
    save(j,{...p,uid,id:old?old.id:id,waktu:old?old.waktu:now,oleh:me.nama,
     status:uid===me.uid||!old?'Menunggu review':old.status,catatan_review:old?old.catatan_review:''});
   }else{need(old); SpreadsheetApp.getActive().getSheetByName(j).deleteRow(all.indexOf(old)+2);}
   // Data output berubah setelah Completed: perlu direview ulang
   if(j==='Output') [old&&old.tanggal,p.tanggal].filter(Boolean).forEach(t=>{
    const r=read('Review').find(x=>x.id===t.slice(0,7)+'|'+uid);
    if(r&&(r.status==='Completed'||(uid===me.uid&&r.status==='Revisi'))) save('Review',{...r,status:'Menunggu review',komentar:'Data diubah oleh '+me.nama,waktu:now});});
  }
  if(q.action==='status'){
   const j=p.jenis; need(['Pekerjaan','Output','Evidence'].includes(j));
   const old=read(j).find(x=>x.id===p.id);
   need(old&&boss&&old.uid!==me.uid&&['Menunggu review','Revisi','Completed'].includes(p.status));
   save(j,{...old,status:p.status,catatan_review:p.catatan_review});
  }
  if(q.action==='target'||q.action==='hapusTarget'){
   const all=read('Target'), old=all.find(x=>p.id?x.id===p.id:(x.uid===p.uid&&x.periode===p.periode&&x.kode===p.kode));
   const uid=old?old.uid:p.uid; need(boss&&(me.role==='hr'||uid!==me.uid));
   if(q.action==='target') save('Target',{...p,uid,id:old?old.id:id,oleh:me.nama});
   else if(old) SpreadsheetApp.getActive().getSheetByName('Target').deleteRow(all.indexOf(old)+2);
  }
  if(q.action==='password'){need(hash(p.lama,me.salt)===me.hash&&String(p.baru).length>=8); setPw(me,p.baru);
   return out({relogin:'Password diganti, silakan login ulang'});}
  if(q.action==='review'){need(boss&&p.uid!==me.uid);
   save('Review',{...p,id:p.periode+'|'+p.uid,oleh:me.nama,waktu:now});}
  if(q.action==='email'){need(me.role==='hr'&&/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(p.email));
   const i=read('Karyawan').findIndex(u=>u.uid===p.uid); need(i>=0);
   SpreadsheetApp.getActive().getSheetByName('Karyawan').getRange(i+2,4).setValue(p.email);}
  let info;
  if(q.action==='remind'){need(me.role==='hr');
   const T=read('Target').filter(t=>t.periode===p.periode), O=read('Output').filter(o=>o.tanggal.startsWith(p.periode));
   const list=read('Karyawan').filter(u=>u.role==='karyawan'&&u.email&&(!p.uid||p.uid===u.uid)
    &&T.some(t=>t.uid===u.uid&&!O.some(o=>o.uid===u.uid&&o.kode===t.kode)));
   list.forEach(u=>MailApp.sendEmail(u.email,'Pengingat isi KPI '+p.periode,'Halo '+u.nama+',\n\nKPI periode '+p.periode+' belum lengkap. Mohon diisi di:\n'+DASHBOARD_URL+'\n\nTerima kasih,\nHR'));
   info=list.length+' email pengingat terkirim';}
  // Filter di server: karyawan hanya menerima datanya sendiri
  const mine=a=>boss?a:a.filter(x=>x.uid===me.uid);
  const aman=u=>({uid:u.uid,nama:u.nama,role:u.role,tim:u.tim,email:me.role==='hr'?u.email:''});
  return out({info,token,me:aman(me),users:mine(read('Karyawan')).map(aman),target:mine(read('Target')),kerja:mine(read('Pekerjaan')),output:mine(read('Output')),review:mine(read('Review')),evidence:mine(read('Evidence'))});
 }catch(err){return out({error:err.message});}
 finally{lock.releaseLock();}
}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
