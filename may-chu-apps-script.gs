// Máy chủ Bản đồ triển khai địa bàn — Trung tâm 3
// Kiểm tra đăng nhập Google, đối chiếu trang PhanQuyen, lưu dữ liệu vào trang DuLieu.
const CLIENT_ID='247324560067-jri4u6gdnkq0cqnaup4b2uumv361eeas.apps.googleusercontent.com';
const OWNER='datlt.marketing@gmail.com';
const PAL=['#e6553a','#2f7de1','#e0a100','#8a4fd6','#1aa39a','#d63d8a','#6b8e23','#ff8c42','#4a5bd4','#a0522d','#00a3d9','#7a7f2a'];
const VT=['Giám đốc','TPKD','Nhân viên','Chỉ xem'];
const QL=['Giám đốc','TPKD'];
const IT=['online','thue','cds','tt'];
const K={"21553":"qnh","21583":"qnh","21589":"qnh","21592":"qnh","21601":"qnh","21637":"hnh","21640":"hnh","21655":"hnh","21661":"hnh","21664":"hnh","21670":"hnh","21673":"hnh","21907":"anh","21910":"anh","21925":"anh","21934":"anh","21943":"anh","23563":"plk","23575":"plk","23584":"plk","23586":"plk","23602":"plk","23614":"ank","23617":"ank","24044":"cse","21607":"qnh","21609":"hnh","21616":"hnh","21622":"hnh","21628":"hnh","21688":"hnh","21697":"hnh","21703":"hnh","21715":"hnh","21727":"hnh","21730":"pcm","21733":"pcm","21739":"pcm","21751":"pcm","21757":"pcm","21769":"pcm","21775":"pcm","21786":"anh","21787":"anh","21796":"anh","21805":"anh","21808":"anh","21817":"anh","21820":"anh","21829":"anh","21835":"anh","21853":"pcm","21859":"pcm","21868":"pcm","21871":"pcm","21880":"pcm","21892":"pcm","21901":"pcm","21940":"anh","21952":"qnh","21964":"qnh","21970":"qnh","21985":"qnh","21994":"qnh","21997":"qnh","22006":"qnh","23590":"plk","23611":"plk","23629":"ank","23638":"ank","23644":"ank","23647":"ank","23650":"ank","23668":"ank","23674":"ank","23677":"plk","23683":"plk","23701":"plk","23710":"plk","23714":"plk","23722":"plk","23728":"plk","23734":"plk","23938":"dco","23749":"plk","23764":"plk","23767":"plk","23776":"plk","23782":"plk","23788":"plk","23794":"ank","23798":"ank","23799":"ank","23812":"ank","23818":"ank","23824":"ank","23830":"ank","23833":"ank","23839":"ank","23842":"ank","23851":"ank","23857":"dco","23866":"dco","23869":"dco","23872":"dco","23881":"dco","23884":"dco","23887":"dco","23896":"dco","23908":"dco","23911":"dco","23917":"dco","23926":"dco","23935":"dco","23941":"cse","23942":"cse","23947":"cse","23954":"cse","23971":"cse","23977":"cse","23986":"cse","23995":"ank","24007":"ank","24013":"cse","24022":"cse","24028":"cse","24043":"cse","24049":"cse","24061":"cse","24065":"cse","24073":"cse","24076":"cse","24100":"cse","24109":"cse","24112":"cse","22015":"thoa","22045":"thoa","22051":"scau","22076":"scau","22240":"thoa","22258":"thoa","22261":"thoa","24121":"bmt","24133":"bmt","24154":"bmt","24163":"bmt","24169":"bmt","24305":"bho","24340":"bho","22057":"scau","22060":"scau","22075":"scau","22081":"scau","22090":"scau","22096":"scau","22111":"scau","22114":"scau","22120":"scau","22132":"scau","22147":"scau","22153":"scau","22165":"shoa","22171":"shoa","22177":"shoa","22192":"shoa","22207":"shoa","22222":"shoa","22225":"shoa","22237":"shoa","22250":"thoa","22255":"thoa","22276":"thoa","22285":"thoa","22291":"thoa","22303":"thoa","22319":"thoa","24175":"bmt","24181":"bho","24184":"bho","24187":"bho","24193":"bho","24208":"bho","24211":"bdo","24214":"bdo","24217":"bdo","24221":"bdo","24229":"bdo","24235":"bdo","24241":"bdo","24250":"bdo","24259":"bdo","24265":"bdo","24277":"bdo","24280":"bdo","24286":"bdo","24301":"bdo","24310":"bho","24313":"bho","24316":"bho","24328":"bho","24343":"bho","24346":"bho","24352":"bho","24364":"bho","24373":"eak","24376":"eak","24400":"eak","24403":"eak","24406":"eak","24412":"eak","24415":"eak","24433":"eak","24436":"eak","24444":"eak","24445":"eak","24448":"lak","24454":"lak","24472":"lak","24478":"lak","24484":"lak","24490":"eak","24496":"eak","24502":"eak","24505":"eak","24526":"eak","24529":"eak","24538":"bmt","24540":"bmt","24544":"bmt","24559":"bmt","24561":"bmt","24568":"bmt","24580":"lak","24595":"lak","24598":"lak","24604":"lak","24607":"lak"};

function ss(){return SpreadsheetApp.getActiveSpreadsheet()}
function sh(n,h){let s=ss().getSheetByName(n);if(!s){s=ss().insertSheet(n);if(h&&h.length){s.appendRow(h);s.setFrozenRows(1);s.getRange(1,1,1,h.length).setFontWeight('bold')}}return s}

// Chạy 1 lần để tạo các trang
function caiDat(){
  const pq=sh('PhanQuyen',['Email','Họ tên','Vai trò','Ghi chú']);
  if(pq.getLastRow()<2)pq.appendRow([OWNER,'Lê Thành Đạt','Giám đốc','Quản lý bảng']);
  pq.getRange('C2:C1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(VT).setAllowInvalid(true).build());
  pq.setColumnWidth(1,260);pq.setColumnWidth(2,200);pq.setColumnWidth(3,120);
  sh('DuLieu',['Loại','Mã','Dữ liệu','Cập nhật lúc','Người cập nhật']);
  sh('NhatKy',['Thời gian','Người','Loại','Mã','Thay đổi']);
  const s1=ss().getSheetByName('Sheet1')||ss().getSheetByName('Trang tính1');if(s1&&ss().getSheets().length>1)ss().deleteSheet(s1);
}

function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON)}
function doGet(){return out({ok:true,msg:'Máy chủ bản đồ địa bàn đang chạy'})}

function verify(tok){
  if(!tok)throw 'auth';
  const c=CacheService.getScriptCache();
  const k='t'+Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,tok)).slice(0,40);
  const hit=c.get(k);if(hit)return hit;
  const r=UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token='+encodeURIComponent(tok),{muteHttpExceptions:true});
  if(r.getResponseCode()!==200)throw 'auth';
  const j=JSON.parse(r.getContentText());
  if(j.aud!==CLIENT_ID||String(j.email_verified)!=='true'||(+j.exp)*1000<Date.now())throw 'auth';
  const em=String(j.email).toLowerCase();
  const ttl=Math.max(60,Math.min(3000,(+j.exp)-Math.floor(Date.now()/1000)));
  c.put(k,em,ttl);return em;
}
function newSid(em){const sid=(Utilities.getUuid()+Utilities.getUuid()).replace(/-/g,'');
  PropertiesService.getScriptProperties().setProperty('s_'+sid,em+'|'+(Date.now()+30*864e5));return sid}
function checkSid(sid){if(!sid||!/^[a-f0-9]{64}$/.test(sid))throw 'auth';const p=PropertiesService.getScriptProperties();const v=p.getProperty('s_'+sid);if(!v)throw 'auth';
  const i=v.lastIndexOf('|'),em=v.slice(0,i),exp=+v.slice(i+1);if(exp<Date.now()){p.deleteProperty('s_'+sid);throw 'auth'}return em}
function hash(s){let h=0;for(let i=0;i<s.length;i++)h=(h*31+s.charCodeAt(i))>>>0;return h}
function users(){const s=sh('PhanQuyen');const v=s.getDataRange().getValues().slice(1);
  return v.map((r,i)=>({email:String(r[0]||'').trim().toLowerCase(),ten:String(r[1]||r[0]||'').trim(),vt:VT.indexOf(String(r[2]).trim())>=0?String(r[2]).trim():(String(r[2]||'').trim()?'Nhân viên':'Chỉ xem'),row:i+2})).filter(u=>u.email)}
function nvList(us){return us.filter(u=>u.vt!=='Chỉ xem').map(u=>({id:u.email,ten:u.ten,mau:PAL[hash(u.email)%PAL.length],vt:u.vt}))}
function readAll(){const v=sh('DuLieu').getDataRange().getValues();const m={};
  for(let i=1;i<v.length;i++){const r=v[i];if(!r[0])continue;let d=null;try{d=r[2]?JSON.parse(r[2]):null}catch(e){}
    m[r[0]+'/'+r[1]]={l:String(r[0]),id:String(r[1]),d:d,t:+r[3]||0,row:i+1}}return m}
function nvId(r,k){return r['n_'+k]!==undefined?String(r['n_'+k]||''):String(r.nv||'')}
function cumOf(id,r){const c=r.cum;return c?(c==='_'?'':c):(K[id]||'')}
function allowed(me,l,id,prev,d,m){
  if(me.vt!=='Giám đốc'){
    if(l==='cum')return 'Chỉ Giám đốc trung tâm được sửa cụm';
    if(l==='xa'&&JSON.stringify(prev.cum===undefined?null:prev.cum)!==JSON.stringify(d.cum===undefined?null:d.cum))return 'Chỉ Giám đốc trung tâm được đổi cụm của xã';
  }
  if(QL.indexOf(me.vt)>=0)return '';
  if(me.vt==='Chỉ xem')return 'Tài khoản chỉ được xem';
  if(l==='tuan')return '';
  if(l!=='xa')return 'Chỉ giám đốc hoặc TPKD được sửa phần này';
  const keys={};Object.keys(prev).concat(Object.keys(d)).forEach(k=>keys[k]=1);
  for(const k in keys){
    if(k==='luc'||k==='id'||/^x_/.test(k))continue;
    if(JSON.stringify(prev[k]===undefined?null:prev[k])===JSON.stringify(d[k]===undefined?null:d[k]))continue;
    if(k==='cum'||k==='nv'||/^n_|^h_/.test(k))return 'Chỉ giám đốc hoặc TPKD được giao người, đổi cụm, đặt hạn';
  }
  return '';
}
function diffTxt(a,b){const o=[];const ks={};Object.keys(a).concat(Object.keys(b)).forEach(k=>ks[k]=1);
  for(const k in ks){if(k==='luc'||k==='id')continue;const x=JSON.stringify(a[k]),y=JSON.stringify(b[k]);if(x!==y)o.push(k+': '+(x||'')+' → '+(y||''))}
  return o.join('; ').slice(0,2000)}

function doPost(e){
  try{
    const q=JSON.parse(e.postData.contents);
    if(q.a==='logout'){try{if(q.sid&&/^[a-f0-9]{64}$/.test(q.sid))PropertiesService.getScriptProperties().deleteProperty('s_'+q.sid)}catch(e){}return out({ok:true})}
    const em=q.sid?checkSid(q.sid):verify(q.token);
    const us=users();const u=us.find(x=>x.email===em);
    if(!u){if(q.sid)try{PropertiesService.getScriptProperties().deleteProperty('s_'+q.sid)}catch(e){}return out({ok:false,err:'denied',email:em})}
    const sid=q.sid?null:newSid(em);
    const me={email:em,ten:u.ten,vt:u.vt};
    if(q.a==='load'||q.a==='poll'){const m=readAll();const since=+q.since||0;const ch=[];let ts=since;
      for(const k in m){const r=m[k];if(q.a==='load'||r.t>since){ch.push({l:r.l,id:r.id,d:r.d});}ts=Math.max(ts,r.t)}
      return out({ok:true,me:me,ch:ch,ts:ts,sid:sid})}
    if(q.a==='set'){
      const l=String(q.l),id=String(q.id);
      if(!/^(xa|cum|cauhinh|tuan|nv)$/.test(l)||!/^[\w-]{1,60}$/.test(id))return out({ok:false,err:'bad'});
      const lock=LockService.getScriptLock();lock.waitLock(20000);
      try{const m=readAll();const old=m[l+'/'+id];const prev=old&&old.d?old.d:{};const d=q.d===null?null:q.d;
        const why=allowed(me,l,id,prev,d||{},m);if(why)return out({ok:false,err:'forbidden',why:why});
        const t=Date.now();const s=sh('DuLieu');const row=[l,id,d===null?'':JSON.stringify(d),t,em];
        if(old)s.getRange(old.row,1,1,5).setValues([row]);else s.appendRow(row);
        if(l!=='tuan')sh('NhatKy').appendRow([new Date(),em,l,id,diffTxt(prev,d||{})]);
        return out({ok:true,ts:t})}finally{lock.releaseLock()}}
    if(q.a==='nv'){
      if(me.vt!=='Giám đốc')return out({ok:false,err:'forbidden',why:'Chỉ giám đốc được quản lý người dùng'});
      const s=sh('PhanQuyen');const email=String(q.email||'').trim().toLowerCase();const x=us.find(y=>y.email===email);
      if(q.xoa){if(x&&x.email!==em)s.deleteRow(x.row);return out({ok:true,nv:nvList(users())})}
      if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email))return out({ok:false,err:'bad',why:'Email không hợp lệ'});
      const vt=VT.indexOf(q.vt)>=0?q.vt:'Nhân viên';const ten=String(q.ten||email).slice(0,60);
      if(x)s.getRange(x.row,2,1,2).setValues([[ten,vt]]);else s.appendRow([email,ten,vt,'']);
      return out({ok:true,nv:nvList(users())})}
    return out({ok:false,err:'bad'});
  }catch(err){const a=String(err)==='auth';return out({ok:false,err:a?'auth':'server',why:a?'':String(err)})}
}

// Chạy 1 lần sau khi cập nhật: thêm TPKD vào danh sách chọn vai trò
function capNhatVaiTro(){sh('PhanQuyen').getRange('C2:C1000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(VT).setAllowInvalid(true).build())}
