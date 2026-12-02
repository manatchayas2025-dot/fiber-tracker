// วางใน Google Sheet > ส่วนขยาย > Apps Script  |  ตั้ง Script property: ADMIN_PASSWORD  |  Deploy > Web app (Execute as: Me, Access: Anyone)
const COLS=['id','created','name','company','sLat','sLng','eLat','eLng','path','len','method','cause','cable','cores','reason','detail','status','fixedDate','fixedBy','folder','token','photos'];
const P=PropertiesService.getScriptProperties();
function sh(n){const ss=SpreadsheetApp.getActiveSpreadsheet();let s=ss.getSheetByName(n);if(!s){s=ss.insertSheet(n);s.appendRow(n=='Records'?COLS:['time','who','action','id','detail']);}return s;}
function out(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
function rows(){const v=sh('Records').getDataRange().getValues();v.shift();return v.map((r,i)=>{const o={_row:i+2};COLS.forEach((c,j)=>o[c]=r[j]);return o;});}
function pub(o){const c=Object.assign({},o);delete c.token;delete c._row;return c;}
function log(w,a,id,d){sh('Log').appendRow([new Date(),w,a,id,d||'']);}
function isAdmin(t){const s=JSON.parse(P.getProperty('sess')||'{}');return !!(t&&s[t]&&s[t]>Date.now());}
function doGet(){return out({ok:true,records:rows().map(pub)});}
function doPost(e){try{return out(act(JSON.parse(e.postData.contents)));}catch(x){return out({ok:false,error:String(x)});}}
function root(){const id=P.getProperty('ROOT');if(id)return DriveApp.getFolderById(id);const f=DriveApp.createFolder('FiberTempFix');P.setProperty('ROOT',f.getId());return f;}
function setc(s,r,c,v){s.getRange(r._row,COLS.indexOf(c)+1).setValue(v);}
function act(b){
 const a=b.action;
 if(a=='login'){const c=CacheService.getScriptCache(),n=+(c.get('fail')||0);if(n>=5)return{ok:false,error:'locked'};
  if(b.password!==P.getProperty('ADMIN_PASSWORD')){c.put('fail',String(n+1),900);return{ok:false,error:'bad'};}
  const t=Utilities.getUuid(),s=JSON.parse(P.getProperty('sess')||'{}');s[t]=Date.now()+2592e6;P.setProperty('sess',JSON.stringify(s));return{ok:true,admin:t};}
 if(a=='create'){const r=b.rec,id='J'+Utilities.formatDate(new Date(),'Asia/Bangkok','yyMMddHHmmss')+Math.floor(Math.random()*90+10),tok=Utilities.getUuid(),f=root().createFolder(id);
  (b.photos||[]).slice(0,32).forEach(p=>f.createFile(Utilities.newBlob(Utilities.base64Decode(p.data),'image/jpeg',p.label+'_'+r.name+'_'+r.company+'_'+Date.now()+'.jpg')));
  const o=Object.assign({},r,{id:id,created:new Date(),path:JSON.stringify(r.path),status:'แดง',fixedDate:'',fixedBy:'',folder:f.getUrl(),token:tok,photos:(b.photos||[]).length});
  sh('Records').appendRow(COLS.map(c=>o[c]===undefined?'':o[c]));log(r.name,'create',id);return{ok:true,id:id,token:tok};}
 const rec=rows().filter(x=>x.id==b.id)[0];if(!rec)return{ok:false,error:'notfound'};
 const adm=isAdmin(b.admin),own=b.token&&b.token===rec.token&&rec.status=='แดง';
 if(!adm&&!own)return{ok:false,error:'denied'};
 const s=sh('Records');
 if(a=='delete'){s.deleteRow(rec._row);try{DriveApp.getFoldersByName(rec.id).next().setTrashed(true);}catch(x){}log(adm?'admin':rec.name,'delete',rec.id,JSON.stringify(pub(rec)).slice(0,500));return{ok:true};}
 if(a=='status'&&adm){setc(s,rec,'status',b.status);setc(s,rec,'fixedDate',b.status=='เขียว'?b.fixedDate:'');setc(s,rec,'fixedBy',b.status=='เขียว'?b.fixedBy:'');log('admin','status',rec.id,b.status);return{ok:true};}
 return{ok:false,error:'bad action'};
}
