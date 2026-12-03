'use strict';
const $=id=>document.getElementById(id);
const DB='rep-balances';
function idb(){return new Promise((res,rej)=>{const r=indexedDB.open(DB,1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)})}
async function kvGet(k){const d=await idb();return new Promise(res=>{const q=d.transaction('kv').objectStore('kv').get(k);q.onsuccess=()=>res(q.result)})}
async function kvSet(k,v){const d=await idb();return new Promise(res=>{const t=d.transaction('kv','readwrite');t.objectStore('kv').put(v,k);t.oncomplete=()=>res()})}

let master=null,bal=null,byId=new Map(),view=[],showMode='flag';
const XC=[{k:'cin',l:'كاش إن'},{k:'cout',l:'كاش أوت ومشتريات'},{k:'pts',l:'نقاط سوبر'},{k:'nota',l:'مستحقات نوتا'}];

function readFile(f){return new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>{try{const wb=XLSX.read(r.result,{type:'array'});res(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:null}))}catch(e){rej(e)}};r.onerror=()=>rej(r.error);r.readAsArrayBuffer(f)})}
const s=v=>v==null?'':String(v).trim();
const num=v=>{const n=Number(v);return isFinite(n)?n:0};
const esc=x=>String(x==null?'':x).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));

async function loadMaster(f){
  const rows=await readFile(f);
  const idKey=rows.length?Object.keys(rows[0]).find(k=>/^terminal.*id$/i.test(k)):null;
  if(!idKey){alert('الملف ده مش ملف الماكينات (مفيش عمود كود الماكينة)');return}
  const data=rows.map(r=>({id:s(r[idKey]),serial:s(r.TerminalSerial),status:s(r.StatusName),name:s(r.MerchantName),gov:s(r.GovernorateName),sup:s(r.Supervisor),user:s(r.UserName)}));
  master={at:Date.now(),file:f.name,data};await kvSet('master',master);init();
}
async function loadBal(f){repInit=false;
  const rows=await readFile(f);
  if(!rows.length||!('Main_ACCOUNT_CODE' in rows[0])){alert('الملف ده مش شيت الأرصدة (مفيش عمود Main_ACCOUNT_CODE)');return}
  const data=rows.map(r=>({id:s(r.Main_ACCOUNT_CODE),main:num(r.main_balance),air:num(r.Airtime_BALANCE),cin:num(r.CashIn_BALANCE),cout:num(r.CashOut_and_Purchase_BALANCE),pts:num(r.Super_Points_BALANCE),nota:num(r.Nota_Dues),sup:s(r.Supervisor),user:s(r.UserName),name:s(r['المحل']).startsWith('=')?'':s(r['المحل'])}));
  bal={at:Date.now(),file:f.name,data};await kvSet('bal',bal);init();
}
const fmtDate=t=>new Date(t).toLocaleString('ar-EG',{dateStyle:'short',timeStyle:'short'});
const fmt=n=>(Math.round(n*100)/100).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
const th=()=>({main:num($('thMain').value),air:num($('thAir').value)});
const cls=(r,t)=>({red:r.main<t.main,yellow:r.air<t.air});
const xcOn=()=>[...document.querySelectorAll('.xc')].filter(c=>c.checked).map(c=>c.value);

function init(){
  $('mInfo').textContent=master?`${master.data.length.toLocaleString('en-US')} ماكينة · ${fmtDate(master.at)}`:'اضغط لرفع الملف';
  $('bInfo').textContent=bal?`${bal.data.length.toLocaleString('en-US')} حساب · ${fmtDate(bal.at)}`:'اضغط لرفع الملف';
  $('tMaster').classList.toggle('done',!!master);$('tBal').classList.toggle('done',!!bal);
  $('stamp').textContent=bal?'آخر شيت: '+fmtDate(bal.at):'';
  byId=new Map();if(master)master.data.forEach(m=>byId.set(m.id,m));
  fillSelects();render();
}
let supSel=new Set(),repSel=new Set(),repInit=false;
const allSups=()=>bal?[...new Set(bal.data.map(r=>r.sup))].sort():[];
const availReps=()=>bal?[...new Set(bal.data.filter(r=>!supSel.size||supSel.has(r.sup)).map(r=>r.user))].sort():[];
function fillSelects(){
  const sups=allSups();supSel=new Set([...supSel].filter(s=>sups.includes(s)));
  const av=availReps();
  if(!repInit)repSel=new Set(av);else repSel=new Set([...repSel].filter(r=>av.includes(r)));
  if(bal)repInit=true;drawLists();
}
function chkList(id,items,sel,cb){
  const box=$(id);box.innerHTML=items.map(x=>`<label class="ck"><input type="checkbox" value="${esc(x)}"${sel.has(x)?' checked':''}><span>${esc(x)}</span></label>`).join('')||'<div class="muted">-</div>';
  box.querySelectorAll('input').forEach(i=>i.onchange=()=>{i.checked?sel.add(i.value):sel.delete(i.value);cb()})}
function drawLists(){
  chkList('supList',allSups(),supSel,()=>{repSel=new Set(availReps());drawLists();render()});
  const av=availReps();chkList('repList',av,repSel,()=>{drawLists2();render()});drawLists2()}
function drawLists2(){const n=availReps().length;$('repCount').textContent=`${repSel.size} / ${n}`;$('supCount').textContent=supSel.size?String(supSel.size):'الكل'}
const enriched=()=>bal.data.map(r=>{const m=byId.get(r.id);return{...r,shop:m?m.name:(r.name||''),serial:m?m.serial:'',status:m?m.status:'',matched:!!m}});

function groupByRep(rows){const g=new Map();rows.forEach(r=>{if(!g.has(r.user))g.set(r.user,[]);g.get(r.user).push(r)});return[...g.entries()].sort((a,b)=>a[0].localeCompare(b[0])).map(([user,rows])=>({user,sup:rows[0].sup,rows}))}
function extraCols(rows){const on=xcOn();return XC.filter(c=>on.includes(c.k)&&rows.some(r=>r[c.k]!==0))}

function render(){
  if(!bal){$('tbl').innerHTML='';$('cards').innerHTML='<div class="muted">ارفع الملفين عشان تبدأ</div>';['bImg','bZip','bPdf','bTxt'].forEach(i=>$(i).disabled=true);return}
  localStorage.setItem('th',JSON.stringify(th()));
  const t=th(),all=enriched(),st=$('status').value,q=$('q').value.trim().toLowerCase();
  // cards
  const g={};all.filter(r=>!supSel.size||supSel.has(r.sup)).forEach(r=>{const o=g[r.user]=g[r.user]||{sup:r.sup,n:0,red:0,yellow:0};const c=cls(r,t);o.n++;if(c.red)o.red++;if(c.yellow)o.yellow++});
  $('cards').innerHTML=Object.keys(g).sort().map(k=>`<button class="card${repSel.has(k)&&repSel.size<availReps().length?' on':''}" data-rep="${esc(k)}" data-sup="${esc(g[k].sup)}"><b>${esc(k)}</b><small>${esc(g[k].sup)} · ${g[k].n} حساب</small><span class="pills"><span class="pill r">${g[k].red} أحمر</span><span class="pill y">${g[k].yellow} أصفر</span></span></button>`).join('');
  [...$('cards').querySelectorAll('.card')].forEach(c=>c.onclick=()=>{const n=availReps().length;if(repSel.size===1&&repSel.has(c.dataset.rep))repSel=new Set(availReps());else repSel=new Set([c.dataset.rep]);drawLists();render();$('tbl').scrollIntoView({behavior:'smooth',block:'start'})});
  // table
  view=all.filter(r=>{
    if(supSel.size&&!supSel.has(r.sup))return false;if(!repSel.has(r.user))return false;if(st&&r.status!==st)return false;
    const c=cls(r,t);
    if(showMode==='flag'&&!c.red&&!c.yellow)return false;if(showMode==='red'&&!c.red)return false;if(showMode==='yellow'&&!c.yellow)return false;
    if(q&&!(r.shop.toLowerCase().includes(q)||r.serial.toLowerCase().includes(q)||r.id.includes(q)||r.user.toLowerCase().includes(q)))return false;
    return true}).sort((a,b)=>a.main-b.main);
  const groups=groupByRep(view);const rep=repSel.size===1?[...repSel][0]:'',sup=supSel.size?[...supSel].join('، '):'';
  $('tTitle').textContent=(rep||(repSel.size<availReps().length?`${repSel.size} مندوب مختار`:(sup?'كل مناديب '+sup:'كل المناديب')))+` (${view.length})`;
  $('note').textContent=master?(rep?'':groups.length+' مندوب'):'ارفع ملف الماكينات عشان تظهر الأسماء';
  const ex=extraCols(view),showRep=!rep;
  $('tbl').innerHTML='<tr><th>كود الحساب</th><th>المحل</th><th class="n">الرئيسي</th><th class="n">الإيرتايم</th>'+ex.map(c=>`<th class="n">${c.l}</th>`).join('')+(showRep?'<th>المندوب</th>':'')+'</tr>'
   +view.map(r=>{const c=cls(r,t);return`<tr><td>${esc(r.id)}</td><td>${esc(r.shop)||'<span class="muted">غير معروف</span>'}</td><td class="n ${c.red?'red':''}">${fmt(r.main)}</td><td class="n ${c.yellow?'yellow':''}">${fmt(r.air)}</td>${ex.map(x=>`<td class="n">${r[x.k]?fmt(r[x.k]):''}</td>`).join('')}${showRep?`<td>${esc(r.user)}</td>`:''}</tr>`}).join('');
  const multi=!rep&&groups.length>1;
  $('bImg').textContent=multi?`تنزيل صور المناديب (${groups.length})`:'تنزيل صورة';
  $('bZip').hidden=!multi;
  ['bImg','bPdf','bTxt'].forEach(i=>$(i).disabled=!view.length);$('bZip').disabled=!view.length;
  const um=master?all.filter(r=>!r.matched):[];
  $('unm').hidden=!um.length;
  $('unmT').innerHTML='<tr><th>كود الحساب</th><th>المندوب</th><th class="n">الرئيسي</th><th class="n">الإيرتايم</th></tr>'+um.map(r=>`<tr><td>${esc(r.id)}</td><td>${esc(r.user)}</td><td class="n">${fmt(r.main)}</td><td class="n">${fmt(r.air)}</td></tr>`).join('');
}

// ---------- export: one complete image per rep ----------
function drawRep(grp){
  const t=th(),rows=[...grp.rows].sort((a,b)=>a.main-b.main),ex=extraCols(rows);
  const cols=[{k:'id',w:130,l:'رقم الحساب',t:'c'},{k:'shop',w:300,l:'اسم التاجر / المكنة',t:'r'},{k:'main',w:130,l:'الرئيسي',t:'n'},...ex.map(c=>({k:c.k,w:130,l:c.l,t:'n'})),{k:'air',w:130,l:'الإيرتايم',t:'n'}];
  const pad=18,W=cols.reduce((a,c)=>a+c.w,0)+pad*2,rh=44,hh=96,th_=46,H=hh+th_+rows.length*rh+pad+34;
  const dpr=rows.length>300?1.2:rows.length>180?1.6:2;
  const cv=document.createElement('canvas');cv.width=Math.round(W*dpr);cv.height=Math.round(H*dpr);
  const x=cv.getContext('2d');x.scale(dpr,dpr);x.textBaseline='middle';
  const F=(sz,b)=>`${b?'700 ':''}${sz}px "Segoe UI",Tahoma,Arial,sans-serif`;
  x.fillStyle='#f4f6fb';x.fillRect(0,0,W,H);
  // header band
  const g=x.createLinearGradient(0,0,W,0);g.addColorStop(0,'#0f172a');g.addColorStop(1,'#1e3a8a');
  x.fillStyle=g;x.fillRect(0,0,W,hh);
  x.direction='rtl';x.textAlign='right';x.fillStyle='#fff';x.font=F(30,1);x.fillText(grp.user,W-pad,34);
  x.font=F(16);x.fillStyle='#cbd5e1';const sw1=x.measureText('المشرف: '+grp.sup).width;x.fillText('المشرف: '+grp.sup,W-pad,62);x.fillText('·   '+rows.length+' حساب',W-pad-sw1-14,62);
  x.direction='ltr';x.textAlign='left';x.font=F(14);x.fillStyle='#cbd5e1';x.fillText(bal?fmtDate(bal.at):'',pad,34);
  // legend
  x.direction='rtl';x.textAlign='right';x.font=F(13);
  let lx=W-pad;
  const leg=(c,txt)=>{x.fillStyle=c;x.beginPath();x.arc(lx-6,84,6,0,7);x.fill();x.fillStyle='#e2e8f0';x.fillText(txt,lx-18,84);lx-=18+x.measureText(txt).width+22};
  x.direction='rtl';x.textAlign='right';
  leg('#f87171',`الرئيسي أقل من ${t.main}`);leg('#facc15',`الإيرتايم أقل من ${t.air}`);
  // table
  let xr=W-pad;const pos=cols.map(c=>{const o={...c,x1:xr,x0:xr-c.w};xr-=c.w;return o});
  const y0=hh+8,left=xr,right=W-pad;
  x.fillStyle='#fff';x.fillRect(left,y0,right-left,th_+rows.length*rh);
  x.fillStyle='#e8edf6';x.fillRect(left,y0,right-left,th_);
  x.fillStyle='#334155';x.font=F(16,1);x.direction='rtl';x.textAlign='center';
  pos.forEach(c=>x.fillText(c.l,(c.x0+c.x1)/2,y0+th_/2));
  rows.forEach((r,i)=>{
    const y=y0+th_+i*rh,cl=cls(r,t);
    if(i%2){x.fillStyle='#f8fafc';x.fillRect(left,y,right-left,rh)}
    pos.forEach(c=>{
      if(c.k==='main'&&cl.red){x.fillStyle='#fecaca';x.fillRect(c.x0,y,c.w,rh)}
      if(c.k==='air'&&cl.yellow){x.fillStyle='#fef08a';x.fillRect(c.x0,y,c.w,rh)}
      const flag=(c.k==='main'&&cl.red)||(c.k==='air'&&cl.yellow);
      x.fillStyle=c.k==='main'&&cl.red?'#991b1b':c.k==='air'&&cl.yellow?'#854d0e':'#0f172a';
      x.font=F(18,flag);
      if(c.k==='shop'){x.direction='rtl';x.textAlign='right';let v=r.shop||'غير معروف';while(x.measureText(v).width>c.w-20&&v.length>3)v=v.slice(0,-2);x.fillText(v,c.x1-12,y+rh/2)}
      else{x.direction='ltr';x.textAlign='center';let v=c.k==='id'?r.id:(r[c.k]?fmt(r[c.k]):'');x.fillText(v,(c.x0+c.x1)/2,y+rh/2)}
    });
    x.strokeStyle='#e5e9f2';x.lineWidth=1;x.beginPath();x.moveTo(left,y+rh);x.lineTo(right,y+rh);x.stroke();
  });
  x.strokeStyle='#cbd5e1';x.strokeRect(left,y0,right-left,th_+rows.length*rh);
  x.strokeStyle='#e5e9f2';pos.slice(0,-1).forEach(c=>{x.beginPath();x.moveTo(c.x0,y0);x.lineTo(c.x0,y0+th_+rows.length*rh);x.stroke()});
  return cv;
}
const stamp=()=>new Date().toISOString().slice(0,16).replace(/[:T]/g,'-');
const safe=n=>n.replace(/[^\w.\-]+/g,'_');
const groups=()=>groupByRep(view);
function dl(url,name){const a=document.createElement('a');a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove()}
const blobOf=cv=>new Promise(r=>cv.toBlob(r,'image/png'));
$('bImg').onclick=async()=>{const gs=groups();for(const g of gs){const b=await blobOf(drawRep(g));const u=URL.createObjectURL(b);dl(u,`${safe(g.user)}_${stamp()}.png`);setTimeout(()=>URL.revokeObjectURL(u),15000);await new Promise(r=>setTimeout(r,500))}};

// ZIP (store) without libraries
const CRCT=(()=>{const t=[];for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
const crc32=b=>{let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=CRCT[(c^b[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0};
function makeZip(files){const enc=new TextEncoder(),parts=[],cen=[];let off=0;
  const u16=n=>new Uint8Array([n&255,(n>>8)&255]),u32=n=>new Uint8Array([n&255,(n>>8)&255,(n>>16)&255,(n>>>24)&255]);
  const cat=(...a)=>{let l=a.reduce((x,y)=>x+y.length,0),o=new Uint8Array(l),p=0;a.forEach(y=>{o.set(y,p);p+=y.length});return o};
  files.forEach(f=>{const nm=enc.encode(f.name),crc=crc32(f.data),sz=f.data.length;
    const lh=cat(u32(0x04034b50),u16(20),u16(0x0800),u16(0),u16(0),u16(0x21),u32(crc),u32(sz),u32(sz),u16(nm.length),u16(0),nm);
    parts.push(lh,f.data);
    cen.push(cat(u32(0x02014b50),u16(20),u16(20),u16(0x0800),u16(0),u16(0),u16(0x21),u32(crc),u32(sz),u32(sz),u16(nm.length),u16(0),u16(0),u16(0),u16(0),u32(0),u32(off),nm));
    off+=lh.length+sz});
  const cd=cat(...cen);parts.push(cd,cat(u32(0x06054b50),u16(0),u16(0),u16(files.length),u16(files.length),u32(cd.length),u32(off),u16(0)));
  return new Blob(parts,{type:'application/zip'})}
$('bZip').onclick=async()=>{const files=[];for(const g of groups()){const b=await blobOf(drawRep(g));files.push({name:`${safe(g.user)}.png`,data:new Uint8Array(await b.arrayBuffer())})}
  const u=URL.createObjectURL(makeZip(files));dl(u,`${safe([...supSel].join('+')||'all')}_${stamp()}.zip`);setTimeout(()=>URL.revokeObjectURL(u),15000)};

// PDF: one page per rep, no library
function makePdf(pages){const enc=new TextEncoder(),parts=[],offs=[];let len=0;
  const push=b=>{if(typeof b==='string')b=enc.encode(b);parts.push(b);len+=b.length};
  const obj=(n,body)=>{offs[n]=len;push(n+' 0 obj\n');push(body);push('\nendobj\n')};
  push('%PDF-1.4\n');const N=pages.length;
  obj(1,'<< /Type /Catalog /Pages 2 0 R >>');
  obj(2,'<< /Type /Pages /Count '+N+' /Kids ['+pages.map((_,i)=>(3+i*3)+' 0 R').join(' ')+'] >>');
  pages.forEach((p,i)=>{const pw=595,ph=Math.round(pw*p.h/p.w),pn=3+i*3,cn=pn+1,im=pn+2;
    obj(pn,'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 '+pw+' '+ph+'] /Resources << /XObject << /I'+i+' '+im+' 0 R >> >> /Contents '+cn+' 0 R >>');
    const c='q '+pw+' 0 0 '+ph+' 0 0 cm /I'+i+' Do Q';
    obj(cn,'<< /Length '+c.length+' >>\nstream\n'+c+'\nendstream');
    offs[im]=len;push(im+' 0 obj\n<< /Type /XObject /Subtype /Image /Width '+p.w+' /Height '+p.h+' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length '+p.jpeg.length+' >>\nstream\n');push(p.jpeg);push('\nendstream\nendobj\n')});
  const total=3+N*3,xr=len;push('xref\n0 '+total+'\n0000000000 65535 f \n');
  for(let n=1;n<total;n++)push(String(offs[n]).padStart(10,'0')+' 00000 n \n');
  push('trailer\n<< /Size '+total+' /Root 1 0 R >>\nstartxref\n'+xr+'\n%%EOF');return new Blob(parts,{type:'application/pdf'})}
const dataUrlBytes=u=>{const b=atob(u.split(',')[1]),a=new Uint8Array(b.length);for(let i=0;i<b.length;i++)a[i]=b.charCodeAt(i);return a};
$('bPdf').onclick=()=>{const pg=groups().map(g=>{const cv=drawRep(g);return{jpeg:dataUrlBytes(cv.toDataURL('image/jpeg',0.92)),w:cv.width,h:cv.height}});
  const u=URL.createObjectURL(makePdf(pg));dl(u,`${safe(repSel.size===1?[...repSel][0]:([...supSel].join('+')||'all'))}_${stamp()}.pdf`);setTimeout(()=>URL.revokeObjectURL(u),15000)};

$('bTxt').onclick=async()=>{const t=th(),gs=groups();
  const txt=gs.map(g=>{const ex=extraCols(g.rows);
    return `${g.user} (${g.sup})${bal?' - '+fmtDate(bal.at):''}\n`+[...g.rows].sort((a,b)=>a.main-b.main).map(r=>{const c=cls(r,t);return `${r.id} | ${r.shop||'-'} | ${fmt(r.main)}${c.red?' 🔴':''}${ex.map(x=>' | '+x.l+' '+fmt(r[x.k])).join('')} | هوا ${fmt(r.air)}${c.yellow?' 🟡':''}`}).join('\n')}).join('\n\n');
  try{await navigator.clipboard.writeText(txt);$('note').textContent='تم النسخ ('+view.length+' سطر)'}catch(e){const ta=document.createElement('textarea');ta.value=txt;document.body.appendChild(ta);ta.select();document.execCommand('copy');ta.remove();$('note').textContent='تم النسخ'}};

$('fMaster').onchange=e=>e.target.files[0]&&loadMaster(e.target.files[0]);
$('fBal').onchange=e=>e.target.files[0]&&loadBal(e.target.files[0]);
$('repAll').onclick=()=>{repSel=new Set(availReps());drawLists();render()};$('repNone').onclick=()=>{repSel=new Set();drawLists();render()};$('supAll').onclick=()=>{supSel=new Set(allSups());repSel=new Set(availReps());drawLists();render()};$('supNone').onclick=()=>{supSel=new Set();repSel=new Set(availReps());drawLists();render()};
['thMain','thAir','status','q'].forEach(i=>$(i).oninput=render);
document.querySelectorAll('.xc').forEach(c=>c.onchange=render);
document.querySelectorAll('#seg button').forEach(b=>b.onclick=()=>{showMode=b.dataset.v;document.querySelectorAll('#seg button').forEach(x=>x.classList.toggle('on',x===b));render()});
try{const t=JSON.parse(localStorage.getItem('th'));if(t){$('thMain').value=t.main;$('thAir').value=t.air}}catch(e){}
(async()=>{master=await kvGet('master')||null;bal=await kvGet('bal')||null;init()})();
