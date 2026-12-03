'use strict';
const $=id=>document.getElementById(id);
const DB='rep-balances';
function idb(){return new Promise((res,rej)=>{const r=indexedDB.open(DB,1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)})}
async function kvGet(k){const d=await idb();return new Promise(res=>{const q=d.transaction('kv').objectStore('kv').get(k);q.onsuccess=()=>res(q.result)})}
async function kvSet(k,v){const d=await idb();return new Promise(res=>{const t=d.transaction('kv','readwrite');t.objectStore('kv').put(v,k);t.oncomplete=()=>res()})}

let master=null, bal=null, byId=new Map(), view=[];

function readFile(f){return new Promise((res,rej)=>{const r=new FileReader();r.onload=()=>{try{const wb=XLSX.read(r.result,{type:'array'});res(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:null}))}catch(e){rej(e)}};r.onerror=()=>rej(r.error);r.readAsArrayBuffer(f)})}
const s=v=>v==null?'':String(v).trim();
const num=v=>{const n=Number(v);return isFinite(n)?n:0};

async function loadMaster(f){
  const rows=await readFile(f);
  const idKey=rows.length?Object.keys(rows[0]).find(k=>/^terminal.*id$/i.test(k)):null;
  if(!idKey){alert('الملف ده مش ملف الماكينات (مفيش عمود كود الماكينة)');return}
  const data=rows.map(r=>({id:s(r[idKey]),serial:s(r.TerminalSerial),status:s(r.StatusName),name:s(r.MerchantName),gov:s(r.GovernorateName),sup:s(r.Supervisor),user:s(r.UserName)}));
  master={at:Date.now(),file:f.name,data};await kvSet('master',master);init();
}
async function loadBal(f){
  const rows=await readFile(f);
  if(!rows.length||!('Main_ACCOUNT_CODE' in rows[0])){alert('الملف ده مش شيت الأرصدة (مفيش عمود Main_ACCOUNT_CODE)');return}
  const data=rows.map(r=>({id:s(r.Main_ACCOUNT_CODE),main:num(r.main_balance),air:num(r.Airtime_BALANCE),cin:num(r.CashIn_BALANCE),cout:num(r.CashOut_and_Purchase_BALANCE),pts:num(r.Super_Points_BALANCE),nota:num(r.Nota_Dues),sup:s(r.Supervisor),user:s(r.UserName),name:s(r['المحل']).startsWith('=')?'':s(r['المحل'])}));
  bal={at:Date.now(),file:f.name,data};await kvSet('bal',bal);init();
}
function fmtDate(t){return new Date(t).toLocaleString('ar-EG',{dateStyle:'short',timeStyle:'short'})}
const fmt=n=>(Math.round(n*100)/100).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});

function th(){return{main:num($('thMain').value),air:num($('thAir').value)}}
function cls(r,t){return{red:r.main<t.main,yellow:r.air<t.air}}

function init(){
  $('mInfo').textContent=master?`${master.data.length.toLocaleString()} ماكينة، ${master.file}، ${fmtDate(master.at)}`:'لم يُرفع بعد';
  $('bInfo').textContent=bal?`${bal.data.length.toLocaleString()} حساب، ${bal.file}، ${fmtDate(bal.at)}`:'لم يُرفع بعد';
  $('stamp').textContent=bal?'آخر شيت: '+fmtDate(bal.at):'';
  byId=new Map(); if(master)master.data.forEach(m=>byId.set(m.id,m));
  fillSelects();
  render();
}
function fillSelects(){
  const curS=$('sup').value,curR=$('rep').value;
  const sups=bal?[...new Set(bal.data.map(r=>r.sup))].sort():[];
  $('sup').innerHTML='<option value="">كل المشرفين</option>'+sups.map(r=>`<option>${esc(r)}</option>`).join('');
  if(sups.includes(curS))$('sup').value=curS;
  fillReps(curR);
}
function fillReps(keep){
  const sv=$('sup').value;
  const reps=bal?[...new Set(bal.data.filter(r=>!sv||r.sup===sv).map(r=>r.user))].sort():[];
  $('rep').innerHTML='<option value="">كل المناديب</option>'+reps.map(r=>`<option>${esc(r)}</option>`).join('');
  if(keep&&reps.includes(keep))$('rep').value=keep;
}
function enriched(){
  return bal.data.map(r=>{const m=byId.get(r.id);return{...r,shop:m?m.name:(r.name||''),serial:m?m.serial:'',status:m?m.status:'',gov:m?m.gov:'',matched:!!m}})
}
function render(){
  if(!bal){$('tbl').innerHTML='';$('sum').innerHTML='';return}
  localStorage.setItem('th',JSON.stringify(th()));
  const t=th(), all=enriched();
  // summary per rep (UserName), limited to the chosen supervisor
  const sv0=$('sup').value;
  const g={};all.filter(r=>!sv0||r.sup===sv0).forEach(r=>{const o=g[r.user]=g[r.user]||{sup:r.sup,n:0,red:0,yellow:0};const c=cls(r,t);o.n++;if(c.red)o.red++;if(c.yellow)o.yellow++});
  $('sum').innerHTML='<tr><th>المندوب</th><th>المشرف</th><th class="n">الحسابات</th><th class="n">أحمر</th><th class="n">أصفر</th></tr>'+Object.keys(g).sort().map(k=>`<tr class="clk" data-rep="${esc(k)}" data-sup="${esc(g[k].sup)}"><td>${esc(k)}</td><td>${esc(g[k].sup)}</td><td class="n">${g[k].n}</td><td class="n red">${g[k].red}</td><td class="n yellow">${g[k].yellow}</td></tr>`).join('');
  [...$('sum').querySelectorAll('tr[data-rep]')].forEach(tr=>tr.onclick=()=>{$('sup').value=tr.dataset.sup;fillReps(tr.dataset.rep);$('rep').value=tr.dataset.rep;render();window.scrollTo({top:$('tbl').offsetTop-200,behavior:'smooth'})});
  // table
  const sup=$('sup').value, rep=$('rep').value, show=$('show').value, st=$('status').value, q=$('q').value.trim().toLowerCase();
  view=all.filter(r=>{
    if(sup&&r.sup!==sup)return false;
    if(rep&&r.user!==rep)return false;
    if(st&&r.status!==st)return false;
    const c=cls(r,t);
    if(show==='flag'&&!c.red&&!c.yellow)return false;
    if(show==='red'&&!c.red)return false;
    if(show==='yellow'&&!c.yellow)return false;
    if(q&&!(r.shop.toLowerCase().includes(q)||r.serial.toLowerCase().includes(q)||r.id.includes(q)||r.user.toLowerCase().includes(q)))return false;
    return true}).sort((a,b)=>a.main-b.main);
  $('tTitle').textContent=(rep||(sup?'كل مناديب '+sup:'كل المناديب'))+` (${view.length})`;
  const nm=all.filter(r=>!r.matched).length;
  $('note').textContent=master?'':'ارفع ملف الماكينات عشان تظهر أسماء المحلات';
  $('tbl').innerHTML='<tr><th>كود الحساب</th><th>المحل</th><th>المندوب</th><th>المشرف</th><th>السيريال</th><th class="n">الرئيسي</th><th class="n">الإيرتايم</th><th>الحالة</th></tr>'+view.map(r=>{const c=cls(r,t);return`<tr><td>${r.id}</td><td>${esc(r.shop)||'<span class=muted>غير معروف</span>'}</td><td>${esc(r.user)}</td><td>${esc(r.sup)}</td><td>${esc(r.serial)}</td><td class="n ${c.red?'red':''}">${fmt(r.main)}</td><td class="n ${c.yellow?'yellow':''}">${fmt(r.air)}</td><td>${esc(r.status)}</td></tr>`}).join('');
  ['bImg','bPdf','bTxt'].forEach(i=>$(i).disabled=!view.length);
  const um=master?all.filter(r=>!r.matched):[];
  $('unm').hidden=!um.length;
  $('unmT').innerHTML='<tr><th>كود الحساب</th><th>المندوب</th><th class="n">الرئيسي</th><th class="n">الإيرتايم</th></tr>'+um.map(r=>`<tr><td>${r.id}</td><td>${esc(r.sup)}</td><td class="n">${fmt(r.main)}</td><td class="n">${fmt(r.air)}</td></tr>`).join('');
}
function esc(x){return String(x||'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]))}

// ---- export ----
const PER=40;
function pages(){const out=[];for(let i=0;i<view.length;i+=PER)out.push(view.slice(i,i+PER));return out}
function drawPage(rows,pg,total){
  const t=th(),W=900,rh=34,top=90,H=top+rh+rows.length*rh+30,dpr=2;
  const cv=document.createElement('canvas');cv.width=W*dpr;cv.height=H*dpr;const x=cv.getContext('2d');x.scale(dpr,dpr);
  x.fillStyle='#fff';x.fillRect(0,0,W,H);
  const font=(sz,b)=>`${b?'bold ':''}${sz}px Tahoma,Arial,sans-serif`;
  x.direction='rtl';x.textBaseline='middle';
  x.fillStyle='#0b3a6e';x.fillRect(0,0,W,60);
  x.fillStyle='#fff';x.font=font(22,1);x.textAlign='right';x.fillText(expTitle()+'  -  الأرصدة',W-16,30);
  x.font=font(13);x.textAlign='left';x.direction='ltr';x.fillText(`${bal?fmtDate(bal.at):''}  |  ${pg}/${total}`,16,30);
  x.direction='rtl';x.fillStyle='#334155';x.font=font(13);x.textAlign='right';
  x.fillText(`الأحمر: الرئيسي أقل من ${t.main}    الأصفر: الإيرتايم أقل من ${t.air}`,W-16,76);
  // columns (x ranges): code, shop, main, air  (RTL layout: code at right)
  const noRep=!$('rep').value;
  const cols=[{k:'id',w:110,l:'كود الحساب',a:'c'},{k:'shop',w:noRep?250:370,l:'المحل',a:'r'},...(noRep?[{k:'user',w:120,l:'المندوب',a:'c'}]:[]),{k:'main',w:140,l:'الرئيسي',a:'n'},{k:'air',w:140,l:'الإيرتايم',a:'n'},{k:'serial',w:130,l:'السيريال',a:'c'}];
  let xr=W-10; const pos=cols.map(c=>{const o={...c,x1:xr,x0:xr-c.w};xr-=c.w;return o});
  const y0=top;
  x.fillStyle='#e2e8f0';x.fillRect(xr,y0,W-10-xr,rh);
  x.fillStyle='#0f172a';x.font=font(14,1);
  pos.forEach(c=>{x.textAlign='center';x.direction='rtl';x.fillText(c.l,(c.x0+c.x1)/2,y0+rh/2)});
  rows.forEach((r,i)=>{
    const y=y0+rh+i*rh,cl=cls(r,t);
    pos.forEach(c=>{
      if(c.k==='main'&&cl.red){x.fillStyle='#fecaca';x.fillRect(c.x0,y,c.w,rh)}
      if(c.k==='air'&&cl.yellow){x.fillStyle='#fef08a';x.fillRect(c.x0,y,c.w,rh)}
      x.fillStyle='#0f172a';x.font=font(14);
      let v=c.k==='main'||c.k==='air'?fmt(r[c.k]):r[c.k];
      if(c.k==='shop'){x.direction='rtl';x.textAlign='right';let s2=v||'';while(x.measureText(s2).width>c.w-12&&s2.length>3)s2=s2.slice(0,-2);x.fillText(s2,c.x1-8,y+rh/2)}
      else{x.direction='ltr';x.textAlign='center';x.fillText(v||'',(c.x0+c.x1)/2,y+rh/2)}
    });
    x.strokeStyle='#cbd5e1';x.beginPath();x.moveTo(xr,y+rh);x.lineTo(W-10,y+rh);x.stroke();
  });
  x.strokeStyle='#94a3b8';x.strokeRect(xr,y0,W-10-xr,rh+rows.length*rh);
  pos.forEach(c=>{x.beginPath();x.moveTo(c.x0,y0);x.lineTo(c.x0,y0+rh+rows.length*rh);x.stroke()});
  return cv;
}
const expTitle=()=>$('rep').value||($('sup').value?'كل مناديب '+$('sup').value:'كل المناديب');
const fname=()=>`${$('rep').value||$('sup').value||'all'}_${new Date().toISOString().slice(0,16).replace(/[:T]/g,'-')}`;
function dl(url,name){const a=document.createElement('a');a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove()}
$('bImg').onclick=async()=>{const ps=pages();for(let i=0;i<ps.length;i++){const cv=drawPage(ps[i],i+1,ps.length);dl(cv.toDataURL('image/png'),`${fname()}_${i+1}.png`);await new Promise(r=>setTimeout(r,400))}};
function makePdf(pages){ // pages: [{jpeg:Uint8Array,w,h}] ; no external library
  const enc=new TextEncoder(),parts=[],offs=[];let len=0;
  const push=b=>{if(typeof b==='string')b=enc.encode(b);parts.push(b);len+=b.length};
  const obj=(n,body)=>{offs[n]=len;push(n+' 0 obj\n');push(body);push('\nendobj\n')};
  push('%PDF-1.4\n');
  const N=pages.length;
  obj(1,'<< /Type /Catalog /Pages 2 0 R >>');
  obj(2,'<< /Type /Pages /Count '+N+' /Kids ['+pages.map((_,i)=>(3+i*3)+' 0 R').join(' ')+'] >>');
  pages.forEach((p,i)=>{
    const pw=595,ph=Math.round(pw*p.h/p.w),pn=3+i*3,cn=pn+1,im=pn+2;
    obj(pn,'<< /Type /Page /Parent 2 0 R /MediaBox [0 0 '+pw+' '+ph+'] /Resources << /XObject << /I'+i+' '+im+' 0 R >> >> /Contents '+cn+' 0 R >>');
    const c='q '+pw+' 0 0 '+ph+' 0 0 cm /I'+i+' Do Q';
    obj(cn,'<< /Length '+c.length+' >>\nstream\n'+c+'\nendstream');
    offs[im]=len;push(im+' 0 obj\n<< /Type /XObject /Subtype /Image /Width '+p.w+' /Height '+p.h+' /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length '+p.jpeg.length+' >>\nstream\n');push(p.jpeg);push('\nendstream\nendobj\n');
  });
  const total=3+N*3,xr=len;
  push('xref\n0 '+total+'\n0000000000 65535 f \n');
  for(let n=1;n<total;n++)push(String(offs[n]).padStart(10,'0')+' 00000 n \n');
  push('trailer\n<< /Size '+total+' /Root 1 0 R >>\nstartxref\n'+xr+'\n%%EOF');
  return new Blob(parts,{type:'application/pdf'});
}
function dataUrlBytes(u){const b=atob(u.split(',')[1]),a=new Uint8Array(b.length);for(let i=0;i<b.length;i++)a[i]=b.charCodeAt(i);return a}
$('bPdf').onclick=()=>{const ps=pages();
  const pg=ps.map((p,i)=>{const cv=drawPage(p,i+1,ps.length);return{jpeg:dataUrlBytes(cv.toDataURL('image/jpeg',0.92)),w:cv.width,h:cv.height}});
  const url=URL.createObjectURL(makePdf(pg));dl(url,fname()+'.pdf');setTimeout(()=>URL.revokeObjectURL(url),10000)};
$('bTxt').onclick=async()=>{const t=th();
  const head=`${expTitle()} - الأرصدة${bal?' ('+fmtDate(bal.at)+')':''}`;
  const lines=view.map(r=>{const c=cls(r,t);return `${r.id} | ${r.shop||'-'} |${$('rep').value?'':' '+r.user+' |'} ${fmt(r.main)}${c.red?' 🔴':''} | ${fmt(r.air)}${c.yellow?' 🟡':''}`});
  const txt=head+'\n'+lines.join('\n');
  try{await navigator.clipboard.writeText(txt);$('note').textContent='تم النسخ ('+view.length+' سطر)'}catch(e){const ta=document.createElement('textarea');ta.value=txt;document.body.appendChild(ta);ta.select();document.execCommand('copy');ta.remove();$('note').textContent='تم النسخ'}};

$('fMaster').onchange=e=>e.target.files[0]&&loadMaster(e.target.files[0]);
$('fBal').onchange=e=>e.target.files[0]&&loadBal(e.target.files[0]);
$('sup').oninput=()=>{fillReps('');render()};
['rep','thMain','thAir','show','status'].forEach(i=>$(i).oninput=render);
$('q').oninput=render;
try{const t=JSON.parse(localStorage.getItem('th'));if(t){$('thMain').value=t.main;$('thAir').value=t.air}}catch(e){}
(async()=>{master=await kvGet('master')||null;bal=await kvGet('bal')||null;init()})();
