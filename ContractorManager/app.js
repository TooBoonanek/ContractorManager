'use strict';
const $ = (id) => document.getElementById(id);
const STORE_KEY = 'contractor-manager-nationalities-v1';
let workbookRows = [];
let people = [];
let currentFileName = '';
let posHeader = '';

const NATIONALITIES = ['ไทย','ลาว','พม่า'];
const NAT_CLASS = {'ไทย':'th','ลาว':'la','พม่า':'mm'};
const natBadge = n => `<span class="nat ${NAT_CLASS[n]||'none'}">${n||'ยังไม่ระบุ'}</span>`;
// แนะนำสัญชาติจากข้อความในคอลัมน์ตำแหน่งเท่านั้น (เช่น "ช่างปูน(พม่า)") ไม่เดาจากชื่อ
function hintNationality(pos){ if(/พม่า|เมียนมา/.test(pos)) return 'พม่า'; if(/ลาว/.test(pos)) return 'ลาว'; return ''; }
const natOf = p => nationalityMap[nationalityKey(p)] || p.hint || '';
const fmt = n => (Number(n || 0)).toFixed(2);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));

function loadNationalityMap(){
  try { return migrateKeys(JSON.parse(localStorage.getItem(STORE_KEY) || '{}')); }
  catch { return {}; }
}
function saveNationalityMap(map){ localStorage.setItem(STORE_KEY, JSON.stringify(map)); }
let nationalityMap = loadNationalityMap();

function normalizeHeader(v){ return String(v ?? '').trim().replace(/\s+/g,'').toLowerCase(); }
function findColumn(headers, candidates){
  const normalized = headers.map(normalizeHeader);
  for(const c of candidates){ const i = normalized.indexOf(normalizeHeader(c)); if(i >= 0) return i; }
  return -1;
}
function parseExcelDateTime(value){
  if(value instanceof Date && !isNaN(value)) return value;
  if(typeof value === 'number' && window.XLSX){
    const p = XLSX.SSF.parse_date_code(value);
    if(p) return new Date(p.y,p.m-1,p.d,p.H,p.M,Math.floor(p.S));
  }
  const s = String(value ?? '').trim();
  // Source file uses day/month/year, e.g. 2/12/2026 07:50:55.
  const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
  if(m){
    let y = Number(m[3]); if(y < 100) y += 2000;
    return new Date(y,Number(m[2])-1,Number(m[1]),Number(m[4]||0),Number(m[5]||0),Number(m[6]||0));
  }
  const d = new Date(s);
  return isNaN(d) ? null : d;
}
function dateKey(d){ return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`; }
function dateLabel(key){ const [y,m,d]=key.split('-'); return `${d}/${m}/${y}`; }
function minutesOfDay(d){ return d.getHours()*60+d.getMinutes()+d.getSeconds()/60; }
function durationBetween(a,b){ return Math.max(0,b-a); }
function regularMinutes(first,last){
  const a=minutesOfDay(first), b=minutesOfDay(last);
  const windows=[[480,720],[780,1020]];
  return windows.reduce((sum,[start,end])=>sum+Math.max(0,Math.min(b,end)-Math.max(a,start)),0);
}
function otMinutes(last){
  return Math.max(0,minutesOfDay(last)-1020);
}
function prefixOf(name){
  const s=String(name||'').trim();
  if(/^น\.?\s*ส\.?/i.test(s) || /^นส\./i.test(s) || /^นางสาว/.test(s)) return 'นส.';
  if(/^นาง/.test(s)) return 'นาง';
  if(/^นาย/.test(s)) return 'นาย';
  return 'ไม่ระบุ';
}
// จำสัญชาติด้วย "รหัสที่เครื่อง" อย่างเดียว (ย้ายชุดแล้วไม่ต้องระบุใหม่); ถ้าไม่มีรหัสใช้ชุด+ชื่อ
function nationalityKey(person){ return person.employeeCode ? `code:${person.employeeCode}` : `${person.group}::${person.name}`; }
// แปลงคีย์รุ่นเก่า (ชุด::รหัส) เป็นคีย์ใหม่ (code:รหัส)
function migrateKeys(m){
  const out={};
  for(const [k,v] of Object.entries(m||{})){
    const x=k.match(/^.*::(\d+)$/);
    out[x?`code:${x[1]}`:k]=v;
  }
  return out;
}

function readRows(matrix){
  if(!matrix.length) throw new Error('ไฟล์ไม่มีข้อมูล');
  const headers = matrix[0] || [];
  const idx = {
    group:findColumn(headers,['แผนก','ชุด','หน่วยงาน']),
    name:findColumn(headers,['ชื่อ','ชื่อ-สกุล','ชื่อสกุล']),
    code:findColumn(headers,['รหัสที่เครื่อง','รหัสบนเครื่อง','รหัส']),
    datetime:findColumn(headers,['วัน/เวลา','วันที่เวลา','เวลา']),
    io:findColumn(headers,['เข้า/ออก','เข้าออก','I/O'])
  };
  const posIdx = findColumn(headers,['รหัสพนักงาน','ตำแหน่ง']);
  posHeader = posIdx>=0 ? String(headers[posIdx]).trim() : '';
  if(idx.code<0) idx.code=posIdx;
  const missing = Object.entries(idx).filter(([,v])=>v<0).map(([k])=>k);
  if(missing.length) throw new Error('ไม่พบคอลัมน์ที่จำเป็น: '+missing.join(', '));
  const grouped = new Map();
  for(let i=1;i<matrix.length;i++){
    const row=matrix[i]; if(!row || row.every(v=>v==null || String(v).trim()==='')) continue;
    const group=String(row[idx.group]??'').trim() || 'ไม่ระบุชุด';
    const name=String(row[idx.name]??'').trim() || 'ไม่ระบุชื่อ';
    const code=String(row[idx.code]??'').trim();
    const dt=parseExcelDateTime(row[idx.datetime]);
    const io=String(row[idx.io]??'').trim().toUpperCase();
    if(!dt || !['I','O'].includes(io)) continue;
    const day=dateKey(dt);
    const personId=code ? `${group}::code:${code}` : `${group}::name:${name}`;
    const key=`${personId}|${day}`;
    if(!grouped.has(key)) grouped.set(key,{personId,employeeCode:code,position:posIdx>=0?String(row[posIdx]??'').trim():'',group,name,day,ins:[],outs:[],scanCount:0});
    const p=grouped.get(key);
    p.scanCount++;
    if(io==='I') p.ins.push(dt); else p.outs.push(dt);
  }
  const out=[...grouped.values()].map(p=>{
    p.ins.sort((a,b)=>a-b); p.outs.sort((a,b)=>a-b);
    p.firstIn=p.ins[0]||null; p.lastOut=p.outs[p.outs.length-1]||null;
    p.status=p.firstIn&&p.lastOut?'ครบ':'ไม่ครบ';
    p.regular=p.status==='ครบ'?regularMinutes(p.firstIn,p.lastOut):0;
    p.ot=p.status==='ครบ'?otMinutes(p.lastOut):0;
    p.prefix=prefixOf(p.name);
    p.hint=hintNationality(p.position);
    p.nationality=natOf(p);
    return p;
  }).sort((a,b)=>a.group.localeCompare(b.group,'th')||a.name.localeCompare(b.name,'th')||a.day.localeCompare(b.day));
  const gs=[...new Set(out.map(p=>p.group))], cnt={}, seen=new Map();
  out.forEach(p=>{
    if(!seen.has(p.personId)){ cnt[p.group]=(cnt[p.group]||0)+1; seen.set(p.personId,[gs.indexOf(p.group)+1,cnt[p.group]]); }
    [p.groupSeq,p.seqInGroup]=seen.get(p.personId);
  });
  return out;
}

function timeLabel(d){ return d ? d.toLocaleTimeString('th-TH',{hour:'2-digit',minute:'2-digit',second:'2-digit',hour12:false}) : '—'; }
const uniqOf=arr=>[...new Map(arr.map(p=>[p.personId,p])).values()];
const natCount=(a,x)=>a.filter(p=>(p.nationality||'')===x).length;
const seqLabel=p=>`${p.groupSeq}.${String(p.seqInGroup).padStart(2,'0')}`;
const match=(p,q)=>!q||`${p.name} ${p.employeeCode} ${p.position} ${p.group}`.toLowerCase().includes(q);
const natMatch=(p,f)=>!f||(f==='ยังไม่ระบุ'?!p.nationality:p.nationality===f);
const hrs=(arr,k)=>arr.reduce((s,p)=>s+p[k],0)/60;
function otDist(arr){
  const f=Math[$('otRound').value], m=new Map();
  arr.filter(p=>p.ot>0).forEach(p=>{ const k=f(p.ot/60); m.set(k,(m.get(k)||0)+1); });
  const dist=[...m].sort((a,b)=>a[0]-b[0]), max=Math.max(0,...dist.map(d=>d[1]));
  return {dist,max,top:dist.filter(d=>d[1]===max).map(d=>d[0]),total:dist.reduce((s,d)=>s+d[1],0)};
}
const hLabel=h=>h===0?($('otRound').value==='round'?'<30 นาที':'<1 ชม.'):h+' ชม.';
function renderOtMode(){
  const groups=[...new Set(people.map(p=>p.group))];
  const row=(i,g,arr,cls='')=>{ const o=otDist(arr);
    return `<tr class="${cls}"><td class="num">${i}</td><td>${esc(g)}</td><td><b>${o.total?o.top.map(hLabel).join(' / '):'—'}</b></td><td class="num">${o.total?o.max:0}</td><td class="num">${o.total}</td><td>${o.dist.map(([h,n])=>`${hLabel(h)} ${n} คน`).join(' · ')||'ไม่มีผู้ทำ OT'}</td></tr>`; };
  $('otMode').innerHTML=`<table><thead><tr><th class="num">ที่</th><th>ชุดผู้รับเหมา</th><th>ส่วนใหญ่ทำ OT</th><th class="num">จำนวนคน</th><th class="num">ทำ OT ทั้งหมด</th><th>การกระจายตามชั่วโมง</th></tr></thead><tbody>${groups.map((g,i)=>row(i+1,g,people.filter(p=>p.group===g))).join('')}${row('','รวมทั้งหมด',people,'total')}</tbody></table>`;
}
function refresh(){ renderGroupSummary(); renderOtMode(); renderNatStats(); renderNationalityList(); renderDetails(); }
function setNat(key,val){
  if(val) nationalityMap[key]=val; else delete nationalityMap[key];
  try{ saveNationalityMap(nationalityMap); }catch{}
  people.forEach(p=>{ if(nationalityKey(p)===key) p.nationality=natOf(p); });
}
function aggregate(){
  const groups=[...new Set(people.map(p=>p.group))];
  $('totalPeople').textContent=uniqOf(people).length;
  $('totalGroups').textContent=groups.length;
  $('totalRegular').textContent=fmt(hrs(people,'regular'));
  $('totalOT').textContent=fmt(hrs(people,'ot'));
  const opts='<option value="">ทุกชุด</option>'+groups.map((g,i)=>`<option value="${esc(g)}">${i+1}. ${esc(g)}</option>`).join('');
  $('groupFilter').innerHTML=opts; $('detailGroupFilter').innerHTML=opts;
  const nopts='<option value="">ทุกสัญชาติ</option>'+[...NATIONALITIES,'ยังไม่ระบุ'].map(n=>`<option>${n}</option>`).join('');
  $('nationalityFilter').innerHTML=nopts; $('detailNatFilter').innerHTML=nopts;
  refresh();
}
const PREFIXES=['นาย','นาง','นส.'];
const preCount=(a,n,x)=>a.filter(p=>(p.nationality||'')===n&&p.prefix===x).length;
const nz=n=>n>0?n:'';   // ซ่อนเลข 0 ในตารางสรุปให้อ่านง่าย
function sumRow(seq,label,arr,cls=''){
  const a=uniqOf(arr);
  const cells=[...NATIONALITIES,''].map(n=>{ const c=NAT_CLASS[n]||'none';
    return `<td class="num nat-${c} grp">${nz(natCount(a,n))}</td>`+PREFIXES.map(x=>`<td class="num">${nz(preCount(a,n,x))}</td>`).join(''); }).join('');
  return `<tr class="${cls}"><td class="num">${seq}</td><td>${esc(label)}</td><td class="num">${a.length}</td>${cells}<td class="num">${hrs(arr,'regular')>0?fmt(hrs(arr,'regular')):''}</td><td class="num">${hrs(arr,'ot')>0?fmt(hrs(arr,'ot')):''}</td></tr>`;
}
function renderGroupSummary(){
  const groups=[...new Set(people.map(p=>p.group))];
  const head1=[...NATIONALITIES,''].map(n=>`<th colspan="4" class="num grp nat-${NAT_CLASS[n]||'none'}">${n||'ยังไม่ระบุสัญชาติ'}</th>`).join('');
  const head2=[...NATIONALITIES,''].map(()=>'<th class="num grp">รวม</th><th class="num">นาย</th><th class="num">นาง</th><th class="num">นส.</th>').join('');
  $('groupSummary').innerHTML=`<table class="wide"><thead><tr><th rowspan="2" class="num">ที่</th><th rowspan="2">ชุดผู้รับเหมา</th><th rowspan="2" class="num">รวม</th>${head1}<th rowspan="2" class="num">ปกติ (ชม.)</th><th rowspan="2" class="num">OT (ชม.)</th></tr><tr>${head2}</tr></thead><tbody>${groups.map((g,i)=>sumRow(i+1,g,people.filter(p=>p.group===g))).join('')}${sumRow('','รวมทั้งหมด',people,'total')}</tbody></table>`;
}
function renderNatStats(){
  const a=uniqOf(people), done=a.filter(p=>p.nationality).length;
  $('natStats').innerHTML=[...NATIONALITIES,''].map(n=>`<button type="button" class="nat-chip ${NAT_CLASS[n]||'none'}" data-nat="${n||'ยังไม่ระบุ'}"><b>${natCount(a,n)}</b><span>${n||'ยังไม่ระบุ'}</span><small>${PREFIXES.map(x=>x+' '+preCount(a,n,x)).join(' · ')}</small></button>`).join('')+`<div class="nat-progress"><span>ระบุสัญชาติแล้ว ${done}/${a.length} คน</span><div class="bar"><i style="width:${a.length?done/a.length*100:0}%"></i></div></div>`;
}
function natList(){
  const q=$('personSearch').value.trim().toLowerCase(), gf=$('groupFilter').value, nf=$('nationalityFilter').value, eng=$('engOnly').checked;
  return uniqOf(people).filter(p=>(!gf||p.group===gf)&&natMatch(p,nf)&&match(p,q)&&(!eng||/[A-Za-z]/.test(p.name)));
}
function renderNationalityList(){
  const list=natList(), y=window.scrollY;
  $('listCount').textContent=`แสดง ${list.length} จาก ${uniqOf(people).length} คน`;
  $('nationalityList').innerHTML=list.length?list.map((p,i)=>{
    const key=nationalityKey(p), saved=nationalityMap[key], cur=p.nationality;
    return `<div class="person-row"><div class="seq">${i+1}</div><div class="who"><div class="person-name">${esc(p.name)}</div><div class="person-meta">รหัส ${esc(p.employeeCode||'—')} · ${esc(p.position||'ไม่มีตำแหน่ง')}<br>${esc(p.group)}${!saved&&p.hint?` · <em>แนะนำจากตำแหน่ง: ${p.hint}</em>`:''}</div></div><div class="seg" data-key="${esc(key)}">${NATIONALITIES.map(n=>`<button type="button" class="${NAT_CLASS[n]} ${cur===n?'on':''} ${cur===n&&!saved?'hint':''}" data-nat="${n}" aria-pressed="${cur===n}">${n}</button>`).join('')}<button type="button" class="clr" data-nat="" title="ล้าง" aria-label="ล้างสัญชาติ">✕</button></div></div>`;
  }).join(''):'<div class="empty">ไม่พบรายชื่อที่ตรงกับการค้นหา</div>';
  window.scrollTo(0,y);
}
function bulk(val,onlyHint){
  const l=natList().filter(p=>!onlyHint||(p.hint&&!nationalityMap[nationalityKey(p)]));
  if(!l.length){ alert('ไม่มีรายการที่เข้าเงื่อนไข'); return; }
  if(!confirm(onlyHint?`ยืนยันสัญชาติตามคำแนะนำจากตำแหน่ง ${l.length} คน?`:`ตั้งสัญชาติ "${val||'ยังไม่ระบุ'}" ให้ ${l.length} คนที่แสดงอยู่?`)) return;
  l.forEach(p=>setNat(nationalityKey(p),onlyHint?p.hint:val)); refresh();
}
let sortKey='', sortDir=1;
const why=p=>!p.firstIn?'ไม่มีเวลาเข้า':!p.lastOut?'ไม่มีเวลาออก':'';
const SORTERS={day:p=>p.day,group:p=>p.group,name:p=>p.name,code:p=>p.employeeCode,position:p=>p.position,nat:p=>p.nationality||'ฮฮ',first:p=>p.firstIn?minutesOfDay(p.firstIn):9999,last:p=>p.lastOut?minutesOfDay(p.lastOut):-1,status:p=>p.status,regular:p=>p.regular,ot:p=>p.ot};
function renderDetails(){
  const q=$('detailSearch').value.trim().toLowerCase(), gf=$('detailGroupFilter').value, sf=$('statusFilter').value, nf=$('detailNatFilter').value;
  const list=people.filter(p=>(!gf||p.group===gf)&&(!sf||p.status===sf)&&natMatch(p,nf)&&match(p,q));
  if(sortKey){ const f=SORTERS[sortKey]; list.sort((a,b)=>{ const x=f(a),y=f(b); return (typeof x==='number'?x-y:String(x).localeCompare(String(y),'th'))*sortDir; }); }
  $('detailCount').textContent=`แสดง ${list.length} จาก ${people.length} รายการ · แตะหัวคอลัมน์เพื่อเรียงลำดับ`;
  const th=(k,l,c='')=>`<th class="sortable ${c}" data-sort="${k}">${l}${sortKey===k?(sortDir>0?' ▲':' ▼'):''}</th>`;
  $('detailTable').innerHTML=list.length?`<table><thead><tr><th class="num">ที่</th>${th('day','วันที่')}${th('group','ชุด')}${th('name','ชื่อ')}${th('code','รหัสที่เครื่อง')}${th('position',esc(posHeader||'ตำแหน่ง'))}${th('nat','สัญชาติ')}${th('first','เข้าแรก')}${th('last','ออกสุดท้าย')}${th('status','สถานะ')}${th('regular','ปกติ (ชม.)','num')}${th('ot','OT (ชม.)','num')}</tr></thead><tbody>${list.map((p,i)=>`<tr><td class="num">${i+1}</td><td>${dateLabel(p.day)}</td><td>${esc(p.group)}</td><td>${esc(p.name)}</td><td>${esc(p.employeeCode||'—')}</td><td>${esc(p.position||'—')}</td><td>${natBadge(p.nationality)}</td><td>${timeLabel(p.firstIn)}</td><td>${timeLabel(p.lastOut)}</td><td>${p.status==='ครบ'?'<span class="good">ครบ</span>':`<span class="bad">ไม่ครบ</span> <small class="muted">${why(p)}</small>`}</td><td class="num">${fmt(p.regular/60)}</td><td class="num">${fmt(p.ot/60)}</td></tr>`).join('')}</tbody></table>`:'<div class="empty">ไม่มีรายการ</div>';
}
function summaryText(){
  const days=[...new Set(people.map(p=>p.day))].sort(), a=uniqOf(people);
  const natLine=arr=>[...NATIONALITIES,''].map(n=>`${n||'ยังไม่ระบุ'} ${natCount(arr,n)}`).join(' · ');
  const lines=[`สรุปเวลาทำงานผู้รับเหมา ${days.length>1?dateLabel(days[0])+' - '+dateLabel(days[days.length-1]):dateLabel(days[0])}`,`รวม ${a.length} คน (${natLine(a)})`,`ชั่วโมงปกติ ${fmt(hrs(people,'regular'))} · OT ${fmt(hrs(people,'ot'))} · ข้อมูลไม่ครบ ${people.filter(p=>p.status!=='ครบ').length} รายการ`,''];
  [...new Set(people.map(p=>p.group))].forEach((g,i)=>{ const arr=people.filter(p=>p.group===g), u=uniqOf(arr), o=otDist(arr);
    lines.push(`${i+1}. ${g}`,`   ${u.length} คน (${natLine(u)})`,`   ปกติ ${fmt(hrs(arr,'regular'))} · OT ${fmt(hrs(arr,'ot'))}`+(o.total?` · OT ส่วนใหญ่ ${o.top.map(hLabel).join('/')} (${o.max} คน)`:'')); });
  return lines.join('\n');
}
async function copySummary(){
  const t=summaryText();
  try{ await navigator.clipboard.writeText(t); }
  catch{ const ta=document.createElement('textarea'); ta.value=t; document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove(); }
  $('uploadMessage').textContent='คัดลอกสรุปแล้ว วางในไลน์ได้เลย'; $('uploadMessage').className='message success';
}
function backupNat(){
  const a=document.createElement('a');
  a.href=URL.createObjectURL(new Blob([JSON.stringify({version:1,nationalities:nationalityMap},null,1)],{type:'application/json'}));
  a.download='nationalities-backup.json'; a.click(); setTimeout(()=>URL.revokeObjectURL(a.href),1000);
}
async function restoreNat(file){
  if(!file) return;
  try{
    const d=JSON.parse(await file.text()), m=migrateKeys(d.nationalities||d); let n=0;
    for(const [k,v] of Object.entries(m)) if(NATIONALITIES.includes(v)){ nationalityMap[k]=v; n++; }
    try{ saveNationalityMap(nationalityMap); }catch{}
    people.forEach(p=>{ p.nationality=natOf(p); }); if(people.length) refresh();
    alert(`นำเข้าสัญชาติ ${n} รายการแล้ว`);
  }catch{ alert('ไฟล์สำรองไม่ถูกต้อง'); }
}
async function handleFile(file){
  if(!file) return;
  currentFileName=file.name;
  $('fileName').textContent=file.name;
  $('uploadMessage').textContent='กำลังอ่านไฟล์...';
  $('uploadMessage').className='message';
  try{
    if(!window.XLSX) throw new Error('โหลดตัวอ่าน Excel ไม่สำเร็จ กรุณาเชื่อมต่ออินเทอร์เน็ตแล้วเปิดโปรแกรมใหม่');
    const data=await file.arrayBuffer();
    const wb=XLSX.read(data,{type:'array',cellDates:true});
    const first=wb.SheetNames[0];
    const matrix=XLSX.utils.sheet_to_json(wb.Sheets[first],{header:1,defval:'',raw:true});
    workbookRows=matrix;
    $('processBtn').disabled=false;
    $('uploadMessage').textContent=`อ่านไฟล์สำเร็จ · ${first} · ${Math.max(0,matrix.length-1)} แถว`;
    $('uploadMessage').className='message success';
    processFile();
  }catch(err){
    $('processBtn').disabled=true;
    $('uploadMessage').textContent=err.message;
    $('uploadMessage').className='message error';
  }
}
function processFile(){
  try{
    people=readRows(workbookRows);
    if(!people.length) throw new Error('ไม่พบรายการสแกนที่มีวันที่ เวลา และสถานะ I/O ถูกต้อง');
    $('reportSection').hidden=false;
    $('exportBtn').disabled=false; $('copyBtn').disabled=false;
    aggregate();
    const incomplete=people.filter(p=>p.status!=='ครบ').length;
    $('uploadMessage').textContent=`ประมวลผลแล้ว ${people.length} รายการบุคคล/วัน · ข้อมูลเข้าออกไม่ครบ ${incomplete} รายการ`;
    $('uploadMessage').className=incomplete?'message':'message success';
    $('reportSection').scrollIntoView({behavior:'smooth',block:'start'});
  }catch(err){$('uploadMessage').textContent=err.message;$('uploadMessage').className='message error';}
}
function exportExcel(){
  if(!window.XLSX||!people.length) return;
  const r2=n=>Number(n.toFixed(2)), groups=[...new Set(people.map(p=>p.group))];
  const NN=[...NATIONALITIES,''], nl=n=>n||'ยังไม่ระบุ';
  const srow=(i,label,arr)=>{ const a=uniqOf(arr);
    return [i,label,a.length,...NN.flatMap(n=>[natCount(a,n),...PREFIXES.map(x=>preCount(a,n,x))]),r2(hrs(arr,'regular')),r2(hrs(arr,'ot'))]; };
  const summary=[['ที่','ชุดผู้รับเหมา','รวมคน',...NN.flatMap(n=>[nl(n)+' รวม',nl(n)+' นาย',nl(n)+' นาง',nl(n)+' นส.']),'ปกติ (ชม.)','OT (ชม.)']];
  groups.forEach((g,i)=>summary.push(srow(i+1,g,people.filter(p=>p.group===g))));
  summary.push(srow('','รวมทั้งหมด',people));
  const detail=[['ที่','วันที่','ชุด','ชื่อ','รหัสที่เครื่อง',posHeader||'ตำแหน่ง','สัญชาติ','คำนำหน้า','เข้าแรก','ออกสุดท้าย','สถานะ','เวลาปกติ (ชม.)','OT (ชม.)','จำนวนสแกน']];
  people.forEach((p,i)=>detail.push([i+1,dateLabel(p.day),p.group,p.name,p.employeeCode,p.position,p.nationality||'ยังไม่ระบุ',p.prefix,timeLabel(p.firstIn),timeLabel(p.lastOut),p.status+(why(p)?' ('+why(p)+')':''),r2(p.regular/60),r2(p.ot/60),p.scanCount]));
  const roster=[['ที่','ชุด','ชื่อ','รหัสที่เครื่อง',posHeader||'ตำแหน่ง','สัญชาติ','ที่มาของสัญชาติ']];
  uniqOf(people).forEach((p,i)=>roster.push([i+1,p.group,p.name,p.employeeCode,p.position,p.nationality||'ยังไม่ระบุ',nationalityMap[nationalityKey(p)]?'กำหนดเอง':(p.hint?'แนะนำจากตำแหน่ง':'')]));
  const sheet=(aoa,w)=>{ const ws=XLSX.utils.aoa_to_sheet(aoa); ws['!cols']=w.map(x=>({wch:x})); return ws; };
  const otSheet=[['ที่','ชุดผู้รับเหมา','ส่วนใหญ่ทำ OT','จำนวนคน','ทำ OT ทั้งหมด','การกระจาย']];
  const orow=(i,g,arr)=>{ const o=otDist(arr); otSheet.push([i,g,o.total?o.top.map(hLabel).join(' / '):'—',o.max,o.total,o.dist.map(([h,n])=>`${hLabel(h)} ${n} คน`).join(' · ')]); };
  groups.forEach((g,i)=>orow(i+1,g,people.filter(p=>p.group===g))); orow('','รวมทั้งหมด',people);
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,sheet(summary,[5,30,9,...Array(16).fill(11),11,10]),'สรุปแยกชุด');
  XLSX.utils.book_append_sheet(wb,sheet(otSheet,[5,30,16,10,13,60]),'OT ส่วนใหญ่');
  XLSX.utils.book_append_sheet(wb,sheet(detail,[5,12,28,26,14,24,10,10,10,12,9,14,10,11]),'รายละเอียดรายคน');
  XLSX.utils.book_append_sheet(wb,sheet(roster,[5,28,26,14,24,12,18]),'รายชื่อ-สัญชาติ');
  const safe=(currentFileName.replace(/\.(xlsx|xls|csv)$/i,'')||'contractor-report');
  XLSX.writeFile(wb,`${safe}-summary.xlsx`);
}

$('excelFile').addEventListener('change',e=>handleFile(e.target.files[0]));
$('processBtn').addEventListener('click',processFile);
$('exportBtn').addEventListener('click',exportExcel);
['personSearch','engOnly','groupFilter','nationalityFilter'].forEach(id=>$(id).addEventListener(id==='personSearch'?'input':'change',renderNationalityList));
['detailSearch'].forEach(id=>$(id).addEventListener('input',renderDetails));
['detailGroupFilter','statusFilter','detailNatFilter'].forEach(id=>$(id).addEventListener('change',renderDetails));
$('nationalityList').addEventListener('click',e=>{
  const b=e.target.closest('button[data-nat]'); if(!b) return;
  const key=b.closest('.seg').dataset.key, val=b.dataset.nat;
  setNat(key,val&&nationalityMap[key]===val?'':val); refresh();
});
$('natStats').addEventListener('click',e=>{
  const b=e.target.closest('.nat-chip'); if(!b) return;
  $('nationalityFilter').value=b.dataset.nat; renderNationalityList();
  $('nationalityList').scrollIntoView({behavior:'smooth',block:'start'});
});
document.querySelectorAll('[data-bulk]').forEach(b=>b.addEventListener('click',()=>bulk(b.dataset.bulk,false)));
$('applyHints').addEventListener('click',()=>bulk('',true));
$('otRound').addEventListener('change',renderOtMode);
$('detailTable').addEventListener('click',e=>{ const t=e.target.closest('[data-sort]'); if(!t) return; const k=t.dataset.sort; if(sortKey===k) sortDir=-sortDir; else{ sortKey=k; sortDir=1; } renderDetails(); });
$('copyBtn').addEventListener('click',copySummary);
$('backupBtn').addEventListener('click',backupNat);
$('restoreFile').addEventListener('change',e=>{ restoreNat(e.target.files[0]); e.target.value=''; });
// นาฬิกาเวลาไทย (Asia/Bangkok) ปรับทุกวินาที
const TZ='Asia/Bangkok';
function tickClock(){
  const now=new Date();
  $('clockTime').textContent=now.toLocaleTimeString('th-TH',{timeZone:TZ,hour:'2-digit',minute:'2-digit',second:'2-digit',hour12:false})+' น.';
  $('clockDate').textContent=now.toLocaleDateString('th-TH',{timeZone:TZ,weekday:'long',day:'numeric',month:'long',year:'numeric'});
}
tickClock(); setInterval(tickClock,1000);
// หุบ/ขยายแต่ละส่วน (จำสถานะไว้ในเครื่อง)
const FOLD_KEY='contractor-manager-collapsed-v1';
const panels=[...document.querySelectorAll('main .panel')].filter(p=>p.querySelector(':scope > .section-heading, :scope > h2'));
function loadFolds(){ try{ return JSON.parse(localStorage.getItem(FOLD_KEY)||'[]'); }catch{ return []; } }
function saveFolds(){ try{ localStorage.setItem(FOLD_KEY,JSON.stringify(panels.map((p,i)=>p.classList.contains('collapsed')?i:-1).filter(i=>i>=0))); }catch{} }
function updateFoldAll(){ $('foldAll').textContent=panels.some(p=>p.closest('#reportSection')&&!p.classList.contains('collapsed'))?'ยุบทั้งหมด':'ขยายทั้งหมด'; }
function setFold(p,collapsed){ p.classList.toggle('collapsed',collapsed); p.querySelector('.fold').setAttribute('aria-expanded',String(!collapsed)); }
panels.forEach((p,i)=>{
  const head=p.querySelector(':scope > .section-heading, :scope > h2'); head.classList.add('panel-head');
  const b=document.createElement('button'); b.type='button'; b.className='fold'; b.title='หุบ/ขยาย'; b.textContent='▾'; head.appendChild(b);
  head.addEventListener('click',e=>{ if(e.target.closest('select,input,a')||(e.target.closest('button')&&e.target.closest('button')!==b)) return; setFold(p,!p.classList.contains('collapsed')); saveFolds(); updateFoldAll(); });
  setFold(p,loadFolds().includes(i));
});
$('foldAll').addEventListener('click',()=>{ const collapse=$('foldAll').textContent==='ยุบทั้งหมด'; panels.forEach(p=>{ if(p.closest('#reportSection')) setFold(p,collapse); }); saveFolds(); updateFoldAll(); });
updateFoldAll();
