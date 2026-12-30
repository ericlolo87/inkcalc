import {Workbook,addr,colName,colNum,isErr} from './engine.mjs';
import {toXlsx} from './xlsx.mjs';
import {fromCSV,fromXlsx} from './import.mjs';
const $=s=>document.querySelector(s);
const iv=window.__TAURI__&&window.__TAURI__.core.invoke;
const wb=new Workbook();
let sheets=['工作表1'],cur='工作表1';
let sel={c:1,r:1},range=null,ranges=[],anchor=null,editing=false,dragging=false;
const formats={},images={},widths={},heights={};
let merges=[],rules=[],hidden=new Set(),valLists={},prot=new Set();
let freeze={r:0,c:0},hist=[],hidx=-1,sessionRecent=[],zoom=1;
const ROWS=100,COLS=26;
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const key=(c,r)=>cur+'!'+addr(c,r);
const round=v=>Math.round(v*1e6)/1e6;
const norm=(a,b)=>({c1:Math.min(a.c,b.c),r1:Math.min(a.r,b.r),c2:Math.max(a.c,b.c),r2:Math.max(a.r,b.r)});
function allRanges(){return ranges.length?ranges:(range?[range]:[{c1:sel.c,r1:sel.r,c2:sel.c,r2:sel.r}]);}
function bounds(){const a=allRanges();return a[a.length-1];}
function eachCell(fn){for(const b of allRanges())for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++)fn(c,r);}
function each(fn){eachCell((c,r)=>{const k=key(c,r);formats[k]=formats[k]||{};fn(formats[k]);});}
function fmtVal(v,f){
  if(isErr(v))return v.code;
  if(v==null)return '';
  if(typeof v==='number'){
    if(f.fmt==='$')return '$'+v.toFixed(f.dp??2);
    if(f.fmt==='0%')return (v*100).toFixed(f.dp??0)+'%';
    if(f.dp!=null)return v.toFixed(f.dp);
    return String(round(v));
  }
  return typeof v==='boolean'?(v?'TRUE':'FALSE'):String(v);
}
const leftOf=c=>{let x=44;for(let i=1;i<c;i++)x+=widths[i]||84;return x;};
function inRange(b,c,r){return c>=b.c1&&c<=b.c2&&r>=b.r1&&r<=b.r2;}
function matchRule(ru,v){
  if(typeof v!=='number')return ru.type==='text'&&String(v).includes(ru.v);
  if(ru.type==='gt')return v>ru.v;
  if(ru.type==='lt')return v<ru.v;
  if(ru.type==='eq')return v===ru.v;
  if(ru.type==='between')return v>=ru.v&&v<=ru.v2;
  return false;
}
function render(){
  const skip=new Set(),anch={};
  for(const m of merges){anch[m.c1+','+m.r1]=m;
    for(let r=m.r1;r<=m.r2;r++)for(let c=m.c1;c<=m.c2;c++)if(!(c===m.c1&&r===m.r1))skip.add(c+','+r);}
  let h='<table><thead><tr><th class="corner"></th>';
  for(let c=1;c<=COLS;c++)h+='<th data-c="'+c+'" style="width:'+(widths[c]||84)+'px">'+colName(c)+'</th>';
  h+='</tr></thead><tbody>';
  for(let r=1;r<=ROWS;r++){
    if(hidden.has(r))continue;
    h+='<tr style="'+(heights[r]?'height:'+heights[r]+'px':'')+'"><th data-r="'+r+'">'+r+'</th>';
    for(let c=1;c<=COLS;c++){
      if(skip.has(c+','+r))continue;
      const m=anch[c+','+r];
      const span=m?(' colspan="'+(m.c2-m.c1+1)+'" rowspan="'+(m.r2-m.r1+1)+'"'):'';
      const v=wb.value(cur,addr(c,r)),f=formats[key(c,r)]||{};
      const cls=[];if(f.b)cls.push('b');if(f.i)cls.push('i');if(f.al)cls.push('al-'+f.al);
      if(typeof v==='number')cls.push('num');if(isErr(v))cls.push('err');
      let st='';
      if(f.fz)st+='font-size:'+f.fz+'px;';
      if(f.ff)st+='font-family:'+f.ff+';';
      if(f.tc)st+='color:'+f.tc+';';
      let bg=f.bc||'';
      for(const ru of rules){if(inRange(ru,c,r)&&matchRule(ru,v)){bg=ru.color;break;}}
      if(freeze.r&&r<=freeze.r){st+='position:sticky;top:'+(26+(r-1)*26)+'px;z-index:4;';bg=bg||'#eef4ff';}
      if(freeze.c&&c<=freeze.c){st+='position:sticky;left:'+leftOf(c)+'px;z-index:4;';bg=bg||'#eef4ff';}
      if(bg)st+='background:'+bg+';';
      const img=images[key(c,r)]?'<img src="'+images[key(c,r)]+'" style="max-width:100%;max-height:60px">':'';
      h+='<td data-c="'+c+'" data-r="'+r+'"'+span+' class="'+cls.join(' ')+'" style="'+st+'">'+img+esc(fmtVal(v,f))+'</td>';
    }
    h+='</tr>';
  }
  $('#grid').innerHTML=h+'</tbody></table>';
  paintSel();updateBar();updateStatus();renderSheets();placeHandle();
}
function paintSel(){
  const rs=allRanges();
  $('#grid').querySelectorAll('td').forEach(td=>{
    const c=+td.dataset.c,r=+td.dataset.r;
    td.classList.toggle('sel',c===sel.c&&r===sel.r);
    td.classList.toggle('inrange',rs.some(b=>inRange(b,c,r))&&!(c===sel.c&&r===sel.r));
  });
  $('#grid').querySelectorAll('thead th[data-c]').forEach(th=>th.classList.toggle('hl',rs.some(b=>+th.dataset.c>=b.c1&&+th.dataset.c<=b.c2)));
  $('#grid').querySelectorAll('tbody th[data-r]').forEach(th=>th.classList.toggle('hl',rs.some(b=>+th.dataset.r>=b.r1&&+th.dataset.r<=b.r2)));
}
function updateBar(){
  $('#refbox').textContent=addr(sel.c,sel.r);
  const c=wb.raw(cur,addr(sel.c,sel.r));
  $('#fx').value=c?c.raw:'';
  const f=formats[key(sel.c,sel.r)]||{};
  const a=$('#swtc'),b=$('#swbc');if(a)a.style.background=f.tc||'#1a2230';if(b)b.style.background=f.bc||'#ffffff';
  const sr=$('#sref');if(sr)sr.textContent=addr(sel.c,sel.r);
}
function updateStatus(){
  let sum=0,n=0,cnt=0;
  eachCell((c,r)=>{const v=wb.value(cur,addr(c,r));cnt++;if(typeof v==='number'){sum+=v;n++;}});
  $('#stat').textContent=n?('加總 '+round(sum)+'　平均 '+round(sum/n)+'　計數 '+n):'儲存格 '+cnt;
}
function renderSheets(){
  $('#tabs').innerHTML=sheets.map(s=>'<button data-s="'+esc(s)+'" class="'+(s===cur?'on':'')+'">'+esc(s)+'</button>').join('');
}
function snap(){return JSON.stringify({s:[...wb.sheets].map(([n,m])=>[n,[...m]]),sheets,cur,formats,merges,images});}
function pushHist(){hist=hist.slice(0,hidx+1);hist.push(snap());if(hist.length>80)hist.shift();hidx=hist.length-1;}
function restore(t){const d=JSON.parse(t);wb.sheets=new Map(d.s.map(([n,m])=>[n,new Map(m)]));sheets=d.sheets;cur=d.cur;
  for(const k in formats)delete formats[k];Object.assign(formats,d.formats);merges=d.merges||[];
  for(const k in images)delete images[k];Object.assign(images,d.images||{});render();}
const _set=wb.set.bind(wb);
wb.set=function(s,a,v){pushHist();return _set(s,a,v);};
function undo(){if(hidx>0){hidx--;restore(hist[hidx]);}}
function redo(){if(hidx<hist.length-1){hidx++;restore(hist[hidx]);}}
function used(){const m=wb.sheets.get(cur);if(!m)return{mc:1,mr:1};let mc=1,mr=1;
  m.forEach((v,k)=>{const mm=/^([A-Z]+)(\d+)$/.exec(k);if(mm){mc=Math.max(mc,colNum(mm[1]));mr=Math.max(mr,+mm[2]);}});return{mc,mr};}
function scrollSel(){const td=$('#grid').querySelector('td[data-c="'+sel.c+'"][data-r="'+sel.r+'"]');if(td)td.scrollIntoView({block:'nearest',inline:'nearest'});}
function Wtoast(m){const t=document.createElement('div');t.className='toast';t.textContent=m;document.body.appendChild(t);setTimeout(()=>t.remove(),2000);}
function startEdit(c,r,init){
  if(prot.has(key(c,r))){Wtoast('此格受保護');return;}
  editing=true;
  const td=$('#grid').querySelector('td[data-c="'+c+'"][data-r="'+r+'"]');
  const wrap=$('#gridwrap'),wr=wrap.getBoundingClientRect(),tr=td.getBoundingClientRect();
  const inp=document.createElement('input');inp.id='cellinput';
  inp.style.left=(tr.left-wr.left+wrap.scrollLeft)+'px';inp.style.top=(tr.top-wr.top+wrap.scrollTop)+'px';
  inp.style.width=tr.width+'px';inp.style.height=tr.height+'px';
  const raw=wb.raw(cur,addr(c,r));
  inp.value=init!==undefined?init:(raw?raw.raw:'');
  wrap.appendChild(inp);inp.focus();inp.select();
  const done=mv=>{
    const val=inp.value;
    if(valLists[key(c,r)]&&!valLists[key(c,r)].includes(val)){Wtoast('不在驗證清單');}
    wb.set(cur,addr(c,r),val);inp.remove();editing=false;render();
    if(mv==='down')sel={c,r:Math.min(ROWS,r+1)};
    if(mv==='up')sel={c,r:Math.max(1,r-1)};
    if(mv==='right')sel={c:Math.min(COLS,c+1),r};
    if(mv==='left')sel={c:Math.max(1,c-1),r};
    paintSel();updateBar();scrollSel();
  };
  inp.addEventListener('keydown',e=>{
    if(e.key==='Enter'){e.preventDefault();done(e.shiftKey?'up':'down');}
    else if(e.key==='Tab'){e.preventDefault();done(e.shiftKey?'left':'right');}
    else if(e.key==='Escape'){inp.remove();editing=false;}
    e.stopPropagation();
  });
  inp.addEventListener('blur',()=>{if(editing)done();});
}
const grid=$('#grid');
grid.addEventListener('mousedown',e=>{
  const td=e.target.closest('td');if(!td||editing)return;
  const c=+td.dataset.c,r=+td.dataset.r;
  if(e.ctrlKey||e.metaKey){ranges.push(range||{c1:sel.c,r1:sel.r,c2:sel.c,r2:sel.r});anchor={c,r};sel={c,r};range=null;}
  else if(e.shiftKey){anchor=anchor||{c:sel.c,r:sel.r};range=norm(anchor,{c,r});ranges=[];}
  else{ranges=[];anchor={c,r};sel={c,r};range=null;}
  dragging=true;paintSel();updateBar();updateStatus();e.preventDefault();
});
grid.addEventListener('mousemove',e=>{
  if(!dragging)return;const td=e.target.closest('td');if(!td)return;
  range=norm(anchor,{c:+td.dataset.c,r:+td.dataset.r});paintSel();updateStatus();
});
document.addEventListener('mouseup',()=>dragging=false);
grid.addEventListener('dblclick',e=>{
  const td=e.target.closest('td');if(td){startEdit(+td.dataset.c,+td.dataset.r);return;}
  const th=e.target.closest('thead th[data-c]');if(th){const c=+th.dataset.c;const w=prompt('欄 '+colName(c)+' 寬度',widths[c]||84);if(w)widths[c]=+w;render();return;}
  const rh=e.target.closest('tbody th[data-r]');if(rh){const r=+rh.dataset.r;const h=prompt('列 '+r+' 高度',heights[r]||26);if(h)heights[r]=+h;render();}
});
document.addEventListener('keydown',e=>{
  if(editing)return;
  if(e.target.tagName==='INPUT'||e.target.tagName==='SELECT'||e.target.tagName==='TEXTAREA')return;
  if(e.ctrlKey||e.metaKey){
    const k=e.key.toLowerCase();
    if(k==='b'){e.preventDefault();each(f=>f.b=!f.b);render();return;}
    if(k==='i'){e.preventDefault();each(f=>f.i=!f.i);render();return;}
    if(k==='s'){e.preventDefault();save();return;}
    if(k==='z'){e.preventDefault();e.shiftKey?redo():undo();return;}
    if(k==='y'){e.preventDefault();redo();return;}
    if(k==='f'){e.preventDefault();doFind();return;}
    if(k==='c'){e.preventDefault();const lines=[];const b=bounds();
      for(let r=b.r1;r<=b.r2;r++){const row=[];for(let c=b.c1;c<=b.c2;c++)row.push(String(wb.value(cur,addr(c,r))??''));lines.push(row.join('\t'));}
      navigator.clipboard.writeText(lines.join('\n'));Wtoast('已複製');return;}
    if(k==='v'){e.preventDefault();navigator.clipboard.readText().then(t=>{
      t.split('\n').forEach((l,i)=>l.split('\t').forEach((v,j)=>{if(v!=='')wb.set(cur,addr(sel.c+j,sel.r+i),isNaN(Number(v))?v:Number(v));}));render();});return;}
    return;
  }
  const mv={ArrowUp:[0,-1],ArrowDown:[0,1],ArrowLeft:[-1,0],ArrowRight:[1,0]}[e.key];
  if(mv){e.preventDefault();
    const nc=Math.min(COLS,Math.max(1,sel.c+mv[0])),nr=Math.min(ROWS,Math.max(1,sel.r+mv[1]));
    if(e.shiftKey){anchor=anchor||{c:sel.c,r:sel.r};range=norm(anchor,{c:nc,r:nr});ranges=[];}
    else{range=null;ranges=[];anchor=null;}
    sel={c:nc,r:nr};paintSel();updateBar();updateStatus();scrollSel();return;}
  if(e.key==='Enter'){e.preventDefault();range=null;ranges=[];sel={c:sel.c,r:Math.min(ROWS,sel.r+(e.shiftKey?-1:1))};paintSel();updateBar();scrollSel();return;}
  if(e.key==='Tab'){e.preventDefault();range=null;ranges=[];sel={c:Math.min(COLS,Math.max(1,sel.c+(e.shiftKey?-1:1))),r:sel.r};paintSel();updateBar();scrollSel();return;}
  if(e.key==='F2'){e.preventDefault();startEdit(sel.c,sel.r);return;}
  if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();eachCell((c,r)=>wb.set(cur,addr(c,r),''));render();return;}
  if(e.key.length===1){startEdit(sel.c,sel.r,e.key);}
});
$('#fx').addEventListener('keydown',e=>{if(e.key==='Enter'){wb.set(cur,addr(sel.c,sel.r),$('#fx').value);render();}});
function placeHandle(){
  let h=$('#fillhandle');
  if(!h){h=document.createElement('div');h.id='fillhandle';$('#gridwrap').appendChild(h);
    h.addEventListener('pointerdown',e=>{h.setPointerCapture(e.pointerId);h.dataset.drag='1';anchor={c:sel.c,r:sel.r};e.preventDefault();});
    h.addEventListener('pointerup',e=>{delete h.dataset.drag;const td=document.elementFromPoint(e.clientX,e.clientY);
      if(td&&td.dataset.c){range=norm(anchor,{c:+td.dataset.c,r:+td.dataset.r});ranges=[];autofill();}anchor=null;});
  }
  const b=bounds(),td=grid.querySelector('td[data-c="'+b.c2+'"][data-r="'+b.r2+'"]'),wrap=$('#gridwrap');
  if(!td){h.style.display='none';return;}
  const wr=wrap.getBoundingClientRect(),tr=td.getBoundingClientRect();
  h.style.display='block';
  h.style.left=(tr.right-wr.left+wrap.scrollLeft-4)+'px';h.style.top=(tr.bottom-wr.top+wrap.scrollTop-4)+'px';
}
function shiftFormula(src,dr,dc){return src.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)/g,(m,d1,col,d2,row)=>(d1?col:colName(colNum(col)+dc))+(d2?row:(+row+dr)));}
function autofill(){
  const b=bounds();if(b.r2<=b.r1&&b.c2<=b.c1){Wtoast('請先選範圍');return;}
  for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){
    if(r===b.r1&&c===b.c1)continue;
    const s=wb.raw(cur,addr(b.c1,b.r1));if(!s)continue;
    const dr=r-b.r1,dc=c-b.c1;
    if(s.ast)wb.set(cur,addr(c,r),'='+shiftFormula(s.raw.slice(1),dr,dc));
    else if(typeof s.raw==='number'){const s2=wb.raw(cur,addr(b.c1+ (dc?1:0),b.r1+(dr?1:0)));
      const step=(s2&&typeof s2.raw==='number')?s2.raw-s.raw:0;
      wb.set(cur,addr(c,r),s.raw+step*(dr||dc));}
    else wb.set(cur,addr(c,r),s.raw);
  }
  render();
}
function doFind(){const q=prompt('搜尋');if(!q)return;
  for(let r=1;r<=ROWS;r++)for(let c=1;c<=COLS;c++){if(String(wb.value(cur,addr(c,r))).includes(q)){sel={c,r};range=null;ranges=[];render();scrollSel();return;}}
  Wtoast('找不到');}
function doSort(){
  const b=bounds();const col=prompt('依哪欄排序',colName(b.c1));if(!col)return;
  const asc=(prompt('asc/desc','asc')||'asc')==='asc';const ci=colNum(col.toUpperCase());
  const rows=[];for(let r=b.r1;r<=b.r2;r++){const a=[];for(let c=b.c1;c<=b.c2;c++)a.push(wb.raw(cur,addr(c,r)));rows.push(a);}
  rows.sort((x,y)=>{const av=x[ci-b.c1]?x[ci-b.c1].raw:null,bv=y[ci-b.c1]?y[ci-b.c1].raw:null;
    const c2=(typeof av==='number'&&typeof bv==='number')?av-bv:String(av).localeCompare(String(bv));return asc?c2:-c2;});
  rows.forEach((a,i)=>a.forEach((cell,j)=>_set(cur,addr(b.c1+j,b.r1+i),cell?cell.raw:'')));
  pushHist();render();
}
function doFilter(){
  const col=prompt('篩選欄',colName(sel.c));if(!col)return;
  const q=prompt('包含文字（空=清除）');hidden.clear();
  if(q){const ci=colNum(col.toUpperCase());for(let r=1;r<=ROWS;r++){if(!String(wb.value(cur,addr(ci,r))).includes(q))hidden.add(r);}}
  render();
}
function doValidate(){const list=prompt('驗證清單（逗號分隔，空=清除）');
  eachCell((c,r)=>{const k=key(c,r);if(list)valLists[k]=list.split(',').map(x=>x.trim());else delete valLists[k];});}
function defineName(){const n=prompt('名稱');if(!n)return;const b=bounds();
  const ref=range?(addr(b.c1,b.r1)+':'+addr(b.c2,b.r2)):addr(sel.c,sel.r);
  Object.defineProperty(wb.names,n.toUpperCase(),{configurable:true,get:()=>ref.includes(':')?wb.range(cur,ref.split(':')[0],ref.split(':')[1]):wb.value(cur,ref)});
  Wtoast('已命名 '+n.toUpperCase());}
function toggleProt(){eachCell((c,r)=>{const k=key(c,r);prot.has(k)?prot.delete(k):prot.add(k);});Wtoast('保護切換');}
function doPrint(){
  const u=used();let h='<table>';
  for(let r=1;r<=u.mr;r++){h+='<tr>';for(let c=1;c<=u.mc;c++)h+='<td>'+esc(fmtVal(wb.value(cur,addr(c,r)),formats[key(c,r)]||{}))+'</td>';h+='</tr>';}
  h+='</table>';
  const f=document.createElement('iframe');f.style.cssText='position:fixed;right:100%';document.body.appendChild(f);
  f.srcdoc='<html><head><style>table{border-collapse:collapse;font:12px sans-serif}td{border:1px solid #999;padding:4px 8px}</style></head><body>'+h+'</body></html>';
  f.onload=()=>{f.contentWindow.print();setTimeout(()=>f.remove(),1500);};
}
function readAloud(){const parts=[];eachCell((c,r)=>{const v=wb.value(cur,addr(c,r));if(v!==null&&v!=='')parts.push(addr(c,r)+' '+fmtVal(v,formats[key(c,r)]||{}));});
  const u=new SpeechSynthesisUtterance(parts.join('，')||'空白');u.lang='zh-TW';speechSynthesis.speak(u);}
function b64(u){let s='';for(let i=0;i<u.length;i+=8192)s+=String.fromCharCode.apply(null,u.subarray(i,i+8192));return btoa(s);}
function unb64(s){const b=atob(s);const u=new Uint8Array(b.length);for(let i=0;i<b.length;i++)u[i]=b.charCodeAt(i);return u;}
async function pwKey(pw,salt){const km=await crypto.subtle.importKey('raw',new TextEncoder().encode(pw),'PBKDF2',false,['deriveKey']);
  return crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:20000,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['encrypt','decrypt']);}
function download(name,text){if(iv){const p=prompt('儲存路徑',name);if(p)iv('write_text',{path:p,data:text});}
  else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([text]));a.download=name;a.click();}}
async function save(){
  const pw=prompt('密碼（空白=不加密）');const data=snap();
  if(!pw){download('活頁簿.inkc',data);Wtoast('已儲存 .inkc');return;}
  const salt=crypto.getRandomValues(new Uint8Array(16)),ivv=crypto.getRandomValues(new Uint8Array(12));
  const ct=await crypto.subtle.encrypt({name:'AES-GCM',iv:ivv},await pwKey(pw,salt),new TextEncoder().encode(data));
  download('活頁簿.inkc',JSON.stringify({enc:1,salt:b64(salt),iv:b64(ivv),ct:b64(new Uint8Array(ct))}));
  Wtoast('已加密儲存');
}
async function open(){
  if(!iv)return;const p=prompt('開啟 .inkc');if(!p)return;
  let t;try{t=await iv('read_text',{path:p});}catch(e){Wtoast('讀取失敗');return;}
  let d;try{d=JSON.parse(t);}catch(e){Wtoast('格式錯誤');return;}
  if(d.enc){const pw=prompt('解密密碼');if(!pw)return;
    try{const pt=await crypto.subtle.decrypt({name:'AES-GCM',iv:unb64(d.iv)},await pwKey(pw,unb64(d.salt)),unb64(d.ct));t=new TextDecoder().decode(pt);}
    catch(e){Wtoast('密碼錯誤');return;}}
  restore(t);sessionRecent.unshift(p);Wtoast('已開啟');
}
function exportXlsx(){const u=toXlsx(wb,sheets);
  if(iv){const p=prompt('儲存 XLSX','活頁簿.xlsx');if(p)iv('write_b64',{path:p,data:b64(u)}).then(()=>Wtoast('已匯出 XLSX'));}
  else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([u]));a.download='活頁簿.xlsx';a.click();}}
function exportCSV(){const u=used();const lines=[];
  for(let r=1;r<=u.mr;r++){const row=[];for(let c=1;c<=u.mc;c++){let v=wb.value(cur,addr(c,r));v=isErr(v)?v.code:(v==null?'':v);v=String(v);if(/[",\n]/.test(v))v='"'+v.replace(/"/g,'""')+'"';row.push(v);}lines.push(row.join(','));}
  download('活頁簿.csv',lines.join('\n'));}
function doImport(){const i=document.createElement('input');i.type='file';i.accept='.csv,.xlsx';
  i.onchange=async()=>{const f=i.files[0];if(!f)return;
    const d=f.name.endsWith('.csv')?fromCSV(await f.text()):await fromXlsx(await f.arrayBuffer());
    pushHist();d.sheets.forEach(n=>{if(!sheets.includes(n))sheets.push(n);d.data[n].forEach(([a,v])=>_set(n,a,v));});
    cur=d.sheets[0];sessionRecent.unshift(f.name);render();};
  i.click();}
const FNDESC=[['SUM','加總'],['AVERAGE','平均'],['COUNT','計數'],['MAX','最大'],['MIN','最小'],['PRODUCT','乘積'],['COUNTIF','條件計數'],['SUMIF','條件加總'],['ROUND','四捨五入'],['ABS','絕對值'],['SQRT','開根號'],['POWER','次方'],['IF','條件判斷'],['IFERROR','錯誤備援'],['AND','且'],['OR','或'],['CONCAT','串接'],['LEFT','取左'],['RIGHT','取右'],['MID','取中'],['LEN','字數'],['UPPER','大寫'],['LOWER','小寫'],['TRIM','去空白'],['VLOOKUP','垂直查詢'],['HLOOKUP','水平查詢'],['INDEX','取值'],['MATCH','找位'],['TODAY','今天'],['NOW','現在']];
const IC={save:'M13 15H3a1 1 0 01-1-1V2a1 1 0 011-1h8l3 3v10a1 1 0 01-1 1zM5 1v3h6V1M5 9h6v5H5z',open:'M1 12V4a1 1 0 011-1h3l2 2h6a1 1 0 011 1v6a1 1 0 01-1 1H2a1 1 0 01-1-1z',xlsx:'M3 1h10v14H3zM6 6l4 4M10 6l-4 4',imp:'M8 1v10M4 7l4 4 4-4M2 12v2h12v-2',seed:'M8 2a6 6 0 100 12 6 6 0 000-12zM8 5v3l2 2',fnlist:'M2 4h9M2 8h9M2 12h9M13 4h.01M13 8h.01M13 12h.01',print:'M4 6V2h8v4M2 6h12v6H2zM4 12v2h8v-2',undo:'M3 7h7a3 3 0 010 6H7M6 4L3 7l3 3',redo:'M13 7H6a3 3 0 000 6h3M10 4l3 3-3 3',find:'M7 2a5 5 0 100 10 5 5 0 000-10zM11 11l3 3',bold:'M5 3h4a3 3 0 010 6H5zM5 9h5a3 3 0 010 6H5z',italic:'M10 3H6M10 13H6M9 3l-2 10','al-left':'M3 3h10M3 7h6M3 11h8','al-center':'M3 3h10M5 7h6M4 11h8','al-right':'M3 3h10M7 7h6M5 11h8',insrow:'M2 2h12v12H2zM8 5v6M5 8h6',delrow:'M2 2h12v12H2zM5 8h6',inscol:'M2 2h12v12H2zM8 5v6M5 8h6',delcol:'M2 2h12v12H2zM8 5v6',merge:'M2 4h12v8H2zM6 4v8M10 4v8',colw:'M2 2h4v12H2zM8 5h6M8 8h6M8 11h6',img:'M2 3h12v10H2zM6 6a1.5 1.5 0 100 3 1.5 1.5 0 000-3zM2 11l4-4 3 3 2-2 3 3',chart:'M2 8h3v6H2zM6 5h3v9H6zM10 2h3v12h-3z',freeze:'M2 6h12M6 2v12M2 2h4v4H2z',cf:'M2 2h5v5H2zM9 2h5v5H9zM2 9h5v5H2zM9 9h5v5H9z',read:'M3 4v8l5-4zM9 4v8l5-4z',sort:'M4 3l3 3 3-3M4 13l3-3 3 3',filter:'M3 3h10l-4 5v4l-2 1V8z',val:'M3 8l3 3 7-7',fill:'M3 3h4v4H3zM7 7h6M7 10h6M7 13h6',name:'M3 3h10v10H3zM6 6h4M6 9h4M6 12h2',prot:'M4 7h8v7H4zM6 7V5a2 2 0 014 0v2',dark:'M8 2a6 6 0 100 12 6 6 0 000-12zM8 2v2M8 12v2M2 8h2M12 8h2',csv:'M3 1h10v14H3zM6 6h4M6 9h4M6 12h4',sum:'M4 3h8L7 8l5 5H4',cur:'M8 1v14M11 4H6.5a2.5 2.5 0 000 5h3a2.5 2.5 0 010 5H5','dec+':'M3 8h6M6 5v6M11 5v6M11 13h.01','dec-':'M3 8h6M11 5v6M11 13h.01',tc:'M4 3h8M8 3v10M5 13h6',bc:'M3 3h10v10H3zM3 13h10'};
const ic=a=>'<svg class="ic" viewBox="0 0 16 16"><path d="'+(IC[a]||IC.seed)+'" fill="none" stroke="currentColor" stroke-width="1.3"/></svg>';
function mkBtn(a,label,hot){const b=document.createElement('button');b.dataset.a=a;b.innerHTML=ic(a)+(label?'<span>'+label+'</span>':'');if(hot)b.classList.add('hot');return b;}
function mkSel(id,opts){const s=document.createElement('select');s.id=id;s.innerHTML=opts.map(o=>'<option value="'+o[0]+'">'+o[1]+'</option>').join('');return s;}
const tb=$('#tb');
const G={};
function grp(name){const g=document.createElement('div');g.className='grp';g.innerHTML='<div class="grow"></div><div class="gcap">'+name+'</div>';G[name]=g;return g;}
function add(g,a,label,hot){g.querySelector('.grow').appendChild(mkBtn(a,label,hot));}
const gEdit=grp('編輯');add(gEdit,'undo','復原');add(gEdit,'redo','重做');add(gEdit,'find','搜尋');
const gFont=grp('字型');
const ffsel=mkSel('ffsel',[['','字型'],['Noto Sans TC','Noto Sans TC'],['Microsoft JhengHei','微軟正黑體'],['DFKai-SB','標楷體'],['PMingLiU','新細明體'],['serif','襯線'],['monospace','等寬']]);
gFont.querySelector('.grow').appendChild(ffsel);
add(gFont,'bold','');add(gFont,'italic','');add(gFont,'al-left','');add(gFont,'al-center','');add(gFont,'al-right','');
const fzsel=mkSel('fzsel',[['','字級'],[10,'10'],[12,'12'],[14,'14'],[16,'16'],[18,'18'],[22,'22'],[28,'28']]);
gFont.querySelector('.grow').appendChild(fzsel);
const numfmt=mkSel('numfmt',[['','一般'],['0','整數'],['0.00','兩位小數'],['0%','百分比'],['$','貨幣']]);
gFont.querySelector('.grow').appendChild(numfmt);
add(gFont,'dec+','');add(gFont,'dec-','');add(gFont,'cur','');
const tcB=mkBtn('tc','');tcB.innerHTML='<span class="sw" id="swtc"></span>';gFont.querySelector('.grow').appendChild(tcB);
const bcB=mkBtn('bc','');bcB.innerHTML='<span class="sw" id="swbc"></span>';gFont.querySelector('.grow').appendChild(bcB);
const gCell=grp('儲存格');add(gCell,'insrow','插入列');add(gCell,'delrow','刪除列');add(gCell,'inscol','插入欄');add(gCell,'delcol','刪除欄');add(gCell,'merge','合併');add(gCell,'colw','欄寬');
const gData=grp('資料');add(gData,'sum','加總',true);
const fnsel=mkSel('fnsel',[['','Σ 函式…']].concat(FNDESC.map(f=>[f[0],f[0]+'（'+f[1]+'）'])));
gData.querySelector('.grow').appendChild(fnsel);
add(gData,'fnlist','說明');add(gData,'sort','排序');add(gData,'filter','篩選');add(gData,'val','驗證');add(gData,'fill','填滿');add(gData,'cf','條件');
const gIns=grp('插入');add(gIns,'img','圖片');add(gIns,'chart','圖表');
const gView=grp('檢視');add(gView,'freeze','凍結');add(gView,'read','朗讀');add(gView,'dark','深色');
const gFile=grp('檔案');add(gFile,'imp','匯入');add(gFile,'xlsx','XLSX');add(gFile,'csv','CSV');add(gFile,'save','儲存');add(gFile,'open','開啟');add(gFile,'print','列印');add(gFile,'name','命名');add(gFile,'prot','保護');add(gFile,'seed','範例');
const panels={};
function mkPanel(n,groups){const p=document.createElement('div');p.className='ribpanel';p.dataset.p=n;groups.forEach(g=>p.appendChild(g));panels[n]=p;tb.appendChild(p);}
mkPanel('常用',[gEdit,gFont]);
mkPanel('格式',[gCell]);
mkPanel('插入',[gIns]);
mkPanel('資料',[gData]);
mkPanel('檢視',[gView]);
mkPanel('檔案',[gFile]);
const strip=document.createElement('div');strip.id='tabstrip';
strip.innerHTML='<button class="tab home" data-t="首頁">首頁</button>'+Object.keys(panels).map((n,i)=>'<button class="tab'+(i===0?' on':'')+'" data-t="'+n+'">'+n+'</button>').join('')+'<span class="tsp"></span><button class="kbd" id="kbd">＃ 快捷鍵</button>';
tb.parentNode.insertBefore(strip,tb);
Object.values(panels).forEach(p=>p.classList.toggle('on',p.dataset.p==='常用'));
strip.addEventListener('click',e=>{
  const t=e.target.closest('.tab');if(!t)return;
  if(t.dataset.t==='首頁'){showHome();return;}
  strip.querySelectorAll('.tab').forEach(x=>x.classList.toggle('on',x===t));
  Object.values(panels).forEach(p=>p.classList.toggle('on',p.dataset.p===t.dataset.t));
});
ffsel.onchange=()=>{each(f=>f.ff=ffsel.value);render();};
fzsel.onchange=()=>{each(f=>f.fz=+fzsel.value);render();};
numfmt.onchange=()=>{each(f=>{f.fmt=numfmt.value;if(numfmt.value==='0.00')f.dp=2;});render();};
fnsel.onchange=()=>{const f=fnsel.value;if(!f)return;const b=bounds();
  const ref=range?(addr(b.c1,b.r1)+':'+addr(b.c2,b.r2)):addr(sel.c,sel.r);
  const t=range?{c:b.c1,r:b.r2+1}:sel;
  wb.set(cur,addr(t.c,t.r),'='+f+'('+ref+')');sel=t;range=null;ranges=[];fnsel.value='';render();};
tb.addEventListener('click',e=>{
  const b=e.target.closest('[data-a]');if(!b)return;const a=b.dataset.a;
  if(a==='undo')undo();else if(a==='redo')redo();else if(a==='find')doFind();
  else if(a==='bold')each(f=>f.b=!f.b);else if(a==='italic')each(f=>f.i=!f.i);
  else if(a.startsWith('al-'))each(f=>f.al=a.slice(3));
  else if(a==='dec+')each(f=>f.dp=(f.dp??0)+1);else if(a==='dec-')each(f=>f.dp=Math.max(0,(f.dp??0)-1));
  else if(a==='cur')each(f=>{f.fmt='$';f.dp=2;});
  else if(a==='tc')openPalette('tc',b);else if(a==='bc')openPalette('bc',b);
  else if(a==='insrow')remap((c,r)=>r>=sel.r?c+(r+1):c+r);
  else if(a==='delrow')remap((c,r)=>r===sel.r?null:(r>sel.r?c+(r-1):c+r));
  else if(a==='inscol')remap((c,r)=>{const n=colNum(c);return n>=sel.c?colName(n+1)+r:c+r;});
  else if(a==='delcol')remap((c,r)=>{const n=colNum(c);return n===sel.c?null:(n>sel.c?colName(n-1)+r:c+r);});
  else if(a==='merge'){const b2=bounds();const ex=merges.findIndex(m=>m.c1===b2.c1&&m.r1===b2.r1);if(ex>=0)merges.splice(ex,1);else merges.push(b2);}
  else if(a==='colw'){const w=prompt('欄寬',widths[sel.c]||84);if(w)widths[sel.c]=+w;}
  else if(a==='sum'){const b2=bounds();const ref=range?(addr(b2.c1,b2.r1)+':'+addr(b2.c2,b2.r2)):addr(sel.c,sel.r);const t=range?{c:b2.c1,r:b2.r2+1}:sel;wb.set(cur,addr(t.c,t.r),'=SUM('+ref+')');sel=t;range=null;ranges=[];}
  else if(a==='fnlist')togglePanel('fnpanel');
  else if(a==='sort')doSort();else if(a==='filter')doFilter();else if(a==='val')doValidate();
  else if(a==='fill')autofill();else if(a==='cf')openCF();
  else if(a==='img')pickImage();else if(a==='chart')openChart();
  else if(a==='freeze')freeze=(freeze.r||freeze.c)?{r:0,c:0}:{r:sel.r-1,c:sel.c-1};
  else if(a==='read')readAloud();else if(a==='dark')toggleDark();
  else if(a==='imp')doImport();else if(a==='xlsx')exportXlsx();else if(a==='csv')exportCSV();
  else if(a==='save')save();else if(a==='open')open();else if(a==='print')doPrint();
  else if(a==='name')defineName();else if(a==='prot')toggleProt();
  else if(a==='seed'){localStorage.removeItem('inkcalc-seeded');location.reload();}
  render();
});
function remap(fn){const m=wb.sheets.get(cur);if(!m)return;const nm=new Map();
  m.forEach((v,k)=>{const mm=/^([A-Z]+)(\d+)$/.exec(k);if(!mm)return;const nk=fn(mm[1],+mm[2]);if(nk)nm.set(nk,v);});
  wb.sheets.set(cur,nm);
  const pre=cur+'!',nf={};
  for(const k in formats){if(!k.startsWith(pre))continue;const mm=/^([A-Z]+)(\d+)$/.exec(k.slice(pre.length));if(!mm)continue;const nk=fn(mm[1],+mm[2]);if(nk)nf[pre+nk]=formats[k];}
  for(const k in formats)if(k.startsWith(pre))delete formats[k];Object.assign(formats,nf);}
function togglePanel(id){const p=$('#'+id);if(p)p.classList.toggle('on');}
function pickImage(){const i=document.createElement('input');i.type='file';i.accept='image/*';
  i.onchange=()=>{const f=i.files[0];if(!f)return;const r=new FileReader();r.onload=()=>{images[key(sel.c,sel.r)]=r.result;render();};r.readAsDataURL(f);};i.click();}
function toggleDark(){document.body.classList.toggle('dark');}
const pal=document.createElement('div');pal.id='palette';document.body.appendChild(pal);
const COLS_P=['#1a2230','#5b6675','#e53935','#f5a623','#f7d154','#12a150','#00b8d4','#3d5ef0','#8b5cf6','#ff7ab6','#8d5a3b','#ffffff','#f6f8fa','#ffe07a','#c8f7dc','#cfe0ff','#000000','#9aa4b2'];
pal.innerHTML=COLS_P.map(c=>'<div class="sw2" data-c="'+c+'" style="background:'+c+'"></div>').join('');
let palTarget=null;
function openPalette(kind,anchorEl){palTarget=kind;const r=anchorEl.getBoundingClientRect();
  pal.style.left=Math.min(innerWidth-220,r.left)+'px';pal.style.top=(r.bottom+6)+'px';pal.classList.add('on');}
pal.addEventListener('click',e=>{const s=e.target.closest('.sw2');if(!s)return;const c=s.dataset.c;
  each(f=>{if(palTarget==='tc')f.tc=c;else f.bc=c;});pal.classList.remove('on');render();});
document.addEventListener('click',e=>{if(!e.target.closest('#palette')&&!e.target.closest('[data-a="tc"]')&&!e.target.closest('[data-a="bc"]'))pal.classList.remove('on');},true);
const fnp=document.createElement('div');fnp.id='fnpanel';document.body.appendChild(fnp);
fnp.innerHTML='<b>函式（點一下插入）</b>'+FNDESC.map(([n,d])=>'<div class="fi" data-f="'+n+'"><span class="fn">'+n+'</span><span class="fd">'+d+'</span></div>').join('');
fnp.addEventListener('click',e=>{const f=e.target.closest('.fi');if(!f)return;const b=bounds();
  const ref=range?(addr(b.c1,b.r1)+':'+addr(b.c2,b.r2)):addr(sel.c,sel.r);const t=range?{c:b.c1,r:b.r2+1}:sel;
  wb.set(cur,addr(t.c,t.r),'='+f.dataset.f+'('+ref+')');sel=t;range=null;ranges=[];fnp.classList.remove('on');render();});
function matrix(){const b=bounds();const rows=[];for(let r=b.r1;r<=b.r2;r++){const row=[];for(let c=b.c1;c<=b.c2;c++){const v=wb.value(cur,addr(c,r));row.push(typeof v==='number'?v:0);}rows.push(row);}return rows;}
function series(){const b=bounds();const labels=[],values=[];
  for(let r=b.r1;r<=b.r2;r++){const first=wb.value(cur,addr(b.c1,r));const vc=b.c2>b.c1?b.c2:b.c1;const v=wb.value(cur,addr(vc,r));
    labels.push(typeof first==='number'?addr(b.c1,r):String(first));values.push(typeof v==='number'?v:0);}return{labels,values};}
const color=i=>['#12a150','#3d5ef0','#f5a623','#e53935','#00b8d4','#8b5cf6'][i%6];
function svgChart(type,labels,values){
  const W=330,H=210,max=Math.max(...values,1);
  if(type==='pie'){const tot=values.reduce((a,b)=>a+b,0)||1;let a0=0;const cx=105,cy=105,r=90;let p='',lg='';
    values.forEach((v,i)=>{const a1=a0+v/tot*2*Math.PI;const x0=cx+r*Math.sin(a0),y0=cy-r*Math.cos(a0),x1=cx+r*Math.sin(a1),y1=cy-r*Math.cos(a1);
      p+='<path d="M'+cx+','+cy+' L'+x0+','+y0+' A'+r+','+r+' 0 '+((a1-a0)>Math.PI?1:0)+' 1 '+x1+','+y1+' Z" fill="'+color(i)+'"/>';
      lg+='<text x="220" y="'+(30+i*16)+'" font-size="11">'+esc(labels[i])+'</text>';a0=a1;});
    return '<svg width="'+W+'" height="'+H+'">'+p+lg+'</svg>';}
  if(type==='area'){const pts=values.map((v,i)=>(30+i*(W-40)/values.length)+','+(170-v/max*150));
    return '<svg width="'+W+'" height="'+H+'"><polygon points="30,170 '+pts.join(' ')+' '+(30+(values.length-1)*(W-40)/values.length)+',170" fill="rgba(18,161,80,.3)" stroke="#12a150"/></svg>';}
  if(type==='scatter'){const m=matrix();const mx=Math.max(...m.map(r=>r[0]||0),1),my=Math.max(...m.map(r=>r[1]||0),1);
    return '<svg width="'+W+'" height="'+H+'">'+m.map(r=>'<circle cx="'+(30+(r[0]||0)/mx*280)+'" cy="'+(170-(r[1]||0)/my*150)+'" r="3" fill="#3d5ef0"/>').join('')+'</svg>';}
  if(type==='stacked'){const m=matrix();const tot=m.map(r=>r.reduce((a,b)=>a+b,0));const mx=Math.max(...tot,1);const bw=(W-40)/m.length;let g='';
    m.forEach((row,i)=>{let y=170;row.forEach((v,j)=>{const h=v/mx*150;y-=h;g+='<rect x="'+(25+i*bw)+'" y="'+y+'" width="'+(bw*0.7)+'" height="'+h+'" fill="'+color(j)+'"/>';});});
    return '<svg width="'+W+'" height="'+H+'">'+g+'</svg>';}
  const n=values.length,bw=(W-40)/n;let g='';
  if(type==='bar')values.forEach((v,i)=>{const h=v/max*150;g+='<rect x="'+(25+i*bw)+'" y="'+(170-h)+'" width="'+(bw*0.7)+'" height="'+h+'" fill="'+color(i)+'"/>';});
  else{const pts=values.map((v,i)=>(30+i*bw)+','+(170-v/max*150)).join(' ');g='<polyline points="'+pts+'" fill="none" stroke="#12a150" stroke-width="2"/>';}
  const xl=labels.map((l,i)=>'<text x="'+(25+i*bw)+'" y="190" font-size="9">'+esc(l)+'</text>').join('');
  return '<svg width="'+W+'" height="'+H+'">'+g+xl+'</svg>';
}
const chb=document.createElement('div');chb.id='chartbox';document.body.appendChild(chb);
chb.innerHTML='<div class="hd"><b>圖表</b><select id="ch-type"><option value="bar">長條</option><option value="line">折線</option><option value="pie">圓餅</option><option value="stacked">堆疊</option><option value="area">面積</option><option value="scatter">散佈</option></select><span class="x" id="ch-x">✕</span></div><div id="ch-svg"></div>';
function openChart(){chb.classList.add('on');const draw=()=>{const{labels,values}=series();$('#ch-svg').innerHTML=svgChart($('#ch-type').value,labels,values);};
  $('#ch-type').onchange=draw;$('#ch-x').onclick=()=>chb.classList.remove('on');draw();}
const cfm=document.createElement('div');cfm.id='cfmodal';document.body.appendChild(cfm);
cfm.innerHTML='<b>條件格式</b><div class="row"><select id="cf-type"><option value="gt">大於</option><option value="lt">小於</option><option value="eq">等於</option><option value="between">介於</option><option value="text">文字包含</option></select></div><div class="row"><input id="cf-v" placeholder="值"><input id="cf-v2" placeholder="值2"></div><div class="row"><input id="cf-color" type="color" value="#ffe07a"></div><div class="acts"><button class="hot" id="cf-add">套用</button><button id="cf-clear">清除</button><button id="cf-x">關閉</button></div>';
function openCF(){cfm.classList.add('on');
  $('#cf-add').onclick=()=>{const b=bounds();rules.push({c1:b.c1,r1:b.r1,c2:b.c2,r2:b.r2,type:$('#cf-type').value,v:parseFloat($('#cf-v').value)||$('#cf-v').value,v2:parseFloat($('#cf-v2').value)||0,color:$('#cf-color').value});render();};
  $('#cf-clear').onclick=()=>{rules=[];render();};$('#cf-x').onclick=()=>cfm.classList.remove('on');}
const km=document.createElement('div');km.id='kbdmodal';document.body.appendChild(km);
km.innerHTML='<b>快捷鍵</b>'+[['Enter','下移'],['Shift+Enter','上移'],['Tab','右移'],['Shift+Tab','左移'],['方向鍵','導覽'],['Shift+方向','扩選'],['Ctrl+點','多選'],['拖曳','範圍'],['F2/雙擊','編輯'],['Ctrl+B/I','粗/斜'],['Ctrl+S','儲存'],['Ctrl+F','搜尋'],['Ctrl+Z/Y','復原/重做'],['Ctrl+C/V','複製/貼上']].map(([k,d])=>'<div class="kr"><span>'+d+'</span><kbd>'+k+'</kbd></div>').join('');
$('#kbd').addEventListener('click',()=>km.classList.toggle('on'));
document.addEventListener('click',e=>{if(!e.target.closest('#kbdmodal')&&!e.target.closest('#kbd'))km.classList.remove('on');},true);
$('#tabs').addEventListener('click',e=>{const b=e.target.closest('[data-s]');if(b){cur=b.dataset.s;range=null;ranges=[];render();}});
$('#tabs').addEventListener('dblclick',e=>{const b=e.target.closest('[data-s]');if(!b)return;const n=prompt('改名',b.dataset.s);
  if(n&&n!==b.dataset.s){const old=b.dataset.s;wb.sheets.set(n,wb.sheets.get(old));wb.sheets.delete(old);sheets=sheets.map(s=>s===old?n:s);cur=n;render();}});
$('#addsheet').addEventListener('click',()=>{const n='工作表'+(sheets.length+1);sheets.push(n);cur=n;render();});
const bar=document.createElement('div');bar.id='titlebar';
bar.innerHTML='<span class="tlogo"><svg width="16" height="16" viewBox="0 0 16 16"><rect x="1" y="1" width="14" height="14" rx="2" fill="none" stroke="#fff" stroke-width="1.6"/><path d="M1 6h14M1 11h14M6 1v14M11 1v14" stroke="#fff" stroke-width="1.2"/></svg></span><span class="tname">InkCalc</span><span class="tver" id="tver"></span><span class="tdoc">活頁簿1</span><span class="tsp"></span><button id="hb">⌂ 首頁</button><button data-q="save">儲存</button><button data-q="open">開啟</button><button data-q="xlsx">匯出</button><button data-q="dark">深色</button><button class="hot" data-q="seed">範例</button>';
document.body.insertBefore(bar,document.body.firstChild);
$('#hb').addEventListener('click',showHome);
bar.addEventListener('click',e=>{const b=e.target.closest('[data-q]');if(!b)return;const t=tb.querySelector('[data-a="'+b.dataset.q+'"]');if(t)t.click();});
if(iv)iv('app_version',{}).then(v=>{$('#tver').textContent='v'+v;});
const sb=document.createElement('div');sb.id='statusbar';
sb.innerHTML='<span id="sref"></span><span class="sp"></span>';
const sbEl=$('#sb');sbEl.parentNode.insertBefore(sb,sbEl);
sb.appendChild($('#stat'));sb.appendChild($('#as')||Object.assign(document.createElement('span'),{id:'as'}));
const zc=document.createElement('span');zc.id='zoomctl';
zc.innerHTML='<button data-z="out">−</button><input type="range" id="zrange" min="50" max="200" step="25" value="100"><button data-z="in">＋</button><span id="szoom">100%</span>';
sb.appendChild(zc);
sb.appendChild(Object.assign(document.createElement('span'),{textContent:'原生 · linux-x86_64'}));
function setZoom(z){zoom=Math.min(2,Math.max(.5,z));$('#gridwrap').style.zoom=zoom;$('#szoom').textContent=Math.round(zoom*100)+'%';$('#zrange').value=Math.round(zoom*100);}
sb.addEventListener('click',e=>{const b=e.target.closest('[data-z]');if(!b)return;setZoom(b.dataset.z==='in'?zoom+.25:b.dataset.z==='out'?zoom-.25:+b.dataset.z);});
$('#zrange').addEventListener('input',e=>setZoom(+e.target.value/100));
const TPL=[
 ['空白活頁簿','乾淨一格',()=>{resetWb();}],
 ['月度營收','營收/成本/利潤',()=>{resetWb();[['月份','營收','成本','利潤'],['一月',120000,70000,''],['二月',135000,76000,''],['三月',150000,82000,'']].forEach((r,ri)=>r.forEach((v,ci)=>{if(v!=='')_set(cur,addr(ci+1,ri+1),v);}));for(let r=2;r<=4;r++)_set(cur,addr(4,r),'=B'+r+'-C'+r);_set(cur,'A5','總計');_set(cur,'B5','=SUM(B2:B4)');_set(cur,'D5','=SUM(D2:D4)');for(let c=1;c<=4;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}],
 ['成績單','總分/平均',()=>{resetWb();['姓名','國文','英文','數學','總分','平均'].forEach((v,i)=>_set(cur,addr(i+1,1),v));[['小明',80,90,85],['小華',70,88,92],['小美',95,80,88]].forEach((r,ri)=>{r.forEach((v,ci)=>_set(cur,addr(ci+1,ri+2),v));_set(cur,addr(5,ri+2),'=SUM(B'+(ri+2)+':D'+(ri+2)+')');_set(cur,addr(6,ri+2),'=AVERAGE(B'+(ri+2)+':D'+(ri+2)+')');});for(let c=1;c<=6;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}],
 ['記帳本','日期/項目/金額',()=>{resetWb();['日期','項目','金額','類別'].forEach((v,i)=>_set(cur,addr(i+1,1),v));[['12/1','午餐',120,'食'],['12/1','捷運',30,'行'],['12/2','書',350,'育']].forEach((r,ri)=>r.forEach((v,ci)=>_set(cur,addr(ci+1,ri+2),v)));_set(cur,'B5','總計');_set(cur,'C5','=SUM(C2:C4)');for(let c=1;c<=4;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}],
 ['庫存表','數量/單價/小計',()=>{resetWb();['品名','數量','單價','小計'].forEach((v,i)=>_set(cur,addr(i+1,1),v));[['筆',50,15],['本',30,40],['資料夾',20,60]].forEach((r,ri)=>{r.forEach((v,ci)=>_set(cur,addr(ci+1,ri+2),v));_set(cur,addr(4,ri+2),'=B'+(ri+2)+'*C'+(ri+2));});for(let c=1;c<=4;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}]
];
function resetWb(){wb.sheets=new Map();sheets=['工作表1'];cur='工作表1';for(const k in formats)delete formats[k];rules=[];merges=[];for(const k in images)delete images[k];}
const home=document.createElement('div');home.id='home';document.body.appendChild(home);
function showHome(){
  const hr=new Date().getHours();const greet=hr<12?'早安':hr<18?'午安':'晚安';
  home.innerHTML='<div class="side"><div class="logo"><span class="b">▦</span><div><b>InkCalc</b><div class="sub">阿羅試算表</div></div></div>'+
   '<div class="nav on" data-h="home">首頁</div><div class="nav" data-h="recent">最近檔案</div><div class="nav" data-h="fam">家族</div><div class="nav" data-h="help">說明／環境</div><span class="sp"></span><div class="bk">已自動備份</div></div>'+
   '<div class="main"><div class="top"><div><div class="greet">'+greet+'，開始算點什麼吧</div><div class="meta">'+new Date().toLocaleString('zh-TW')+' · linux-x86_64</div></div><span class="sp"></span><button class="hot" id="enter">進入編輯器</button></div>'+
   '<div class="qa"><button data-a="seed">載入範例</button><button data-a="imp">匯入 XLSX/CSV</button><button data-a="open">開啟舊檔</button><button data-a="fnlist">函式說明</button><button data-a="dark">深色</button></div>'+
   '<h3>範本 · 點了就開新活頁簿</h3><div class="tpl">'+TPL.map((t,i)=>'<div class="t" data-t="'+i+'"><div class="pv">'+t[0]+'</div><div class="nm">'+t[0]+'</div><div class="ds">'+t[1]+'</div></div>').join('')+'</div><div id="hsub"></div></div>';
  home.style.display='flex';
  $('#enter').addEventListener('click',()=>home.style.display='none');
  home.querySelector('.tpl').addEventListener('click',e=>{const t=e.target.closest('.t');if(!t)return;
    TPL[+t.dataset.t][2]();sessionRecent.unshift(TPL[+t.dataset.t][0]);pushHist();render();home.style.display='none';});
  home.querySelector('.side').addEventListener('click',e=>{const n=e.target.closest('.nav');if(!n)return;
    home.querySelectorAll('.nav').forEach(x=>x.classList.toggle('on',x===n));const sub=$('#hsub');const k=n.dataset.h;
    if(k==='home')sub.innerHTML='';
    if(k==='recent')sub.innerHTML='<h3>最近</h3>'+(sessionRecent.length?sessionRecent.map(x=>'<div>'+esc(x)+'</div>').join(''):'<div class="dim">本次尚無紀錄</div>');
    if(k==='fam')sub.innerHTML='<h3>Ink 家族</h3><div class="fam">'+[['InkWord','inkword'],['InkCalc','inkcalc'],['InkSlide','inkslide'],['InkCut','inkcut']].map(([a,r])=>'<div class="card" data-fam="https://github.com/ericlolo87/'+r+'"><b>'+a+'</b></div>').join('')+'</div>';
    if(k==='help')sub.innerHTML='<h3>說明</h3><div class="dim">Enter下移/Tab右移/拖曳或Shift選範圍/Ctrl点多選/F2編輯/Ctrl+S儲存/Ctrl+Z復原。</div>';});
  home.addEventListener('click',e=>{
    const c=e.target.closest('[data-fam]');if(c&&iv){iv('open_url',{url:c.dataset.fam});return;}
    const a=e.target.closest('[data-a]');if(a){const t=tb.querySelector('[data-a="'+a.dataset.a+'"]');if(t)t.click();home.style.display='none';}});
}
setInterval(()=>{try{localStorage.setItem('inkcalc-auto',snap());const a=$('#as');if(a)a.textContent='自動儲存 '+new Date().toLocaleTimeString();}catch(e){}},20000);
if(localStorage.getItem('inkcalc-auto')&&confirm('偵測到自動儲存檔，要復原嗎？'))restore(localStorage.getItem('inkcalc-auto'));
if(!localStorage.getItem('inkcalc-seeded')){TPL[1][2]();localStorage.setItem('inkcalc-seeded','1');pushHist();}
render();
showHome();
function miniTable(head,rows){return '<table><tr>'+head.map(h=>'<th>'+h+'</th>').join('')+'</tr>'+rows.map(r=>'<tr>'+r.map(c=>'<td>'+c+'</td>').join('')+'</tr>').join('')+'</table>';}
const CALC_PV=['<div class="empty"></div>',
 miniTable(['月份','營收','成本'],[['一月','120000','70000'],['二月','135000','76000'],['三月','150000','82000']]),
 miniTable(['姓名','國文','英文'],[['小明','80','90'],['小華','70','88'],['小美','95','80']]),
 miniTable(['日期','項目','金額'],[['12/1','午餐','120'],['12/1','捷運','30'],['12/2','書','350']]),
 miniTable(['品名','數量','單價'],[['筆','50','15'],['本','30','40'],['夾','20','60']])];
const FAM_C=[['InkWord','文書','inkword','#3d5ef0','W'],['InkCalc','試算表','inkcalc','#12a150','▦'],['InkSlide','簡報','inkslide','#e03131','▧'],['InkCut','剪輯','inkcut','#8b5cf6','✂'],['Inkns2mouse','指標','Ink','#f5a623','➤']];
showHome=function(){
  const hr=new Date().getHours();const greet=hr<5?'夜深了':hr<12?'早安':hr<18?'午安':'晚安';
  home.innerHTML='<div class="side"><div class="logo"><span class="b">▦</span><div><b>InkCalc</b><div class="sub">阿羅試算表</div></div></div>'+
   '<div class="nav on" data-h="home"><span class="ni">⌂</span>首頁</div>'+
   '<div class="nav" data-h="recent"><span class="ni">🕘</span>最近檔案</div>'+
   '<div class="nav" data-h="tpl"><span class="ni">▤</span>範本</div>'+
   '<div class="nav" data-h="fam"><span class="ni">◈</span>家族</div>'+
   '<div class="nav" data-h="help"><span class="ni">?</span>說明／環境</div>'+
   '<span class="sp"></span><div class="bk" id="hbk">✓ 已自動備份</div></div>'+
   '<div class="main"><div class="hero"><div class="greet">'+greet+'，開始算點什麼吧</div>'+
   '<div class="meta">'+new Date().toLocaleString('zh-TW')+' · linux-x86_64 · 離線・不訂閱・不追蹤</div>'+
   '<div class="acts"><button class="enter" id="enter">進入編輯器 →</button><button class="blank" data-tpl="0">＋ 空白活頁簿</button></div></div>'+
   '<div class="body"><div class="chips">'+
   '<span class="chip" data-a="imp">⬇ 匯入 XLSX/CSV</span><span class="chip" data-a="open">📂 開啟舊檔</span><span class="chip" data-a="fnlist">ƒ 函式說明</span><span class="chip" data-a="seed">✦ 載入範例資料</span><span class="chip" data-a="dark">◐ 深色</span></div>'+
   '<div class="feat"><div class="f"><b>61</b><span>內建函式</span></div><div class="f"><b>6</b><span>圖表類型</span></div><div class="f"><b>XLSX</b><span>匯入／匯出</span></div><div class="f"><b>AES</b><span>.inkc 加密</span></div></div>'+
   '<div class="sec">範本 · 點了就開新活頁簿</div><div class="tpl" id="tpl">'+
   TPL.map((t,i)=>'<div class="t" data-t="'+i+'"><div class="pv">'+CALC_PV[i]+'</div><div class="nm">'+t[0]+'</div><div class="ds">'+t[1]+'</div></div>').join('')+'</div>'+
   '<div class="cols"><div><div class="sec">最近檔案</div><div class="recent" id="recent"></div></div>'+
   '<div><div class="sec">Ink 家族</div><div class="fam">'+FAM_C.map(([n,d,r,c,ic])=>'<div class="card" data-fam="https://github.com/ericlolo87/'+r+'"><span class="fi" style="background:'+c+'">'+ic+'</span><div><b>'+n+'</b><span>'+d+'</span></div></div>').join('')+'</div></div></div>'+
   '<div id="hsub"></div></div></div>';
  home.style.display='flex';
  const rc=$('#recent');rc.innerHTML=sessionRecent.length?sessionRecent.slice(0,6).map(x=>'<div class="r"><span class="ri">▦</span>'+esc(x)+'</div>').join(''):'<div class="dim">本次尚無紀錄。開啟或從範本建立會列在這。</div>';
  $('#enter').addEventListener('click',()=>home.style.display='none');
  home.querySelector('.tpl').addEventListener('click',e=>{const t=e.target.closest('.t');if(!t)return;TPL[+t.dataset.t][2]();sessionRecent.unshift(TPL[+t.dataset.t][0]);pushHist();render();home.style.display='none';});
  home.querySelector('.hero').addEventListener('click',e=>{const b=e.target.closest('[data-tpl]');if(b){TPL[0][2]();pushHist();render();home.style.display='none';}});
  home.querySelector('.side').addEventListener('click',e=>{const n=e.target.closest('.nav');if(!n)return;
    home.querySelectorAll('.nav').forEach(x=>x.classList.toggle('on',x===n));const k=n.dataset.h;
    if(k==='recent')$('#recent').scrollIntoView({behavior:'smooth'});
    if(k==='tpl')$('#tpl').scrollIntoView({behavior:'smooth'});
    if(k==='fam')home.querySelector('.fam').scrollIntoView({behavior:'smooth'});
    if(k==='help')$('#hsub').innerHTML='<div class="sec">說明／環境</div><div class="dim">Enter下移・Tab右移・拖曳或Shift選範圍・Ctrl点多選・F2編輯・Ctrl+S儲存・Ctrl+Z復原。匯出XLSX可給Excel/Google。版本 v0.8・Tauri 原生・linux-x86_64。</div>';
    if(k==='home')$('#hsub').innerHTML='';});
  home.addEventListener('click',e=>{
    const c=e.target.closest('[data-fam]');if(c&&iv){iv('open_url',{url:c.dataset.fam});return;}
    const a=e.target.closest('[data-a]');if(a){const t=tb.querySelector('[data-a="'+a.dataset.a+'"]');if(t)t.click();if(a.dataset.a!=='dark'&&a.dataset.a!=='fnlist')home.style.display='none';}});
};
showHome();
