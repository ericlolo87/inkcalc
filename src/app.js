import {Workbook,addr,colName,colNum,isErr} from './engine.mjs';
const $=s=>document.querySelector(s);
const wb=new Workbook();
let sheets=['工作表1'],cur='工作表1';
let sel={c:1,r:1},range=null,editing=false;
const formats={};
const ROWS=100,COLS=26;
const esc=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
const key=(c,r)=>cur+'!'+addr(c,r);
const iv=window.__TAURI__?window.__TAURI__.core.invoke:null;
function fmtVal(v,f){
  if(isErr(v))return v.code;
  if(v===null||v===undefined)return '';
  if(typeof v==='number'&&f&&f.fmt){
    if(f.fmt==='0')return String(Math.round(v));
    if(f.fmt==='0.00')return v.toFixed(2);
    if(f.fmt==='0%')return Math.round(v*100)+'%';
    if(f.fmt==='$')return '$'+v.toFixed(2);
  }
  return typeof v==='boolean'?(v?'TRUE':'FALSE'):String(v);
}
function bounds(){
  if(range)return range;
  return {c1:sel.c,r1:sel.r,c2:sel.c,r2:sel.r};
}
function render(){
  let h='<table><thead><tr><th class="corner"></th>';
  for(let c=1;c<=COLS;c++)h+='<th data-c="'+c+'">'+colName(c)+'</th>';
  h+='</tr></thead><tbody>';
  for(let r=1;r<=ROWS;r++){
    h+='<tr><th data-r="'+r+'">'+r+'</th>';
    for(let c=1;c<=COLS;c++){
      const v=wb.value(cur,addr(c,r));
      const f=formats[key(c,r)]||{};
      const cls=[];
      if(f.b)cls.push('b');if(f.i)cls.push('i');
      if(f.al)cls.push('al-'+f.al);
      if(typeof v==='number')cls.push('num');
      if(isErr(v))cls.push('err');
      h+='<td data-c="'+c+'" data-r="'+r+'" class="'+cls.join(' ')+'">'+esc(fmtVal(v,f))+'</td>';
    }
    h+='</tr>';
  }
  $('#grid').innerHTML=h+'</tbody></table>';
  paintSel();updateBar();updateStatus();renderTabs();
}
function paintSel(){
  const b=bounds();
  $('#grid').querySelectorAll('td').forEach(td=>{
    const c=+td.dataset.c,r=+td.dataset.r;
    td.classList.toggle('sel',c===sel.c&&r===sel.r);
    td.classList.toggle('inrange',c>=b.c1&&c<=b.c2&&r>=b.r1&&r<=b.r2&&!(c===sel.c&&r===sel.r));
  });
  $('#grid').querySelectorAll('thead th[data-c]').forEach(th=>th.classList.toggle('hl',+th.dataset.c>=b.c1&&+th.dataset.c<=b.c2));
  $('#grid').querySelectorAll('tbody th[data-r]').forEach(th=>th.classList.toggle('hl',+th.dataset.r>=b.r1&&+th.dataset.r<=b.r2));
}
function updateBar(){
  $('#refbox').textContent=addr(sel.c,sel.r);
  const c=wb.raw(cur,addr(sel.c,sel.r));
  $('#fx').value=c?c.raw:'';
}
function updateStatus(){
  const b=bounds();let sum=0,n=0,cnt=0;
  for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){
    const v=wb.value(cur,addr(c,r));cnt++;
    if(typeof v==='number'){sum+=v;n++;}
  }
  $('#stat').textContent=n?('加總 '+round(sum)+'　平均 '+round(sum/n)+'　計數 '+n):'儲存格 '+cnt;
}
const round=v=>Math.round(v*1e6)/1e6;
function renderTabs(){
  $('#tabs').innerHTML=sheets.map(s=>'<button data-s="'+esc(s)+'" class="'+(s===cur?'on':'')+'">'+esc(s)+'</button>').join('');
}
function setCell(c,r,val){wb.set(cur,addr(c,r),val);}
function startEdit(c,r,init){
  editing=true;
  const td=$('#grid').querySelector('td[data-c="'+c+'"][data-r="'+r+'"]');
  const wrap=$('#gridwrap');
  const wr=wrap.getBoundingClientRect(),tr=td.getBoundingClientRect();
  const inp=document.createElement('input');
  inp.id='cellinput';
  inp.style.left=(tr.left-wr.left+wrap.scrollLeft)+'px';
  inp.style.top=(tr.top-wr.top+wrap.scrollTop)+'px';
  inp.style.width=tr.width+'px';inp.style.height=tr.height+'px';
  const raw=wb.raw(cur,addr(c,r));
  inp.value=init!==undefined?init:(raw?raw.raw:'');
  wrap.appendChild(inp);inp.focus();inp.select();
  const done=(move)=>{
    setCell(c,r,inp.value);inp.remove();editing=false;render();
    if(move==='down')sel={c,r:Math.min(ROWS,r+1)};
    if(move==='right')sel={c:Math.min(COLS,c+1),r};
    paintSel();updateBar();
  };
  inp.addEventListener('keydown',e=>{
    if(e.key==='Enter'){e.preventDefault();done('down');}
    else if(e.key==='Tab'){e.preventDefault();done('right');}
    else if(e.key==='Escape'){inp.remove();editing=false;}
    e.stopPropagation();
  });
  inp.addEventListener('blur',()=>{if(editing)done();});
}
$('#grid').addEventListener('click',e=>{
  const td=e.target.closest('td');if(!td||editing)return;
  const c=+td.dataset.c,r=+td.dataset.r;
  if(e.shiftKey){range={c1:Math.min(sel.c,c),r1:Math.min(sel.r,r),c2:Math.max(sel.c,c),r2:Math.max(sel.r,r)};}
  else{sel={c,r};range=null;}
  paintSel();updateBar();updateStatus();
});
$('#grid').addEventListener('dblclick',e=>{
  const td=e.target.closest('td');if(td)startEdit(+td.dataset.c,+td.dataset.r);
});
document.addEventListener('keydown',e=>{
  if(editing)return;
  if(e.target.tagName==='INPUT'||e.target.tagName==='SELECT')return;
  const mv={ArrowUp:[0,-1],ArrowDown:[0,1],ArrowLeft:[-1,0],ArrowRight:[1,0]}[e.key];
  if(mv){e.preventDefault();range=null;
    sel={c:Math.min(COLS,Math.max(1,sel.c+mv[0])),r:Math.min(ROWS,Math.max(1,sel.r+mv[1]))};
    paintSel();updateBar();updateStatus();return;}
  if(e.key==='Enter'||e.key==='F2'){e.preventDefault();startEdit(sel.c,sel.r);return;}
  if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();setCell(sel.c,sel.r,'');render();return;}
  if(e.key==='Tab'){e.preventDefault();sel={c:Math.min(COLS,sel.c+1),r:sel.r};paintSel();updateBar();return;}
  if(e.key.length===1&&!e.ctrlKey&&!e.metaKey){startEdit(sel.c,sel.r,e.key);}
});
$('#fx').addEventListener('keydown',e=>{
  if(e.key==='Enter'){setCell(sel.c,sel.r,$('#fx').value);render();}
});
$('#tb').addEventListener('click',e=>{
  const b=e.target.closest('[data-a]');if(!b)return;
  const a=b.dataset.a,bb=bounds();
  const each=f=>{for(let r=bb.r1;r<=bb.r2;r++)for(let c=bb.c1;c<=bb.c2;c++){const k=key(c,r);formats[k]=formats[k]||{};f(formats[k]);}};
  if(a==='bold')each(f=>f.b=!f.b);
  if(a==='italic')each(f=>f.i=!f.i);
  if(a.startsWith('al-'))each(f=>f.al=a.slice(3));
  if(a==='sum'){
    const t=range?{c:bb.c1,r:bb.r2+1}:sel;
    const ref=range?(addr(bb.c1,bb.r1)+':'+addr(bb.c2,bb.r2)):addr(sel.c,sel.r);
    wb.set(cur,addr(t.c,t.r),'=SUM('+ref+')');sel=t;range=null;
  }
  if(a==='save')save();
  if(a==='open')open();
  if(a==='csv')csv();
  render();
});
$('#numfmt').addEventListener('change',e=>{
  const bb=bounds();
  for(let r=bb.r1;r<=bb.r2;r++)for(let c=bb.c1;c<=bb.c2;c++){const k=key(c,r);formats[k]=formats[k]||{};formats[k].fmt=e.target.value;}
  render();
});
$('#tabs').addEventListener('click',e=>{
  const b=e.target.closest('[data-s]');if(b){cur=b.dataset.s;range=null;render();}
});
$('#tabs').addEventListener('dblclick',e=>{
  const b=e.target.closest('[data-s]');if(!b)return;
  const n=prompt('重新命名工作表',b.dataset.s);
  if(n&&n!==b.dataset.s){const old=b.dataset.s;
    wb.sheets.set(n,wb.sheets.get(old));wb.sheets.delete(old);
    sheets=sheets.map(s=>s===old?n:s);cur=n;render();}
});
$('#addsheet').addEventListener('click',()=>{
  const n='工作表'+(sheets.length+1);sheets.push(n);cur=n;render();
});
function used(){let mc=1,mr=1;
  const mm0=wb.sheets.get(cur);if(!mm0)return{mc:1,mr:1};
  mm0.forEach((v,k)=>{const m=/^([A-Z]+)([0-9]+)$/.exec(k);
    if(m){mc=Math.max(mc,require_col(m[1]));mr=Math.max(mr,+m[2]);}});
  return{mc,mr};}
function require_col(s){let n=0;for(const ch of s)n=n*26+(ch.charCodeAt(0)-64);return n;}
function csv(){
  const u=used();const lines=[];
  for(let r=1;r<=u.mr;r++){const row=[];
    for(let c=1;c<=u.mc;c++){let v=wb.value(cur,addr(c,r));v=isErr(v)?v.code:(v==null?'':v);
      v=String(v);if(/[",\n]/.test(v))v='"'+v.replace(/"/g,'""')+'"';row.push(v);}
    lines.push(row.join(','));}
  download('inkcalc.csv',lines.join('\n'));
}
function download(name,text){
  if(iv){const p=prompt('儲存路徑',name);if(p)iv('write_text',{path:p,data:text});}
  else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([text]));a.download=name;a.click();}
}
function save(){
  const data=JSON.stringify({sheets,cur,formats,cells:[...wb.sheets].map(([n,m])=>[n,[...m]])});
  download('活頁簿.inkc',data);
}
function open(){
  if(!iv)return;
  const p=prompt('開啟 .inkc 路徑');if(!p)return;
  iv('read_text',{path:p}).then(t=>{
    const d=JSON.parse(t);sheets=d.sheets;cur=d.cur;
    Object.assign(formats,d.formats);
    wb.sheets=new Map(d.cells.map(([n,m])=>[n,new Map(m)]));
    render();
  }).catch(e=>alert('開啟失敗：'+e));
}
render();
function remap(fn){
  const m=wb.sheets.get(cur);if(!m)return;
  const nm=new Map();
  m.forEach((v,k)=>{const mm=/^([A-Z]+)(\d+)$/.exec(k);if(!mm)return;
    const nk=fn(mm[1],+mm[2]);if(nk)nm.set(nk,v);});
  wb.sheets.set(cur,nm);
  const pre=cur+'!',nf={};
  for(const k in formats){if(!k.startsWith(pre))continue;
    const mm=/^([A-Z]+)(\d+)$/.exec(k.slice(pre.length));if(!mm)continue;
    const nk=fn(mm[1],+mm[2]);if(nk)nf[pre+nk]=formats[k];}
  for(const k in formats)if(k.startsWith(pre))delete formats[k];
  Object.assign(formats,nf);
}
(function(){
  const tb=$('#tb'),sp=tb.querySelector('.sp');
  const mk=(a,l)=>{const b=document.createElement('button');b.dataset.a=a;b.textContent=l;tb.insertBefore(b,sp);};
  mk('insrow','插入列');mk('delrow','刪除列');mk('inscol','插入欄');mk('delcol','刪除欄');
  tb.addEventListener('click',e=>{
    const b=e.target.closest('[data-a]');if(!b)return;const a=b.dataset.a;
    if(a==='insrow')remap((c,r)=>r>=sel.r?c+(r+1):c+r);
    else if(a==='delrow')remap((c,r)=>r===sel.r?null:(r>sel.r?c+(r-1):c+r));
    else if(a==='inscol')remap((c,r)=>{const n=colNum(c);return n>=sel.c?colName(n+1)+r:c+r;});
    else if(a==='delcol')remap((c,r)=>{const n=colNum(c);return n===sel.c?null:(n>sel.c?colName(n-1)+r:c+r);});
    else return;
    range=null;render();
  });
})();
