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
function scrollSel(){const td=$('#grid').querySelector('td[data-c="'+sel.c+'"][data-r="'+sel.r+'"]');if(td)td.scrollIntoView({block:'nearest',inline:'nearest'});}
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
    if(move==='up')sel={c,r:Math.max(1,r-1)};
    if(move==='left')sel={c:Math.max(1,c-1),r};
    if(move==='right')sel={c:Math.min(COLS,c+1),r};
    paintSel();updateBar();
  };
  inp.addEventListener('keydown',e=>{
    if(e.key==='Enter'){e.preventDefault();done(e.shiftKey?'up':'down');}
    else if(e.key==='Tab'){e.preventDefault();done(e.shiftKey?'left':'right');}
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
  if(mv){e.preventDefault();
    const nc=Math.min(COLS,Math.max(1,sel.c+mv[0])),nr=Math.min(ROWS,Math.max(1,sel.r+mv[1]));
    if(e.shiftKey){if(!anchor)anchor={c:sel.c,r:sel.r};
      range={c1:Math.min(anchor.c,nc),r1:Math.min(anchor.r,nr),c2:Math.max(anchor.c,nc),r2:Math.max(anchor.r,nr)};}
    else{range=null;anchor=null;}
    sel={c:nc,r:nr};paintSel();updateBar();updateStatus();scrollSel();return;}
  if(e.key==='F2'){e.preventDefault();startEdit(sel.c,sel.r);return;}
  if(e.key==='Enter'){e.preventDefault();range=null;sel={c:sel.c,r:Math.min(ROWS,sel.r+(e.shiftKey?-1:1))};paintSel();updateBar();updateStatus();scrollSel();return;}
  if(e.key==='Delete'||e.key==='Backspace'){e.preventDefault();setCell(sel.c,sel.r,'');render();return;}
  if(e.key==='Tab'){e.preventDefault();range=null;sel={c:Math.min(COLS,Math.max(1,sel.c+(e.shiftKey?-1:1))),r:sel.r};paintSel();updateBar();updateStatus();scrollSel();return;}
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
let freeze={r:0,c:0};
let rules=[];
function inRange(ru,c,r){return c>=ru.c1&&c<=ru.c2&&r>=ru.r1&&r<=ru.r2;}
function matchRule(ru,v){
  if(typeof v!=='number')return ru.type==='text'&&String(v).includes(ru.v);
  if(ru.type==='gt')return v>ru.v;
  if(ru.type==='lt')return v<ru.v;
  if(ru.type==='eq')return v===ru.v;
  if(ru.type==='between')return v>=ru.v&&v<=ru.v2;
  return false;
}
function decorate(){
  $('#grid').querySelectorAll('td').forEach(td=>{
    const c=+td.dataset.c,r=+td.dataset.r;let st='';
    if(freeze.r&&r<=freeze.r)st+='position:sticky;top:'+(26+(r-1)*26)+'px;z-index:4;background:#eef4ff;';
    if(freeze.c&&c<=freeze.c)st+='position:sticky;left:'+(44+(c-1)*84)+'px;z-index:4;background:#eef4ff;';
    if(freeze.r&&freeze.c&&r<=freeze.r&&c<=freeze.c)st+='z-index:5;';
    const v=wb.value(cur,addr(c,r));
    for(const ru of rules){if(inRange(ru,c,r)&&matchRule(ru,v)){st+='background:'+ru.color+';';break;}}
    if(st)td.style.cssText+=st;
  });
}
const _render=render;
render=function(){_render();decorate();};
(function(){
  const tb=$('#tb'),sp=tb.querySelector('.sp');
  const mk=(a,l)=>{const b=document.createElement('button');b.dataset.a=a;b.textContent=l;tb.insertBefore(b,sp);};
  mk('freeze','凍結窗格');mk('cf','條件格式');mk('chart','圖表');
  tb.addEventListener('click',e=>{
    const b=e.target.closest('[data-a]');if(!b)return;
    if(b.dataset.a==='freeze'){freeze=(freeze.r||freeze.c)?{r:0,c:0}:{r:sel.r-1,c:sel.c-1};render();}
    if(b.dataset.a==='cf')openCF();
    if(b.dataset.a==='chart')openChart();
  });
})();
function openCF(){
  let m=$('#cfmodal');
  if(!m){m=document.createElement('div');m.id='cfmodal';document.body.appendChild(m);
    m.innerHTML='<b>條件格式（套用到選取範圍）</b>'+
    '<div class="row"><select id="cf-type"><option value="gt">大於</option><option value="lt">小於</option><option value="eq">等於</option><option value="between">介於</option><option value="text">文字包含</option></select></div>'+
    '<div class="row"><input id="cf-v" placeholder="值"><input id="cf-v2" placeholder="值2(介於)"></div>'+
    '<div class="row"><input id="cf-color" type="color" value="#ffe07a"></div>'+
    '<div class="acts"><button class="hot" id="cf-add">套用</button><button id="cf-clear">清除全部</button><button id="cf-x">關閉</button></div>';}
  m.classList.add('on');
  $('#cf-add').onclick=()=>{const b=bounds();
    rules.push({c1:b.c1,r1:b.r1,c2:b.c2,r2:b.r2,type:$('#cf-type').value,v:parseFloat($('#cf-v').value)||$('#cf-v').value,v2:parseFloat($('#cf-v2').value)||0,color:$('#cf-color').value});
    render();};
  $('#cf-clear').onclick=()=>{rules=[];render();};
  $('#cf-x').onclick=()=>m.classList.remove('on');
}
function series(){
  const b=bounds();const labels=[],values=[];
  for(let r=b.r1;r<=b.r2;r++){
    const first=wb.value(cur,addr(b.c1,r));
    const valCol=b.c2>b.c1?b.c2:b.c1;
    const v=wb.value(cur,addr(valCol,r));
    labels.push(typeof first==='number'?addr(b.c1,r):String(first));
    values.push(typeof v==='number'?v:0);
  }
  return{labels,values};
}
function openChart(){
  let box=$('#chartbox');
  if(!box){box=document.createElement('div');box.id='chartbox';document.body.appendChild(box);
    box.innerHTML='<div class="hd"><b>圖表</b><select id="ch-type"><option value="bar">長條</option><option value="line">折線</option><option value="pie">圓餅</option></select><span class="x" id="ch-x">✕</span></div><div id="ch-svg"></div>';}
  box.classList.add('on');
  const draw=()=>{const{labels,values}=series();$('#ch-svg').innerHTML=svgChart($('#ch-type').value,labels,values);};
  $('#ch-type').onchange=draw;$('#ch-x').onclick=()=>box.classList.remove('on');
  draw();
}
function svgChart(type,labels,values){
  const W=330,H=210,max=Math.max(...values,1);
  if(type==='pie'){
    const tot=values.reduce((a,b)=>a+b,0)||1;let a0=0,cx=105,cy=105,r=90;
    let paths='',lg='';
    values.forEach((v,i)=>{const a1=a0+v/tot*2*Math.PI;
      const x0=cx+r*Math.sin(a0),y0=cy-r*Math.cos(a0),x1=cx+r*Math.sin(a1),y1=cy-r*Math.cos(a1);
      const la=(a1-a0)>Math.PI?1:0;
      paths+='<path d="M'+cx+','+cy+' L'+x0+','+y0+' A'+r+','+r+' 0 '+la+' 1 '+x1+','+y1+' Z" fill="'+color(i)+'"/>';
      lg+='<text x="220" y="'+(30+i*16)+'" font-size="11" fill="#333">'+esc(labels[i])+'</text>';
      a0=a1;});
    return '<svg width="'+W+'" height="'+H+'">'+paths+lg+'</svg>';
  }
  const n=values.length,bw=(W-40)/n;
  let g='';
  if(type==='bar'){values.forEach((v,i)=>{const h=v/max*150;g+='<rect x="'+(25+i*bw)+'" y="'+(170-h)+'" width="'+(bw*0.7)+'" height="'+h+'" fill="'+color(i)+'"/>';});}
  else{const pts=values.map((v,i)=>(30+i*bw)+','+(170-v/max*150)).join(' ');g='<polyline points="'+pts+'" fill="none" stroke="#12a150" stroke-width="2"/>'+values.map((v,i)=>'<circle cx="'+(30+i*bw)+'" cy="'+(170-v/max*150)+'" r="3" fill="#12a150"/>').join('');}
  let xl=labels.map((l,i)=>'<text x="'+(25+i*bw)+'" y="190" font-size="9" fill="#555">'+esc(l)+'</text>').join('');
  return '<svg width="'+W+'" height="'+H+'">'+g+xl+'</svg>';
}
function color(i){return ['#12a150','#3d5ef0','#f5a623','#e53935','#00b8d4','#8b5cf6'][i%6];}
render();
import {toXlsx} from './xlsx.mjs';
const widths={};
const _dec=decorate;
decorate=function(){_dec();
  $('#grid').querySelectorAll('td').forEach(td=>{const c=+td.dataset.c;if(widths[c])td.style.width=widths[c]+'px',td.style.maxWidth=widths[c]+'px';});
  $('#grid').querySelectorAll('thead th[data-c]').forEach(th=>{const c=+th.dataset.c;if(widths[c])th.style.width=widths[c]+'px';});
};
function shiftFormula(src,dr,dc){
  return src.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)/g,(m,d1,col,d2,row)=>{
    const c=d1?col:colName(colNum(col)+dc);
    const r=d2?row:(+row+dr);
    return d1+c+d2+r;});
}
function autofill(){
  const b=bounds();if(b.r2<=b.r1){Wtoast('請先選一個範圍（含來源列）');return;}
  for(let r=b.r1+1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){
    const s=wb.raw(cur,addr(c,b.r1));if(!s)continue;
    if(s.ast){wb.set(cur,addr(c,r),'='+shiftFormula(s.raw.slice(1),r-b.r1,0));}
    else if(typeof s.raw==='number'){
      const s2=wb.raw(cur,addr(c,b.r1+1));
      const step=(s2&&typeof s2.raw==='number')?s2.raw-s.raw:0;
      wb.set(cur,addr(c,r),s.raw+step*(r-b.r1));
    }else wb.set(cur,addr(c,r),s.raw);
  }
  render();
}
function Wtoast(m){const t=document.createElement('div');t.textContent=m;t.style.cssText='position:fixed;bottom:60px;left:50%;transform:translateX(-50%);background:#333;color:#fff;padding:6px 14px;border-radius:8px;z-index:99';document.body.appendChild(t);setTimeout(()=>t.remove(),1800);}
function b64(u){let s='';for(let i=0;i<u.length;i+=8192)s+=String.fromCharCode.apply(null,u.subarray(i,i+8192));return btoa(s);}
function exportXlsx(){
  const u=toXlsx(wb,sheets);
  if(iv){const p=prompt('儲存 XLSX 路徑','活頁簿.xlsx');if(p)iv('write_b64',{path:p,data:b64(u)}).then(()=>Wtoast('已匯出 XLSX'));}
  else{const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([u]));a.download='活頁簿.xlsx';a.click();}
}
(function(){
  const tb=$('#tb'),sp=tb.querySelector('.sp');
  const mk=(a,l)=>{const b=document.createElement('button');b.dataset.a=a;b.textContent=l;tb.insertBefore(b,sp);};
  mk('colw','欄寬');mk('fill','自動填滿');mk('xlsx','匯出XLSX');
  tb.addEventListener('click',e=>{
    const b=e.target.closest('[data-a]');if(!b)return;
    if(b.dataset.a==='colw'){const w=prompt('欄 '+colName(sel.c)+' 寬度(px)',widths[sel.c]||84);if(w)widths[sel.c]=+w;render();}
    if(b.dataset.a==='fill')autofill();
    if(b.dataset.a==='xlsx')exportXlsx();
  });
  $('#grid').addEventListener('dblclick',e=>{
    const th=e.target.closest('thead th[data-c]');if(!th)return;
    const c=+th.dataset.c;const w=prompt('欄 '+colName(c)+' 寬度(px)',widths[c]||84);if(w)widths[c]=+w;render();
  });
})();
render();
let merges=[],images={};
const leftOf=c=>{let x=44;for(let i=1;i<c;i++)x+=widths[i]||84;return x;};
fmtVal=function(v,f){
  if(isErr(v))return v.code;
  if(v==null)return '';
  if(typeof v==='number'){
    if(f.fmt==='$')return '$'+v.toFixed(f.dp??2);
    if(f.fmt==='0%')return (v*100).toFixed(f.dp??0)+'%';
    if(f.dp!=null)return v.toFixed(f.dp);
    return String(Math.round(v*1e10)/1e10);
  }
  return typeof v==='boolean'?(v?'TRUE':'FALSE'):String(v);
};
render=function(){
  const skip=new Set(),anchor={};
  for(const m of merges){anchor[m.c1+','+m.r1]=m;
    for(let r=m.r1;r<=m.r2;r++)for(let c=m.c1;c<=m.c2;c++)if(!(c===m.c1&&r===m.r1))skip.add(c+','+r);}
  let h='<table><thead><tr><th class="corner"></th>';
  for(let c=1;c<=COLS;c++)h+='<th data-c="'+c+'" style="width:'+(widths[c]||84)+'px">'+colName(c)+'</th>';
  h+='</tr></thead><tbody>';
  for(let r=1;r<=ROWS;r++){
    h+='<tr><th data-r="'+r+'">'+r+'</th>';
    for(let c=1;c<=COLS;c++){
      if(skip.has(c+','+r))continue;
      const m=anchor[c+','+r];
      const span=m?(' colspan="'+(m.c2-m.c1+1)+'" rowspan="'+(m.r2-m.r1+1)+'"'):'';
      const v=wb.value(cur,addr(c,r));const f=formats[key(c,r)]||{};
      const cls=[];if(f.b)cls.push('b');if(f.i)cls.push('i');if(f.al)cls.push('al-'+f.al);
      if(typeof v==='number')cls.push('num');if(isErr(v))cls.push('err');
      let st='';
      if(f.fz)st+='font-size:'+f.fz+'px;';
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
  paintSel();updateBar();updateStatus();renderTabs();
};
(function(){
  const tb=$('#tb'),sp=tb.querySelector('.sp');
  const mk=(a,l)=>{const b=document.createElement('button');b.dataset.a=a;b.textContent=l;tb.insertBefore(b,sp);return b;};
  const fnSel=document.createElement('select');fnSel.id='fnsel';
  fnSel.innerHTML='<option value="">Σ 函式…</option>'+['SUM','AVERAGE','COUNT','MAX','MIN','PRODUCT','COUNTIF','SUMIF','ROUND','ABS','IF','CONCAT','LEFT','RIGHT','LEN','TODAY'].map(f=>'<option>'+f+'</option>').join('');
  tb.insertBefore(fnSel,sp);
  fnSel.onchange=()=>{const f=fnSel.value;if(!f)return;const b=bounds();
    const ref=range?(addr(b.c1,b.r1)+':'+addr(b.c2,b.r2)):addr(sel.c,sel.r);
    const t=range?{c:b.c1,r:b.r2+1}:sel;
    wb.set(cur,addr(t.c,t.r),'='+f+'('+ref+')');sel=t;range=null;fnSel.value='';render();};
  const fz=document.createElement('select');fz.id='fzsel';fz.innerHTML='<option value="">字級</option>'+[10,12,14,16,18,22,28].map(x=>'<option>'+x+'</option>').join('');
  tb.insertBefore(fz,sp);
  fz.onchange=()=>{each(f=>f.fz=+fz.value);render();};
  mk('dec+','小數+');mk('dec-','小數-');mk('cur','$');mk('merge','合併');mk('img','插入圖片');mk('find','搜尋');mk('tc','文字色');mk('bc','格色');mk('dark','深色');
  const tcIn=document.createElement('input');tcIn.type='color';tcIn.id='tcIn';tcIn.value='#1a2230';tcIn.style.width='30px';tb.insertBefore(tcIn,sp);
  const bcIn=document.createElement('input');bcIn.type='color';bcIn.id='bcIn';bcIn.value='#ffffff';bcIn.style.width='30px';tb.insertBefore(bcIn,sp);
  tb.addEventListener('click',e=>{
    const b=e.target.closest('[data-a]');if(!b)return;const a=b.dataset.a;
    if(a==='dec+')each(f=>f.dp=(f.dp??0)+1);
    if(a==='dec-')each(f=>f.dp=Math.max(0,(f.dp??0)-1));
    if(a==='cur')each(f=>{f.fmt='$';f.dp=2;});
    if(a==='merge'){const b2=bounds();
      const ex=merges.findIndex(m=>m.c1===b2.c1&&m.r1===b2.r1);
      if(ex>=0)merges.splice(ex,1);else merges.push({c1:b2.c1,r1:b2.r1,c2:b2.c2,r2:b2.r2});}
    if(a==='img'){const i=document.createElement('input');i.type='file';i.accept='image/*';
      i.onchange=()=>{const f=i.files[0];if(!f)return;const rd=new FileReader();rd.onload=()=>{images[key(sel.c,sel.r)]=rd.result;render();};rd.readAsDataURL(f);};i.click();}
    if(a==='find'){const q=prompt('搜尋儲存格內容');if(!q)return;
      outer:for(let r=1;r<=ROWS;r++)for(let c=1;c<=COLS;c++){const v=wb.value(cur,addr(c,r));
        if(String(v).includes(q)){sel={c,r};range=null;render();break outer;}}}
    if(a==='tc')each(f=>f.tc=tcIn.value);
    if(a==='bc')each(f=>f.bc=bcIn.value);
    if(a==='dark'){document.body.classList.toggle('dark');
      document.documentElement.style.setProperty('--bg',document.body.classList.contains('dark')?'#141a24':'#f6f8fa');
      document.documentElement.style.setProperty('--sf',document.body.classList.contains('dark')?'#1d2634':'#fff');
      document.documentElement.style.setProperty('--t',document.body.classList.contains('dark')?'#e8ecf4':'#1a2230');}
    render();
  });
  function each(fn){const b=bounds();for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const k=key(c,r);formats[k]=formats[k]||{};fn(formats[k]);}}
  document.addEventListener('keydown',e=>{
    if(!e.ctrlKey&&!e.metaKey)return;
    const k=e.key.toLowerCase();
    if(k==='b'){e.preventDefault();each(f=>f.b=!f.b);render();}
    if(k==='i'){e.preventDefault();each(f=>f.i=!f.i);render();}
    if(k==='s'){e.preventDefault();save();}
    if(k==='f'){e.preventDefault();const q=prompt('搜尋');if(q)outer:for(let r=1;r<=ROWS;r++)for(let c=1;c<=COLS;c++){if(String(wb.value(cur,addr(c,r))).includes(q)){sel={c,r};render();break outer;}}}
  });
})();
render();
import {fromCSV,fromXlsx} from './import.mjs';
let hidden=new Set(),valLists={},hist=[],hidx=-1;
function snap(){return JSON.stringify({s:[...wb.sheets].map(([n,m])=>[n,[...m]]),sheets,cur,formats,merges,images});}
function pushHist(){hist=hist.slice(0,hidx+1);hist.push(snap());if(hist.length>80)hist.shift();hidx=hist.length-1;}
function restore(t){const d=JSON.parse(t);wb.sheets=new Map(d.s.map(([n,m])=>[n,new Map(m)]));sheets=d.sheets;cur=d.cur;
  for(const k in formats)delete formats[k];Object.assign(formats,d.formats);merges=d.merges;images=d.images;render();}
const _set=wb.set.bind(wb);
wb.set=function(s,a,v){pushHist();return _set(s,a,v);};
function undo(){if(hidx>0){hidx--;restore(hist[hidx]);}}
function redo(){if(hidx<hist.length-1){hidx++;restore(hist[hidx]);}}
const _render2=render;
render=function(){_render2();
  $('#grid').querySelectorAll('tbody tr').forEach(tr=>{const r=+tr.querySelector('th').dataset.r;tr.style.display=hidden.has(r)?'none':'';});
};
function doSort(){
  const b=bounds();const col=prompt('依哪欄排序（A/B/…）',colName(b.c1));if(!col)return;
  const asc=(prompt('asc 或 desc','asc')||'asc')==='asc';
  const ci=colNum(col.toUpperCase());
  const rows=[];for(let r=b.r1;r<=b.r2;r++){const arr=[];for(let c=b.c1;c<=b.c2;c++)arr.push(wb.raw(cur,addr(c,r)));rows.push(arr);}
  rows.sort((x,y)=>{const a=x[ci-b.c1],b2=y[ci-b.c1];const av=a?a.raw:null,bv=b2?b2.raw:null;
    const an=typeof av==='number',bn=typeof bv==='number';
    let c2=an&&bn?av-bv:String(av).localeCompare(String(bv));return asc?c2:-c2;});
  rows.forEach((arr,i)=>arr.forEach((cell,j)=>{const r=b.r1+i,c=b.c1+j;
    if(cell)_set(cur,addr(c,r),cell.raw);else _set(cur,addr(c,r),'');}));
  pushHist();render();
}
function doFilter(){
  const col=prompt('篩選欄（A/B/…）',colName(sel.c));if(!col)return;
  const q=prompt('包含文字（空=清除篩選）');hidden.clear();
  if(q){const ci=colNum(col.toUpperCase());
    for(let r=1;r<=ROWS;r++){const v=wb.value(cur,addr(ci,r));if(!String(v).includes(q))hidden.add(r);}}
  render();
}
function doValidate(){
  const list=prompt('驗證清單（逗號分隔，空=清除）');const b=bounds();
  for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const k=key(c,r);
    if(list)valLists[k]=list.split(',').map(x=>x.trim());else delete valLists[k];}
}
function doImport(){
  const i=document.createElement('input');i.type='file';i.accept='.csv,.xlsx';
  i.onchange=async()=>{const f=i.files[0];if(!f)return;
    const d=f.name.endsWith('.csv')?fromCSV(await f.text()):await fromXlsx(await f.arrayBuffer());
    pushHist();
    d.sheets.forEach(n=>{if(!sheets.includes(n))sheets.push(n);
      d.data[n].forEach(([a,v])=>_set(n,a,v));});
    cur=d.sheets[0];render();};
  i.click();
}
(function(){
  const tb=$('#tb'),sp=tb.querySelector('.sp');
  const mk=(a,l)=>{const b=document.createElement('button');b.dataset.a=a;b.textContent=l;tb.insertBefore(b,sp);};
  mk('sort','排序');mk('filter','篩選');mk('val','驗證');mk('imp','匯入');mk('undo','復原');mk('redo','重做');
  tb.addEventListener('click',e=>{
    const b=e.target.closest('[data-a]');if(!b)return;
    if(b.dataset.a==='sort')doSort();
    if(b.dataset.a==='filter')doFilter();
    if(b.dataset.a==='val')doValidate();
    if(b.dataset.a==='imp')doImport();
    if(b.dataset.a==='undo')undo();
    if(b.dataset.a==='redo')redo();
  });
  document.addEventListener('keydown',e=>{
    if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='z'){e.preventDefault();e.shiftKey?redo():undo();}
    if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='y'){e.preventDefault();redo();}
  });
})();
render();
let prot=new Set(),heights={};
function defineName(){
  const n=prompt('名稱（之後公式可直接用）');if(!n)return;const b=bounds();
  const ref=range?(addr(b.c1,b.r1)+':'+addr(b.c2,b.r2)):addr(sel.c,sel.r);
  Object.defineProperty(wb.names,n.toUpperCase(),{configurable:true,get:()=>ref.includes(':')?wb.range(cur,ref.split(':')[0],ref.split(':')[1]):wb.value(cur,ref)});
  Wtoast('已命名 '+n.toUpperCase());
}
function toggleProt(){const b=bounds();
  for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const k=key(c,r);prot.has(k)?prot.delete(k):prot.add(k);}
  Wtoast('保護切換');render();}
function doPrint(){
  const u=used();let h='<table>';
  for(let r=1;r<=u.mr;r++){h+='<tr>';for(let c=1;c<=u.mc;c++)h+='<td>'+esc(fmtVal(wb.value(cur,addr(c,r)),formats[key(c,r)]||{}))+'</td>';h+='</tr>';}
  h+='</table>';
  const f=document.createElement('iframe');f.style.cssText='position:fixed;right:100%;width:0;height:0';document.body.appendChild(f);
  f.srcdoc='<html><head><style>table{border-collapse:collapse;font:12px sans-serif}td{border:1px solid #999;padding:4px 8px}</style></head><body>'+h+'</body></html>';
  f.onload=()=>{f.contentWindow.print();setTimeout(()=>f.remove(),1500);};
}
const _startEdit=startEdit;
startEdit=function(c,r,init){if(prot.has(key(c,r))){Wtoast('此格受保護');return;}_startEdit(c,r,init);};
setInterval(()=>{try{localStorage.setItem('inkcalc-auto',snap());const a=$('#as');if(a)a.textContent='自動儲存 '+new Date().toLocaleTimeString();}catch(e){}},20000);
(function(){
  const sb=$('#sb');const as=document.createElement('span');as.id='as';as.style.marginLeft='8px';sb.appendChild(as);
  if(localStorage.getItem('inkcalc-auto')&&confirm('偵測到自動儲存檔，要復原嗎？'))restore(localStorage.getItem('inkcalc-auto'));
  const tb=$('#tb'),sp=tb.querySelector('.sp');
  const mk=(a,l)=>{const b=document.createElement('button');b.dataset.a=a;b.textContent=l;tb.insertBefore(b,sp);};
  mk('name','命名');mk('prot','保護');mk('print','列印');
  tb.addEventListener('click',e=>{
    const b=e.target.closest('[data-a]');if(!b)return;
    if(b.dataset.a==='name')defineName();
    if(b.dataset.a==='prot')toggleProt();
    if(b.dataset.a==='print')doPrint();
  });
  document.addEventListener('keydown',e=>{
    if(!(e.ctrlKey||e.metaKey))return;
    const k=e.key.toLowerCase();
    if(k==='c'){e.preventDefault();const b=bounds();const lines=[];
      for(let r=b.r1;r<=b.r2;r++){const row=[];for(let c=b.c1;c<=b.c2;c++)row.push(String(wb.value(cur,addr(c,r))??''));lines.push(row.join('\t'));}
      navigator.clipboard.writeText(lines.join('\n'));Wtoast('已複製');}
    if(k==='v'){e.preventDefault();navigator.clipboard.readText().then(t=>{
      t.split('\n').forEach((line,i)=>line.split('\t').forEach((v,j)=>{if(v!=='')wb.set(cur,addr(sel.c+j,sel.r+i),isNaN(Number(v))?v:Number(v));}));
      render();});}
  });
  $('#grid').addEventListener('dblclick',e=>{
    const th=e.target.closest('tbody th[data-r]');if(!th)return;
    const r=+th.dataset.r;const h=prompt('列 '+r+' 高度(px)',heights[r]||26);if(h)heights[r]=+h;render();
  });
  const _r3=render;
  render=function(){_r3();$('#grid').querySelectorAll('tbody tr').forEach(tr=>{const r=+tr.querySelector('th').dataset.r;if(heights[r])tr.style.height=heights[r]+'px';});};
})();
render();
function unb64(s){const b=atob(s);const u=new Uint8Array(b.length);for(let i=0;i<b.length;i++)u[i]=b.charCodeAt(i);return u;}
async function pwKey(pw,salt){
  const km=await crypto.subtle.importKey('raw',new TextEncoder().encode(pw),'PBKDF2',false,['deriveKey']);
  return crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:20000,hash:'SHA-256'},km,{name:'AES-GCM',length:256},false,['encrypt','decrypt']);
}
save=async function(){
  const pw=prompt('密碼（空白=不加密）');const data=snap();
  if(!pw){download('活頁簿.inkc',data);Wtoast('已儲存 .inkc');return;}
  const salt=crypto.getRandomValues(new Uint8Array(16)),iv=crypto.getRandomValues(new Uint8Array(12));
  const ct=await crypto.subtle.encrypt({name:'AES-GCM',iv},await pwKey(pw,salt),new TextEncoder().encode(data));
  download('活頁簿.inkc',JSON.stringify({enc:1,salt:b64(salt),iv:b64(iv),ct:b64(new Uint8Array(ct))}));
  Wtoast('已加密儲存 .inkc');
};
open=async function(){
  if(!iv)return;const p=prompt('開啟 .inkc 路徑');if(!p)return;
  let t;try{t=await iv('read_text',{path:p});}catch(e){Wtoast('讀取失敗');return;}
  let d;try{d=JSON.parse(t);}catch(e){Wtoast('格式錯誤');return;}
  if(d.enc){const pw=prompt('解密密碼');if(!pw)return;
    try{const pt=await crypto.subtle.decrypt({name:'AES-GCM',iv:unb64(d.iv)},await pwKey(pw,unb64(d.salt)),unb64(d.ct));t=new TextDecoder().decode(pt);}
    catch(e){Wtoast('密碼錯誤');return;}}
  restore(t);Wtoast('已開啟');
};
function matrix(){
  const b=bounds();const rows=[];
  for(let r=b.r1;r<=b.r2;r++){const row=[];for(let c=b.c1;c<=b.c2;c++){const v=wb.value(cur,addr(c,r));row.push(typeof v==='number'?v:0);}rows.push(row);}
  return rows;
}
const _svg=svgChart;
svgChart=function(type,labels,values){
  const W=330,H=210;
  if(type==='area'){const pts=values.map((v,i)=>(30+i*(W-40)/values.length)+','+(170-v/Math.max(...values,1)*150));
    return '<svg width="'+W+'" height="'+H+'"><polygon points="30,170 '+pts.join(' ')+' '+(30+(values.length-1)*(W-40)/values.length)+',170" fill="rgba(18,161,80,.3)" stroke="#12a150"/></svg>';}
  if(type==='scatter'){const m=matrix();const xs=m.map(r=>r[0]||0),ys=m.map(r=>r[1]||0);
    const mx=Math.max(...xs,1),my=Math.max(...ys,1);
    return '<svg width="'+W+'" height="'+H+'">'+m.map(r=>'<circle cx="'+(30+(r[0]||0)/mx*280)+'" cy="'+(170-(r[1]||0)/my*150)+'" r="3" fill="#3d5ef0"/>').join('')+'</svg>';}
  if(type==='stacked'){const m=matrix();const totals=m.map(r=>r.reduce((a,b)=>a+b,0));const mx=Math.max(...totals,1);
    const bw=(W-40)/m.length;let g='';
    m.forEach((row,i)=>{let y=170;row.forEach((v,j)=>{const h=v/mx*150;y-=h;g+='<rect x="'+(25+i*bw)+'" y="'+y+'" width="'+(bw*0.7)+'" height="'+h+'" fill="'+color(j)+'"/>';});});
    return '<svg width="'+W+'" height="'+H+'">'+g+'</svg>';}
  return _svg(type,labels,values);
};
(function(){
  const sel=$('#ch-type');
  if(sel&&!sel.querySelector('option[value="stacked"]')){
    sel.insertAdjacentHTML('beforeend','<option value="stacked">堆疊</option><option value="area">面積</option><option value="scatter">散佈</option>');
  }
})();
function readAloud(){
  const b=bounds();const parts=[];
  for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const v=wb.value(cur,addr(c,r));if(v!==null&&v!=='')parts.push(addr(c,r)+' '+fmtVal(v,formats[key(c,r)]||{}));}
  const text=parts.join('，')||'空白';
  if(iv){iv('tts_say',{text:text}).catch(()=>{});}
  else if(window.speechSynthesis){const u=new SpeechSynthesisUtterance(text);u.lang='zh-TW';speechSynthesis.speak(u);}
}
let anchor=null,dragging=false;
const _paint=paintSel;
paintSel=function(){_paint();placeHandle();};
function placeHandle(){
  let h=$('#fillhandle');
  if(!h){h=document.createElement('div');h.id='fillhandle';$('#gridwrap').appendChild(h);
    h.addEventListener('pointerdown',e=>{dragging=true;anchor={c:sel.c,r:sel.r};h.setPointerCapture(e.pointerId);e.preventDefault();});
    h.addEventListener('pointerup',e=>{dragging=false;const td=document.elementFromPoint(e.clientX,e.clientY);
      if(td&&td.dataset.c){range={c1:Math.min(anchor.c,+td.dataset.c),r1:Math.min(anchor.r,+td.dataset.r),c2:Math.max(anchor.c,+td.dataset.c),r2:Math.max(anchor.r,+td.dataset.r)};autofill();}
      anchor=null;});
  }
  const b=bounds();const td=$('#grid').querySelector('td[data-c="'+b.c2+'"][data-r="'+b.r2+'"]');
  const wrap=$('#gridwrap');
  if(!td){h.style.display='none';return;}
  const wr=wrap.getBoundingClientRect(),tr=td.getBoundingClientRect();
  h.style.display='block';
  h.style.left=(tr.right-wr.left+wrap.scrollLeft-4)+'px';
  h.style.top=(tr.bottom-wr.top+wrap.scrollTop-4)+'px';
}
(function(){
  const tb=$('#tb'),sp=tb.querySelector('.sp');
  const b=document.createElement('button');b.dataset.a='read';b.textContent='朗讀';tb.insertBefore(b,sp);
  tb.addEventListener('click',e=>{const x=e.target.closest('[data-a]');if(x&&x.dataset.a==='read')readAloud();});
})();
render();
(function(){
  const tb=$('#tb');
  ['插入列','凍結窗格','排序','儲存'].forEach(txt=>{
    const b=[...tb.querySelectorAll('button')].find(x=>x.textContent===txt);
    if(b){const d=document.createElement('span');d.className='div';tb.insertBefore(d,b);}
  });
  const pal=document.createElement('div');pal.id='palette';document.body.appendChild(pal);
  const cols=['#1a2230','#5b6675','#e53935','#f5a623','#f7d154','#12a150','#00b8d4','#3d5ef0','#8b5cf6','#ff7ab6','#8d5a3b','#ffffff','#f6f8fa','#ffe07a','#c8f7dc','#cfe0ff','#000000','#9aa4b2'];
  pal.innerHTML=cols.map(c=>'<div class="sw" data-c="'+c+'" style="background:'+c+'"></div>').join('');
  let target=null;
  window.openPalette=function(kind,anchor){
    target=kind;const r=anchor.getBoundingClientRect();
    pal.style.left=Math.min(innerWidth-220,r.left)+'px';pal.style.top=(r.bottom+6)+'px';
    pal.classList.add('on');
  };
  pal.addEventListener('click',e=>{
    const s=e.target.closest('.sw');if(!s)return;
    const c=s.dataset.c,b=bounds();
    for(let r=b.r1;r<=b.r2;r++)for(let cc=b.c1;cc<=b.c2;cc++){const k=key(cc,r);formats[k]=formats[k]||{};
      if(target==='tc')formats[k].tc=c;else formats[k].bc=c;}
    pal.classList.remove('on');render();
  });
  document.addEventListener('click',e=>{if(!e.target.closest('#palette')&&!e.target.closest('[data-a="tc"]')&&!e.target.closest('[data-a="bc"]'))pal.classList.remove('on');},true);
  tb.addEventListener('click',e=>{
    const b=e.target.closest('[data-a="tc"],[data-a="bc"]');if(!b)return;
    e.stopImmediatePropagation();
    openPalette(b.dataset.a,b);
  },true);
})();
const FNDESC=[['SUM','加總'],['AVERAGE','平均'],['COUNT','計數（數字）'],['COUNTA','計數（非空）'],['MAX','最大'],['MIN','最小'],['PRODUCT','乘積'],['COUNTIF','條件計數'],['SUMIF','條件加總'],['AVERAGEIF','條件平均'],['ROUND','四捨五入'],['ROUNDUP','無條件進位'],['ROUNDDOWN','無條件捨去'],['ABS','絕對值'],['SQRT','開根號'],['POWER','次方'],['MOD','餘數'],['IF','條件判斷'],['IFERROR','錯誤時備援'],['AND','且'],['OR','或'],['NOT','反'],['CONCAT','字串串接'],['LEFT','取左N字'],['RIGHT','取右N字'],['MID','取中段'],['LEN','字數'],['UPPER','轉大寫'],['LOWER','轉小寫'],['TRIM','去空白'],['FIND','找字位置'],['SUBSTITUTE','取代文字'],['VLOOKUP','垂直查詢'],['HLOOKUP','水平查詢'],['INDEX','取儲存格'],['MATCH','找位置'],['TODAY','今天日期'],['NOW','現在時間'],['SUMPRODUCT','乘積和']];
(function(){
  const fs=$('#fnsel');
  if(fs){fs.innerHTML='<option value="">Σ 函式…</option>'+FNDESC.map(([n,d])=>'<option value="'+n+'" title="'+d+'">'+n+'（'+d+'）</option>').join('');}
  const tb=$('#tb');
  const fb=document.createElement('button');fb.dataset.a='fnlist';fb.textContent='函式說明';tb.appendChild(fb);
  const p=document.createElement('div');p.id='fnpanel';document.body.appendChild(p);
  p.innerHTML='<b>函式說明（點一下插入）</b>'+FNDESC.map(([n,d])=>'<div class="fi" data-f="'+n+'"><span class="fn">'+n+'</span><span class="fd">'+d+'</span></div>').join('');
  p.addEventListener('click',e=>{
    const f=e.target.closest('.fi');if(!f)return;
    const b=bounds();const ref=range?(addr(b.c1,b.r1)+':'+addr(b.c2,b.r2)):addr(sel.c,sel.r);
    const t=range?{c:b.c1,r:b.r2+1}:sel;
    wb.set(cur,addr(t.c,t.r),'='+f.dataset.f+'('+ref+')');sel=t;range=null;p.classList.remove('on');render();
  });
  tb.addEventListener('click',e=>{const b=e.target.closest('[data-a="fnlist"]');if(b)p.classList.toggle('on');});
  document.addEventListener('click',e=>{if(!e.target.closest('#fnpanel')&&!e.target.closest('[data-a="fnlist"]'))p.classList.remove('on');},true);
})();
(function(){
  const tb=$('#tb');const items={};
  [...tb.children].forEach(el=>{const k=(el.dataset&&el.dataset.a)||el.id;if(k)items[k]=el;});
  tb.innerHTML='';
  const G=[['編輯',['undo','redo','find']],
   ['儲存格',['insrow','delrow','inscol','delcol','merge','colw']],
   ['格式',['bold','italic','al-left','al-center','al-right','fzsel','numfmt','dec+','dec-','cur','tc','bc','dark']],
   ['資料',['sum','fnsel','fnlist','sort','filter','val','fill']],
   ['插入',['img','chart']],
   ['檢視',['freeze','cf','read']],
   ['檔案',['imp','xlsx','csv','save','open','print','name','prot']]];
  G.forEach(([cap,keys])=>{
    const g=document.createElement('div');g.className='grp';
    const row=document.createElement('div');row.className='grow';
    keys.forEach(k=>{if(items[k])row.appendChild(items[k]);});
    const c=document.createElement('div');c.className='gcap';c.textContent=cap;
    g.appendChild(row);g.appendChild(c);tb.appendChild(g);
  });
})();
render();
(function(){
  const brand=document.createElement('div');brand.id='brand';
  brand.innerHTML='<span class="bl">▦ InkCalc</span><span id="ver"></span>';
  document.body.insertBefore(brand,document.body.firstChild);
  if(iv)iv('app_version',{}).then(v=>{const e=$('#ver');if(e)e.textContent=v;});
  const ff=document.createElement('select');ff.id='ffsel';
  ff.innerHTML='<option value="">字型</option>'+[['Noto Sans TC','Noto Sans TC'],['Microsoft JhengHei','微軟正黑體'],['DFKai-SB','標楷體'],['PMingLiU','新細明體'],['serif','襯線'],['monospace','等寬']].map(([v,l])=>'<option value="'+v+'">'+l+'</option>').join('');
  const grp=[...$('#tb').querySelectorAll('.grp')].find(g=>g.querySelector('.gcap').textContent==='格式');
  if(grp)grp.querySelector('.grow').insertBefore(ff,grp.querySelector('.grow').firstChild);
  ff.onchange=()=>{const b=bounds();for(let r=b.r1;r<=b.r2;r++)for(let c=b.c1;c<=b.c2;c++){const k=key(c,r);formats[k]=formats[k]||{};formats[k].ff=ff.value;}render();};
  const _rF=render;
  render=function(){_rF();$('#grid').querySelectorAll('td').forEach(td=>{const f=formats[key(+td.dataset.c,+td.dataset.r)];if(f&&f.ff)td.style.fontFamily=f.ff;});};
})();
render();
(function(){
  const b=$('#brand');
  if(b)b.innerHTML='<span class="logo"><svg width="16" height="16" viewBox="0 0 16 16"><rect x="1" y="1" width="14" height="14" rx="2" fill="none" stroke="#fff" stroke-width="1.6"/><path d="M1 6h14M1 11h14M6 1v14M11 1v14" stroke="#fff" stroke-width="1.2"/></svg></span><span class="bl">InkCalc</span><span class="tag">離線中文試算表</span><span id="ver"></span>';
  if(iv)iv('app_version',{}).then(v=>{const e=$('#ver');if(e)e.textContent='v'+v;});
  const sum=[...$('#tb').querySelectorAll('button')].find(x=>x.textContent.includes('加總'));
  if(sum)sum.classList.add('hot');
  if(!localStorage.getItem('inkcalc-seeded')){
    const rows=[['月份','營收','成本','利潤','成長率'],['一月',120000,70000,'',''],['二月',135000,76000,'',''],['三月',150000,82000,'',''],['四月',142000,80000,'',''],['五月',168000,90000,'',''],['六月',185000,97000,'','']];
    rows.forEach((r,ri)=>r.forEach((v,ci)=>{if(v!=='')_set(cur,addr(ci+1,ri+1),v);}));
    for(let r=2;r<=7;r++){_set(cur,addr(4,r),'=B'+r+'-C'+r);_set(cur,addr(5,r),r===2?'': '=(B'+r+'-B'+(r-1)+')/B'+(r-1));}
    _set(cur,'A8','總計');_set(cur,'B8','=SUM(B2:B7)');_set(cur,'C8','=SUM(C2:C7)');_set(cur,'D8','=SUM(D2:D7)');
    for(let c=1;c<=5;c++){const k=key(c,1);formats[k]={b:true,bc:'#d9f2e3',tc:'#0b3d24'};}
    for(let c=1;c<=5;c++){const k=key(c,8);formats[k]={b:true,bc:'#e9f7ef'};}
    rules.push({c1:4,r1:2,c2:4,r2:7,type:'gt',v:0,v2:0,color:'#c8f7dc'});
    formats[key(5,2)]={fmt:'0%',dp:1};for(let r=3;r<=7;r++)formats[key(5,r)]={fmt:'0%',dp:1};
    localStorage.setItem('inkcalc-seeded','1');pushHist();
  }
  const tb=$('#tb');const sp=document.createElement('button');sp.textContent='載入範例';sp.dataset.a='seed';tb.appendChild(sp);
  tb.addEventListener('click',e=>{if(e.target.closest('[data-a="seed"]')){localStorage.removeItem('inkcalc-seeded');location.reload();}});
})();
render();
let sessionRecent=[];
function resetWb(){wb.sheets=new Map();sheets=['工作表1'];cur='工作表1';
  for(const k in formats)delete formats[k];rules.length=0;merges.length=0;for(const k in images)delete images[k];}
const TPL=[
 ['空白活頁簿','乾淨一格',()=>{resetWb();}],
 ['月度營收','營收/成本/利潤',()=>{resetWb();const rows=[['月份','營收','成本','利潤'],['一月',120000,70000,''],['二月',135000,76000,''],['三月',150000,82000,'']];
   rows.forEach((r,ri)=>r.forEach((v,ci)=>{if(v!=='')_set(cur,addr(ci+1,ri+1),v);}));
   for(let r=2;r<=4;r++)_set(cur,addr(4,r),'=B'+r+'-C'+r);
   _set(cur,'A5','總計');_set(cur,'B5','=SUM(B2:B4)');_set(cur,'D5','=SUM(D2:D4)');
   for(let c=1;c<=4;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}],
 ['成績單','總分/平均',()=>{resetWb();const h=['姓名','國文','英文','數學','總分','平均'];h.forEach((v,i)=>_set(cur,addr(i+1,1),v));
   [['小明',80,90,85],['小華',70,88,92],['小美',95,80,88]].forEach((r,ri)=>{r.forEach((v,ci)=>_set(cur,addr(ci+1,ri+2),v));
     _set(cur,addr(5,ri+2),'=SUM(B'+(ri+2)+':D'+(ri+2)+')');_set(cur,addr(6,ri+2),'=AVERAGE(B'+(ri+2)+':D'+(ri+2)+')');});
   for(let c=1;c<=6;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}],
 ['記帳本','日期/項目/金額',()=>{resetWb();['日期','項目','金額','類別'].forEach((v,i)=>_set(cur,addr(i+1,1),v));
   [['12/1','午餐',120,'食'],['12/1','捷運',30,'行'],['12/2','書',350,'育']].forEach((r,ri)=>r.forEach((v,ci)=>_set(cur,addr(ci+1,ri+2),v)));
   _set(cur,'B5','總計');_set(cur,'C5','=SUM(C2:C4)');for(let c=1;c<=4;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}],
 ['庫存表','數量/單價/小計',()=>{resetWb();['品名','數量','單價','小計'].forEach((v,i)=>_set(cur,addr(i+1,1),v));
   [['筆',50,15],['本',30,40],['資料夾',20,60]].forEach((r,ri)=>{r.forEach((v,ci)=>_set(cur,addr(ci+1,ri+2),v));_set(cur,addr(4,ri+2),'=B'+(ri+2)+'*C'+(ri+2));});
   for(let c=1;c<=4;c++)formats[key(c,1)]={b:true,bc:'#d9f2e3'};}]
];
function buildHome(){
  const h=document.createElement('div');h.id='home';
  const hr=new Date().getHours();const greet=hr<12?'早安':hr<18?'午安':'晚安';
  h.innerHTML='<div class="side"><div class="logo"><span class="b">▦</span><div><b>InkCalc</b><div style="font-size:11px">阿羅試算表</div></div></div>'+
   '<div class="nav on" data-h="home">首頁</div><div class="nav" data-h="recent">最近檔案</div><div class="nav" data-h="fam">家族</div><div class="nav" data-h="help">說明／環境</div><span class="sp"></span>'+
   '<div class="bk" id="hbk">已自動備份</div></div>'+
   '<div class="main"><div style="display:flex;align-items:center"><div><div class="greet">'+greet+'，開始算點什麼吧</div><div class="meta">'+new Date().toLocaleString('zh-TW')+' · linux-x86_64</div></div><span style="flex:1"></span><button class="qa hot" id="enter" style="border:none;border-radius:8px;padding:9px 16px;color:#fff;background:#4b3fd6">進入編輯器</button></div>'+
   '<div class="qa"><button data-a="seed">載入範例</button><button data-a="imp">匯入 XLSX/CSV</button><button data-a="open">開啟舊檔</button><button data-a="fnlist">函式說明</button><button data-a="dark">深色</button></div>'+
   '<h3>頁面縮放</h3><div class="qa"><button data-z="1">100%</button><button data-z="1.25">125%</button><button data-z="1.5">150%</button><button data-z="2">200%</button></div>'+
   '<h3>範本 · 點了就開新活頁簿</h3><div class="tpl" id="tpl"></div><div id="hsub"></div></div>';
  document.body.appendChild(h);
  $('#tpl').innerHTML=TPL.map((t,i)=>'<div class="t" data-t="'+i+'"><div class="pv">'+t[0]+'</div><div class="nm">'+t[0]+'</div><div class="ds">'+t[1]+'</div></div>').join('');
  const hide=()=>{h.style.display='none';};
  $('#enter').onclick=hide;
  $('#tpl').addEventListener('click',e=>{const t=e.target.closest('.t');if(!t)return;
    TPL[+t.dataset.t][2]();sessionRecent.unshift(TPL[+t.dataset.t][0]);pushHist();render();hide();});
  h.querySelector('.side').addEventListener('click',e=>{
    const n=e.target.closest('.nav');if(!n)return;
    h.querySelectorAll('.nav').forEach(x=>x.classList.toggle('on',x===n));
    const sub=$('#hsub');const k=n.dataset.h;
    if(k==='home'){sub.innerHTML='';}
    if(k==='recent'){sub.innerHTML='<h3>最近</h3>'+(sessionRecent.length?sessionRecent.map(x=>'<div>'+x+'</div>').join(''):'<div style="color:var(--t2)">本次尚無紀錄</div>');}
    if(k==='fam'){sub.innerHTML='<h3>Ink 家族</h3><div class="fam">'+[['InkWord','inkword'],['InkCalc','inkcalc'],['InkSlide','inkslide'],['InkCut','inkcut']].map(([a,r])=>'<div class="card" data-fam="https://github.com/ericlolo87/'+r+'"><b>'+a+'</b></div>').join('')+'</div>';}
    if(k==='help'){sub.innerHTML='<h3>說明</h3><div style="color:var(--t2);font-size:13px">Enter下移/Tab右移/F2編輯/Ctrl+S儲存/Ctrl+Z復原。匯出XLSX可給Excel/Google。</div>';}
  });
  h.addEventListener('click',e=>{
    const c=e.target.closest('[data-fam]');if(c&&iv){iv('open_url',{url:c.dataset.fam});return;}
    const a=e.target.closest('[data-a]');if(a){const t=$('#tb').querySelector('[data-a="'+a.dataset.a+'"]');if(t)t.click();return;}
    const z=e.target.closest('[data-z]');if(z){const t=$('#tb').querySelector('[data-z="'+z.dataset.z+'"]');if(t)t.click();}
  });
  window.showHome=()=>{h.style.display='flex';};
  const tb=$('#titlebar');if(tb){const b=document.createElement('button');b.textContent='首頁';b.onclick=window.showHome;tb.insertBefore(b,tb.querySelector('[data-q]'));}
}
buildHome();
