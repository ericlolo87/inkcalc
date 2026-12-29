const $=s=>document.querySelector(s);
const iv=window.__TAURI__&&window.__TAURI__.core.invoke;
(function(){
  const tb=$('#tb');
  const groups=[...tb.querySelectorAll('.grp')];
  const byCap={};groups.forEach(g=>{byCap[(g.querySelector('.gcap')||{}).textContent]=g;});
  tb.innerHTML='';tb.classList.add('ribbon');
  const panels={};
  const mkPanel=n=>{const p=document.createElement('div');p.className='ribpanel';p.dataset.p=n;tb.appendChild(p);panels[n]=p;return p;};
  const home=mkPanel('首頁');
  const hg=document.createElement('div');hg.className='grp';
  hg.innerHTML='<div class="grow">'+
   '<button data-a="save">儲存</button><button data-a="open">開啟</button><button data-a="xlsx">匯出XLSX</button><button data-a="imp">匯入</button><button data-a="seed">載入範例</button><button data-a="fnlist">函式說明</button><button data-a="print">列印</button>'+
   '</div><div class="gcap">快速開始</div>';
  home.appendChild(hg);
  const map={'常用':['編輯','儲存格'],'格式':['格式'],'資料':['資料'],'插入':['插入'],'檢視':['檢視'],'檔案':['檔案']};
  Object.entries(map).forEach(([tab,caps])=>{const p=mkPanel(tab);caps.forEach(c=>{if(byCap[c])p.appendChild(byCap[c]);});});
  const vz=document.createElement('div');vz.className='grp';
  vz.innerHTML='<div class="grow"><button data-z="1">100%</button><button data-z="1.25">125%</button><button data-z="1.5">150%</button><button data-z="1.75">175%</button><button data-z="2">200%</button><button data-z="out">−</button><button data-z="in">＋</button></div><div class="gcap">縮放</div>';
  panels['檢視'].appendChild(vz);
  const strip=document.createElement('div');strip.id='tabstrip';
  strip.innerHTML=Object.keys(panels).map((n,i)=>'<button class="tab'+(n==='常用'?' on':'')+'" data-t="'+n+'">'+n+'</button>').join('')+
   '<span class="tsp"></span><button class="kbd" id="kbd">＃ 快捷鍵</button>';
  tb.parentNode.insertBefore(strip,tb);
  Object.values(panels).forEach(p=>p.classList.toggle('on',p.dataset.p==='常用'));
  strip.addEventListener('click',e=>{
    const t=e.target.closest('.tab');if(!t)return;
    strip.querySelectorAll('.tab').forEach(x=>x.classList.toggle('on',x===t));
    Object.values(panels).forEach(p=>p.classList.toggle('on',p.dataset.p===t.dataset.t));
  });
  const bar=document.createElement('div');bar.id='titlebar';
  bar.innerHTML='<span class="tlogo"><svg width="16" height="16" viewBox="0 0 16 16"><rect x="1" y="1" width="14" height="14" rx="2" fill="none" stroke="#fff" stroke-width="1.6"/><path d="M1 6h14M1 11h14M6 1v14M11 1v14" stroke="#fff" stroke-width="1.2"/></svg></span>'+
   '<span class="tname">InkCalc</span><span class="tver" id="tver"></span><span class="tdoc">活頁簿1</span><span class="tsp"></span>'+
   '<button data-q="save">儲存</button><button data-q="open">開啟</button><button data-q="xlsx">匯出</button><button data-q="dark">深色</button><button class="t hot" data-q="seed">範例</button>';
  document.body.insertBefore(bar,document.body.firstChild);
  bar.addEventListener('click',e=>{const b=e.target.closest('[data-q]');if(!b)return;
    const t=tb.querySelector('[data-a="'+b.dataset.q+'"]');if(t)t.click();});
  if(iv){iv('app_version',{}).then(v=>{const e=$('#tver');if(e)e.textContent='v'+v;});}
  const sb=document.createElement('div');sb.id='statusbar';
  sb.innerHTML='<span class="sitem" id="sref"></span><span class="sitem" id="szoom">100%</span><span class="sp"></span>';
  const sbEl=$('#sb');sbEl.parentNode.insertBefore(sb,sbEl);
  ['#stat','#as'].forEach(s=>{const e=$(s);if(e)sb.appendChild(e);});
  const plat=document.createElement('span');plat.className='sitem';plat.textContent='原生 · linux-x86_64';sb.appendChild(plat);
  let zoom=1;
  const setZoom=z=>{zoom=Math.min(2,Math.max(0.5,z));$('#gridwrap').style.zoom=zoom;$('#szoom').textContent=Math.round(zoom*100)+'%';};
  tb.addEventListener('click',e=>{const b=e.target.closest('[data-z]');if(!b)return;
    const v=b.dataset.z;
    if(v==='in')setZoom(zoom+0.25);else if(v==='out')setZoom(zoom-0.25);else setZoom(parseFloat(v));});
  const _ub=updateBar;
  updateBar=function(){_ub();const r=$('#sref');if(r)r.textContent=$('#refbox').textContent;};
  const km=document.createElement('div');km.id='kbdmodal';document.body.appendChild(km);
  km.innerHTML='<b>快捷鍵</b>'+[['Enter','下移'],['Shift+Enter','上移'],['Tab','右移'],['Shift+Tab','左移'],['方向鍵','導覽'],['Shift+方向','扩選'],['F2 / 雙擊','編輯'],['Esc','取消'],['Ctrl+B','粗體'],['Ctrl+I','斜體'],['Ctrl+S','儲存'],['Ctrl+F','搜尋'],['Ctrl+Z','復原'],['Ctrl+Y','重做'],['Ctrl+C/V','複製/貼上']].map(([k,d])=>'<div class="kr"><span>'+d+'</span><kbd>'+k+'</kbd></div>').join('');
  $('#kbd').addEventListener('click',()=>km.classList.toggle('on'));
  document.addEventListener('click',e=>{if(!e.target.closest('#kbdmodal')&&!e.target.closest('#kbd'))km.classList.remove('on');},true);
})();
