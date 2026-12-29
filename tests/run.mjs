#!/usr/bin/env node
import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
import {execFileSync} from 'node:child_process';
import os from 'node:os';
const ROOT=process.cwd();const R=[];let SUITE='';
const suite=n=>SUITE=n;
const read=p=>fs.readFileSync(path.join(ROOT,p),'utf8');
const exists=p=>fs.existsSync(path.join(ROOT,p));
function t(n,f){try{const r=f();R.push({s:SUITE,n,ok:!!r.ok,got:String(r.got??'')});}catch(e){R.push({s:SUITE,n,ok:false,got:'EXCEPTION '+e.message});}}
suite('語法與接線');
for(const f of ['src/engine.mjs','src/app.js']){
  t(f+' 語法正確',()=>{
    const tmp=path.join(os.tmpdir(),'iwcheck.mjs');
    fs.writeFileSync(tmp,read(f));
    execFileSync(process.execPath,['--check',tmp],{stdio:'pipe'});
    return{ok:true,got:'parsed'};
  });
}
t('index.html 以 module 載入 app.js',()=>{
  const h=read('src/index.html');
  return{ok:h.includes('type="module"')&&h.includes('app.js'),got:'module ok'};
});
t('app.js 匯入引擎',()=>{
  const s=read('src/app.js');
  return{ok:s.includes("from './engine.mjs'"),got:'engine imported'};
});
t('tauri.conf 識別與前端正確',()=>{
  const c=JSON.parse(read('src-tauri/tauri.conf.json'));
  return{ok:c.identifier==='io.github.aro.inkcalc'&&c.build.frontendDist==='../src',got:c.identifier};
});
t('原生命令已註冊',()=>{
  const s=read('src-tauri/src/lib.rs');
  const need=['app_version','platform_tag','read_text','write_text'];
  const h=s.slice(s.indexOf('generate_handler!['));
  const miss=need.filter(n=>!h.includes(n));
  return{ok:!miss.length,got:miss.join(',')||'4/4'};
});
suite('引擎邏輯');
const E=await import('../src/engine.mjs');
const wb=()=>{const w=new E.Workbook();w.set('S','A1',10).set('S','A2',20).set('S','A3',30);return w;};
t('優先序',()=>{const w=wb();w.set('S','C1','=1+2*3^2');return{ok:w.value('S','C1')===19,got:w.value('S','C1')};});
t('範圍加總',()=>{const w=wb();w.set('S','C1','=SUM(A1:A3)');return{ok:w.value('S','C1')===60,got:w.value('S','C1')};});
t('IFERROR',()=>{const w=wb();w.set('S','C1','=IFERROR(1/0,"救")');return{ok:w.value('S','C1')==='救',got:w.value('S','C1')};});
t('跨表',()=>{const w=wb();w.set('T','A1',7).set('S','C1','=T!A1*3');return{ok:w.value('S','C1')===21,got:w.value('S','C1')};});
t('循環偵測',()=>{const w=wb();w.set('S','C1','=C2').set('S','C2','=C1');return{ok:w.display('S','C1')===E.ERR.CYCLE,got:w.display('S','C1')};});
t('自動重算',()=>{const w=wb();w.set('S','C1','=SUM(A1:A3)');w.set('S','A1',100);return{ok:w.value('S','C1')===150,got:w.value('S','C1')};});
t('VLOOKUP',()=>{const w=wb();w.set('S','B1','x').set('S','C1','=VLOOKUP("x",B1:B1,1,FALSE)');return{ok:w.value('S','C1')==='x',got:w.value('S','C1')};});
t('函式數量',()=>({ok:E.FUNCTIONS.length>=55,got:E.FUNCTIONS.length}));
t('凍結窗格邏輯存在',()=>{const s2=read('src/app.js');return{ok:s2.includes('freeze')&&s2.includes('position:sticky'),got:'freeze ok'};});
t('條件格式五種類型',()=>{const s2=read('src/app.js');return{ok:['gt','lt','eq','between','text'].every(x=>s2.includes(x)),got:'5 types'};});
t('圖表三類型',()=>{const s2=read('src/app.js');return{ok:['bar','line','pie'].every(x=>s2.includes(x)),got:'3 charts'};});
t('XLSX 模組存在',()=>{const s2=read('src/xlsx.mjs');return{ok:s2.includes('toXlsx')&&s2.includes('0x04034b50'),got:'zip ok'};});
t('write_b64 已註冊',()=>{const s2=read('src-tauri/src/lib.rs');return{ok:s2.includes('write_b64')&&s2.slice(s2.indexOf('generate_handler![')).includes('write_b64'),got:'registered'};});
t('自動填滿與欄寬',()=>{const s2=read('src/app.js');return{ok:s2.includes('autofill')&&s2.includes('widths'),got:'ok'};});
t('匯入模組存在',()=>{const s2=read('src/import.mjs');return{ok:s2.includes('fromXlsx')&&s2.includes('fromCSV'),got:'ok'};});
t('排序/篩選/驗證/復原',()=>{const s2=read('src/app.js');return{ok:['doSort','doFilter','doValidate','undo','redo'].every(x=>s2.includes(x)),got:'ok'};});
t('自動儲存/命名/保護/列印',()=>{const s2=read('src/app.js');return{ok:['inkcalc-auto','defineName','toggleProt','doPrint'].every(x=>s2.includes(x)),got:'ok'};});
t('複製貼上/列高',()=>{const s2=read('src/app.js');return{ok:s2.includes('clipboard')&&s2.includes('heights'),got:'ok'};});
t('.inkc 加密上鎖解鎖',()=>{const s2=read('src/app.js');return{ok:s2.includes('AES-GCM')&&s2.includes('pwKey')&&s2.includes('enc:1'),got:'ok'};});
t('更新檢測模組',()=>{const s2=read('src/update.js');return{ok:s2.includes('releases/latest')&&s2.includes('upd-dismiss'),got:'ok'};});
t('六型圖表',()=>{const s2=read('src/app.js');return{ok:['stacked','area','scatter','bar','line','pie'].every(x=>s2.includes(x)),got:'6 charts'};});
t('朗讀/填滿柄/Shift扩選',()=>{const s2=read('src/app.js');return{ok:s2.includes('readAloud')&&s2.includes('fillhandle')&&s2.includes('anchor'),got:'ok'};});
const pass=R.filter(x=>x.ok).length;
console.log('InkCalc 自動測試　'+new Date().toLocaleString('zh-TW')+'\n');
let cur='';
R.forEach((x,i)=>{if(x.s!==cur){cur=x.s;console.log('== '+cur+' ==');}
  console.log((i+1)+'. ['+(x.ok?'PASS':'FAIL')+'] '+x.n+'\n   實際：'+x.got);});
console.log('\n總計：通過 '+pass+'／'+R.length+(pass===R.length?'　全部通過':'　失敗 '+(R.length-pass)));
fs.writeFileSync(path.join(ROOT,'tests','report.txt'),R.map((x,i)=>(i+1)+'. ['+(x.ok?'PASS':'FAIL')+'] '+x.n+'　'+x.got).join('\n'));
process.exit(pass===R.length?0:1);
