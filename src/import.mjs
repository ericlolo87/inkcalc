import {addr,colNum} from './engine.mjs';
const te=s=>new TextEncoder().encode(s);
async function unzip(buf){
  const u=new Uint8Array(buf),out={};let i=0;
  while(i<u.length-4){
    if(u[i]===0x50&&u[i+1]===0x4b&&u[i+2]===3&&u[i+3]===4){
      const method=u[i+8]|u[i+9]<<8;
      const csize=u[i+18]|u[i+19]<<8|u[i+20]<<16|u[i+21]<<24;
      const nlen=u[i+26]|u[i+27]<<8,elen=u[i+28]|u[i+29]<<8;
      const name=new TextDecoder().decode(u.subarray(i+30,i+30+nlen));
      const data=u.subarray(i+30+nlen+elen,i+30+nlen+elen+csize);
      if(method===8){const ds=new DecompressionStream('deflate-raw');
        out[name]=await new Response(new Blob([data]).stream().pipeThrough(ds)).text();}
      else out[name]=new TextDecoder().decode(data);
      i+=30+nlen+elen+csize;
    }else i++;
  }
  return out;
}
export function fromCSV(text){
  const rows=[];let row=[],cur='',inQ=false;
  for(let i=0;i<text.length;i++){const ch=text[i];
    if(inQ){if(ch==='"'){if(text[i+1]==='"'){cur+='"';i++;}else inQ=false;}else cur+=ch;}
    else if(ch==='"')inQ=true;
    else if(ch===','){row.push(cur);cur='';}
    else if(ch==='\n'){row.push(cur);rows.push(row);row=[];cur='';}
    else if(ch!=='\r')cur+=ch;}
  if(cur||row.length){row.push(cur);rows.push(row);}
  const cells=[];rows.forEach((r,ri)=>r.forEach((v,ci)=>{if(v!=='')cells.push([addr(ci+1,ri+1),isNaN(Number(v))?v:Number(v)]);}));
  return {sheets:['匯入CSV'],data:{'匯入CSV':cells}};
}
export async function fromXlsx(buf){
  const z=await unzip(buf);
  const ss=(z['xl/sharedStrings.xml']||'').match(/<si>[\s\S]*?<\/si>/g)||[];
  const shared=ss.map(s=>s.replace(/<[^>]+>/g,''));
  const wbxml=z['xl/workbook.xml']||'';
  const names=[...wbxml.matchAll(/<sheet [^>]*name="([^"]+)"/g)].map(m=>m[1]);
  const data={};
  names.forEach((n,idx)=>{
    const xml=z['xl/worksheets/sheet'+(idx+1)+'.xml']||'';
    const cells=[];
    for(const m of xml.matchAll(/<c r="([A-Z]+[0-9]+)"([^>]*)>([\s\S]*?)<\/c>/g)){
      const ref=m[1],attr=m[2],body=m[3];
      let v;
      if(/t="s"/.test(attr)){const i=parseInt((body.match(/<v>(\d+)<\/v>/)||[])[1]);v=shared[i]||'';}
      else if(/t="inlineStr"/.test(attr)){v=(body.match(/<t[^>]*>([\s\S]*?)<\/t>/)||[])[1]||'';}
      else{const raw=(body.match(/<v>([\s\S]*?)<\/v>/)||[])[1];v=raw==null?'':(isNaN(Number(raw))?raw:Number(raw));}
      if(v!=='')cells.push([ref,v]);
    }
    data[n]=cells;
  });
  return {sheets:names,data};
}
