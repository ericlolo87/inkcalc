const CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c;}return t;})();
const crc32=u=>{let c=0xFFFFFFFF;for(let i=0;i<u.length;i++)c=CRC[(c^u[i])&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0;};
const te=s=>new TextEncoder().encode(s);
const cat=a=>{const n=a.reduce((x,p)=>x+p.length,0);const o=new Uint8Array(n);let i=0;for(const p of a){o.set(p,i);i+=p.length;}return o;};
function zip(files){
  const parts=[],central=[];let offset=0;
  for(const f of files){
    const name=te(f.name),data=f.data,crc=crc32(data);
    const lh=new DataView(new ArrayBuffer(30));
    lh.setUint32(0,0x04034b50,true);lh.setUint16(4,20,true);lh.setUint32(14,crc,true);
    lh.setUint32(18,data.length,true);lh.setUint32(22,data.length,true);lh.setUint16(26,name.length,true);
    parts.push(new Uint8Array(lh.buffer),name,data);
    const ch=new DataView(new ArrayBuffer(46));
    ch.setUint32(0,0x02014b50,true);ch.setUint16(4,20,true);ch.setUint16(6,20,true);
    ch.setUint32(16,crc,true);ch.setUint32(20,data.length,true);ch.setUint32(24,data.length,true);
    ch.setUint16(28,name.length,true);ch.setUint32(42,offset,true);
    central.push(new Uint8Array(ch.buffer),name);
    offset+=30+name.length+data.length;
  }
  const cs=central.reduce((a,p)=>a+p.length,0);
  const eo=new DataView(new ArrayBuffer(22));
  eo.setUint32(0,0x06054b50,true);eo.setUint16(8,files.length,true);eo.setUint16(10,files.length,true);
  eo.setUint32(12,cs,true);eo.setUint32(16,offset,true);
  return cat([...parts,...central,new Uint8Array(eo.buffer)]);
}
const xe=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
export function toXlsx(wb,sheets){
  const files=[];let maxR=1,maxC=1;
  const sheetXml=sheets.map((sn,idx)=>{
    const m=wb.sheets.get(sn);let rows='';
    if(m){m.forEach((v,k)=>{const mm=/^([A-Z]+)(\d+)$/.exec(k);if(mm){maxR=Math.max(maxR,+mm[2]);maxC=Math.max(maxC,mm[1].length);}});}
    for(let r=1;r<=maxR;r++){let cells='';
      for(let c=1;c<=maxC;c++){const v=wb.value(sn,addr(c,r));if(v===null||v===undefined||v==='')continue;
        const ref=addr(c,r);
        if(typeof v==='number')cells+='<c r="'+ref+'"><v>'+v+'</v></c>';
        else cells+='<c r="'+ref+'" t="inlineStr"><is><t>'+xe(v)+'</t></is></c>';}
      if(cells)rows+='<row r="'+r+'">'+cells+'</row>';}
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+rows+'</sheetData></worksheet>';
  });
  files.push({name:'[Content_Types].xml',data:te('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+sheets.map((s,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('')+'</Types>')});
  files.push({name:'_rels/.rels',data:te('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')});
  files.push({name:'xl/workbook.xml',data:te('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+sheets.map((s,i)=>'<sheet name="'+xe(s)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets></workbook>')});
  files.push({name:'xl/_rels/workbook.xml.rels',data:te('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+sheets.map((s,i)=>'<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')+'</Relationships>')});
  sheetXml.forEach((x,i)=>files.push({name:'xl/worksheets/sheet'+(i+1)+'.xml',data:te(x)}));
  return zip(files);
}
import {addr} from './engine.mjs';
