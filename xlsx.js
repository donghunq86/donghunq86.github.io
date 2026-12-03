/* 외부 라이브러리 없는 최소 XLSX 생성기 (무압축 ZIP) */
const XLSX=(()=>{
const T=new Uint32Array(256).map((_,n)=>{let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;return c>>>0});
const crc=b=>{let c=-1;for(const x of b)c=T[(c^x)&255]^(c>>>8);return(c^-1)>>>0};
const enc=s=>new TextEncoder().encode(s);
const col=i=>{let s='';for(i++;i>0;i=Math.floor((i-1)/26))s=String.fromCharCode(65+(i-1)%26)+s;return s};
const esc=s=>String(s).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
function zip(files){const P=[],C=[];let off=0;
for(const[n,d]of files){const nb=enc(n),c=crc(d);
const h=new DataView(new ArrayBuffer(30));h.setUint32(0,0x04034b50,true);h.setUint16(4,20,true);h.setUint16(6,0x800,true);h.setUint32(14,c,true);h.setUint32(18,d.length,true);h.setUint32(22,d.length,true);h.setUint16(26,nb.length,true);
P.push(new Uint8Array(h.buffer),nb,d);
const e=new DataView(new ArrayBuffer(46));e.setUint32(0,0x02014b50,true);e.setUint16(4,20,true);e.setUint16(6,20,true);e.setUint16(8,0x800,true);e.setUint32(16,c,true);e.setUint32(20,d.length,true);e.setUint32(24,d.length,true);e.setUint16(28,nb.length,true);e.setUint32(42,off,true);
C.push(new Uint8Array(e.buffer),nb);off+=30+nb.length+d.length}
const cs=C.reduce((a,b)=>a+b.length,0),z=new DataView(new ArrayBuffer(22));
z.setUint32(0,0x06054b50,true);z.setUint16(8,files.length,true);z.setUint16(10,files.length,true);z.setUint32(12,cs,true);z.setUint32(16,off,true);
return new Blob([...P,...C,new Uint8Array(z.buffer)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
const X='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',RN='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
function sheetXml(rows,wide){const sd=rows.map((r,i)=>`<row r="${i+1}">`+r.map((v,j)=>{const a=col(j)+(i+1);
return typeof v==='number'?`<c r="${a}"><v>${v}</v></c>`:`<c r="${a}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`}).join('')+'</row>').join('');
return X+`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="1" max="1" width="18" customWidth="1"/>${wide?'<col min="2" max="6" width="24" customWidth="1"/>':''}</cols><sheetData>${sd}</sheetData></worksheet>`}
function buildMulti(S){const n=S.length,ix=Array.from({length:n},(_,i)=>i+1);
return zip([
['[Content_Types].xml',enc(X+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+ix.map(i=>`<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')+'</Types>')],
['_rels/.rels',enc(X+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')],
['xl/workbook.xml',enc(X+`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${RN}"><sheets>`+S.map((s,k)=>`<sheet name="${esc(s.name)}" sheetId="${k+1}" r:id="rId${k+1}"/>`).join('')+'</sheets></workbook>')],
['xl/_rels/workbook.xml.rels',enc(X+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+ix.map(i=>`<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i}.xml"/>`).join('')+'</Relationships>')],
...S.map((s,k)=>[`xl/worksheets/sheet${k+1}.xml`,enc(sheetXml(s.rows,k>0))])])}
const build=(rows,name)=>buildMulti([{name,rows}]);
return{build,buildMulti}})();
if(typeof module!=='undefined')module.exports=XLSX;
