/**
 * xlsx-mini.js — Minimal XLSX writer (offline replacement for SheetJS)
 * Generates real .xlsx files using pure JavaScript (no dependencies).
 * Supports: aoa_to_sheet, book_new, book_append_sheet, writeFile
 */
(function(global){
'use strict';

// ── ZIP / DEFLATE helpers (store-only, no compression) ──────────────────────
function uint8(str){
  const a=new Uint8Array(str.length);
  for(let i=0;i<str.length;i++) a[i]=str.charCodeAt(i)&0xff;
  return a;
}
function crc32(buf){
  let c=0xffffffff;
  for(let i=0;i<buf.length;i++){
    c^=buf[i];
    for(let j=0;j<8;j++) c=(c>>>1)^(c&1?0xedb88320:0);
  }
  return (c^0xffffffff)>>>0;
}
function le16(v){return [v&0xff,(v>>8)&0xff];}
function le32(v){return [v&0xff,(v>>8)&0xff,(v>>16)&0xff,(v>>24)&0xff];}

function zipFile(name, data){
  // data = Uint8Array
  const nameB=uint8(name);
  const crc=crc32(data);
  const sz=data.length;
  // Local file header
  const lh=[0x50,0x4b,0x03,0x04,
    0x14,0x00,0x00,0x00,0x00,0x00, // version, flag, method(store)
    0x00,0x00,0x00,0x00,           // mod time/date
    ...le32(crc),...le32(sz),...le32(sz),
    ...le16(nameB.length),...le16(0),...nameB];
  return {localHeader:new Uint8Array(lh), data, crc, sz, name, nameB};
}

function buildZip(files){
  const parts=[];
  const cdEntries=[];
  let offset=0;
  for(const f of files){
    const lh=f.localHeader;
    parts.push(lh);
    parts.push(f.data);
    // Central dir entry
    const cd=[0x50,0x4b,0x01,0x02,
      0x14,0x00,0x14,0x00,0x00,0x00,0x00,0x00,
      0x00,0x00,0x00,0x00,
      ...le32(f.crc),...le32(f.sz),...le32(f.sz),
      ...le16(f.nameB.length),...le16(0),...le16(0),
      ...le16(0),...le16(0),...le32(0),...le32(offset),...f.nameB];
    cdEntries.push(new Uint8Array(cd));
    offset+=lh.length+f.data.length;
  }
  const cdStart=offset;
  let cdSize=0;
  for(const e of cdEntries) cdSize+=e.length;
  const eocd=[0x50,0x4b,0x05,0x06,
    0x00,0x00,0x00,0x00,
    ...le16(files.length),...le16(files.length),
    ...le32(cdSize),...le32(cdStart),
    0x00,0x00];
  const total=parts.reduce((s,p)=>s+p.length,0)+cdSize+eocd.length;
  const out=new Uint8Array(total);
  let pos=0;
  for(const p of parts){out.set(p,pos);pos+=p.length;}
  for(const e of cdEntries){out.set(e,pos);pos+=e.length;}
  out.set(new Uint8Array(eocd),pos);
  return out;
}

// ── XLSX XML builders ────────────────────────────────────────────────────────
function esc(s){
  return String(s)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;');
}

function colName(n){ // 0-based → A, B, ...Z, AA...
  let s='';
  n++;
  while(n>0){n--;s=String.fromCharCode(65+(n%26))+s;n=Math.floor(n/26);}
  return s;
}

function sheetXML(aoa, sharedStrings, ssMap){
  let maxCol=0;
  const rows=aoa.map((row,ri)=>{
    if(row.length>maxCol) maxCol=row.length;
    const cells=row.map((val,ci)=>{
      const addr=colName(ci)+(ri+1);
      if(val===null||val===undefined||val==='') return `<c r="${addr}"/>`;
      const n=Number(val);
      if(!isNaN(n)&&val!=='') return `<c r="${addr}" t="n"><v>${n}</v></c>`;
      // string → shared strings
      const sv=String(val);
      if(!(sv in ssMap)){ssMap[sv]=sharedStrings.length;sharedStrings.push(sv);}
      return `<c r="${addr}" t="s"><v>${ssMap[sv]}</v></c>`;
    }).join('');
    return `<row r="${ri+1}">${cells}</row>`;
  }).join('');
  const dim=`A1:${colName(maxCol-1)}${aoa.length}`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<dimension ref="${dim}"/>
<sheetData>${rows}</sheetData>
</worksheet>`;
}

function sharedStringsXML(strings){
  const items=strings.map(s=>`<si><t>${esc(s)}</t></si>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">${items}</sst>`;
}

function workbookXML(sheetNames){
  const sheets=sheetNames.map((n,i)=>`<sheet name="${esc(n)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>${sheets}</sheets></workbook>`;
}

function wbRelsXML(sheetNames){
  const rels=sheetNames.map((n,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('');
  const ss=`<Relationship Id="rId${sheetNames.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}${ss}</Relationships>`;
}

const contentTypesXML=(count)=>{
  let sheets='';
  for(let i=1;i<=count;i++) sheets+=`<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
${sheets}
<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`;
};

const relsXML=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

// ── Public API ───────────────────────────────────────────────────────────────
const XLSX={
  utils:{
    book_new:()=>({SheetNames:[],Sheets:{}}),
    book_append_sheet:(wb,ws,name)=>{wb.SheetNames.push(name);wb.Sheets[name]=ws;},
    aoa_to_sheet:(aoa)=>({__aoa:aoa})
  },
  writeFile:(wb,filename)=>{
    const ss=[]; const ssMap={};
    const sheetXMLs=wb.SheetNames.map(n=>sheetXML(wb.Sheets[n].__aoa||[],ss,ssMap));
    const enc=s=>uint8(s);
    const files=[
      zipFile('[Content_Types].xml', enc(contentTypesXML(wb.SheetNames.length))),
      zipFile('_rels/.rels',          enc(relsXML)),
      zipFile('xl/workbook.xml',      enc(workbookXML(wb.SheetNames))),
      zipFile('xl/_rels/workbook.xml.rels', enc(wbRelsXML(wb.SheetNames))),
      zipFile('xl/sharedStrings.xml', enc(sharedStringsXML(ss))),
      ...sheetXMLs.map((x,i)=>zipFile(`xl/worksheets/sheet${i+1}.xml`,enc(x)))
    ];
    const blob=new Blob([buildZip(files)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
    const a=document.createElement('a');
    a.href=URL.createObjectURL(blob);
    a.download=filename;
    a.click();
    setTimeout(()=>URL.revokeObjectURL(a.href),3000);
  }
};

global.XLSX=XLSX;
})(window);
