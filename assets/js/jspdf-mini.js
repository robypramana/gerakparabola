/**
 * jspdf-mini.js — Minimal jsPDF + autoTable replacement (offline)
 * Generates real PDF files using pure JavaScript.
 * API-compatible with jsPDF 2.x + autoTable 3.x for the LKPD use case.
 */
(function(global){
'use strict';

// ── PDF low-level primitives ─────────────────────────────────────────────────
function PDFDoc(){
  this._objs=[];    // array of {id, lines[]}
  this._pages=[];   // array of obj ids
  this._pageW=595.28; this._pageH=841.89; // A4 in points
  this._fontId=1;
  this._nextId=1;
  this._streams={}; // objId → raw stream content
  this.lastAutoTable={finalY:0};
  this._curPage=null;
  this._curPageStream='';
  // Standard fonts
  this._fonts={helvetica:'F1'};
  this._curFont='F1'; this._curFontSize=12; this._curStyle='normal';
  this._textColor='0 0 0';
  this._addStdResources();
  this._newPage();
}

PDFDoc.prototype._newObj=function(){
  const id=this._nextId++;
  this._objs.push({id,lines:[]});
  return id;
};

PDFDoc.prototype._addStdResources=function(){
  // Font obj
  this._fontObjId=this._newObj();
  const fobj=this._objs[this._objs.length-1];
  fobj.lines.push('<<','  /Type /Font','  /Subtype /Type1','  /BaseFont /Helvetica',
    '  /Encoding /WinAnsiEncoding','>>');
  this._fontBoldObjId=this._newObj();
  const fbobj=this._objs[this._objs.length-1];
  fbobj.lines.push('<<','  /Type /Font','  /Subtype /Type1','  /BaseFont /Helvetica-Bold',
    '  /Encoding /WinAnsiEncoding','>>');
};

PDFDoc.prototype._newPage=function(){
  if(this._curPage!==null) this._flushPage();
  this._curPageStreamId=this._newObj(); // content stream placeholder
  this._curPage=this._newObj();
  this._pages.push(this._curPage);
  this._curPageStream='';
  this._curY=820; // start near top (PDF coords: 0=bottom)
};

PDFDoc.prototype._flushPage=function(){
  // write stream content into the stream obj
  const so=this._objs.find(o=>o.id===this._curPageStreamId);
  const s=this._curPageStream;
  const sb=unescape(encodeURIComponent(s)); // utf8 bytes estimate
  so.lines.push(`<<\n  /Length ${sb.length}\n>>`,'stream',s,'endstream');
  // write page obj
  const po=this._objs.find(o=>o.id===this._curPage);
  po.lines.push('<<','  /Type /Page','  /Parent 2 0 R',
    `  /MediaBox [0 0 ${this._pageW} ${this._pageH}]`,
    `  /Contents ${this._curPageStreamId} 0 R`,
    '  /Resources <<',
    '    /Font <<',
    `      /F1 ${this._fontObjId} 0 R`,
    `      /F2 ${this._fontBoldObjId} 0 R`,
    '    >>',
    '  >>','>>');
};

PDFDoc.prototype._op=function(s){ this._curPageStream+=s+'\n'; };

PDFDoc.prototype.setFontSize=function(sz){ this._curFontSize=sz; };
PDFDoc.prototype.setFont=function(family,style){
  this._curStyle=style||'normal';
  this._curFontName=(this._curStyle==='bold')?'F2':'F1';
};

PDFDoc.prototype._pt2y=function(y){ return this._pageH-y; };

// safe latin-1 encode
function safeStr(s){
  s=String(s);
  let out='';
  for(let i=0;i<s.length;i++){
    const c=s.charCodeAt(i);
    if(c<32||c>126) out+=' '; else out+=s[i];
  }
  return out;
}

PDFDoc.prototype.text=function(txt,x,y){
  const fn=this._curFontName||'F1';
  const sz=this._curFontSize||12;
  if(Array.isArray(txt)){
    txt.forEach((line,i)=>{
      const py=this._pt2y(y+i*sz*1.4);
      const safe=safeStr(line);
      this._op(`BT\n  /${fn} ${sz} Tf\n  ${x} ${py} Td\n  (${safe.replace(/\(/g,'\\(').replace(/\)/g,'\\)')}) Tj\nET`);
    });
  } else {
    const py=this._pt2y(y);
    const safe=safeStr(txt);
    this._op(`BT\n  /${fn} ${sz} Tf\n  ${x} ${py} Td\n  (${safe.replace(/\(/g,'\\(').replace(/\)/g,'\\)')}) Tj\nET`);
  }
};

PDFDoc.prototype.splitTextToSize=function(txt,maxW){
  // rough split: ~1.6 chars per pt at font size 10
  const charsPerLine=Math.floor(maxW/5.5);
  const words=(txt||'').split(' ');
  const lines=[]; let cur='';
  for(const w of words){
    if((cur+' '+w).length>charsPerLine&&cur){lines.push(cur);cur=w;}
    else cur=cur?cur+' '+w:w;
  }
  if(cur) lines.push(cur);
  return lines.length?lines:['-'];
};

PDFDoc.prototype.autoTable=function(opts){
  const startY=opts.startY||40;
  const head=opts.head||[];
  const body=opts.body||[];
  const ml=(opts.margin&&opts.margin.left)||14;
  const mr=(opts.margin&&opts.margin.right)||14;
  const usableW=this._pageW-ml-mr;
  const allRows=[...head,...body];
  const cols=allRows.reduce((m,r)=>Math.max(m,r.length),0)||1;
  const colW=usableW/cols;
  const rowH=7; const fontSize=opts.styles&&opts.styles.fontSize||9;
  const headFill=(opts.headStyles&&opts.headStyles.fillColor)||[59,130,246];
  let cy=startY;

  // draw table
  for(let ri=0;ri<allRows.length;ri++){
    const row=allRows[ri];
    const isHead=ri<head.length;
    const rowTop=cy; const rowBot=cy+rowH;
    const py=this._pt2y(rowBot);
    const ph=rowH;

    if(isHead){
      // filled header
      const r=headFill[0]/255,g=headFill[1]/255,b=headFill[2]/255;
      this._op(`${r.toFixed(3)} ${g.toFixed(3)} ${b.toFixed(3)} rg`);
      this._op(`${ml} ${py} ${usableW} ${ph} re f`);
      this._op('0 0 0 rg');
      this.setFont('helvetica','bold');
    } else {
      // alternating rows
      if(ri%2===0){this._op('0.95 0.98 0.95 rg');this._op(`${ml} ${py} ${usableW} ${ph} re f`);this._op('0 0 0 rg');}
      this.setFont('helvetica','normal');
    }

    // row border
    this._op(`0.7 0.7 0.7 RG 0.3 w`);
    this._op(`${ml} ${py} ${usableW} ${ph} re S`);

    // cell content + vertical lines
    for(let ci=0;ci<cols;ci++){
      const cx=ml+ci*colW;
      const val=row[ci]!==undefined?String(row[ci]):'';
      const safe=safeStr(val);
      const fn=isHead?'F2':'F1';
      const textY=this._pt2y(cy+rowH-2);
      this._op(`BT /${fn} ${fontSize} Tf ${cx+2} ${textY} Td (${safe.replace(/\(/g,'\\(').replace(/\)/g,'\\)')}) Tj ET`);
      if(ci>0){
        this._op(`0.7 0.7 0.7 RG 0.3 w ${cx} ${py} m ${cx} ${py+ph} l S`);
      }
    }
    cy+=rowH;
  }
  this.lastAutoTable={finalY:cy};
};

PDFDoc.prototype.save=function(filename){
  this._flushPage();
  // Build catalog, pages
  // obj 1 = catalog (we'll append), obj 2 = pages dict
  // We reserved spots: we'll insert them at the right place
  const catId=this._newObj();
  const pagesId=this._newObj();

  const pagesObj=this._objs.find(o=>o.id===pagesId);
  const kids=this._pages.map(id=>`${id} 0 R`).join(' ');
  pagesObj.lines.push('<<','  /Type /Pages',`  /Kids [${kids}]`,`  /Count ${this._pages.length}`,'>>');

  const catObj=this._objs.find(o=>o.id===catId);
  catObj.lines.push('<<','  /Type /Catalog',`  /Pages ${pagesId} 0 R`,'>>');

  // update page /Parent to pagesId
  // page objs already ref obj 2, fix them
  for(const pid of this._pages){
    const po=this._objs.find(o=>o.id===pid);
    for(let i=0;i<po.lines.length;i++){
      po.lines[i]=po.lines[i].replace('/Parent 2 0 R',`/Parent ${pagesId} 0 R`);
    }
  }

  // serialise
  let pdf=`%PDF-1.4\n`;
  const offsets={};
  for(const obj of this._objs){
    offsets[obj.id]=pdf.length;
    pdf+=`${obj.id} 0 obj\n`;
    pdf+=obj.lines.join('\n')+'\n';
    pdf+=`endobj\n`;
  }
  // xref
  const xrefPos=pdf.length;
  const ids=Object.keys(offsets).map(Number).sort((a,b)=>a-b);
  const maxId=ids[ids.length-1];
  pdf+=`xref\n0 ${maxId+1}\n`;
  pdf+=`0000000000 65535 f \n`;
  for(let i=1;i<=maxId;i++){
    const off=offsets[i]||0;
    pdf+=`${String(off).padStart(10,'0')} 00000 n \n`;
  }
  pdf+=`trailer\n<<\n  /Size ${maxId+1}\n  /Root ${catId} 0 R\n>>\n`;
  pdf+=`startxref\n${xrefPos}\n%%EOF\n`;

  const bytes=new Uint8Array(pdf.length);
  for(let i=0;i<pdf.length;i++) bytes[i]=pdf.charCodeAt(i)&0xff;
  const blob=new Blob([bytes],{type:'application/pdf'});
  const a=document.createElement('a');
  a.href=URL.createObjectURL(blob);
  a.download=filename;
  a.click();
  setTimeout(()=>URL.revokeObjectURL(a.href),3000);
};

// Expose as window.jspdf.jsPDF (matching the CDN API)
global.jspdf={jsPDF:function(){return new PDFDoc();}};
})(window);
