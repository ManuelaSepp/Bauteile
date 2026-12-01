// xlsx-mini: kleine Excel-Datei (.xlsx) schreiben und lesen – ohne externe Bibliothek.
// Schreiben: ZIP ohne Kompression. Lesen: auch von Excel gespeicherte (komprimierte) Dateien.
(function(){
"use strict";
const enc=new TextEncoder(), dec=new TextDecoder();
const CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
function crc32(b){let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=CRC[(c^b[i])&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0}
function zip(files){ // files: [{name, data:Uint8Array}]
  const parts=[],central=[];let off=0;
  for(const f of files){
    const nm=enc.encode(f.name),d=f.data,crc=crc32(d);
    const h=new DataView(new ArrayBuffer(30));
    h.setUint32(0,0x04034b50,true);h.setUint16(4,20,true);h.setUint16(6,0x0800,true);h.setUint16(8,0,true);
    h.setUint16(10,0,true);h.setUint16(12,0x21,true);h.setUint32(14,crc,true);h.setUint32(18,d.length,true);h.setUint32(22,d.length,true);
    h.setUint16(26,nm.length,true);h.setUint16(28,0,true);
    parts.push(new Uint8Array(h.buffer),nm,d);
    const c=new DataView(new ArrayBuffer(46));
    c.setUint32(0,0x02014b50,true);c.setUint16(4,20,true);c.setUint16(6,20,true);c.setUint16(8,0x0800,true);c.setUint16(10,0,true);
    c.setUint16(12,0,true);c.setUint16(14,0x21,true);c.setUint32(16,crc,true);c.setUint32(20,d.length,true);c.setUint32(24,d.length,true);
    c.setUint16(28,nm.length,true);c.setUint32(42,off,true);
    central.push(new Uint8Array(c.buffer),nm);
    off+=30+nm.length+d.length;
  }
  const csize=central.reduce((a,b)=>a+b.length,0);
  const e=new DataView(new ArrayBuffer(22));
  e.setUint32(0,0x06054b50,true);e.setUint16(8,files.length,true);e.setUint16(10,files.length,true);e.setUint32(12,csize,true);e.setUint32(16,off,true);
  return new Blob([...parts,...central,new Uint8Array(e.buffer)],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"});
}
async function unzip(buf){
  const u=new Uint8Array(buf),v=new DataView(buf);let e=-1;
  for(let i=u.length-22;i>=Math.max(0,u.length-70000);i--)if(v.getUint32(i,true)===0x06054b50){e=i;break}
  if(e<0)throw new Error("Keine gültige Excel-Datei");
  const n=v.getUint16(e+10,true);let p=v.getUint32(e+16,true);const out={};
  for(let k=0;k<n;k++){
    const meth=v.getUint16(p+10,true),csz=v.getUint32(p+20,true),nl=v.getUint16(p+28,true),xl=v.getUint16(p+30,true),cl=v.getUint16(p+32,true),lo=v.getUint32(p+42,true);
    const name=dec.decode(u.subarray(p+46,p+46+nl));p+=46+nl+xl+cl;
    const s=lo+30+v.getUint16(lo+26,true)+v.getUint16(lo+28,true);let d=u.subarray(s,s+csz);
    if(meth===8){d=new Uint8Array(await new Response(new Blob([d]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).arrayBuffer())}
    else if(meth!==0)throw new Error("Unbekannte Kompression");
    out[name]=d;
  }
  return out;
}
const xe=s=>String(s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c])).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g,"");
function colName(i){let s="";i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26)}return s}
// sheets: [{name, rows:[[...]], widths:[...]}] – Zahlen werden Zahlen, alles andere Text
function schreiben(sheets){
  const files=[];const T=s=>enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'+s);
  files.push({name:"[Content_Types].xml",data:T(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${sheets.map((s,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")}</Types>`)});
  files.push({name:"_rels/.rels",data:T(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`)});
  files.push({name:"xl/workbook.xml",data:T(`<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheets.map((s,i)=>`<sheet name="${xe(s.name)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join("")}</sheets></workbook>`)});
  files.push({name:"xl/_rels/workbook.xml.rels",data:T(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((s,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join("")}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`)});
  files.push({name:"xl/styles.xml",data:T(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDE7F2"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="49" fontId="1" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles></styleSheet>`)});
  sheets.forEach((s,i)=>{
    const rows=s.rows.map((r,ri)=>`<row r="${ri+1}">${r.map((v,ci)=>{
      const ref=colName(ci)+(ri+1),st=ri===0?' s="1"':"";
      if(v===null||v===undefined||v==="")return "";
      if(typeof v==="number"&&isFinite(v))return `<c r="${ref}"${st}><v>${v}</v></c>`;
      return `<c r="${ref}" t="inlineStr"${st||' s="2"'}><is><t xml:space="preserve">${xe(v)}</t></is></c>`;
    }).join("")}</row>`).join("");
    const cols=s.widths?`<cols>${s.widths.map((w,ci)=>`<col min="${ci+1}" max="${ci+1}" width="${w}" customWidth="1"/>`).join("")}</cols>`:"";
    files.push({name:`xl/worksheets/sheet${i+1}.xml`,data:T(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${cols}<sheetData>${rows}</sheetData>${s.rows.length>1?`<autoFilter ref="A1:${colName(s.rows[0].length-1)}${s.rows.length}"/>`:""}</worksheet>`)});
  });
  return zip(files);
}
// liefert {Blattname: [[Zellen…], …]} – Text bleibt Text, Zahlen werden Zahlen
async function lesen(buf){
  const f=await unzip(buf);const P=new DOMParser();
  const xml=n=>f[n]?P.parseFromString(dec.decode(f[n]),"application/xml"):null;
  const wb=xml("xl/workbook.xml"),rels=xml("xl/_rels/workbook.xml.rels");if(!wb)throw new Error("Keine gültige Excel-Datei");
  const ss=[];const sst=xml("xl/sharedStrings.xml");
  if(sst)for(const si of sst.getElementsByTagName("si"))ss.push([...si.getElementsByTagName("t")].map(t=>t.textContent).join(""));
  const ziel={};for(const r of rels.getElementsByTagName("Relationship"))ziel[r.getAttribute("Id")]=r.getAttribute("Target");
  const out={};
  for(const s of wb.getElementsByTagName("sheet")){
    const rid=s.getAttribute("r:id")||s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships","id");
    let pfad=ziel[rid]||"";pfad=pfad.startsWith("/")?pfad.slice(1):"xl/"+pfad.replace(/^\.\//,"");
    const doc=xml(pfad);if(!doc)continue;const rows=[];
    for(const r of doc.getElementsByTagName("row")){
      const ri=parseInt(r.getAttribute("r"),10)-1;const row=[];
      for(const c of r.getElementsByTagName("c")){
        const ref=c.getAttribute("r")||"";const m=/^([A-Z]+)/.exec(ref);let ci=0;if(m)for(const ch of m[1])ci=ci*26+(ch.charCodeAt(0)-64);ci--;
        const t=c.getAttribute("t");const vEl=c.getElementsByTagName("v")[0];let v;
        if(t==="s")v=ss[parseInt(vEl?.textContent,10)]??"";
        else if(t==="inlineStr")v=[...c.getElementsByTagName("t")].map(x=>x.textContent).join("");
        else if(t==="str"||t==="b")v=vEl?vEl.textContent:"";
        else v=vEl?Number(vEl.textContent):"";
        row[ci<0?row.length:ci]=v;
      }
      rows[ri<0?rows.length:ri]=row;
    }
    out[s.getAttribute("name")]=rows.map(r=>r||[]);
  }
  return out;
}
window.XlsxMini={schreiben,lesen};
})();
