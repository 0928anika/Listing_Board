// Independent binary fixture writers and Apps Script platform adapters; no production parser imports.
const zlib=require('node:zlib'),assert=require('node:assert/strict');
function crc32(bytes){let c=0xffffffff;for(const b of bytes){c^=b;for(let i=0;i<8;i++)c=(c>>>1)^((c&1)?0xedb88320:0);}return (c^0xffffffff)>>>0;}
class Blob{
  constructor(bytes,name='file'){this.buffer=Buffer.from(bytes);this.name=name;}
  getBytes(){return Array.from(this.buffer,b=>b>127?b-256:b);}getName(){return this.name;}
  getDataAsString(charset='UTF-8'){const mapped={'MS949':'euc-kr','UTF-16LE':'utf-16le','UTF-16BE':'utf-16be'};return new TextDecoder(mapped[charset]||charset).decode(this.buffer);}
}
function zip(entries,{descriptor=false,stored=false}={}){
  const locals=[],centrals=[];let offset=0;
  for(const [name,data] of entries){const bytes=Buffer.from(data),filename=Buffer.from(name),payload=stored?bytes:zlib.deflateRawSync(bytes),crc=crc32(bytes),flags=0x800|(descriptor?8:0),local=Buffer.alloc(30+filename.length);
    local.writeUInt32LE(0x04034b50);local.writeUInt16LE(20,4);local.writeUInt16LE(flags,6);local.writeUInt16LE(stored?0:8,8);if(!descriptor){local.writeUInt32LE(crc,14);local.writeUInt32LE(payload.length,18);local.writeUInt32LE(bytes.length,22);}local.writeUInt16LE(filename.length,26);filename.copy(local,30);
    let tail=Buffer.alloc(0);if(descriptor){tail=Buffer.alloc(16);tail.writeUInt32LE(0x08074b50);tail.writeUInt32LE(crc,4);tail.writeUInt32LE(payload.length,8);tail.writeUInt32LE(bytes.length,12);}
    const central=Buffer.alloc(46+filename.length);central.writeUInt32LE(0x02014b50);central.writeUInt16LE(20,4);central.writeUInt16LE(20,6);central.writeUInt16LE(flags,8);central.writeUInt16LE(stored?0:8,10);central.writeUInt32LE(crc,16);central.writeUInt32LE(payload.length,20);central.writeUInt32LE(bytes.length,24);central.writeUInt16LE(filename.length,28);central.writeUInt32LE(offset,42);filename.copy(central,46);locals.push(local,payload,tail);centrals.push(central);offset+=local.length+payload.length+tail.length;
  }
  const directory=Buffer.concat(centrals),end=Buffer.alloc(22);end.writeUInt32LE(0x06054b50);end.writeUInt16LE(entries.length,8);end.writeUInt16LE(entries.length,10);end.writeUInt32LE(directory.length,12);end.writeUInt32LE(offset,16);return Buffer.concat([...locals,directory,end]);
}
const escape=s=>s.replace(/&/g,'&amp;').replace(/"/g,'&quot;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
function xlsx(names,opts={}){const ns=opts.strict?'http://purl.oclc.org/ooxml/spreadsheetml/main':'http://schemas.openxmlformats.org/spreadsheetml/2006/main',xml=opts.xml||'<?xml version="1.0"?><workbook xmlns="'+ns+'"><sheets>'+names.map((name,i)=>'<sheet name="'+escape(name)+'" sheetId="'+(i+1)+'" state="'+(i?'veryHidden':'visible')+'"/>').join('')+'</sheets></workbook>',bytes=opts.utf16?Buffer.concat([Buffer.from([255,254]),Buffer.from(xml,'utf16le')]):Buffer.from(xml);return zip([['xl/worksheets/sheet1.xml',Buffer.from('<worksheet>POS text that is not a tab name</worksheet>')],['xl/workbook.xml',bytes],['xl/media/image.png',Buffer.alloc(1024,0)]],opts);}
function record(id,bytes){const h=Buffer.alloc(4);h.writeUInt16LE(id);h.writeUInt16LE(bytes.length,2);return Buffer.concat([h,bytes]);}
function biff(names,{legacy=false,encrypted=false,codepage=1252}={}){
  const bof=Buffer.alloc(16);bof.writeUInt16LE(legacy?0x500:0x600);bof.writeUInt16LE(5,2);const global=[record(0x809,bof)];if(encrypted)global.push(record(0x2f,Buffer.alloc(4)));const cp=Buffer.alloc(2);cp.writeUInt16LE(codepage);global.push(record(0x42,cp));
  const bound=names.map(name=>{const wide=!legacy&&Array.from(name).some(c=>c.charCodeAt(0)>255),n=Buffer.from(name,legacy?'latin1':wide?'utf16le':'latin1'),data=Buffer.alloc((legacy?7:8)+n.length);data[4]=2;data[6]=legacy?n.length:name.length;if(!legacy)data[7]=wide?1:0;n.copy(data,legacy?7:8);return data;});
  const eof=record(0xa,Buffer.alloc(0)),sheetBof=Buffer.from(bof);sheetBof.writeUInt16LE(0x10,2);const sheet=Buffer.concat([record(0x809,sheetBof),eof]);let offset=global.reduce((n,b)=>n+b.length,0)+bound.reduce((n,b)=>n+b.length+4,0)+eof.length;bound.forEach(data=>{data.writeUInt32LE(offset);global.push(record(0x85,data));offset+=sheet.length;});return Buffer.concat([...global,eof,...names.map(()=>sheet)]);
}
function cfb(stream,{mini=false,major=3,encryptedPackage=false,difat=false,book=false}={}){
  const sector=major===4?4096:512,FAT=difat?110:1,dirId=FAT,miniFatId=dirId+1,firstData=mini?miniFatId+1:dirId+1,raw=mini?Buffer.from(stream):Buffer.concat([stream,Buffer.alloc(Math.max(0,4096-stream.length))]),payloadSize=mini?Math.ceil(raw.length/64)*64:raw.length,dataSectors=Math.ceil(payloadSize/sector),difatId=firstData+dataSectors,count=difat?difatId+1:difatId,file=Buffer.alloc((count+1)*sector);
  Buffer.from([0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1]).copy(file);file.writeUInt16LE(major,26);file.writeUInt16LE(0xfffe,28);file.writeUInt16LE(major===4?12:9,30);file.writeUInt16LE(6,32);file.writeUInt32LE(FAT,44);file.writeUInt32LE(dirId,48);file.writeUInt32LE(4096,56);file.writeUInt32LE(mini?miniFatId:0xfffffffe,60);file.writeUInt32LE(mini?1:0,64);file.writeUInt32LE(difat?difatId:0xfffffffe,68);file.writeUInt32LE(difat?1:0,72);for(let i=0;i<109;i++)file.writeUInt32LE(i<FAT?i:0xffffffff,76+i*4);
  const table=Buffer.alloc(FAT*sector,255);for(let i=0;i<FAT;i++)table.writeUInt32LE(0xfffffffd,i*4);table.writeUInt32LE(0xfffffffe,dirId*4);if(mini)table.writeUInt32LE(0xfffffffe,miniFatId*4);for(let i=0;i<dataSectors;i++)table.writeUInt32LE(i===dataSectors-1?0xfffffffe:firstData+i+1,(firstData+i)*4);if(difat)table.writeUInt32LE(0xfffffffc,difatId*4);table.copy(file,sector);
  if(difat){const d=Buffer.alloc(sector,255);d.writeUInt32LE(109);d.writeUInt32LE(0xfffffffe,sector-4);d.copy(file,(difatId+1)*sector);}
  const directory=(dirId+1)*sector;function entry(index,name,type,first,size,child=0xffffffff){const p=directory+index*128,bytes=Buffer.from(name+'\0','utf16le');bytes.copy(file,p);file.writeUInt16LE(bytes.length,p+64);file[p+66]=type;file[p+67]=1;file.writeUInt32LE(0xffffffff,p+68);file.writeUInt32LE(0xffffffff,p+72);file.writeUInt32LE(child,p+76);file.writeUInt32LE(first,p+116);file.writeUInt32LE(size,p+120);}
  entry(0,'Root Entry',5,mini?firstData:0xfffffffe,mini?payloadSize:0,1);entry(1,encryptedPackage?'EncryptedPackage':book?'Book':'Workbook',2,mini?0:firstData,raw.length);raw.copy(file,(firstData+1)*sector);
  if(mini){const m=Buffer.alloc(sector,255),n=Math.ceil(raw.length/64);for(let i=0;i<n;i++)m.writeUInt32LE(i===n-1?0xfffffffe:i+1,i*4);m.copy(file,(miniFatId+1)*sector);}return file;
}
function xls(names,opts={}){return cfb(biff(names,opts),opts);}
function unzipMetadata(blob){const a=blob.buffer,parts=[];let p=0;while(a.readUInt32LE(p)===0x04034b50){const method=a.readUInt16LE(p+8),crc=a.readUInt32LE(p+14),size=a.readUInt32LE(p+18),rawSize=a.readUInt32LE(p+22),nl=a.readUInt16LE(p+26),el=a.readUInt16LE(p+28),name=a.subarray(p+30,p+30+nl).toString();assert.equal(name,'xl/workbook.xml','Only workbook metadata may be inflated');const start=p+30+nl+el,bytes=method===0?a.subarray(start,start+size):zlib.inflateRawSync(a.subarray(start,start+size));assert.equal(bytes.length,rawSize);assert.equal(crc32(bytes),crc);parts.push(new Blob(bytes,name));p=start+size;}return parts;}
const entities=s=>s.replace(/&(#x[0-9a-f]+|#\d+|amp|quot|apos|lt|gt);/gi,(_,x)=>x[0]==='#'?String.fromCodePoint(x[1].toLowerCase()==='x'?parseInt(x.slice(2),16):parseInt(x.slice(1),10)):({amp:'&',quot:'"',apos:"'",lt:'<',gt:'>'})[x]);
const ns=uri=>({getURI:()=>uri});
function parseXml(xml){
  const root=(xml.replace(/^\s*<\?xml[^>]*>\s*/,'').match(/^\s*<(?:\w+:)?(workbook|Workbook)\b([^>]*)>/)||[]),uri=(root[2]||'').match(/xmlns(?:\:\w+)?="([^"]+)"/);if(!root[1])throw Error('Invalid XML');
  function children(tag){const re=new RegExp('<(?:\\w+:)?'+tag+'\\b([^>]*?)(?:\\/?>)','g'),out=[];let m;while((m=re.exec(xml))){const attrs=m[1];out.push({getAttribute(name){const a=attrs.match(new RegExp('(?:^|\\s)(?:\\w+:)?'+name+'="([^"]*)"'));return a?{getValue:()=>entities(a[1])}:null;}});}return out;}
  return {getRootElement:()=>({getName:()=>root[1],getNamespace:()=>ns(uri?uri[1]:''),getChildren:tag=>children(tag),getChild:tag=>new RegExp('<(?:\\w+:)?'+tag+'\\b').test(xml)?{getChildren:t=>children(t)}:null})};
}
module.exports={Blob,xlsx,xls,cfb,biff,zip,unzipMetadata,xml:{parse:parseXml,getNamespace:ns}};
