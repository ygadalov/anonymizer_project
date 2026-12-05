/* Minimal single-sheet OOXML profile. Only public cell values reach write(). */
const SafeXlsx = (() => {
  const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel='http://schemas.openxmlformats.org/package/2006/relationships';
  const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const type='application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const parts={
    '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="'+type+'sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="'+type+'worksheet+xml"/></Types>',
    '_rels/.rels':'<Relationships xmlns="'+rel+'"><Relationship Id="rId1" Type="'+office+'/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    'xl/workbook.xml':'<workbook xmlns="'+ns+'" xmlns:r="'+office+'"><sheets><sheet name="Лист 1" sheetId="1" r:id="rId1"/></sheets></workbook>',
    'xl/_rels/workbook.xml.rels':'<Relationships xmlns="'+rel+'"><Relationship Id="rId1" Type="'+office+'/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
  };
  const path='xl/worksheets/sheet1.xml';
  function xmlText(s) {
    return s.replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('\r','&#13;');
  }
  function cellXml(cell) {
    const {address,type,value}=cell;
    if (!/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(address)) throw new Error('Некорректный адрес');
    const start='<c r="'+address+'" t="';
    if (type==='string') return start+'inlineStr"><is><t xml:space="preserve">'+xmlText(value)+'</t></is></c>';
    const tag={number:'n',boolean:'b',date:'d'}[type];
    if (!tag) throw new Error('Неподдерживаемый тип');
    return start+tag+'"><v>'+xmlText(String(type==='boolean'?Number(value):value))+'</v></c>';
  }
  async function write(cells) {
    const zip=new JSZip();
    for(const [name,xml] of Object.entries(parts)) zip.file(name,xml,{createFolders:false});
    const rows=new Map();
    for(const cell of cells) {
      const row=Number(cell.address.match(/\d+$/)[0]);
      if(!rows.has(row)) rows.set(row,[]);
      rows.get(row).push(cellXml(cell));
    }
    const body=Array.from(rows,([r,c])=>'<row r="'+r+'">'+c.join('')+'</row>').join('');
    zip.file(path,'<worksheet xmlns="'+ns+'"><sheetData>'+body+'</sheetData></worksheet>',{createFolders:false});
    return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
  }
  function matchesSecret(secret, raw, type, value) {
    if (raw.includes(secret)) return true;
    const token=secret.trim();
    const numeric=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(token);
    if(type==='n' && numeric) return Number(token)===value;
    if(type==='d') {
      const ms=Date.parse(value);
      if(/^\d{4}-\d{2}-\d{2}(?:T|$)/.test(token) && Date.parse(token)===ms) return true;
      if(numeric) {
        const serial=Number(token);
        const epoch1900=Date.UTC(1899,11,serial<60?31:30);
        return (serial!==60 && Math.round(epoch1900+86400000*serial)===ms) ||
          Math.round(Date.UTC(1904,0,1)+86400000*serial)===ms;
      }
    }
    return false;
  }
  async function verify(bytes,cells,secrets) {
    const fail=()=>{throw new Error('Проверка готовой книги не пройдена');};
    const summary=RedactLimits.checkZip(bytes.buffer.slice(bytes.byteOffset,bytes.byteOffset+bytes.byteLength));
    if(summary.entries!==Object.keys(parts).length+1) fail();
    const zip=await JSZip.loadAsync(bytes,{checkCRC32:true});
    const entries=Object.keys(zip.files);
    if(entries.length!==Object.keys(parts).length+1 || !entries.includes(path)) fail();
    for(const [name,body] of Object.entries(parts))
      if(!zip.file(name) || await zip.file(name).async('string')!==body) fail();
    const xml=await zip.file(path).async('string');
    const doc=new DOMParser().parseFromString(xml,'application/xml');
    const all=[...doc.getElementsByTagName('*')];
    const allowed={worksheet:['xmlns'],sheetData:[],row:['r'],c:['r','t'],is:[],t:['xml:space'],v:[]};
    const parents={sheetData:'worksheet',row:'sheetData',c:'row',is:'c',t:'is',v:'c'};
    if(doc.doctype||doc.documentElement.localName!=='worksheet'||doc.getElementsByTagNameNS(ns,'sheetData').length!==1) fail();
    const walk=doc.createTreeWalker(doc,0xffffffff);
    while(walk.nextNode()) {
      const n=walk.currentNode;
      if(n.nodeType!==1 && !(n.nodeType===3 && ['v','t'].includes(n.parentNode.localName))) fail();
    }
    for(const e of all) {
      const name=e.localName;
      if(e.namespaceURI!==ns || !Object.hasOwn(allowed,name) ||
        [...e.attributes].some(a=>!allowed[name].includes(a.name)) ||
        (parents[name] && e.parentElement?.localName!==parents[name])) fail();
    }
    const actual=all.filter(e=>e.localName==='c');
    if(actual.length!==cells.length) fail();
    for(const [i,c] of actual.entries()) {
      const expected=cells[i], t=c.getAttribute('t'), raw=c.textContent;
      if(c.getAttribute('r')!==expected.address || c.parentElement.getAttribute('r')!==expected.address.match(/\d+$/)[0]) fail();
      const names=[...c.getElementsByTagName('*')].map(e=>e.localName).join(',');
      if(names!==(t==='inlineStr'?'is,t':'v')) fail();
      if(t!==({string:'inlineStr',number:'n',boolean:'b',date:'d'})[expected.type]) fail();
      let value=raw;
      if(t==='n') {value=Number(raw);if(!raw.trim()||!Number.isFinite(value)) fail();}
      if(t==='b') {if(!['1','0'].includes(raw)) fail();value=raw==='1';}
      if(t==='d') value=new Date(raw).toISOString();
      if(value!==expected.value) fail();
      if(secrets.some(s=>matchesSecret(s,raw,t,value))) fail();
    }
  }
  return {write,verify};
})();
