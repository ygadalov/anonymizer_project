/* Minimal OOXML profile. Only approved cell values reach write(). */
const SafeXlsx = (() => {
  const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rel='http://schemas.openxmlformats.org/package/2006/relationships';
  const office='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const type='application/vnd.openxmlformats-officedocument.spreadsheetml.';
  const worksheetPath=index=>'xl/worksheets/sheet'+(index+1)+'.xml';
  function sheetsOf(plan) {
    return Array.isArray(plan)?[{outputName:'Лист 1',cells:plan}]:plan.sheets;
  }
  function packageParts(sheets) {
    const overrides=[], names=[], relationships=[];
    for(const [index,sheet] of sheets.entries()) {
      if(sheet.outputName!=='Лист '+(index+1)) throw new Error('Некорректное имя листа');
      const id=index+1, path=worksheetPath(index);
      overrides.push('<Override PartName="/'+path+'" ContentType="'+type+'worksheet+xml"/>');
      names.push('<sheet name="'+sheet.outputName+'" sheetId="'+id+'" r:id="rId'+id+'"/>');
      relationships.push('<Relationship Id="rId'+id+'" Type="'+office+'/worksheet" Target="'+path.slice(3)+'"/>');
    }
    return {
      '[Content_Types].xml':'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="'+type+'sheet.main+xml"/>'+overrides.join('')+'</Types>',
      '_rels/.rels':'<Relationships xmlns="'+rel+'"><Relationship Id="rId1" Type="'+office+'/officeDocument" Target="xl/workbook.xml"/></Relationships>',
      'xl/workbook.xml':'<workbook xmlns="'+ns+'" xmlns:r="'+office+'"><sheets>'+names.join('')+'</sheets></workbook>',
      'xl/_rels/workbook.xml.rels':'<Relationships xmlns="'+rel+'">'+relationships.join('')+'</Relationships>'
    };
  }
  function orderedCells(cells) {
    const seen=new Set();
    return cells.map(cell=>{
      const match=/^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(cell.address);
      if(!match || seen.has(cell.address)) throw new Error('Некорректный или повторный адрес');
      const column=[...match[1]].reduce((n,ch)=>n*26+ch.charCodeAt(0)-64,0), row=Number(match[2]);
      if(column>16384||row>1048576) throw new Error('Адрес вне листа Excel');
      seen.add(cell.address);
      const {type,value}=cell;
      const valid=type==='string'?typeof value==='string' && !/[^\u0009\u000A\u000D\u0020-\uD7FF\uE000-\uFFFD\u{10000}-\u{10FFFF}]/u.test(value):
        type==='number'?typeof value==='number' && Number.isFinite(value):
        type==='boolean'?typeof value==='boolean':
        type==='date' && typeof value==='string' && /^\d{4}-\d{2}-\d{2}T/.test(value) &&
          Number.isFinite(Date.parse(value)) && new Date(value).toISOString()===value;
      if(!valid) throw new Error('Некорректный тип или значение ячейки '+cell.address);
      return {cell,row,column};
    }).sort((a,b)=>a.row-b.row||a.column-b.column);
  }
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
  async function write(plan) {
    const sheets=sheetsOf(plan);
    if(!sheets.length) throw new Error('Выберите лист для выгрузки');
    const zip=new JSZip();
    for(const [name,xml] of Object.entries(packageParts(sheets))) zip.file(name,xml,{createFolders:false});
    for(const [index,sheet] of sheets.entries()) {
      const rows=new Map();
      for(const {cell,row} of orderedCells(sheet.cells)) {
        if(!rows.has(row)) rows.set(row,[]);
        rows.get(row).push(cellXml(cell));
      }
      const body=Array.from(rows,([r,c])=>'<row r="'+r+'">'+c.join('')+'</row>').join('');
      zip.file(worksheetPath(index),'<worksheet xmlns="'+ns+'"><sheetData>'+body+'</sheetData></worksheet>',{createFolders:false});
    }
    return zip.generateAsync({type:'uint8array',compression:'DEFLATE'});
  }
  function matchesSecret(secret, raw, type, value) {
    if (raw.normalize('NFC').toLocaleLowerCase('ru-RU').includes(secret.normalize('NFC').toLocaleLowerCase('ru-RU'))) return true;
    const token=secret.trim();
    const numeric=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(token);
    if(type==='n' && numeric) return Number(token)===value;
    if(type==='d') {
      const ms=Date.parse(value);
      if(/^\d{4}-\d{2}-\d{2}(?:T|$)/.test(token) && Date.parse(token)===ms) return true;
      const date=window.Anon?.parseTextDate(token);
      if(date) {
        const [h=0,m=0,s=0]=date.rest.trim().replace(/^T/,'').split(':').map(Number);
        if(h<24 && m<60 && s<60 && Date.UTC(date.y,date.m-1,date.d,h,m,s)===ms) return true;
      }
      if(numeric) {
        const serial=Number(token);
        const epoch1900=Date.UTC(1899,11,serial<60?31:30);
        return (serial!==60 && Math.round(epoch1900+86400000*serial)===ms) ||
          Math.round(Date.UTC(1904,0,1)+86400000*serial)===ms;
      }
    }
    return false;
  }
  async function verify(bytes,plan,secrets=[],originals=[],transformedDates=new Map()) {
    const sheets=sheetsOf(plan), parts=packageParts(sheets);
    const expectedCount=Object.keys(parts).length+sheets.length;
    const summary=RedactLimits.checkZip(bytes);
    if(summary.entries!==expectedCount) throw new Error('Неожиданный состав XLSX');
    const zip=await JSZip.loadAsync(bytes,{checkCRC32:true});
    if(Object.keys(zip.files).length!==expectedCount) throw new Error('Неожиданный состав XLSX');
    for(const [name,body] of Object.entries(parts))
      if(!zip.file(name) || await zip.file(name).async('string')!==body) throw new Error('Неожиданная часть XLSX');
    const findings={count:0,cells:[]};
    for(const [index,sheet] of sheets.entries()) {
      const file=zip.file(worksheetPath(index));
      if(!file) throw new Error('В XLSX отсутствует ожидаемый лист');
      verifySheet(await file.async('string'),orderedCells(sheet.cells).map(x=>x.cell),secrets,originals,sheet.outputName,findings,transformedDates.get(sheet.outputName));
    }
    if(findings.count) {
      const error=new Error('В выгрузке найдены контрольные или исходные значения');
      error.findings=findings;
      throw error;
    }
  }
  function verifySheet(xml,cells,secrets,originals,outputName,findings,transformedDates) {
    const fail=()=>{throw new Error('Проверка готовой книги не пройдена');};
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
    const rows=all.filter(e=>e.localName==='row');
    const expectedRows=[...new Set(cells.map(cell=>cell.address.match(/\d+$/)[0]))];
    if(rows.length!==expectedRows.length || rows.some((row,index)=>row.getAttribute('r')!==expectedRows[index] || !row.children.length)) fail();
    const actual=all.filter(e=>e.localName==='c');
    if(actual.length!==cells.length) fail();
    for(const [i,c] of actual.entries()) {
      const expected=cells[i], t=c.getAttribute('t'), raw=c.textContent;
      if(c.getAttribute('r')!==expected.address || c.parentElement.getAttribute('r')!==expected.address.match(/\d+$/)[0]) fail();
      const names=[...c.getElementsByTagName('*')].map(e=>e.localName).join(',');
      if(names!==(t==='inlineStr'?'is,t':'v')) fail();
      if(t==='inlineStr' && c.firstElementChild.firstElementChild.getAttribute('xml:space')!=='preserve') fail();
      if(t!==({string:'inlineStr',number:'n',boolean:'b',date:'d'})[expected.type]) fail();
      let value=raw;
      if(t==='n') {value=Number(raw);if(!raw.trim()||!Number.isFinite(value)) fail();}
      if(t==='b') {if(!['1','0'].includes(raw)) fail();value=raw==='1';}
      if(t==='d') value=new Date(raw).toISOString();
      if(value!==expected.value) fail();
      const control=secrets.some(secret=>matchesSecret(secret,raw,t,value));
      const normalized=raw.trim().toLocaleLowerCase('ru-RU');
      const original=!control && (t==='inlineStr'||t==='n') && originals.find(secret=>{
        // A date changed by the selected method can land on another original date.
        // Control words above remain mandatory even at these addresses.
        if(t==='inlineStr' && transformedDates?.has(expected.address) && normalized===secret) return false;
        return t==='inlineStr' && secret.length>=6 && /\p{L}/u.test(secret)
          ? normalized.includes(secret) : normalized===secret;
      });
      if(control || original) {
        findings.count++;
        if(findings.cells.length<20) findings.cells.push({outputName,address:expected.address,
          kind:control?'control':'original',original:original||null});
      }
    }
  }
  return {write,verify};
})();
