/* Offline XLSX workflow. Each edit invalidates any pending result. */
(() => {
  const { $, download } = window.RedactUI;
  const status = text => { $('safeStatus').textContent = text; };
  let revision = 0, book, state, plan, exported;
  const choices=new WeakMap(), areaSettings=new WeakMap();
  const areaFields=['safeRange','safeExclude','safeText','safeValues','safeSecrets'];
  let loading=false, areaMode;
  function saveArea() {
    if(!state || !areaMode) return;
    if(!areaSettings.has(state)) areaSettings.set(state,{});
    areaSettings.get(state)[areaMode]=Object.fromEntries(areaFields.map(id=>[id,$(id).value]));
  }
  let previewRows=[], offset=0;
  const pageSize=100;
  const show=(id,visible)=>$(id).classList.toggle('hidden',!visible);
  function renderRows() {
    const body=document.createDocumentFragment();
    for(const [src,before,after,dest] of previewRows.slice(offset,offset+pageSize)) {
      const row=document.createElement('tr');
      for(const [index,value] of [src,before,after,dest].entries()) {
        const td=row.insertCell(), span=document.createElement('span');
        if(index===1 && dest && before!==after) span.className='rv rv-detected';
        if(index===2 && dest && before!==after) span.className='rv rv-token';
        span.textContent=value;
        td.append(span);
      }
      body.append(row);
    }
    $('safeRows').replaceChildren(body);
    $('safeCount').textContent=previewRows.length ? (offset+1)+'–'+Math.min(offset+pageSize,previewRows.length)+' из '+previewRows.length : 'Диапазон пуст';
    show('safePrev',offset>0); show('safeNext',offset+pageSize<previewRows.length);
  }
  $('safePrev').onclick=()=>{offset-=pageSize;renderRows();};
  $('safeNext').onclick=()=>{offset+=pageSize;renderRows();};
  function suggestRange() {
    const sheet=book?.getWorksheet(state?.name);
    const d=sheet?.dimensions;
    $('safeRange').value=d?.bottom ? address(state.mode==='table'?state.an.headerRow:d.top,d.left)+':'+address(d.bottom,d.right) : '';
  }
  function reset() {
    revision++;
    plan = exported = null;
    previewRows=[]; offset=0; $('safeRows').replaceChildren();
    show('safeResult',false); show('safeExport',false);
    for (const id of ['safeBuild','safeSave','safeSaveKey']) $(id).disabled = true;
    status('');
  }
  for (const id of ['safeRange','safeText','safeValues','safeSecrets','safeExclude'])
    $(id).addEventListener($(id).tagName==='SELECT'?'change':'input', reset);

  $('safePassword').addEventListener('input', () => {
    revision++;
    exported = null;
    $('safeSave').disabled = $('safeSaveKey').disabled = true;
    $('safeBuild').disabled = !plan;
  });
  async function read(file) {
    if (!file) throw new Error('Выберите файл');
    RedactLimits.checkFile(file.size);
    return file.arrayBuffer();
  }
  function refresh() {
    saveArea(); areaMode=null; reset();
    const ai=$('destAI').checked;
    $('modeRedact').classList.toggle('ai-mode',ai);
    state=loading?null:window.RedactUI.currentSheet();
    book=window.RedactUI.currentBook();
    if(state) window.RedactUI.renderSheetOptions();
    const supported=book && /\.xlsx$/i.test(window.RedactUI.currentFile());
    const sheet=book?.getWorksheet(state?.name);
    const visible=sheet && (!sheet.state || sheet.state==='visible');
    $('destinationHint').textContent=ai ? 'Выгрузка выбранного листа XLSX с отдельным ключом.' : 'Сохраняются формулы и поддерживаемое оформление.';
    show('safeSettings',Boolean(state && ai && supported && visible));
    if(!ai || !state) return;
    if(!supported || !visible) {
      status(!supported?'Для этого формата выберите внутренний режим. Для выгрузки в ИИ откройте XLSX.':'Скрытый лист исключён. Выберите видимый лист.');
      return;
    }
    areaMode=state.mode;
    suggestRange();
    const defaults={safeRange:$('safeRange').value,safeExclude:'',safeText:'alias',safeValues:'',safeSecrets:''};
    const settings=areaSettings.get(state)?.[areaMode] || defaults;
    for(const id of areaFields) $(id).value=settings[id];
    const table=state.mode==='table';
    show('aiTable',table); show('aiFree',!table);
    if(!table) return;
    if(!choices.has(state)) choices.set(state,new Map());
    const rules=choices.get(state), body=$('aiColumns');
    body.replaceChildren();
    for(const column of state.an.columns) {
      if(!column.nonEmpty && !sheet.getCell(state.an.headerRow,column.c).value) continue;
      const row=body.insertRow(), cfg=state.cols[column.c];
      row.insertCell().textContent=column.letter+' · '+column.name;
      row.insertCell().textContent=window.Anon.TYPE_NAMES[column.detected] || 'Текст';
      row.insertCell().textContent=column.samples.map(window.RedactUI.fmt).join(' · ');
      const select=document.createElement('select');
      select.setAttribute('aria-label','Действие для '+column.name);
      const incompatible=['scale','shift','noise','round','smart'].includes(cfg?.method);
      select.add(new Option(incompatible?'Выберите замену внутреннему методу':'Выберите действие',''));
      for(const [key,label] of [['alias','Заменить псевдонимом'],['skip','Исключить'],['keep','Оставить исходные значения']])
        select.add(new Option(label,key));
      const saved=rules.get(column.c);
      if(saved && saved.method===cfg?.method) select.value=saved.action;
      else rules.delete(column.c);
      select.onchange=()=>{rules.set(column.c,{method:cfg?.method,action:select.value});reset();};
      row.insertCell().append(select);
    }
  }
  window.addEventListener('redact-loading',()=>{
    loading=true;areaMode=null;book=state=null;reset();show('safeSettings',false);
    for(const id of ['safePassword','safeExclude','safeSecrets']) $(id).value='';
  });
  window.addEventListener('redact-sheet',()=>{loading=false;refresh();});
  for(const id of ['destAI','destInternal']) $(id).onchange=refresh;
  function position(address) {
    const m=/^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(address);
    if (!m) throw new Error('Введите адрес в формате B2 или B2:D20');
    const col=[...m[1]].reduce((n,c)=>26*n+c.charCodeAt(0)-64,0), row=Number(m[2]);
    if(col>16384 || row>1048576) throw new Error('Адрес вне листа Excel');
    return {col,row};
  }
  function address(row,col) {
    let name='';
    while(col){col--; name=String.fromCharCode(65+col%26)+name; col=Math.floor(col/26);}
    return name+row;
  }
  $('safePreview').onclick = async () => {
    reset(); const turn=revision;
    try {
      const sheet=book?.getWorksheet(state?.name);
      if(!sheet) throw new Error('Выберите видимый лист');
      const coords=$('safeRange').value.trim().toUpperCase().split(':');
      if(coords.length>2) throw new Error('Выберите один прямоугольный диапазон');
      const start=position(coords[0]), end=position(coords.at(-1));
      if(end.row<start.row || end.col<start.col) throw new Error('Проверьте границы диапазона');
      RedactLimits.checkGrid(end.row-start.row+1,end.col-start.col+1);
      const excludes=new Set($('safeExclude').value.toUpperCase().trim().split(/[\s,;]+/).filter(Boolean));
      for(const token of excludes) position(token);
      const alias=await SafeKey.pseudonyms();
      if(turn!==revision) return;
      const replaced=new Set();
      const cells=[], original=[], lines=[], secretSet=new Set($('safeSecrets').value.split(/\r?\n/).filter(Boolean));
      const values=$('safeValues').value, texts=$('safeText').value;
      let blocked=false;
      for(let r=start.row;r<=end.row;r++) for(let c=start.col;c<=end.col;c++) {
        const cell=sheet.getCell(r,c), src=cell.address, v=cell.value;
        if(v==null) continue;
        if(excludes.has(src)||sheet.getRow(r).hidden||sheet.getColumn(c).hidden) {
          lines.push([src,'','Исключено','']); continue;
        }
        const table=state.mode==='table';
        const columnAction=table?choices.get(state)?.get(c)?.action:null;
        if(table && (r<state.an.headerRow || columnAction==='skip')) {
          lines.push([src,'','Исключено','']);continue;
        }
        let type=v instanceof Date?'date':typeof v;
        if(!['number','string','date','boolean'].includes(type) || cell.isMerged || (type==='number'&&!Number.isFinite(v))) {
          lines.push([src,'','Добавьте адрес в исключения (формула или неподдерживаемая ячейка)','']); blocked=true;continue;
        }
        const action=columnAction || (state.mode==='table'?'':type==='string'?texts:values);
        if(!action) {blocked=true; lines.push([src,String(v),'Выберите действие','']);continue;}
        if(action==='skip'){lines.push([src,'','Исключено','']);continue;}
        const value=type==='date'?v.toISOString():v;
        const neutralHeader=table && r===state.an.headerRow && action==='alias';
        const out=neutralHeader?'Столбец '+address(1,c).slice(0,-1):action==='alias'?await alias(String(value)):value;
        if(turn!==revision) return;
        if(action==='alias') replaced.add(value);
        const dst=address(r-start.row+1,c-start.col+1);
        cells.push({address:dst,type:action==='alias'?'string':type,value:out});
        original.push({address:src,output:dst,type,value,published:out});
        lines.push([src,String(value),String(out),dst]);
      }
      previewRows=lines; offset=0; renderRows(); show('safeResult',true);
      if(blocked || !cells.length) throw new Error('Проверьте отмеченные адреса и выбранные действия.');
      plan={cells,records:{sheet:sheet.name,outputSheet:'Лист 1',original},secrets:[...secretSet],replaced};
      show('safeExport',true); $('safeBuild').disabled=false;
      status('Проверьте значения перед созданием файлов.');
    } catch(e){if(turn===revision) status(e.message);}
  };
  $('safeBuild').onclick=async () => {
    if(!plan) return;
    const turn=++revision, selected=plan, password=$('safePassword').value;
    $('safeBuild').disabled=true;
    try {
      const bytes=await SafeXlsx.write(selected.cells);
      await SafeXlsx.verify(bytes,selected.cells,selected.secrets);
      if(selected.cells.some(c=>c.type==='string' && selected.replaced.has(c.value)))
        throw new Error('В результате осталось исходное текстовое значение');
      const key=await SafeKey.seal(selected.records,bytes,password);
      RedactLimits.checkFile(new Blob([key]).size);
      if(turn!==revision) return;
      exported={bytes,key};
      $('safeSave').disabled=$('safeSaveKey').disabled=false;
      status('Проверка пройдена. Сохраните оба файла. Ключ оставьте у себя.');
    } catch(e){if(turn===revision){status(e.message);$('safeBuild').disabled=false;}}
  };
  $('safeSave').onclick=()=>exported && download(new Blob([exported.bytes]),'Export.xlsx');
  $('safeSaveKey').onclick=()=>exported && download(new Blob([exported.key]),'Export.redactkey');
  for(const [zone,input,label] of [['safeReturnDrop','safeReturn','safeReturnName'],['safeKeyDrop','safeKeyFile','safeKeyName']]) {
    const field=$(input);
    field.onchange=()=>{
      if(field.files[0]) $(label).textContent=field.files[0].name;
      $('safeRestoreStatus').textContent='';
    };
    for(const name of ['dragenter','dragover','dragleave','drop']) $(zone).addEventListener(name,e=>{
      e.preventDefault();
      $(zone).classList.toggle('over',name==='dragenter'||name==='dragover');
      if(name==='drop' && e.dataTransfer.files.length===1) {field.files=e.dataTransfer.files;field.onchange();}
    });
  }
  $('safeRestore').onclick=async () => {
    const msg=$('safeRestoreStatus');
    const file=$('safeReturn').files[0], keyFile=$('safeKeyFile').files[0], pass=$('safeUnlock').value;
    try {
      if(!keyFile) throw new Error();
      const bytes=await read(file);
      const keyText=new TextDecoder().decode(await read(keyFile));
      const records=await SafeKey.open(keyText,bytes,pass);
      const restored=new ExcelJS.Workbook(), sheet=restored.addWorksheet(records.sheet);
      for(const entry of records.original)
        sheet.getCell(entry.address).value=entry.type==='date'?new Date(entry.value):entry.value;
      const data=await restored.xlsx.writeBuffer();
      if(file!==$('safeReturn').files[0] || keyFile!==$('safeKeyFile').files[0] || pass!==$('safeUnlock').value) return;
      download(new Blob([data]),'Restored.xlsx');
      msg.textContent='Выбранные значения восстановлены.';
    } catch {msg.textContent='Проверьте пароль, ключ и соответствие файла исходной выгрузке.';}
  };
})();
