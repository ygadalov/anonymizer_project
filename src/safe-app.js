/* Offline XLSX workflow. Each edit invalidates any pending result. */
(() => {
  const { $, download } = window.RedactUI;
  const status = text => { $('safeStatus').textContent = text; };
  let revision = 0, loadId = 0, book, plan, exported;
  function reset() {
    revision++;
    plan = exported = null;
    $('safeRows').textContent = '';
    for (const id of ['safeBuild','safeSave','safeSaveKey']) $(id).disabled = true;
    status('');
  }
  for (const id of ['safeSheet','safeRange','safeText','safeValues','safeSecrets','safeExclude'])
    $(id).addEventListener('input', reset);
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
  $('safeFile').onchange = async () => {
    const turn = ++loadId;
    reset(); book = null;
    $('safeSheet').replaceChildren(); $('safeInventory').textContent = '';
    for(const id of ['safeExclude','safeSecrets','safePassword','safeRange','safeValues']) $(id).value='';
    try {
      const buffer = await read($('safeFile').files[0]);
      await RedactLimits.preflight(buffer);
      const next = new ExcelJS.Workbook();
      await next.xlsx.load(buffer);
      if (turn !== loadId) return;
      book = next;
      $('safeInventory').textContent = next.worksheets.map(s => s.name + ' (' + (s.state || 'visible') + ')').join(', ');
      for (const sheet of next.worksheets)
        if (!sheet.state || sheet.state === 'visible') $('safeSheet').add(new Option(sheet.name, sheet.id));
      status('Укажите диапазон. Остальные области будут исключены.');
    } catch { if(turn===loadId) status('Не удалось открыть XLSX. Проверьте формат и размер книги.'); }
  };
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
      const sheet=book?.getWorksheet(Number($('safeSheet').value));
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
          lines.push(src+' — исключено'); continue;
        }
        let type=v instanceof Date?'date':typeof v;
        if(!['number','string','date','boolean'].includes(type) || cell.isMerged || (type==='number'&&!Number.isFinite(v))) {
          lines.push(src+' — добавьте адрес в исключения (формула или неподдерживаемая ячейка)'); blocked=true;continue;
        }
        const action=type==='string'?texts:values;
        if(!action) {blocked=true; lines.push(src+' — выберите действие');continue;}
        if(action==='skip'){lines.push(src+' — исключено');continue;}
        const value=type==='date'?v.toISOString():v;
        const out=action==='alias'?await alias(value):value;
        if(turn!==revision) return;
        if(action==='alias') replaced.add(value);
        const dst=address(r-start.row+1,c-start.col+1);
        cells.push({address:dst,type,value:out});
        original.push({address:src,output:dst,type,value,published:out});
        lines.push(src+' → '+dst+'   '+String(value)+' → '+String(out));
      }
      $('safeRows').textContent=lines.join('\n');
      if(blocked || !cells.length) throw new Error('Проверьте отмеченные адреса и выбранные действия.');
      plan={cells,records:{sheet:sheet.name,outputSheet:'Лист 1',original},secrets:[...secretSet],replaced};
      $('safeBuild').disabled=false;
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
