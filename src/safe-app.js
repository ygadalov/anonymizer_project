/* Packaging and verification for the shared Excel preview. */
(() => {
  const ui=window.RedactUI;
  const { $, download, esc, fmt } = ui;
  const panel=$('modeSafe'), exportButton=$('btnPrepareAI');
  let snapshot, plan, exported, revision=0, preparing=false, open=false;
  const selected=new Set(), ranges=new Map(), invalidRanges=new Set();
  const selection=new Map(), rangeTexts=new Map(), rules=new Map();
  let reviewPage=0, expanded='', cellPage=0, profileRevision=0, exportSheet='';
  const pageSize=25;
  const reviewTab=()=>document.querySelector('[name=safeReviewTab]:checked').value;
  const exportActive=()=>document.querySelector('[name=previewView]:checked').value==='export';
  const ruleFor=id=>{
    if(!rules.has(id)) rules.set(id,{headers:new Map(),columns:new Set(),cells:new Set()});
    return rules.get(id);
  };
  const sameValue=(before,after)=>before.type===after.type && before.value===after.value;
  const display=({type,value})=>type==='number'?String(value):fmt(type==='date'?new Date(value):value);
  const status=text=>{$('aiExportStatus').textContent=text;};
  function show(id,visible) { $(id).classList.toggle('hidden',!visible); }
  function invalidate() {
    revision++;
    exported=null;
    preparing=false;
    $('safeSave').disabled=$('safeSaveKey').disabled=true;
    show('aiVerificationDetails',false);
    $('aiVerificationCells').replaceChildren();
  }
  function sync() {
    $('safeBuild').disabled=preparing || !plan?.approved.sheets.length ||
      Boolean(plan.retained.length && !$('safeKeepConfirm').checked) ||
      Boolean((plan.formulas.length||plan.unsupported.length) && !$('safeExcludeConfirm').checked) ||
      Boolean(plan.headers.some(header=>header.action==='custom'&&!header.after.value.trim()));
  }
  function list(id,items,describe) {
    const content=document.createDocumentFragment();
    for(const item of items) {
      const li=document.createElement('li');
      li.textContent=describe(item);
      content.append(li);
    }
    $(id).replaceChildren(content);
  }
  const action=(operation,id,label,value='')=>
    `<button class="btn secondary" type="button" data-op="${operation}" data-sheet="${id}" data-value="${esc(value)}">${label}</button>`;
  const columnName=item=>esc(item.column+(item.name?' · '+item.name:''));
  const itemKey=item=>[item.sheetId,item.column,item.type].join(':');
  function dataRow(item) {
    const example=item.examples.map(({address,value})=>`${address} · ${esc(display({type:item.type,value}))}`).join('<br>');
    const key=itemKey(item), isExpanded=expanded===key;
    const entry=snapshot.sheets.find(({worksheet})=>worksheet.id===item.sheetId);
    const column=SafePlan.position(item.column+'1').c;
    let detail='';
    if(isExpanded) {
      cellPage=Math.min(cellPage,Math.floor((item.addresses.length-1)/pageSize));
      const start=cellPage*pageSize, end=Math.min(start+pageSize,item.addresses.length);
      detail=`<div class="review-cells">${item.addresses.slice(start,end).map(address=>{
        const {r,c}=SafePlan.position(address);
        const value=fmt(entry.state.grid.rows[r]?.[c]?.v);
        return `<label><input type="checkbox" value="${address}" aria-label="Исключить ${address}"> <code>${address}</code> ${esc(value)}</label>`;
      }).join('')}
      <div class="row-controls">${start?action('cells-prev',item.sheetId,'Назад'):''}
      <span class="small muted">${start+1}–${end} из ${item.count}</span>
      ${end<item.count?action('cells-next',item.sheetId,'Далее'):''}</div>
      ${action('exclude-marked',item.sheetId,'Исключить отмеченные')}</div>`;
    }
    return [esc(item.sheet),columnName(item),
      `<div>${example}</div><div class="small muted">Ячеек: ${item.count}</div>
      ${action('expand',item.sheetId,isExpanded?'Свернуть ячейки':'Показать ячейки',key)}${detail}`,
      `<select data-change="column" data-sheet="${item.sheetId}" data-value="${item.column}" aria-label="Действие для столбца ${item.column}">
       <option value="keep">По общим настройкам</option><option value="exclude">Исключить из XLSX</option></select>`,
      entry.state.mode==='table'?action('column-settings',item.sheetId,'К настройке столбца',column):''];
  }
  function headerRow(item) {
    const {sheetId,address,column,before,after,action:method}=item;
    const attrs=`data-sheet="${sheetId}" data-value="${column}"`;
    const choices=[['keep','Оставить исходный'],['neutral','Нейтральный заголовок'],['custom','Задать свой']];
    const editor=`<div class="header-rule"><select data-change="header" ${attrs} aria-label="Заголовок ${esc(item.sheet)} · ${address}">
      ${choices.map(([value,label])=>`<option value="${value}"${method===value?' selected':''}>${label}</option>`).join('')}</select>
      ${method==='custom'?`<input type="text" data-change="header-text" ${attrs} maxlength="32767" aria-label="Свой заголовок ${esc(item.sheet)} · ${address}" placeholder="Название для выгрузки" value="${esc(after.value)}">`:''}</div>`;
    return [esc(item.sheet),address,esc(display(before)),editor,esc(display(after))];
  }
  function renderReview() {
    const data=plan.retained.filter(item=>item.kind==='data');
    const totals=plan.retained.filter(item=>item.kind==='total');
    const excluded=[
      ...plan.formulas.map(item=>({...item,reason:'Формула'})),
      ...plan.unsupported.map(item=>({...item,reason:'Неподдерживаемая ячейка'})),
      ...plan.excluded.filter(item=>!item.byColumn).map(item=>({...item,reason:'Исключена вручную',manual:true})),
      ...[...new Map(plan.excluded.filter(item=>item.byColumn)
        .map(item=>[item.sheetId+':'+item.column,item])).values()]
        .map(item=>({...item,address:item.column,reason:'Исключён столбец',manual:true}))
    ];
    const totalsCount=totals.reduce((count,item)=>count+item.count,0);
    $('safeDataTab').textContent='Данные · '+data.length;
    $('safeTotalTab').textContent='Итоги · '+totalsCount;
    $('safeExcludedTab').textContent='Исключено · '+excluded.length;
    const tab=reviewTab();
    show('safeHeaderFilter',tab==='header');
    show('safeGoTotals',tab==='total' && totalsCount>0);
    const table=$('safeReviewTable');
    let items, labels, row, empty;
    if(tab==='header') {
      items=$('safeOnlyOriginalHeaders').checked?plan.headers.filter(item=>sameValue(item.before,item.after)):plan.headers;
      labels=['Лист','Ячейка','Исходный заголовок','Действие','В XLSX для ИИ'];
      row=headerRow;
      empty=$('safeOnlyOriginalHeaders').checked?'Все включённые заголовки изменены.':'В выбранных диапазонах нет распознанных заголовков.';
    } else if(tab==='total') {
      items=totals.flatMap(item=>item.addresses.map(address=>({item,address})));
      labels=['Лист','Ячейка','Столбец','Исходное значение','Действия'];
      row=({item,address})=>{
        const {r,c}=SafePlan.position(address);
        const {state}=snapshot.sheets.find(({worksheet})=>worksheet.id===item.sheetId);
        return [esc(item.sheet),address,columnName(item),esc(fmt(state.grid.rows[r]?.[c]?.v)),
          action('source',item.sheetId,'Показать строку',address)+' '+action('exclude-cell',item.sheetId,'Исключить из XLSX',address)];
      };
      empty='В выгрузке нет итоговых ячеек с исходными значениями.';
    } else if(tab==='excluded') {
      items=excluded;
      labels=['Лист','Ячейка или столбец','Причина','Действие'];
      row=item=>[esc(item.sheet),item.address,item.reason,item.manual
        ?action(item.byColumn?'restore-column':'restore-cell',item.sheetId,'Отменить исключение',item.address)
        :action('source',item.sheetId,'Показать ячейку',item.address)];
      empty='В выбранных диапазонах нет исключённых ячеек или столбцов.';
    } else {
      items=data;
      labels=['Лист','Столбец','Исходные значения','Действие для выгрузки','Общий метод'];
      row=dataRow;
      empty='В выгрузке нет обычных ячеек с исходными значениями.';
    }
    reviewPage=Math.min(reviewPage,Math.max(0,Math.ceil(items.length/pageSize)-1));
    const start=reviewPage*pageSize,end=Math.min(start+pageSize,items.length);
    table.innerHTML=items.length?`<thead><tr>${labels.map(label=>`<th scope="col">${label}</th>`).join('')}</tr></thead>
      <tbody>${items.slice(start,end).map(item=>`<tr>${row(item).map(value=>`<td>${value}</td>`).join('')}</tr>`).join('')}</tbody>`:'';
    show('safeReviewTableWrap',items.length>0);
    show('safeReviewEmpty',items.length===0);
    $('safeReviewEmpty').textContent=empty;
    show('safeReviewPager',items.length>pageSize);
    $('safeReviewPageLabel').textContent=`${start+1}–${end} из ${items.length}`;
    $('safeReviewPrev').disabled=start===0;
    $('safeReviewNext').disabled=end===items.length;
  }
  function refreshExportPreview() {
    const enabled=open && Boolean(plan?.approved.sheets.length);
    show('previewViews',enabled);
    const active=enabled && exportActive();
    $('step4').classList.toggle('export-preview',active);
    show('previewExportSheet',active);
    if(!active) {ui.setExportPreview(null);return;}
    const sheets=plan.recovery.sheets;
    if(!sheets.some(item=>item.sheet===exportSheet)) exportSheet=sheets[0].sheet;
    const previewSelect=$('previewExportSheet');
    previewSelect.innerHTML=sheets.map(item=>`<option value="${esc(item.sheet)}">${esc(item.outputSheet)} · ${esc(item.sheet)}</option>`).join('');
    previewSelect.value=exportSheet;
    const sheet=sheets.find(item=>item.sheet===exportSheet);
    const {state}=snapshot.sheets.find(item=>item.state.name===sheet.sheet);
    const values=new Map(), headers=new Map(), cols=new Set();
    let headerRow;
    for(const entry of sheet.original) {
      const {r,c}=SafePlan.position(entry.output);
      const value=display({type:entry.publishedType,value:entry.published});
      cols.add(c);
      if(state.mode==='table' && SafePlan.position(entry.address).r===state.an.headerRow) {
        headers.set(c,value);
        headerRow=r;
      }
      if(!values.has(r)) values.set(r,new Map());
      values.get(r).set(c,value);
    }
    const rows=[...values.keys()].filter(r=>r!==headerRow);
    const columns=[...cols].sort((a,b)=>a-b).map(c=>({
      c,label:headers.get(c)||window.Anon.colLetter(c)
    }));
    ui.setExportPreview({rows,columns,values,grid:state.grid});
  }
  function resetRules() {
    selection.clear();rangeTexts.clear();ranges.clear();invalidRanges.clear();rules.clear();
    expanded='';reviewPage=cellPage=0;
  }
  function showVerificationError(error,prepared) {
    if(!error.findings) {status(error.message);return;}
    const {count,cells}=error.findings;
    status('Скачивание заблокировано. Совпадений в ячейках: '+count+
      (count>cells.length?'. Показаны первые '+cells.length+'.':'.'));
    const sheets=new Map(prepared.recovery.sheets.map(sheet=>[sheet.outputSheet,sheet]));
    const relevant=new Map();
    for(const hit of cells) {
      if(!relevant.has(hit.outputName)) relevant.set(hit.outputName,new Set());
      relevant.get(hit.outputName).add(hit.address);
    }
    const addresses=new Map();
    for(const [outputName,locations] of relevant) {
      const sheet=sheets.get(outputName);
      addresses.set(outputName,new Map(sheet?.original.filter(entry=>locations.has(entry.output))
        .map(entry=>[entry.output,entry.address])));
    }
    list('aiVerificationCells',cells,hit=>{
      const sheet=sheets.get(hit.outputName);
      const address=addresses.get(hit.outputName).get(hit.address);
      const location=sheet&&address?'«'+sheet.sheet+'» · '+address:hit.outputName+' · '+hit.address;
      if(hit.kind==='control') return location+' — найдено обязательное контрольное значение.';
      const source=prepared.originals.get(hit.original);
      return location+' — найдено исходное текстовое значение'+
        (source?' из «'+source.sheet+'» · '+source.address:'')+'.';
    });
    show('aiVerificationDetails',true);
  }
  function renderPlan(redraw=true) {
    invalidate();
    $('safeKeepConfirm').checked=$('safeExcludeConfirm').checked=false;
    if([...invalidRanges].some(id=>selected.has(id))) {
      plan=null;show('safeKeepReview',false);show('safeExcludeReview',false);
      show('safeReviewTableWrap',false);show('safeReviewPager',false);show('safeReviewEmpty',false);
      refreshExportPreview();
      $('safeScope').textContent='';
      status('Исправьте диапазон выбранного листа.');
      sync();
      return;
    }
    plan=SafePlan.build(snapshot,selected,ranges,rules);
    show('safeKeepReview',plan.retained.length>0);
    show('safeExcludeReview',plan.formulas.length+plan.unsupported.length>0);
    if(redraw) renderReview();
    refreshExportPreview();
    $('safeExcludeCount').textContent='Исключаемые формулы: '+plan.formulas.length+' · неподдерживаемые ячейки: '+plan.unsupported.length;
    $('safeScope').textContent='Листов в XLSX: '+plan.approved.sheets.length+' · ячеек: '+
      plan.approved.sheets.reduce((sum,sheet)=>sum+sheet.cells.length,0);
    status(plan.headers.some(header=>header.action==='custom'&&!header.after.value.trim())
      ?'Заполните своё название на вкладке «Заголовки».'
      :plan.approved.sheets.length?'Проверьте состав выгрузки и введите пароль.':'Выберите лист с включаемыми значениями.');
    sync();
  }
  function renderSheets() {
    const content=document.createDocumentFragment();
    for(const {state,worksheet,included} of snapshot.sheets) {
      const block=document.createElement('div'), label=document.createElement('label'), box=document.createElement('input');
      const range=document.createElement('input');
      block.className='ai-sheet-scope';
      box.type='checkbox';
      box.checked=selected.has(worksheet.id);
      box.disabled=worksheet.state!=='visible'||!included;
      range.disabled=!box.checked;
      range.type='text';
      range.placeholder='Весь лист';
      range.value=rangeTexts.get(worksheet.id)||'';
      range.setAttribute('aria-invalid',String(invalidRanges.has(worksheet.id)));
      range.setAttribute('aria-label','Диапазон листа '+state.name);
      label.className='chk';
      label.append(box,document.createTextNode(state.name+(worksheet.state!=='visible'?' · скрыт, исключён':!included?' · исключён общей настройкой':'')));
      box.onchange=()=>{
        selection.set(worksheet.id,box.checked);
        if(box.checked) selected.add(worksheet.id);else selected.delete(worksheet.id);
        range.disabled=!box.checked;
        renderPlan();
      };
      range.oninput=()=>{
        rangeTexts.set(worksheet.id,range.value);
        try {
          ranges.set(worksheet.id,SafePlan.parseRange(range.value));
          invalidRanges.delete(worksheet.id);
        } catch {invalidRanges.add(worksheet.id);}
        range.setAttribute('aria-invalid',String(invalidRanges.has(worksheet.id)));
        renderPlan();
      };
      block.append(label);
      if(!box.disabled) block.append(range);
      content.append(block);
    }
    $('safeSheets').replaceChildren(content);
  }
  function clearSnapshot() {
    snapshot=null;plan=null;invalidate();sync();
    $('safeKeepConfirm').checked=$('safeExcludeConfirm').checked=false;
    $('safePassword').value='';
    show('safeReview',false);
    refreshExportPreview();
    status('');
  }
  window.addEventListener('redact-invalidated',clearSnapshot);
  function setOpen(visible) {
    open=visible;
    show('modeSafe',visible);
    exportButton.setAttribute('aria-expanded',String(visible));
    exportButton.classList.toggle('primary',visible);
    exportButton.classList.toggle('ghost',!visible);
    refreshExportPreview();
  }
  window.addEventListener('redact-file-reset',()=>{
    setOpen(false);
    resetRules();
    profileRevision++;
    $('safeProfileInfo').textContent='';
    document.querySelector('[name=previewView][value=shared]').checked=true;
    document.querySelector('[name=safeReviewTab][value=data]').checked=true;
    $('safeOnlyOriginalHeaders').checked=false;
    exportSheet='';
    $('safeSecrets').value='';
  });
  window.addEventListener('redact-snapshot',()=>{
    if(open) startReview();
  });
  function startReview() {
    clearSnapshot();
    if(!open) return;
    snapshot=window.RedactUI.exportSnapshot();
    if(!snapshot) {status('Для выгрузки в XLSX загрузите книгу Excel и дождитесь предпросмотра.');return;}
    selected.clear();
    for(const {worksheet,included} of snapshot.sheets)
      if(included && worksheet.state==='visible' && selection.get(worksheet.id)!==false) selected.add(worksheet.id);
    renderSheets();renderPlan();show('safeReview',true);
  }
  exportButton.onclick=()=>{
    setOpen(!open);
    if(!open) return;
    window.RedactUI.ensurePreview();
    if(!snapshot) startReview();
    panel.scrollIntoView({block:'start'});
  };
  for(const field of document.querySelectorAll('[name=safeReviewTab],#safeOnlyOriginalHeaders')) field.onchange=()=>{
    reviewPage=0;expanded='';cellPage=0;
    if(plan) renderReview();
  };
  $('safeReviewPrev').onclick=()=>{reviewPage--;renderReview();};
  $('safeReviewNext').onclick=()=>{reviewPage++;renderReview();};
  $('safeGoTotals').onclick=()=>{
    $('keepTotals').scrollIntoView({block:'center'});
    $('keepTotals').focus({preventScroll:true});
  };
  $('safeSaveProfile').onclick=()=>$('btnSaveProfile').click();
  for(const field of document.querySelectorAll('[name=previewView]')) field.onchange=refreshExportPreview;
  $('previewExportSheet').onchange=()=>{
    exportSheet=$('previewExportSheet').value;
    refreshExportPreview();
  };
  $('safeReviewTable').oninput=event=>{
    const field=event.target;
    if(field.dataset.change!=='header-text') return;
    const {sheet,value:column}=field.dataset;
    const value=field.value.trim();
    ruleFor(Number(sheet)).headers.set(column,{action:'custom',value});
    field.closest('tr').lastElementChild.textContent=value;
    renderPlan(false);
  };
  $('safeReviewTable').onchange=event=>{
    const field=event.target;
    const {change,sheet,value:column}=field.dataset;
    if(!change || change==='header-text') return;
    const rule=ruleFor(Number(sheet));
    if(change==='column') {
      if(field.value==='exclude') rule.columns.add(column);
    } else if(change==='header') {
      if(field.value==='keep') rule.headers.delete(column);
      else if(field.value==='neutral') rule.headers.set(column,{action:'neutral',value:''});
      else {
        $('safeOnlyOriginalHeaders').checked=false;
        rule.headers.set(column,{action:'custom',value:''});
      }
    }
    renderPlan();
    if(change==='header' && field.value==='custom')
      $('safeReviewTable').querySelector(`[data-change="header-text"][data-sheet="${sheet}"][data-value="${column}"]`)?.focus();
  };
  $('safeReviewTable').onclick=event=>{
    const button=event.target.closest('button[data-op]');
    if(!button) return;
    const {op,sheet,value}=button.dataset, id=Number(sheet);
    const {state}=snapshot.sheets.find(({worksheet})=>worksheet.id===id);
    if(op==='expand') {
      expanded=expanded===value?'':value;cellPage=0;renderReview();return;
    }
    if(op==='cells-prev'||op==='cells-next') {
      cellPage+=op==='cells-prev'?-1:1;renderReview();return;
    }
    if(op==='source'||op==='column-settings') {
      if(op==='source') {
        document.querySelector('[name=previewView][value=shared]').checked=true;
        refreshExportPreview();
      }
      ui.showSource(state.name,value,op==='column-settings'?value:undefined);
      return;
    }
    const rule=ruleFor(id);
    if(op==='exclude-marked') {
      const marked=button.closest('.review-cells').querySelectorAll('input:checked');
      if(!marked.length) {status('Отметьте ячейки, которые нужно исключить.');return;}
      for(const field of marked) rule.cells.add(field.value);
    }
    if(op==='exclude-cell') rule.cells.add(value);
    if(op==='restore-cell') rule.cells.delete(value);
    if(op==='restore-column') rule.columns.delete(value);
    renderPlan();
  };
  async function digest(bytes) {
    return [...new Uint8Array(await crypto.subtle.digest('SHA-256',bytes))]
      .map(byte=>byte.toString(16).padStart(2,'0')).join('');
  }
  function layoutDigest(state) {
    const columns=state.mode==='table'?state.an.columns.map(({letter,name})=>[letter,name]):[];
    return digest(new TextEncoder().encode(JSON.stringify([state.name,state.mode,state.an.headerRow,columns])));
  }
  async function saveProfile() {
    const sheets=ui.profileSheets(), file=ui.sourceFile();
    if(!sheets.length || (!selection.size&&!rangeTexts.size&&!rules.size)) return;
    if(invalidRanges.size) throw Error('Исправьте диапазоны выгрузки для ИИ.');
    const settings=await Promise.all(sheets.map(async ({state,worksheet})=>{
      const id=worksheet.id, rule=rules.get(id);
      const output={selected:selection.get(id),range:rangeTexts.get(id),
        columns:[...(rule?.columns||[])],headers:[...(rule?.headers||[])],cells:[...(rule?.cells||[])]};
      output.layout=await layoutDigest(state);
      return output;
    }));
    const source=settings.some(item=>item.cells.length)&&file?await digest(await file.arrayBuffer()):undefined;
    return {version:1,sheets:settings,source};
  }
  async function loadProfile(profile) {
    const revision=++profileRevision, file=ui.sourceFile(), sheets=ui.profileSheets();
    resetRules();
    $('safeProfileInfo').textContent='';
    if(!profile) {if(open) startReview();return;}
    if(profile.version!==1||!Array.isArray(profile.sheets)||profile.sheets.length!==sheets.length) {
      $('safeProfileInfo').textContent='Настройки для ИИ пропущены: структура книги или версия профиля отличается.';
      if(open) startReview();
      return;
    }
    const layouts=await Promise.all(sheets.map(({state})=>layoutDigest(state)));
    const exact=Boolean(profile.source && file && profile.source===await digest(await file.arrayBuffer()));
    if(revision!==profileRevision||file!==ui.sourceFile()) return;
    let skipped=0, skippedCells=0;
    for(const [index,{worksheet}] of sheets.entries()) {
      const item=profile.sheets[index];
      if(item?.layout!==layouts[index]) {skipped++;continue;}
      const id=worksheet.id;
      const rule=ruleFor(id);
      if(typeof item.selected==='boolean') selection.set(id,item.selected);
      if(typeof item.range==='string') {
        try {
          ranges.set(id,SafePlan.parseRange(item.range));
          rangeTexts.set(id,item.range);
        } catch {skipped++;}
      }
      if(Array.isArray(item.columns)) for(const column of item.columns) {
        if(typeof column==='string' && SafePlan.position(column+'1')) rule.columns.add(column);
      }
      if(Array.isArray(item.headers)) for(const pair of item.headers) {
        if(!Array.isArray(pair)) continue;
        const [column,header]=pair;
        if(typeof column!=='string'||!SafePlan.position(column+'1')) continue;
        if(header?.action==='neutral') rule.headers.set(column,{action:'neutral',value:''});
        if(header?.action==='custom'&&typeof header.value==='string'&&header.value.length<=32767)
          rule.headers.set(column,{action:'custom',value:header.value.trim()});
      }
      if(Array.isArray(item.cells)) {
        if(exact) for(const address of item.cells) {
          if(typeof address==='string'&&SafePlan.position(address)) rule.cells.add(address);
        }
        else skippedCells+=item.cells.length;
      }
    }
    $('safeProfileInfo').textContent=['Настройки выгрузки для ИИ загружены.',
      skipped?'Часть правил пропущена: структура не совпадает.':'',
      skippedCells?'Исключения по адресам пропущены: исходный файл отличается.':''].filter(Boolean).join(' ');
    if(open) {ui.ensurePreview();startReview();}
  }
  window.RedactAI={saveProfile,loadProfile};
  for(const id of ['safeKeepConfirm','safeExcludeConfirm','safeSecrets','safePassword']) {
    $(id).addEventListener('input',()=>{invalidate();sync();status('Подготовьте файлы после проверки настроек.');});
  }
  $('safeBuild').onclick=async()=>{
    if($('safeBuild').disabled) return;
    invalidate();
    const turn=revision, prepared=plan;
    const secrets=$('safeSecrets').value.split(/\r?\n/).map(x=>x.trim()).filter(Boolean);
    const password=$('safePassword').value;
    preparing=true;sync();status('Проверяем готовый XLSX…');
    try {
      const bytes=await SafeXlsx.write(prepared.approved);
      await SafeXlsx.verify(bytes,prepared.approved,secrets,[...prepared.originals.keys()],prepared.transformedDates);
      if(turn!==revision) return;
      const key=await SafeKey.seal(prepared.recovery,bytes,password);
      RedactLimits.checkFile(new Blob([key]).size);
      if(turn!==revision) return;
      exported={bytes,key};
      $('safeSave').disabled=$('safeSaveKey').disabled=false;
      status('Проверка пройдена. Скачайте XLSX и отдельный ключ.');
    } catch(error) {
      if(turn===revision) showVerificationError(error,prepared);
    } finally {
      if(turn===revision) {preparing=false;sync();}
    }
  };
  $('safeSave').onclick=()=>exported && download(new Blob([exported.bytes]),'Export.xlsx');
  $('safeSaveKey').onclick=()=>exported && download(new Blob([exported.key]),'Export.redactkey');
  async function read(file) {
    if(!file) throw new Error('Выберите файл');
    RedactLimits.checkFile(file.size);
    return file.arrayBuffer();
  }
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
      const recovered=await SafeKey.open(keyText,bytes,pass);
      const records=SafePlan.recoverySheets(recovered);
      if(recovered.version===2) await SafeXlsx.verify(new Uint8Array(bytes), {
        sheets:records.map(record=>({outputName:record.outputSheet,cells:record.original.map(entry=>({
          address:entry.output,type:entry.publishedType,value:entry.published
        }))}))
      });
      const restored=new ExcelJS.Workbook();
      for(const record of records) {
        const sheet=restored.addWorksheet(record.sheet);
        for(const entry of record.original)
          sheet.getCell(entry.address).value=entry.type==='date'?new Date(entry.value):entry.value;
      }
      const data=await restored.xlsx.writeBuffer();
      if(file!==$('safeReturn').files[0] || keyFile!==$('safeKeyFile').files[0] || pass!==$('safeUnlock').value) return;
      download(new Blob([data]),'Restored.xlsx');
      msg.textContent='Выбранные значения восстановлены.';
    } catch {msg.textContent='Проверьте пароль, ключ и соответствие файла исходной выгрузке.';}
  };
})();
