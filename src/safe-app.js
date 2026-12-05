/* Offline XLSX workflow. Each edit invalidates any pending result. */
(() => {
  const { $, download } = window.RedactUI;
  function status(text) {
    const hasExport=!$('safeExport').classList.contains('hidden');
    $('safeStatus').textContent=hasExport?'':text;
    $('aiExportStatus').textContent=hasExport?text:'';
  }
  let revision = 0, book, state, plan, exported;
  const choices=new WeakMap(), areaSettings=new WeakMap();
  const areaFields=['safeRange','safeExclude','safeText','safeValues','safeSecrets'];
  let loading=false, areaMode, open=false;
  function saveArea() {
    if(!state || !areaMode) return;
    if(!areaSettings.has(state)) areaSettings.set(state,{});
    areaSettings.get(state)[areaMode]=Object.fromEntries(areaFields.map(id=>[id,$(id).value]));
  }
  let previewRows=[], tableRows=[], previewColumns=[], visibleRows=[], offset=0;
  const needsReview=([,before,after,dest])=>!dest || before!==after;
  function refreshPreviewRows() {
    const table=state.mode==='table';
    visibleRows=table?tableRows:previewRows;
    if($('aiOnlyChanged').checked) {
      visibleRows=table?tableRows.filter(([,entries])=>[...entries.values()].some(needsReview)):
        previewRows.filter(needsReview);
    }
    offset=0;
    renderRows();
  }
  $('aiOnlyChanged').onchange=refreshPreviewRows;
  function previewStats(lines) {
    let changed=0, kept=0, excluded=0, pending=0;
    for(const entry of lines) {
      if(entry[3]) {
        if(needsReview(entry)) changed++;
        else kept++;
      } else if(entry[2]==='Исключено') excluded++;
      else pending++;
    }
    const format=value=>value.toLocaleString('ru-RU');
    const parts=['Ячеек к выгрузке: '+format(changed+kept),
      'заменено: '+format(changed),'без изменений: '+format(kept),'исключено: '+format(excluded)];
    if(pending) parts.push('требуют решения: '+format(pending));
    $('aiPreviewStats').textContent=parts.join(' · ');
    show('aiLegendExcluded',excluded>0);
  }
  function arrangePreview(lines) {
    previewRows=lines;
    const table=state.mode==='table';
    const head=$('aiPreviewHead');
    head.replaceChildren();
    const headers=new Map();
    if(table) {
      const byRow=new Map(), used=new Set();
      for(const entry of lines) {
        const {row,col}=position(entry[0]);
        used.add(col);
        if(row===state.an.headerRow) { headers.set(col,entry); continue; }
        if(!byRow.has(row)) byRow.set(row,new Map());
        byRow.get(row).set(col,entry);
      }
      tableRows=[...byRow]; previewColumns=state.an.columns.filter(c=>used.has(c.c));
    }
    const names=table?['Строка',...previewColumns.map(c=>{
      const header=headers.get(c.c);
      return c.letter+' · '+c.name+(header?.[3] && header[2]!==c.name?' → '+header[2]:'');
    })]:['Ячейка','Было','Стало','В выгрузке'];
    for(const name of names) {const th=document.createElement('th');th.textContent=name;head.append(th);}
    $('aiPreviewTitle').textContent=(table?'Предпросмотр таблицы':'Предпросмотр свободного листа')+' · '+state.name;
  }
  function tablePreviewRow(number,entries) {
    const row=document.createElement('tr');
    const index=row.insertCell();
    index.className='rownum'; index.textContent=number;
    for(const col of previewColumns) {
      const td=row.insertCell(), entry=entries.get(col.c);
      if(!entry) continue;
      const [src,before,after,dest]=entry;
      td.title=dest?src+' → '+dest:src;
      if(dest && before!==after) {
        const pair=document.createElement('div');pair.className='pair';
        const old=document.createElement('span'), next=document.createElement('span');
        old.className='rv rv-detected'; next.className='rv rv-token';
        old.title=old.textContent=before; next.title=after; next.textContent='→ '+after;
        pair.append(old,next);td.append(pair);
      } else {
        td.textContent=after;
        if(!dest) td.classList.add('muted');
      }
    }
    return row;
  }
  const pageSize=25;
  const show=(id,visible)=>$(id).classList.toggle('hidden',!visible);
  function renderRows() {
    const body=document.createDocumentFragment();
    const table=state.mode==='table', count=visibleRows.length;
    if(table) for(const [number,entries] of visibleRows.slice(offset,offset+pageSize)) body.append(tablePreviewRow(number,entries));
    else for(const [src,before,after,dest] of visibleRows.slice(offset,offset+pageSize)) {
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
    $('safeCount').textContent=count ? (table?'Строки ':'Ячейки ')+(offset+1)+'–'+Math.min(offset+pageSize,count)+' из '+count : ($('aiOnlyChanged').checked?'Изменений и замечаний нет':'Диапазон пуст');
    show('safePrev',offset>0); show('safeNext',offset+pageSize<count);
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
    previewRows=[]; tableRows=[]; previewColumns=[]; visibleRows=[]; offset=0; $('safeRows').replaceChildren();
    show('safeResult',false);
    for (const id of ['safeBuild','safeSave','safeSaveKey']) $(id).disabled = true;
    status($('safeExport').classList.contains('hidden')?'':'Выберите действия и нажмите «Показать предпросмотр».');
  }
  for (const id of ['safeRange','safeText','safeValues','safeSecrets','safeExclude'])
    $(id).addEventListener($(id).tagName==='SELECT'?'change':'input', reset);

  $('safePassword').addEventListener('input', () => {
    revision++;
    exported = null;
    $('safeSave').disabled = $('safeSaveKey').disabled = true;
    $('safeBuild').disabled = !plan;
    if(plan) status('Нажмите «Проверить и подготовить файлы», чтобы открыть скачивание.');
  });
  async function read(file) {
    if (!file) throw new Error('Выберите файл');
    RedactLimits.checkFile(file.size);
    return file.arrayBuffer();
  }
  function refresh() {
    saveArea(); areaMode=null; reset(); $('aiRulesInfo').textContent='';
    const ai=open;
    show('modeSafe',ai);
    $('btnAIExport').setAttribute('aria-expanded',String(ai));
    state=loading?null:window.RedactUI.currentSheet();
    book=window.RedactUI.currentBook();
    const supported=book && /\.xlsx$/i.test(window.RedactUI.currentFile());
    const sheet=book?.getWorksheet(state?.name);
    const visible=sheet && (!sheet.state || sheet.state==='visible');
    $('btnAIExport').disabled=!supported;
    $('btnAIExport').title=supported?'Подготовить выгрузку выбранного листа с отдельным ключом':'Для выгрузки в ИИ откройте XLSX';
    show('safeExport',Boolean(state && ai && supported && visible));
    status(ai && state && supported && visible?'Выберите действия и нажмите «Показать предпросмотр».':'');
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
    show('aiArea',!table); show('aiTable',table); show('aiFree',!table);
    if(!table) return;
    if(!choices.has(state)) choices.set(state,new Map());
    const rules=choices.get(state), body=$('aiColumns');
    body.replaceChildren();
    for(const column of state.an.columns) {
      if(!column.nonEmpty && !sheet.getCell(state.an.headerRow,column.c).value) continue;
      const row=body.insertRow(), cfg=state.cols[column.c];
      const name=row.insertCell(), letter=document.createElement('b');
      name.className='colname'; letter.textContent=column.letter;
      name.append(letter,document.createTextNode(column.name));
      row.insertCell().textContent=window.Anon.TYPE_NAMES[column.detected] || 'Текст';
      const examples=row.insertCell(); examples.className='samples';
      for(const value of column.samples) {
        const sample=document.createElement('span');
        sample.title=sample.textContent=window.RedactUI.fmt(value);
        examples.append(sample);
      }
      const select=document.createElement('select');
      select.setAttribute('aria-label','Действие для '+column.name);
      if(['scale','shift','noise','round','smart'].includes(cfg?.method)) select.title='Для внутреннего метода требуется отдельное действие в режиме для ИИ';
      select.add(new Option('Выберите действие',''));
      for(const [key,label] of [['alias','Заменить псевдонимом'],['skip','Исключить'],['keep','Оставить исходные значения']])
        select.add(new Option(label,key));
      const saved=rules.get(column.c);
      if(saved && saved.method===cfg?.method) select.value=saved.action;
      const heading=row.insertCell();
      heading.className='ai-heading';
      const header=document.createElement('select'), label=document.createElement('input');
      header.setAttribute('aria-label','Заголовок для '+column.name);
      header.add(new Option('Нейтральный заголовок','neutral'));
      header.add(new Option('Оставить исходный','keep'));
      header.add(new Option('Задать свой','custom'));
      header.value=saved?.header || 'neutral';
      label.type='text';
      label.maxLength=120;
      label.value=saved?.label || '';
      label.placeholder='Название для выгрузки';
      label.setAttribute('aria-label','Новое название для '+column.name);
      const sync=()=>{
        row.classList.toggle('active',['alias','skip'].includes(select.value));
        header.disabled=label.disabled=select.value==='skip';
        label.classList.toggle('hidden',header.value!=='custom' || header.disabled);
        rules.set(column.c,{method:cfg?.method,action:select.value,header:header.value,label:label.value});
      };
      for(const field of [select,header,label]) field.onchange=()=>{sync();reset();};
      label.oninput=label.onchange;
      select.dataset.column=column.c;
      select.syncRule=sync;
      row.insertBefore(document.createElement('td'),heading).append(select);
      heading.append(header,label);
      sync();
    }
  }
  function selectRules(getAction, restored) {
    const columns=new Map(state.an.columns.map(col=>[col.c,col]));
    for(const select of $('aiColumns').querySelectorAll('select[data-column]')) {
      const c=Number(select.dataset.column);
      select.value=getAction(columns.get(c));
      if(restored) {
        const rule=restored.get(c);
        select.closest('tr').querySelector('.ai-heading select').value=rule?.header || 'neutral';
        select.closest('tr').querySelector('.ai-heading input').value=rule?.label || '';
      }
      select.syncRule();
    }
    reset();
  }
  function sourceValue(cell) {
    const parsed=state.grid.rows[cell.row]?.[cell.col];
    return parsed?.rich && !parsed.f ? parsed.v : cell.value;
  }
  function valueType(value) {
    if(value==null) return 'blank';
    if(value instanceof Date && Number.isFinite(value.getTime())) return 'date';
    if(typeof value==='number' && Number.isFinite(value)) return 'number';
    if(typeof value==='string' || typeof value==='boolean') return typeof value;
    return 'unsupported';
  }
  const analyticalHeader=/^(?:сумма(?: долга| задолженности| оплаты)?|задолженность|остаток|дата(?: отч[её]та| оплаты| платежа| поставки| документа)?|дни просрочки|просрочка, дни|количество|ставка|ставка, %|срок оплаты|просрочен)$/iu;
  const identityHeader=/^(?:контрагент|организация|клиент|покупатель|поставщик|дебитор|кредитор|инн(?: ?контрагента)?|код (?:контрагента|клиента|договора)|номер договора|фио)$/iu;

  function applyInternalRules() {
    const proposed=new Map();
    const pending=[];
    for(const col of state.an.columns) {
      const cfg=state.cols[col.c];
      const method=cfg?.method;
      const action=method==='clear'?'skip':
        window.Anon.DICT_METHODS.has(method)?'alias':'';
      if(!action) pending.push(col.name);
      proposed.set(col.c,{action,header:analyticalHeader.test(col.name)||identityHeader.test(col.name)?'keep':'neutral'});
    }
    selectRules(col=>proposed.get(col.c).action,proposed);
    $('aiRulesInfo').textContent=pending.length
      ? 'Выберите действие для оставшихся столбцов или нажмите «Подобрать методы». Исходные значения передаются только по явному правилу для ИИ.'
      : 'Перенесены исключения и методы замены идентификаторов. Проверьте результат.';
    $('safePreview').click();
  }
  function quickStart() {
    const sheet=book.getWorksheet(state.name);
    const table=state.mode==='table';
    const typesByColumn=new Map(), unsupportedCells=[];
    sheet.eachRow((row,r)=>{
      if(row.hidden || (table && r<state.an.headerRow)) return;
      row.eachCell(cell=>{
        if(sheet.getColumn(cell.col).hidden || (cell.isMerged && cell.master!==cell)) return;
        const type=valueType(sourceValue(cell));
        if(type==='unsupported') unsupportedCells.push(cell.address);
        if(table && (r!==state.an.headerRow || type==='unsupported') && type!=='blank') {
          if(!typesByColumn.has(cell.col)) typesByColumn.set(cell.col,new Set());
          typesByColumn.get(cell.col).add(type);
        }
      });
    });
    const details=[];
    if(table) {
      const proposed=new Map(), kept=[], skipped=[];
      for(const col of state.an.columns) {
        const types=typesByColumn.get(col.c);
        const analytical=analyticalHeader.test(col.name);
        const action=types?.has('unsupported')?'skip':
          analytical && types?.size && [...types].every(type=>['number','date','boolean'].includes(type))?'keep':'alias';
        if(action==='keep') kept.push(col.name);
        if(action==='skip') skipped.push(col.name);
        proposed.set(col.c,{action,header:analytical || identityHeader.test(col.name)?'keep':'neutral'});
      }
      selectRules(c=>proposed.get(c.c).action,proposed);
      if(kept.length) details.push('Исходные значения попадут в XLSX: '+kept.join(', ')+'.');
      if(skipped.length) details.push('Столбцы с формулами или неподдерживаемыми значениями исключены: '+skipped.join(', ')+'.');
    } else {
      const excluded=new Set($('safeExclude').value.toUpperCase().split(/[\s,;]+/).filter(Boolean));
      for(const address of unsupportedCells) excluded.add(address);
      $('safeExclude').value=[...excluded].join(', ');
      $('safeText').value='alias';
      $('safeValues').value='skip';
      reset();
      details.push('Текст заменён псевдонимами. Числа, даты и логические значения исключены.');
      if(unsupportedCells.length) details.push('Формулы и неподдерживаемые ячейки добавлены в исключения.');
    }
    $('aiRulesInfo').textContent=['Правила готовы. Проверьте предпросмотр.',...details].join(' ');
    $('safePreview').click();
  }
  function preset(name) {
    if(state.mode==='table') {
      selectRules(()=>name==='reset'?'':'alias');
    } else {
      $('safeText').value=name==='reset'?'':'alias';
      $('safeValues').value=name==='all'?'skip':'';
      reset();
    }
    const messages={
      reset:'Выбор методов сброшен.',
      all:state.mode==='table'?'Всем столбцам назначены псевдонимы. Проверьте предпросмотр.':'Текст заменяется псевдонимами. Числа, даты и логические значения исключены.'
    };
    $('aiRulesInfo').textContent=messages[name];
  }
  $('aiSuggest').onclick=quickStart;
  $('aiAll').onclick=()=>preset('all');
  $('aiReset').onclick=()=>preset('reset');

  // A profile describes one sheet layout. Do not write headers, samples or control words.
  async function layoutSignature(columns) {
    const description=JSON.stringify(columns.map(c=>[c.c,c.name]));
    const bytes=await crypto.subtle.digest('SHA-256',new TextEncoder().encode(description));
    return Array.from(new Uint8Array(bytes),b=>b.toString(16).padStart(2,'0')).join('');
  }
  $('aiSaveProfile').onclick=async()=>{
    const current=state;
    try {
      const table=state.mode==='table';
      const profile={format:'redact-ai-settings',version:3,mode:state.mode};
      if(table) {
        profile.header=state.an.headerRow;
        profile.actions=[...choices.get(state)].map(([c,rule])=>
          [c,rule.action,rule.header,rule.header==='custom'?rule.label:'']);
        profile.layout=await layoutSignature(state.an.columns);
      } else {
        profile.range=$('safeRange').value; profile.exclude=$('safeExclude').value;
        profile.text=$('safeText').value; profile.values=$('safeValues').value;
      }
      if(state!==current) return;
      download(new Blob([JSON.stringify(profile,null,2)],{type:'application/json'}),'Redact_AI_settings.json');
      $('aiRulesInfo').textContent='Настройки текущего листа сохранены. Контрольные слова и пароль в файл не входят.';
    } catch { $('aiRulesInfo').textContent='Не удалось сохранить настройки.'; }
  };
  $('aiLoadProfile').onchange=async e=>{
    const file=e.target.files[0], current=state, currentRevision=revision;
    e.target.value='';
    if(!file) return;
    try {
      if(file.size>2*1024*1024) throw Error();
      const p=JSON.parse(await file.text());
      if(p?.format!=='redact-ai-settings'||![1,2,3].includes(p.version)||!['table','free'].includes(p.mode)) throw Error();
      if(p.mode==='free' || p.version===1) {
      if(typeof p.range!=='string'||typeof p.exclude!=='string') throw Error();
      const bounds=p.range.trim().toUpperCase().split(':');
      if(bounds.length>2) throw Error();
      const from=position(bounds[0]), to=position(bounds.at(-1));
      if(from.row>to.row||from.col>to.col) throw Error();
      RedactLimits.checkGrid(to.row-from.row+1,to.col-from.col+1);
      for(const token of p.exclude.trim().toUpperCase().split(/[\s,;]+/).filter(Boolean)) position(token);
      }
      let actions;
      if(p.mode==='table') {
        if(!Number.isInteger(p.header)||p.header<1||p.header>current.grid.maxRow||!Array.isArray(p.actions)) throw Error();
        const bounds=book.getWorksheet(current.name).dimensions;
        const full=address(p.header,bounds.left)+':'+address(bounds.bottom,bounds.right);
        if(p.version===1 && (p.exclude.trim() || p.range.toUpperCase()!==full.toUpperCase())) throw new Error('В профиле ограничен диапазон. Используйте свободный лист или сохраните новые правила столбцов.');
        const columns=window.Anon.analyze(current.grid,p.header).columns;
        if(await layoutSignature(columns)!==p.layout) throw new Error('Заголовки или порядок столбцов отличаются от сохранённых.');
        actions=new Map();
        const valid=new Set(columns.map(c=>c.c));
        for(const [c,action,header,label] of p.actions) {
          if(!valid.has(c)||actions.has(c)||!['','skip','keep','alias'].includes(action)) throw Error();
          if(p.version===3 && (!['neutral','keep','custom'].includes(header)||typeof label!=='string'||label.length>120)) throw Error();
          actions.set(c,{action,header:p.version===3?header:action==='keep'?'keep':'neutral',label:p.version===3?label:''});
        }
      } else if(!['','skip','alias'].includes(p.text)||!['','skip','keep'].includes(p.values)) throw Error();
      if(state!==current || revision!==currentRevision) return;
      if(state.mode!==p.mode) document.querySelector('input[name=sheetMode][value='+p.mode+']').click();
      if(p.mode==='table') {
        if(state.an.headerRow!==p.header) {
          $('headerRow').value=p.header;
          $('headerRow').dispatchEvent(new Event('change'));
        }
        selectRules(c=>actions.get(c.c)?.action||'',actions);
      } else { $('safeText').value=p.text; $('safeValues').value=p.values; }
      if(p.mode==='free') { $('safeRange').value=p.range; $('safeExclude').value=p.exclude; }
      reset();
      $('aiRulesInfo').textContent='Настройки применены к текущему листу. Проверьте предпросмотр.';
    } catch(err) {
      $('aiRulesInfo').textContent=/^(Заголовки|В профиле)/.test(err.message)?err.message:'Не удалось применить файл настроек для ИИ. Проверьте формат и диапазон.';
    }
  };
  window.addEventListener('redact-loading',()=>{
    loading=true;open=false;areaMode=null;book=state=null;show('modeSafe',false);show('safeExport',false);reset();show('safeSettings',false);
    for(const id of ['safePassword','safeExclude','safeSecrets']) $(id).value='';
  });
  window.addEventListener('redact-sheet',()=>{loading=false;refresh();});
  window.addEventListener('redact-config',()=>{
    if(open && !loading && state && state===window.RedactUI.currentSheet()) refresh();
  });
  $('btnAIExport').onclick=()=>{
    open=!open;
    refresh();
    if(open && areaMode) {
      if(state.mode==='table' && ![...choices.get(state).values()].some(rule=>rule.action)) {
        applyInternalRules();
      } else {
        $('safePreview').click();
      }
      $('safeSettings').scrollIntoView({block:'start'});
    }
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
      const sheet=book?.getWorksheet(state?.name);
      if(!sheet) throw new Error('Выберите видимый лист');
      if(state.mode==='table') suggestRange();
      const coords=$('safeRange').value.trim().toUpperCase().split(':');
      if(coords.length>2) throw new Error('Выберите один прямоугольный диапазон');
      const start=position(coords[0]), end=position(coords.at(-1));
      if(end.row<start.row || end.col<start.col) throw new Error('Проверьте границы диапазона');
      RedactLimits.checkGrid(end.row-start.row+1,end.col-start.col+1);
      const excludes=new Set((state.mode==='free'?$('safeExclude').value:'').toUpperCase().trim().split(/[\s,;]+/).filter(Boolean));
      for(const token of excludes) position(token);
      const alias=await SafeKey.pseudonyms();
      if(turn!==revision) return;
      const replaced=new Set();
      const cells=[], original=[], lines=[], secretSet=new Set($('safeSecrets').value.split(/\r?\n/).filter(Boolean));
      const values=$('safeValues').value, texts=$('safeText').value;
      const missing=new Set(), unsupported=new Set(), missingHeaders=new Set();
      const columnNames=new Map(state.an.columns.map(col=>[col.c,col.name]));
      for(let r=start.row;r<=end.row;r++) for(let c=start.col;c<=end.col;c++) {
        const cell=sheet.getCell(r,c), src=cell.address;
        if(cell.isMerged && cell.master!==cell) continue;
        const v=sourceValue(cell);
        const table=state.mode==='table';
        const rule=table?choices.get(state)?.get(c):null;
        const columnAction=rule?.action;
        const isHeader=table && r===state.an.headerRow;
        const replaceHeader=isHeader && rule?.header!=='keep';
        if(v==null && !(replaceHeader && columnAction && columnAction!=='skip')) continue;
        if(excludes.has(src)||sheet.getRow(r).hidden||sheet.getColumn(c).hidden) {
          lines.push([src,'','Исключено','']); continue;
        }
        if(table && (r<state.an.headerRow || columnAction==='skip')) {
          lines.push([src,'','Исключено','']);continue;
        }
        const type=valueType(v);
        if(type==='unsupported') {
          lines.push([src,'',table?'Исключите столбец: формула или неподдерживаемое значение':'Добавьте адрес в исключения (формула или неподдерживаемая ячейка)','']); unsupported.add(table?columnNames.get(c) || src:src);continue;
        }
        const action=columnAction || (state.mode==='table'?'':type==='string'?texts:values);
        if(!action) {missing.add(table?columnNames.get(c) || src:type==='string'?'Текст':'Числа, даты и логические значения'); lines.push([src,String(v),'Выберите действие','']);continue;}
        if(action==='skip'){lines.push([src,'','Исключено','']);continue;}
        const value=type==='date'?v.toISOString():v;
        if(replaceHeader && rule?.header==='custom' && !rule.label.trim()) {
          missingHeaders.add(columnNames.get(c) || src);
          lines.push([src,String(value),'Укажите новый заголовок','']);continue;
        }
        const out=replaceHeader
          ? (rule?.header==='custom'?rule.label.trim():'Столбец '+address(1,c).slice(0,-1))
          : !isHeader && action==='alias'?await alias(String(value)):value;
        if(turn!==revision) return;
        if((replaceHeader || (!isHeader && action==='alias')) && out!==value) replaced.add(value);
        const dst=address(r-start.row+1,c-start.col+1);
        cells.push({address:dst,type:replaceHeader || (!isHeader && action==='alias')?'string':type,value:out});
        original.push({address:src,output:dst,type,value,published:out});
        lines.push([src,value==null?'':String(value),String(out),dst]);
      }
      arrangePreview(lines); previewStats(lines); refreshPreviewRows(); show('safeResult',true);
      const describe=set=>[...set].slice(0,6).join(', ')+(set.size>6?' и ещё '+(set.size-6):'');
      const reasons=[];
      if(missing.size) reasons.push('Выберите действие: '+describe(missing)+'.');
      if(missingHeaders.size) reasons.push('Укажите новый заголовок: '+describe(missingHeaders)+'.');
      if(unsupported.size) reasons.push((state.mode==='table'?'Исключите столбцы с неподдерживаемыми ячейками: ':'Добавьте ячейки в исключения: ')+describe(unsupported)+'.');
      if(reasons.length) throw new Error(reasons.join(' ')+' Затем обновите предпросмотр.');
      if(!cells.length) throw new Error('Все ячейки исключены или пусты. Выберите данные для выгрузки.');
      plan={cells,records:{sheet:sheet.name,outputSheet:'Лист 1',original},secrets:[...secretSet],replaced};
      show('safeExport',true); $('safeBuild').disabled=false;
      status('Проверьте предпросмотр, введите пароль от 15 символов и нажмите «Проверить и подготовить файлы».');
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
