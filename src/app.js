
/* Интерфейс Redact (обезличивание таблиц). Логика замен — в engine.js (window.Anon). */
(function () {
  'use strict';
  const A = window.Anon;
  const F = window.RedactFree;
  const $ = id => document.getElementById(id);
  const icon = (name, cls = 'i') => `<svg class="${cls}" aria-hidden="true"><use href="#i-${name}"></use></svg>`;
  const KEY_SHEET = 'redact-key';
  const esc = s => String(s).replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));

  const S = {
    pending: null,    // настройки, загруженные до файла с данными
    loadNotes: [],    // что пришлось исправить в файле при чтении
    kind: null,       // 'xlsx' | 'csv'
    fileName: '',
    buffer: null,     // исходный файл — для записи результата в «чистую» копию книги
    wb: null,
    sheets: [],       // состояние каждого листа: { name, grid, an, cols, saved }
    sheetIndex: 0,    // текущий лист; grid, an и cols ниже — его же, для краткости
    grid: null,
    csv: null,        // { delim, decSep }
    an: null,
    cols: {},         // настройки текущего листа по номеру столбца
    result: null,
  };
  // «Свободные листы»: снятые типы и значения — общие для всех свободных листов книги
  const FS = { types: {}, skip: new Set() };

  $('appVersion').textContent = 'v' + A.VERSION;

  // ---------- Тема: системная по умолчанию, выбор пользователя запоминается ----------
  $('btnTheme').addEventListener('click', () => {
    const cur = document.documentElement.dataset.theme ||
      (window.matchMedia && matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
    const next = cur === 'dark' ? 'light' : 'dark';
    document.documentElement.dataset.theme = next;
    try { localStorage.setItem('redact-theme', next); } catch (e) { /* без сохранения */ }
  });

  // ---------- Уведомления ----------
  let toastTimer;
  function toast(msg, ms = 3500, kind) {
    const t = $('toast');
    kind = kind || (/^(ошибк|не удалось)/i.test(msg) ? 'error' : 'ok');
    t.className = 'toast ' + kind;
    t.innerHTML = icon(kind === 'error' ? 'circle-alert' : kind === 'warn' ? 'triangle-alert' : 'circle-check') + `<span>${esc(msg)}</span>`;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => t.classList.add('hidden'), ms);
  }

  const store = new Map();
  const layoutKey = (an = S.an) => an ? 'anon-layout:' + A.cyrb128(an.columns.map(c => c.name).join('␟'))[0].toString(36) : null;

  // ---------- Загрузка файла ----------
  const drop = $('drop');
  ['dragenter', 'dragover'].forEach(e => drop.addEventListener(e, ev => { ev.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(e => drop.addEventListener(e, ev => { ev.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', ev => { const f = ev.dataTransfer.files[0]; if (f) loadFile(f); });
  $('file').addEventListener('change', ev => { const f = ev.target.files[0]; if (f) loadFile(f); ev.target.value = ''; });

  let reading=false, sourceFile, fileRevision=0;
  function showFileLoading(file, error='') {
    reading=!!file;
    $('fileLoadStatus').textContent=file ? 'Читаем «'+file.name+'»…' : error;
    for(const id of ['workbookOverview','step2','step3','step4','modeSafe']) $(id).inert=reading;
  }
  async function loadFile(file) {
    const revision=++fileRevision;
    showFileLoading(file);
    let error='';
    const ext = (file.name.split('.').pop() || '').toLowerCase();
    try {
      window.RedactLimits.checkFile(file.size);
      const buf = await file.arrayBuffer();
      if(revision!==fileRevision) return;
      if (ext === 'docx' || ext === 'doc') throw new Error('это документ Word — откройте вкладку «Документ Word»');
      const xls = window.RedactXls.isXls(buf, file.name);
      const data={fileName:file.name,buffer:buf,loadNotes:[],wb:null,csv:null,sheetIndex:0};
      if (!xls && (ext === 'csv' || ext === 'txt')) {
        data.kind = 'csv';
        let text = new TextDecoder('utf-8').decode(buf);
        if (text.includes('�')) text = new TextDecoder('windows-1251').decode(buf);
        const parsed = A.parseCsv(text);
        data.csv = { delim: parsed.delim, decSep: parsed.decSep };
        data.sheets = [makeState('CSV', parsed.grid)];
      } else {
        data.kind = 'xlsx';
        const conv = xls ? await window.RedactXls.toXlsx(buf) : null;
        const fixed = await A.repairXlsx(conv?.buffer ?? buf, JSZip);
        if(revision!==fileRevision) return;
        data.buffer = fixed.buffer;
        data.loadNotes = [...(conv ? conv.notes : []), ...fixed.notes];
        const charts = Object.keys((await JSZip.loadAsync(data.buffer)).files).filter(n => /^xl\/charts\/chart\d+\.xml$/.test(n)).length;
        if (charts) data.loadNotes.push(`В книге ${charts} ${A.plural(charts, 'диаграмма', 'диаграммы', 'диаграмм')}: в обезличенный файл ${charts > 1 ? 'они не попадут' : 'она не попадёт'} — постройте заново по обезличенным данным. Это и защита: диаграмма хранит копию подписей и чисел.`);
        data.wb = new ExcelJS.Workbook();
        await data.wb.xlsx.load(data.buffer);
        if(revision!==fileRevision) return;
        if (!data.wb.worksheets.length) throw new Error('В книге нет листов.');
        data.sheets = data.wb.worksheets.map(ws => makeState(ws.name, A.gridFromWorksheet(ws)));
        linkGroupsAcrossSheets(data.sheets);
        const area=ws=>ws.rowCount*ws.columnCount;
        data.wb.worksheets.forEach((ws,i)=>{
          if(area(ws)>area(data.wb.worksheets[data.sheetIndex])) data.sheetIndex=i;
        });
      }
      invalidateResult();
      window.dispatchEvent(new Event('redact-file-reset'));
      Object.assign(S,data);
      sourceFile=file;
      resetWorkbookOverview();
      previewLocation=null;
      $('fileInfo').innerHTML = `${icon('file-spreadsheet', 'i i20')}<b>${esc(file.name)}</b><span class="muted">${(file.size / 1024).toFixed(0)} КБ` +
        (xls ? ' · преобразован из .xls в .xlsx, подробности в шаге 4' : S.loadNotes.length ? ' · файл исправлен при чтении, подробности в шаге 4' : '') + '</span>';
      if (!$('seed').value) newSeed();
      $('settingsInfo').textContent = '';
      $('btnClear').classList.remove('hidden');
      ['step2', 'step3', 'step4'].forEach(id => $(id).classList.remove('hidden'));
      showSheet(S.sheetIndex);
      if (S.pending) {
        const {p,name}=S.pending;
        try { await applySettings(p,name); }
        catch(error) { if(revision===fileRevision) toast('Не удалось применить настройки: '+error.message,6000); }
      }
    } catch (e) {
      if(revision===fileRevision) {
        const message='Не удалось прочитать «'+file.name+'»: '+e.message;
        error=S.an ? message+' Предыдущий файл остался открыт.' : message;
        toast(message,7000,'error');
      }
    } finally {
      if(revision===fileRevision) {
        showFileLoading(null,error);
        if(S.an) ensurePreview();
      }
    }
  }

  // ---------- Очистить: начать работу с другим файлом без перезагрузки страницы ----------
  // Убираются файл, настройки столбцов, предпросмотр и пароль ключа; общие параметры шага 3 остаются,
  // чтобы несколько выгрузок можно было обезличить одним ключом
  function clearRedact() {
    fileRevision++;
    showFileLoading();
    sourceFile=null;
    resetWorkbookOverview();
    previewLocation=null;
    invalidateResult();
    window.dispatchEvent(new Event('redact-file-reset'));
    Object.assign(S, {
      pending: null, loadNotes: [], kind: null, fileName: '', buffer: null, wb: null,
      sheets: [], sheetIndex: 0, grid: null, csv: null, an: null, cols: {}, result: null,
    });
    Object.assign(FS, { types: {}, skip: new Set() });
    clearTimeout(previewTimer);
    ['step2', 'step3', 'step4'].forEach(id => $(id).classList.add('hidden'));
    $('btnClear').classList.add('hidden');
    $('fileInfo').textContent = '';
    $('pendingInfo').textContent = '';
    $('sheet').innerHTML = '';
    $('colsTable').tBodies[0].innerHTML = '';
    for (const id of ['rowsInfo', 'settingsInfo', 'previewStats', 'warnings', 'previewTable']) $(id).innerHTML = '';
    $('legend').classList.add('hidden');
    window.scrollTo({ top: 0, behavior: 'smooth' });
    toast('Готово к новому файлу. Общие параметры сохранены');
  }
  $('btnClear').addEventListener('click', async () => {
    const ok = await window.RedactUI.confirm({
      title: 'Очистить и начать с другим файлом?',
      text: 'Будут убраны загруженный файл, настройки столбцов и предпросмотр. Секретная фраза, коэффициент, сдвиг дат и флажки шага 3 сохранятся.',
      confirm: 'Да, очистить',
    });
    if (ok) clearRedact();
  });

  // ---------- Листы ----------
  // Состояние листа: разбор, подобранные методы (или сохранённые для такой же структуры столбцов)
  function makeState(name, grid, headerRow) {
    const an = A.analyze(grid, headerRow || A.detectHeaderRow(grid));
    const cols = {};
    for (const col of an.columns) cols[col.c] = A.suggest(col);
    const saved = store.get(layoutKey(an));
    const st = { name, grid, an, cols, saved: !!(saved && saved.columns), mode: (saved && saved.mode) || 'table' };
    if (st.saved) applySettingsColumns(saved.columns, st);
    return st;
  }
  const isActive = cfg => cfg && cfg.method && cfg.method !== 'keep';
  const activeCount = st => st.an.columns.filter(col => isActive(st.cols[col.c])).length;
  // лист обезличивается: свободный — всегда, таблица — если у столбцов есть методы
  const isUsed = st => st.mode === 'free' || activeCount(st) > 0;
  const usedSheets = () => S.sheets.filter(isUsed);
  const resultSheets = () => S.sheets.filter(st => isUsed(st) || !$('dropUnused').checked);

  // Однотипные столбцы на разных листах (контрагенты, ИНН, организация) получают общую группу замен —
  // одна и та же компания на «ДЗ» и «КЗ» станет одним псевдонимом. Группы, заданные вручную, не трогаются
  const GROUP_KINDS = [
    [/инн/i, 'ИНН'],
    [/^код\s+(контрагент|клиент|покупател|поставщик)/i, 'Код контрагента'],
    [/организац/i, 'Организация'],
    [/контрагент|покупател|поставщик|клиент|дебитор|кредитор|counterpart|customer|client|vendor|supplier/i, 'Контрагент'],
  ];
  function linkGroupsAcrossSheets(sheets=S.sheets) {
    if (sheets.filter(isUsed).length < 2) return;
    const byKind = new Map();
    sheets.forEach(st => st.an.columns.forEach(col => {
      const cfg = st.cols[col.c];
      if (!A.DICT_METHODS.has(cfg.method) || (cfg.group && cfg.group !== col.letter)) return;
      const kind = (GROUP_KINDS.find(([re]) => re.test(col.name)) || [])[1];
      if (!kind) return;
      if (!byKind.has(kind)) byKind.set(kind, []);
      byKind.get(kind).push({ st, cfg });
    }));
    for (const [kind, list] of byKind) {
      if (new Set(list.map(x => x.st)).size < 2) continue; // только если такие столбцы есть на разных листах
      for (const { cfg } of list) cfg.group = kind;
    }
  }

  // Подпись листа в списке: обезличивается ли он и сколько столбцов
  function renderSheetOptions() {
    const sel = $('sheet');
    sel.innerHTML = S.sheets.map((st, i) => {
      const n = activeCount(st);
      const hidden = S.wb && S.wb.worksheets[i].state && S.wb.worksheets[i].state !== 'visible' ? ' (скрытый)' : '';
      const status = st.mode === 'free' ? 'свободный лист' : n ? `${n} ${A.plural(n, 'столбец', 'столбца', 'столбцов')}` : 'не обезличивается';
      return `<option value="${i}">${esc(st.name)}${hidden}${status ? ' · '+status : ''}</option>`;
    }).join('');
    sel.value = String(S.sheetIndex);
    sel.disabled = S.sheets.length < 2;
  }

  const hiddenAreasBySheet=new WeakMap();
  const workbookModes={table:'Таблица со столбцами',free:'Свободный лист'};
  const workbookModeDraft=new Map();
  function showWorkbookModeDraft(message='') {
    $('workbookApplySheetModes').disabled=!workbookModeDraft.size;
    $('workbookSheetModeStatus').textContent=workbookModeDraft.size
      ? 'Листов с неприменёнными изменениями: '+workbookModeDraft.size : message;
  }
  function resetWorkbookOverview() {
    $('workbookOverview').classList.add('hidden');
    $('internalExportDetails').open=false;
    $('workbookOverviewBody').replaceChildren();
    $('workbookMode').value='';
    $('workbookApplyMode').disabled=true;
    $('workbookModeStatus').textContent='';
    workbookModeDraft.clear();
    showWorkbookModeDraft();
  }
  function compactAreas(indices,label) {
    const ranges=[];
    for(const index of indices) {
      const previous=ranges.at(-1);
      if(previous && previous[1]+1===index) previous[1]=index;
      else ranges.push([index,index]);
    }
    return ranges.map(([first,last])=>first===last?label(first):label(first)+'–'+label(last)).join(', ');
  }
  function hiddenAreas(worksheet) {
    if(!hiddenAreasBySheet.has(worksheet)) {
      const rows=[], columns=[];
      // eachRow() skips empty rows, even if they are hidden.
      worksheet._rows.forEach(row=>{ if(row?.hidden) rows.push(row.number); });
      (worksheet.columns || []).forEach((column,index)=>{ if(column?.hidden) columns.push(index+1); });
      hiddenAreasBySheet.set(worksheet,{
        rows:compactAreas(rows,String),columns:compactAreas(columns,A.colLetter),
        rowCount:rows.length,columnCount:columns.length,
      });
    }
    return hiddenAreasBySheet.get(worksheet);
  }
  function renderWorkbookOverview() {
    $('workbookOverview').classList.toggle('hidden',!S.wb);
    if(!S.wb) return;
    const body=$('workbookOverviewBody');
    const expanded=new Set([...body.querySelectorAll('details[open]')].map(node=>node.dataset.sheet));
    $('workbookOverviewSummary').textContent=`· листов: ${S.sheets.length}`;
    body.innerHTML=profileSheets().map(({state,worksheet,id,visible},index)=>{
      const {rows,columns,rowCount,columnCount}=hiddenAreas(worksheet);
      const hidden=rowCount||columnCount
        ? `<details data-sheet="${id}"${expanded.has(String(id))?' open':''}><summary>Строк: ${rowCount} · столбцов: ${columnCount}</summary>
          ${rows?`<div>Строки: ${rows}</div>`:''}${columns?`<div>Столбцы: ${columns}</div>`:''}</details>`
        : '<span class="muted">Нет</span>';
      if(workbookModeDraft.get(index)===state.mode) workbookModeDraft.delete(index);
      const mode=workbookModeDraft.get(index) ?? state.mode;
      const options=Object.entries(workbookModes).map(([value,label])=>
        `<option value="${value}"${mode===value?' selected':''}>${label}</option>`).join('');
      return `<tr data-sheet="${id}"><th scope="row">
        <button class="btn ghost workbook-sheet-link" type="button" data-workbook-sheet="${index}" title="К настройкам листа"><span>${esc(state.name)}</span></button>
        ${visible?'':`<div class="small muted">${worksheet.state==='veryHidden'?'Глубоко скрыт':'Скрыт'}</div>`}
        </th><td><select class="workbook-sheet-mode" data-mode-sheet="${index}" aria-label="Вид листа ${esc(state.name)}">${options}</select></td>
        <td>${hidden}</td></tr>`;
    }).join('');
    showWorkbookModeDraft();
  }

  function renderInternalExportSummary() {
    if(!S.wb) return;
    const sheets=resultSheets();
    const untouched=sheets.filter(state=>!isUsed(state)).length;
    const blocked=!usedSheets().length;
    $('internalExportScope').textContent=blocked
      ? 'Выгрузка заблокирована.'
      : `Листов: ${sheets.length} из ${S.sheets.length} · листы целиком` +
        (untouched?` · без обезличивания: ${untouched}`:'');
    $('internalExportDetails').classList.toggle('hidden',blocked);
    $('internalExportAction').classList.toggle('hidden',!blocked);
    $('internalExportSheets').textContent=sheets.map(state=>state.name).join(', ');
    $('internalExportBlocker').textContent=blocked
      ? 'Выберите метод хотя бы для одного столбца или назначьте вид «Свободный лист».':'';
  }
  $('internalExportAction').onclick=()=>{
    $('step2').scrollIntoView({block:'start'});
    $('btnAuto').focus({preventScroll:true});
  };
  $('workbookOverviewBody').addEventListener('click',event=>{
    const button=event.target.closest('button[data-workbook-sheet]');
    if(!button || reading) return;
    showSheet(Number(button.dataset.workbookSheet));
    $('step2').scrollIntoView({block:'start'});
    document.querySelector('input[name=sheetMode]:checked').focus({preventScroll:true});
  });
  $('workbookOverviewBody').addEventListener('change',event=>{
    const field=event.target.closest('select[data-mode-sheet]');
    if(!field || reading || !Object.hasOwn(workbookModes,field.value)) return;
    const index=Number(field.dataset.modeSheet);
    if(S.sheets[index].mode===field.value) workbookModeDraft.delete(index);
    else workbookModeDraft.set(index,field.value);
    $('workbookModeStatus').textContent='';
    showWorkbookModeDraft();
  });
  $('workbookApplySheetModes').onclick=()=>{
    if(reading || S.kind!=='xlsx' || !workbookModeDraft.size) return;
    for(const [index,mode] of workbookModeDraft) S.sheets[index].mode=mode;
    workbookModeDraft.clear();
    showSheet(S.sheetIndex);
    showWorkbookModeDraft('Изменения применены.');
  };
  $('workbookMode').onchange=()=>{
    $('workbookApplyMode').disabled=!$('workbookMode').value;
    $('workbookModeStatus').textContent='';
  };
  $('workbookApplyMode').onclick=()=>{
    const mode=$('workbookMode').value;
    if(reading || S.kind!=='xlsx' || !Object.hasOwn(workbookModes,mode)) return;
    workbookModeDraft.clear();
    S.sheets.forEach(state=>{ state.mode=mode; });
    showSheet(S.sheetIndex);
    $('workbookModeStatus').textContent='Вид применён ко всем листам книги.';
  };

  function showSheet(i) {
    S.sheetIndex = i;
    const st = S.sheets[i];
    S.grid = st.grid; S.an = st.an; S.cols = st.cols;
    $('headerRow').value = st.an.headerRow;
    // вид листа: таблица со столбцами или свободный лист (для CSV — только таблица)
    const free = st.mode === 'free';
    document.querySelector(`input[name=sheetMode][value=${free ? 'free' : 'table'}]`).checked = true;
    const csv = S.kind === 'csv';
    $('modeRedact').classList.toggle('csv-source', csv);
    $('internalDownloadLabel').textContent = csv ? 'Скачать внутренний .csv' : 'Скачать внутренний файл';
    $('step2').classList.toggle('free', free);
    $('sheetModeTip').innerHTML = free
      ? '<b>Свободный лист</b> — для листа, где таблицы разбросаны, есть заголовки, подписи и выводы (например, источник для презентации). Redact проверяет каждую ячейку, как текст документа Word: организации, ФИО, ИНН, телефоны, суммы и даты. Названия, обезличенные в столбцах других листов, получают те же замены. По ключу лист восстанавливается целиком.'
      : '<b>Таблица со столбцами</b> — для выгрузки, где на листе одна таблица со строкой заголовков: метод задаётся для каждого столбца. Если таблицы на листе разбросаны или вокруг них есть подписи и выводы, выберите «Свободный лист».';
    $('freeMode').classList.toggle('hidden', !free);
    const tot = st.an.totalsRows.size;
    $('rowsInfo').textContent = `Строк данных: ${st.an.dataRows.length - tot}${tot ? `, строк итогов: ${tot}` : ''} · столбцов: ${st.an.columns.length}` + (st.saved ? ' · применены настройки, сохранённые для этой структуры' : '');
    renderSheetOptions();
    renderWorkbookOverview();
    renderColumns();
    schedulePreview();

  }

  $('sheet').addEventListener('change', () => showSheet(+$('sheet').value));
  document.querySelectorAll('input[name=sheetMode]').forEach(r => r.addEventListener('change', () => {
    const st = S.sheets[S.sheetIndex];
    st.mode = r.value;
    workbookModeDraft.delete(S.sheetIndex);
    rememberLayout();
    showSheet(S.sheetIndex);
  }));
  $('headerRow').addEventListener('change', () => {
    const v = Math.max(1, Math.min(S.grid.maxRow, parseInt($('headerRow').value, 10) || 1));
    $('headerRow').value = v;
    setupSheet(false, v);
  });
  $('keepTotals').addEventListener('change', schedulePreview);
  $('dropUnused').addEventListener('change', schedulePreview);

  // Строка заголовков изменена — текущий лист разбирается заново
  function setupSheet(autoHeader, headerRow) {
    const st = S.sheets[S.sheetIndex];
    S.sheets[S.sheetIndex] = makeState(st.name, st.grid, autoHeader ? null : headerRow);
    showSheet(S.sheetIndex);
  }

  // ---------- Таблица столбцов ----------
  function fmt(v) {
    if (v === null || v === undefined) return '';
    if (A.isDate(v)) {
      const d = v;
      const p = n => String(n).padStart(2, '0');
      const time = (d.getUTCHours() || d.getUTCMinutes()) ? ` ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}` : '';
      return `${p(d.getUTCDate())}.${p(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}${time}`;
    }
    if (typeof v === 'number') return v.toLocaleString('ru-RU', { maximumFractionDigits: 2 });
    return String(v);
  }

  function paramsHtml(col, cfg) {
    const m = cfg.method;
    const parts = [];
    const tipAttr = t => `title="${esc(t)}"`;
    if (m === 'pseudo') parts.push(`<label ${tipAttr('Начало псевдонима: «Контрагент» → «Контрагент 017 ООО». Номер подставляется автоматически')}>префикс <input type="text" data-p="prefix" value="${esc(cfg.prefix || '')}"></label>`);
    if (m === 'noise') parts.push(`<label ${tipAttr('На сколько процентов в обе стороны случайно меняется каждое число')}>отклонение, ± % <input type="number" data-p="pct" min="0" step="1" value="${esc(cfg.pct)}"></label>`);
    if (m === 'round') parts.push(`<label ${tipAttr('До какого шага округлять: 1000 → 274 800 станет 275 000')}>шаг <input type="number" data-p="step" min="0" step="any" value="${esc(cfg.step)}"></label>`);
    if (A.DICT_METHODS.has(m)) parts.push(`<label ${tipAttr(`Одинаковые значения в столбцах одной группы получают одинаковую замену. Например, укажите одну группу у «Покупателя» и «Грузополучателя» — одна и та же компания в обоих станет одним псевдонимом. По умолчанию у каждого столбца своя группа — его буква (${col.letter})`)}>группа замен <input type="text" data-p="group" value="${esc(cfg.group || col.letter)}"></label>`);
    if (m === 'scale') parts.push('<span class="muted">коэффициент — в шаге 3</span>');
    if (m === 'shift' || m === 'smart') parts.push('<span class="muted">сдвиг дат — в шаге 3</span>');
    // необратимые методы: пометка остаётся, пока метод выбран
    if (A.IRREVERSIBLE.has(m)) parts.push(`<span class="irrev">${icon('triangle-alert', 'i')}${m === 'clear'
      ? 'Значения удаляются — по ключу их не вернуть'
      : 'Необратимо — по ключу исходные значения не вернуть'}</span>`);
    return `<div class="params">${parts.join('')}</div>`;
  }

  function rowHtml(col) {
    const cfg = S.cols[col.c];
    const types = Object.entries(A.TYPE_NAMES).map(([k, n]) => `<option value="${k}"${k === cfg.type ? ' selected' : ''}${k === col.detected ? ' title="Определено автоматически по значениям столбца"' : ''}>${n}${k === col.detected ? ' · авто' : ''}</option>`).join('');
    const methods = A.METHODS[cfg.type].map(([k, n]) => `<option value="${k}" title="${esc(A.METHOD_HINTS[k] || '')}"${k === cfg.method ? ' selected' : ''}>${n}</option>`).join('');
    const samples = col.samples.map(v => `<span title="${esc(fmt(v))}">${esc(fmt(v))}</span>`).join('');
    return `<tr data-c="${col.c}" class="${cfg.method !== 'keep' ? 'active' : ''}">
      <td class="colname"><b>${col.letter}</b>${esc(col.name)}</td>
      <td><select data-k="type" title="Тип данных в столбце: от него зависят доступные методы. «авто» — тип, определённый по значениям">${types}</select></td>
      <td class="samples">${samples}</td>
      <td class="r counts">${col.nonEmpty} / ${col.uniques}</td>
      <td><select data-k="method" title="${esc(A.METHOD_HINTS[cfg.method] || '')}">${methods}</select></td>
      <td>${paramsHtml(col, cfg)}</td>
    </tr>`;
  }

  function renderColumns() {
    $('colsTable').tBodies[0].innerHTML = S.an.columns.map(rowHtml).join('');
  }
  function rerenderRow(c) {
    const tr = $('colsTable').querySelector(`tr[data-c="${c}"]`);
    const col = S.an.columns.find(x => x.c === c);
    const tmp = document.createElement('tbody');
    tmp.innerHTML = rowHtml(col);
    tr.replaceWith(tmp.firstElementChild);
  }

  $('colsTable').addEventListener('change', ev => {
    const tr = ev.target.closest('tr[data-c]');
    if (!tr) return;
    const c = +tr.dataset.c;
    const cfg = S.cols[c];
    if (ev.target.dataset.k === 'type') {
      cfg.type = ev.target.value;
      if (!A.METHODS[cfg.type].some(([k]) => k === cfg.method)) cfg.method = 'keep';
      rerenderRow(c);
    } else if (ev.target.dataset.k === 'method') {
      cfg.method = ev.target.value;
      rerenderRow(c);
      if (A.IRREVERSIBLE.has(cfg.method)) {
        const col = S.an.columns.find(x => x.c === c);
        toast(cfg.method === 'clear'
          ? `Столбец «${col.name}» будет очищен: значения удалятся из файла, и по ключу их не вернуть`
          : `Метод для «${col.name}» необратим: по ключу исходные значения не вернуть`, 6000, 'warn');
      }
    } else if (ev.target.dataset.p) {
      cfg[ev.target.dataset.p] = ev.target.value;
    }
    rememberLayout();
    schedulePreview();
  });

  $('btnAuto').addEventListener('click', () => {
    for (const col of S.an.columns) S.cols[col.c] = A.suggest(col);
    renderColumns(); rememberLayout(); schedulePreview();
  });
  // все непустые столбцы листа — восстанавливаемыми методами (по названию или по типу данных)
  $('btnAll').addEventListener('click', () => {
    let n = 0;
    for (const col of S.an.columns) { S.cols[col.c] = A.suggestAll(col); if (S.cols[col.c].method !== 'keep') n++; }
    linkGroupsAcrossSheets();
    renderColumns(); rememberLayout(); schedulePreview();
    toast(`Метод задан для ${n} ${A.plural(n, 'столбца', 'столбцов', 'столбцов')} из ${S.an.columns.length}: все восстанавливаются по ключу. Проверьте и при необходимости измените вручную`, 6000);
  });
  $('btnReset').addEventListener('click', () => {
    for (const col of S.an.columns) S.cols[col.c].method = 'keep';
    renderColumns(); rememberLayout(); schedulePreview();
  });

  // ---------- Общие параметры ----------
  function newSeed() {
    const seed = A.randomSeed();
    $('seed').value = seed;
    $('factor').value = A.factorFromSeed(seed);
    $('shiftDays').value = A.shiftFromSeed(seed);
  }
  $('btnSeed').addEventListener('click', () => { newSeed(); schedulePreview(); });
  $('btnFactor').addEventListener('click', () => { $('factor').value = A.factorFromSeed(A.randomSeed()); schedulePreview(); });
  $('btnShift').addEventListener('click', () => { $('shiftDays').value = A.shiftFromSeed(A.randomSeed()); schedulePreview(); });
  ['seed','factor','shiftDays'].forEach(id=>$(id).addEventListener('input',schedulePreview));
  ['keepForm','clearHF','clearNotes','clearMeta'].forEach(id=>$(id).addEventListener('change',schedulePreview));
  $('headerRow').addEventListener('input',()=>{invalidateResult();});
  $('colsTable').addEventListener('input',event=>{
    if(event.target.matches('input[data-p]')) {
      const row=event.target.closest('tr[data-c]');
      S.cols[Number(row.dataset.c)][event.target.dataset.p]=event.target.value;
      schedulePreview();
    }
  });

  function config() {
    return {
      seed: $('seed').value || 'default',
      factor: parseFloat($('factor').value) || 1,
      shiftDays: parseInt($('shiftDays').value, 10) || 0,
      keepForm: $('keepForm').checked,
      keepTotals: $('keepTotals').checked,
    };
  }
  const bookForEngine = (list = S.sheets) => list.map(st => ({ name: st.name, grid: st.grid, an: st.an, columns: st.mode === 'free' ? {} : st.cols }));

  // Результат для книги: листы-таблицы — по столбцам (engine.js), свободные листы — по ячейкам (freesheet.js).
  // Названия из столбцов передаются свободным листам, чтобы одна компания везде получила один псевдоним
  const fCustom = () => $('fCustom').value.split('\n').map(x => x.trim()).filter(x => x.length >= 2);
  function computeResult(cfg, list = S.sheets, columnsOf = st => st.cols, valuesOnly = false) {
    const gridOf = st => valuesOnly ? A.valuesOnlyGrid(st.grid) : st.grid;
    const result = A.transformBook(list.map(st => ({ name: st.name, grid: gridOf(st), an: st.an, columns: st.mode === 'free' ? {} : columnsOf(st) })), cfg);
    const free = S.kind === 'xlsx' ? list.filter(st => st.mode === 'free') : [];
    result.free = null;
    result.stats.freeSheets = free.length;
    if (!free.length) return result;
    const known = new Map(result.groups.flatMap(g => g.pairs).filter(([o, n]) => typeof o === 'string' && typeof n === 'string'));
    const sheets = free.map(st => ({ name: st.name, grid: gridOf(st) }));
    const plan = F.planFree(sheets, {
      seed: cfg.seed, factor: cfg.factor, shiftDays: cfg.shiftDays, types: FS.types, skip: [...FS.skip],
      custom: fCustom(), customCase: $('fCustomCase').checked, customForms: $('fCustomForms').checked, known,
      // текст листов-таблиц: вымышленные ФИО и названия не совпадут с настоящими из них
      extraText: list.filter(st => st.mode !== 'free').flatMap(st => F.cellsOf(st.grid).map(([, , x]) => x.v).filter(v => typeof v === 'string')).join('\n'),
    });
    const applied = F.applyFree(sheets, plan, { factor: cfg.factor, shiftDays: cfg.shiftDays, numbers: $('fNumbers').checked, dates: $('fDates').checked });
    for (const sh of sheets) {
      result.bySheet[sh.name] = applied.bySheet[sh.name];
      result.stats.changed += applied.bySheet[sh.name].changed;
    }
    result.free = { names: sheets.map(sh => sh.name), plan, applied };
    return result;
  }

  // Найденное на свободных листах: типы и значения, которые можно снять
  function renderFree() {
    const fr = S.result && S.result.free;
    if (!fr) return;
    const rows = fr.plan.rows, D = window.RedactDocx;
    const counts = {};
    for (const r of rows) if (!r.fromTable) counts[r.type] = (counts[r.type] || 0) + 1;
    $('fTypes').innerHTML = Object.entries(D.TYPES).filter(([t]) => counts[t]).map(([t, name]) =>
      `<label class="chk"><input type="checkbox" data-type="${t}"${FS.types[t] === false ? '' : ' checked'}> ${esc(name)} — ${counts[t]}</label>`).join('');
    const st = fr.applied.stats;
    $('fSummary').textContent = `Свободные листы: ${fr.names.map(n => `«${n}»`).join(', ')}. Найдено значений: ${rows.length}` +
      ` · чисел к умножению: ${st.numbers} · дат: ${st.dates}. Снимите флажок у типа или значения, чтобы оставить его как есть.`;
    $('fFound').tBodies[0].innerHTML = rows.map((r, i) => `<tr class="${r.on ? 'active' : ''}">
        <td class="c-chk"><input type="checkbox" data-v="${i}"${r.on ? ' checked' : ''}${FS.types[r.type] === false ? ' disabled' : ''} aria-label="Заменять «${esc(r.value)}»"></td>
        <td class="small muted">${r.fromTable ? 'Из столбцов других листов' : esc(D.TYPES[r.type])}</td>
        <td><span class="rv ${r.on ? 'rv-detected' : 'rv-original'}">${esc(r.value)}</span>${r.forms && r.forms.length ? `<span class="small muted found-forms">также: ${r.forms.map(esc).join(', ')}</span>` : ''}</td>
        <td class="r small">${r.count}</td>
        <td>${r.on ? `<span class="rv rv-token">${esc(r.repl)}</span>` : '<span class="small muted">останется как есть</span>'}</td>
      </tr>`).join('');
  }
  $('fTypes').addEventListener('change', ev => { const t = ev.target.dataset.type; if (t) { FS.types[t] = ev.target.checked; schedulePreview(); } });
  $('fFound').addEventListener('change', ev => {
    const i = ev.target.dataset.v;
    if (i === undefined || !S.result.free) return;
    const v = S.result.free.plan.rows[+i].value;
    if (ev.target.checked) FS.skip.delete(v); else FS.skip.add(v);
    schedulePreview();
  });

  $('fCustom').addEventListener('input', schedulePreview);
  ['fCustomForms', 'fCustomCase', 'fNumbers', 'fDates'].forEach(id => $(id).addEventListener('change', schedulePreview));

  // ---------- Файл настроек (JSON) ----------
  const COL_KEYS = ['type', 'method', 'prefix', 'pct', 'step', 'group'];
  function settingsColumns(st = S.sheets[S.sheetIndex]) {
    const out = {};
    for (const col of st.an.columns) {
      const cfg = st.cols[col.c];
      const item = { letter: col.letter };
      for (const k of COL_KEYS) if (cfg[k] !== undefined && cfg[k] !== '') item[k] = cfg[k];
      out[col.name] = item;
    }
    return out;
  }
  // Столбцы сопоставляются по названию, а если названия нет в файле — по букве столбца
  function applySettingsColumns(columns, st = S.sheets[S.sheetIndex]) {
    const names = new Set(st.an.columns.map(c => c.name));
    const byLetter = {};
    for (const [name, item] of Object.entries(columns)) if (!names.has(name) && item.letter) byLetter[item.letter] = name;
    const used = new Set();
    let hit = 0;
    for (const col of st.an.columns) {
      const name = columns[col.name] ? col.name : byLetter[col.letter];
      if (!name) continue;
      const item = columns[name];
      const cfg = { ...st.cols[col.c] };
      for (const k of COL_KEYS) if (item[k] !== undefined) cfg[k] = item[k];
      if (!A.METHODS[cfg.type] || !A.METHODS[cfg.type].some(([k]) => k === cfg.method)) continue;
      st.cols[col.c] = cfg;
      used.add(name);
      hit++;
    }
    return { hit, missing: Object.keys(columns).filter(n => !used.has(n)) };
  }
  function rememberLayout() {
    const k = layoutKey();
    if (k) store.set(k, { columns: settingsColumns(), mode: S.sheets[S.sheetIndex].mode });
  }
  function collectSettings() {
    const groups=new Map();
    function columnRule(st,col) {
      const cfg=st.cols[col.c];
      const rule={letter:col.letter,type:cfg.type,method:cfg.method};
      for(const field of ['pct','step']) if(cfg[field]!==undefined && Number.isFinite(Number(cfg[field])))
        rule[field]=Number(cfg[field]);
      if(cfg.group) {
        if(!groups.has(cfg.group)) groups.set(cfg.group,'Группа '+(groups.size+1));
        rule.group=groups.get(cfg.group);
      }
      return rule;
    }
    const optionIds=['keepTotals','keepForm','clearMeta','clearNotes','clearHF','dropUnused'];
    return {
      app:'Redact',format:2,
      options:Object.fromEntries(optionIds.map(id=>[id,$(id).checked])),
      sheets:S.sheets.map(st=>({mode:st.mode,headerRow:st.an.headerRow,columns:st.an.columns.map(col=>columnRule(st,col))}))
    };
  }
  function applyPositionalSettings(profile) {
    if(!Array.isArray(profile.sheets) || profile.sheets.length!==S.sheets.length)
      throw new Error('В книге другое количество листов');
    const replacements=profile.sheets.map((rule,i)=>{
      const current=S.sheets[i];
      if(!['table','free'].includes(rule.mode)||!Number.isInteger(rule.headerRow)||rule.headerRow<1||
        rule.headerRow>Math.max(1,current.grid.maxRow)||!Array.isArray(rule.columns))
        throw new Error('Некорректные настройки листа');
      const st=makeState(current.name,current.grid,rule.headerRow);
      st.mode=rule.mode;
      if(st.an.columns.map(c=>c.letter).join('|')!==rule.columns.map(c=>c.letter).join('|'))
        throw new Error('Порядок столбцов отличается от файла настроек');
      for(const [j,col] of st.an.columns.entries()) {
        const item=rule.columns[j];
        if(!A.METHODS[item.type]?.some(([key])=>key===item.method)) throw new Error('Некорректный метод столбца');
        const cfg={...A.suggest(col),type:item.type,method:item.method};
        for(const field of ['pct','step']) if(typeof item[field]==='number'&&Number.isFinite(item[field])) cfg[field]=item[field];
        if(typeof item.group==='string' && /^Группа [1-9]\d*$/.test(item.group)) cfg.group=item.group;
        st.cols[col.c]=cfg;
      }
      return st;
    });
    applyOptions(profile);
    S.sheets=replacements;
    workbookModeDraft.clear();
    showSheet(S.sheetIndex);
    rememberLayout();
  }
  function applyOptions(p) {
    const o = p.options || p; // формат ранней версии хранил флаги в корне
    for (const id of ['keepTotals', 'keepForm', 'clearMeta', 'clearNotes', 'clearHF', 'dropUnused']) if (typeof o[id] === 'boolean') $(id).checked = o[id];
    const sec = p.secret || (p.seed ? p : null);
    if (sec && sec.seed) {
      $('seed').value = sec.seed;
      if (sec.factor !== undefined) $('factor').value = sec.factor;
      if (sec.shiftDays !== undefined) $('shiftDays').value = sec.shiftDays;
    }
  }
  // Применить настройки к загруженному файлу
  async function applySettings(p, name) {
    const file=sourceFile;
    if(p.format===2) {
      applyPositionalSettings(p);
      await window.RedactAI?.loadProfile(p.ai);
      if(file!==sourceFile) return;
      $('settingsInfo').textContent='Настройки применены по порядку листов и столбцов. Проверьте предпросмотр.';
      toast('Настройки применены');
      return;
    }
    applyOptions(p);
    await window.RedactAI?.loadProfile();
    if(file!==sourceFile) return;
    // настройки по листам (с версии 3.6) или одного листа (прежние версии)
    const entries = p.sheets ? Object.entries(p.sheets) : [[p.sheet, { headerRow: p.headerRow, columns: p.columns || {} }]];
    let hit = 0, total = 0;
    const missing = [], noSheet = [];
    workbookModeDraft.clear();
    for (const [sheetName, cfg] of entries) {
      let i = S.sheets.findIndex(st => st.name === sheetName);
      if (i < 0) { if (p.sheets && S.sheets.length > 1) { noSheet.push(sheetName); continue; } i = S.sheetIndex; }
      let st = S.sheets[i];
      if (cfg.headerRow && cfg.headerRow !== st.an.headerRow && cfg.headerRow <= st.grid.maxRow) st = S.sheets[i] = makeState(st.name, st.grid, cfg.headerRow);
      if (cfg.mode) st.mode = cfg.mode;
      const r = applySettingsColumns(cfg.columns || {}, st);
      hit += r.hit; total += st.an.columns.length;
      missing.push(...r.missing.map(n => entries.length > 1 ? `${st.name} · ${n}` : n));
      if (!p.sheets && p.sheet && i !== S.sheetIndex) S.sheetIndex = i;
    }
    showSheet(S.sheetIndex);
    rememberLayout();
    $('settingsInfo').innerHTML = `Настройки <b>${esc(name)}</b> применены: столбцов ${hit} из ${total}` +
      (missing.length ? `. <span class="text-danger">Нет в файле: ${missing.map(esc).join(', ')}</span>` : '') +
      (noSheet.length ? `. <span class="text-danger">Нет листов: ${noSheet.map(esc).join(', ')}</span>` : '');
    toast(`Настройки применены: ${hit} из ${total} ${A.plural(total, 'столбца', 'столбцов', 'столбцов')}`);
  }
  async function readSettingsFile(f) {
    window.RedactLimits.checkFile(f.size);
    const p = JSON.parse(await f.text());
    if (!p || typeof p !== 'object' || (!p.columns && !(p.app==='Redact' && p.format===2 && Array.isArray(p.sheets)))) throw new Error('это не файл настроек Redact (нет раздела columns)');
    return p;
  }

  $('btnSaveProfile').addEventListener('click', async () => {
    if (!S.an || reading) return;
    const revision=fileRevision;
    const p = collectSettings();
    try {
      const ai=await window.RedactAI?.saveProfile();
      if(revision!==fileRevision) return;
      if(ai) p.ai=ai;
      download(new Blob([JSON.stringify(p, null, 2)], { type: 'application/json' }), 'Redact_settings.json');
      toast('Настройки сохранены');
    } catch(error) { toast('Не удалось сохранить настройки: '+error.message,6000); }
  });
  // Загрузить настройки можно и до файла с данными — тогда они применятся при его загрузке
  for (const id of ['profileFile', 'profileFile1']) {
    $(id).addEventListener('change', async ev => {
      const f = ev.target.files[0];
      ev.target.value = '';
      if (!f) return;
      try {
        const p = await readSettingsFile(f);
        if (S.an && !reading) await applySettings(p, f.name);
        else {
          S.pending = { p, name: f.name };
          $('pendingInfo').innerHTML = `Загружены настройки <b>${esc(f.name)}</b> — применятся к файлу с данными.`;
        }
      } catch (e) { toast('Не удалось прочитать настройки: ' + e.message, 6000); }
    });
  }

  // ---------- Предпросмотр ----------
  let previewTimer, generation=0, snapshotConfig;
  function invalidateResult() {
    clearTimeout(previewTimer);
    generation++;
    S.result=null;
    $('previewPagination').classList.add('hidden');
    window.dispatchEvent(new Event('redact-invalidated'));
  }
  function schedulePreview() {
    invalidateResult();
    previewTimer=setTimeout(runPreview,250);
  }
  function ensurePreview() { if(!S.result) runPreview(); }
  $('btnPreview').addEventListener('click', runPreview);

  const previewPageSize=25;
  const previewDefaultWidth=152, previewMinWidth=88, previewMaxWidth=4096;
  const previewRowNumberWidth=80, previewRowNumberMinWidth=76;
  const previewWidths=new WeakMap();
  let previewPage=0, previewRows=[], previewColumns=[], previewChanges;
  let exportPreview, previewLocation;
  function setExportPreview(view) {
    exportPreview=view;
    previewPage=0;
    if(S.result) renderPreviewPage();
  }
  function showSource(sheetName,address,column) {
    const index=S.sheets.findIndex(st=>st.name===sheetName);
    if(index<0) return;
    if(index!==S.sheetIndex) showSheet(index);
    if(column) {
      const row=$('colsTable').querySelector(`tr[data-c="${column}"]`);
      row?.scrollIntoView({block:'center'});
      row?.querySelector('select[data-k="method"]')?.focus({preventScroll:true});
      return;
    }
    exportPreview=null;
    ensurePreview();
    previewLocation=address;
    const rowIndex=previewRows.indexOf(SafePlan.position(address)?.r);
    previewPage=Math.floor(Math.max(0,rowIndex)/previewPageSize);
    renderPreviewPage();
    const cell=$('previewTable').querySelector('.is-located');
    (cell||$('previewTable')).scrollIntoView({block:'nearest',inline:'nearest'});
  }
  function preparePreview(free,changes) {
    const rows=[], columns=new Set(), names=new Map(S.an.columns.map(col=>[col.c,col.name]));
    for(let r=1;r<=S.grid.maxRow;r++) {
      if(!free && r===S.an.headerRow) continue;
      const row=S.grid.rows[r];
      if(!row) continue;
      let populated=false;
      for(let c=1;c<row.length;c++) {
        const cell=row[c];
        if(cell && !cell.slave && (cell.f || cell.v!=null && cell.v!=='')) {
          populated=true;
          columns.add(c);
        }
      }
      if(populated) rows.push(r);
    }
    previewRows=rows;
    previewColumns=[...columns].sort((a,b)=>a-b).map(c=>({
      c, label:A.colLetter(c)+(!free && names.has(c)?' · '+names.get(c):'')
    }));
    previewChanges=changes;
    previewPage=0;
    renderPreviewPage();
  }
  function previewCell(r,c) {
    const address=A.colLetter(c)+r;
    const cell=S.grid.rows[r]?.[c];
    if(!cell || cell.slave) return '<td></td>';
    const mark=address===previewLocation?' class="is-located"':'';
    const before=fmt(cell.v);
    if(cell.f) return `<td${mark} title="${address} · Формула"><span class="small muted">Формула</span>${before?' · '+esc(before):''}</td>`;
    const id=r+':'+c;
    if(!previewChanges.has(id)) return `<td${mark} title="${address} · ${esc(before)}">${esc(before)}</td>`;
    const after=fmt(previewChanges.get(id));
    const replacement=after
      ?`<span class="rv rv-token">${esc(after)}</span>`
      :'<span class="rv-empty" style="width:6ch" aria-label="Пустая ячейка"></span>';
    return `<td${mark} title="${address} · ${esc(before)} → ${esc(after || 'пустая ячейка')}"><div class="pair"><span class="rv rv-detected">${esc(before)}</span><span class="line"><span class="rv-arrow" aria-hidden="true">→</span>${replacement}</span></div></td>`;
  }
  function renderPreviewPage() {
    const rows=exportPreview?.rows ?? previewRows;
    const dataColumns=exportPreview?.columns ?? previewColumns;
    const grid=exportPreview?.grid ?? S.grid;
    const start=previewPage*previewPageSize;
    const end=Math.min(start+previewPageSize,rows.length);
    const table=$('previewTable');
    const hasRows=rows.length>0 || dataColumns.length>0;
    table.innerHTML='';
    if(hasRows) {
      let widths=previewWidths.get(grid);
      if(!widths) {
        widths=new Map();
        previewWidths.set(grid,widths);
      }
      const columns=[{c:0,label:'Строка'}, ...dataColumns].map(({c,label})=>{
        const defaultWidth=c===0?previewRowNumberWidth:previewDefaultWidth;
        const minWidth=c===0?previewRowNumberMinWidth:previewMinWidth;
        return {c,label,defaultWidth,minWidth,width:widths.get(c) ?? defaultWidth};
      });
      const cols=columns.map(({width})=>`<col style="width:${width}px">`).join('');
      const head=columns.map(({c,label,minWidth,width})=>`<th scope="col"${c===0?' class="r"':''}>${esc(label)}<span class="preview-resize" role="separator" aria-orientation="vertical" aria-label="Ширина столбца ${esc(label)}" aria-valuemin="${minWidth}" aria-valuemax="${previewMaxWidth}" aria-valuenow="${width}" tabindex="0"></span></th>`).join('');
      const body=rows.slice(start,end).map(r=>`<tr><td class="r rownum">${r}</td>${dataColumns.map(col=>{
        if(!exportPreview) return previewCell(r,col.c);
        const value=exportPreview.values.get(r)?.get(col.c) ?? '';
        return `<td title="${esc(value)}">${esc(value)}</td>`;
      }).join('')}</tr>`).join('');
      table.innerHTML=`<colgroup>${cols}</colgroup><thead><tr>${head}</tr></thead><tbody>${body}</tbody>`;
      let totalWidth=columns.reduce((sum,col)=>sum+col.width,0);
      table.style.width=totalWidth+'px';
      const columnElements=table.querySelectorAll('col');
      table.querySelectorAll('.preview-resize').forEach((handle,index)=>{
        const {c,defaultWidth,minWidth}=columns[index];
        const currentWidth=()=>widths.get(c) ?? defaultWidth;
        const resize=target=>{
          const width=Math.max(minWidth,Math.min(previewMaxWidth,Math.round(target)));
          totalWidth+=width-currentWidth();
          widths.set(c,width);
          columnElements[index].style.width=width+'px';
          table.style.width=totalWidth+'px';
          handle.setAttribute('aria-valuenow',width);
        };
        let startX, startWidth;
        handle.onpointerdown=event=>{
          if(!event.isPrimary || event.button!==0) return;
          startX=event.clientX;
          startWidth=currentWidth();
          handle.setPointerCapture(event.pointerId);
        };
        handle.onpointermove=event=>{
          if(handle.hasPointerCapture(event.pointerId)) resize(startWidth+event.clientX-startX);
        };
        handle.ondblclick=()=>resize(defaultWidth);
        handle.onkeydown=event=>{
          const widthsByKey={ArrowLeft:currentWidth()-12,ArrowRight:currentWidth()+12,Home:defaultWidth};
          if(!Object.hasOwn(widthsByKey,event.key)) return;
          event.preventDefault();
          resize(widthsByKey[event.key]);
        };
      });
    }
    $('previewWidthHelp').classList.toggle('hidden',!hasRows);
    $('previewPagination').classList.toggle('hidden',!rows.length);
    $('previewPageLabel').textContent=rows.length?`Строки ${start+1}–${end} из ${rows.length}`:'';
    $('previewPrev').disabled=previewPage===0;
    $('previewNext').disabled=end>=rows.length;
  }
  $('previewPrev').onclick=()=>{previewPage--;renderPreviewPage();};
  $('previewNext').onclick=()=>{previewPage++;renderPreviewPage();};

  function runPreview() {
    if (!S.an || reading) return;
    clearTimeout(previewTimer);
    const t0 = performance.now();
    snapshotConfig=config();
    S.result = computeResult(snapshotConfig);
    const ms = Math.round(performance.now() - t0);
    renderSheetOptions();
    renderFree();
    const curFree = S.sheets[S.sheetIndex].mode === 'free';
    const { mapping, warnings, stats } = S.result;
    const changes = S.result.bySheet[S.sheets[S.sheetIndex].name].changes;
    const where = stats.sheets > 1
      ? `в ${stats.columns} ${A.plural(stats.columns, 'столбце', 'столбцах', 'столбцах')} на ${stats.sheets} ${A.plural(stats.sheets, 'листе', 'листах', 'листах')}`
      : `в ${stats.columns} ${A.plural(stats.columns, 'столбце', 'столбцах', 'столбцах')}`;
    const freeNote = stats.freeSheets ? ` и на ${stats.freeSheets} ${A.plural(stats.freeSheets, 'свободном листе', 'свободных листах', 'свободных листах')}` : '';
    $('previewStats').textContent = stats.columns || stats.freeSheets
      ? `Будет обезличено ячеек: ${stats.changed.toLocaleString('ru-RU')} ${stats.columns ? where : ''}${freeNote}` +
        ` · уникальных замен: ${(mapping.length + (S.result.free ? S.result.free.plan.keyPairs.length : 0)).toLocaleString('ru-RU')} · ${ms} мс` +
        (stats.sheets + stats.freeSheets > 1 ? ` · ниже — лист «${S.sheets[S.sheetIndex].name}»` : '')
      : 'Столбцы для обезличивания не выбраны. Выберите метод хотя бы для одного столбца на шаге 2.';
    preparePreview(curFree,changes);
    $('legend').classList.toggle('hidden', !changes.size);
    $('legendCleared').classList.toggle('hidden', ![...changes.values()].some(value=>value===null||value===''));
    const w = [...S.loadNotes, ...warnings];
    // что не вернётся по ключу
    const lost = usedSheets().filter(st => st.mode !== 'free').flatMap(st => st.an.columns.filter(col => A.IRREVERSIBLE.has(st.cols[col.c].method)).map(col => {
      const name = A.METHODS[st.cols[col.c].type].find(([k]) => k === st.cols[col.c].method)[1];
      return `«${S.sheets.length > 1 ? st.name + ' · ' : ''}${col.name}» — ${name.toLowerCase()}`;
    }));
    if (lost.length) w.push(`По ключу не вернутся (${lost.length > 1 ? 'эти методы необратимы' : 'метод необратим'}): ${lost.join('; ')}.`);
    const leaks = [...S.result.leaks];
    // строки над заголовками таблиц: то, что поиск находит и после замен (ФИО, телефоны, почта, названия)
    for (const st of usedSheets().filter(x => x.mode !== 'free' && x.an.headerRow > 1)) {
      const ch = S.result.bySheet[st.name].changes, texts = [];
      for (let r = 1; r < st.an.headerRow; r++) for (let c = 1; c <= st.grid.maxCol; c++) {
        const cell = st.grid.rows[r][c];
        if (!cell || cell.slave || typeof cell.v !== 'string') continue;
        const k = r + ':' + c;
        texts.push(ch.has(k) ? String(ch.get(k)) : cell.v);
      }
      const left = F.findLeft(texts);
      if (left.length) leaks.push(`Над таблицей${S.sheets.length > 1 ? ` на листе «${st.name}»` : ''} есть текст с данными, которые столбцы не закрывают (например: «${left[0].text.slice(0, 90)}»). ${S.kind === 'csv' ? 'Проверьте эти строки перед скачиванием CSV.' : 'Выберите для листа вид «Свободный лист» — тогда Redact проверит каждую ячейку.'}`);
    }
    if (S.kind === 'xlsx') {
      for (const st of resultSheets()) {
        const hf = A.headerFooterText(S.wb.worksheets[S.sheets.indexOf(st)]);
        if (!hf.length) continue;
        const where = S.sheets.length > 1 ? ` листа «${st.name}»` : '';
        if ($('clearHF').checked) w.push(`В колонтитулах${where} есть текст («${hf.join('», «').slice(0, 150)}»). Он будет удалён.`);
        else leaks.push(`В колонтитулах${where} есть текст («${hf.join('», «').slice(0, 150)}»), и он останется в файле. Включите «Очистить колонтитулы» на шаге 3.`);
      }
      const unused = S.sheets.filter(st => !isUsed(st)).map(st => `«${st.name}»`);
      if (unused.length && S.sheets.length > 1) {
        const list = unused.join(', '), many = unused.length > 1;
        if ($('dropUnused').checked) w.push(many
          ? `Листы ${list} не обезличиваются и в результат не попадут. Чтобы обезличить, выберите их в списке «Лист» и задайте методы.`
          : `Лист ${list} не обезличивается и в результат не попадёт. Чтобы обезличить, выберите его в списке «Лист» и задайте методы.`);
        else leaks.push(many
          ? `Листы ${list} не обезличиваются и останутся в файле как есть. Задайте методы или включите «Удалять из результата листы, которые не обезличиваются» на шаге 3.`
          : `Лист ${list} не обезличивается и останется в файле как есть. Задайте методы или включите «Удалять из результата листы, которые не обезличиваются» на шаге 3.`);
      }
    }
    if (S.kind === 'xlsx') {
      const risk = A.workbookRisks(S.wb);
      if (risk.formulas) leaks.push(`В исходной книге есть формулы (${risk.formulas}): обычная выгрузка сохраняет их, включая текст и ссылки внутри. Для удаления формул используйте «Для внешней передачи».`);
      if (risk.hyperlinks || risk.names) leaks.push(`В исходной книге есть гиперссылки (${risk.hyperlinks}) и именованные диапазоны (${risk.names}). Обычная выгрузка может сохранить их. «Для внешней передачи» удаляет их.`);
      if (risk.validations || risk.conditionalFormats || risk.tables) leaks.push('В книге есть проверки данных, условное форматирование или определения таблиц. Их правила могут содержать исходные данные; «Для внешней передачи» удаляет эти правила.');
      if (risk.hiddenSheets.length) leaks.push(`В исходной книге есть скрытые листы (${risk.hiddenSheets.length}). Они также требуют проверки; «Для внешней передачи» удаляет все скрытые листы.`);
      if (risk.images) leaks.push(`В книге есть изображения (${risk.images}). Redact не распознаёт текст на них: проверьте их отдельно перед любой выгрузкой.`);
    } else {
      const risky = S.grid.rows.some(row => row && row.some(cell => cell && A.csvInjectionRisk(cell.v)));
      if (risky) leaks.push('При скачивании CSV Redact добавит апостроф к текстовым значениям, которые Excel может прочитать как формулы.');
    }
    const notice = (cls, ic, title, items) => items.length
      ? `<div class="notice ${cls}"><div class="notice-title">${icon(ic, 'i i20')}${title}</div><ul>${items.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '';
    $('warnings').innerHTML =
      notice('danger', 'triangle-alert', `Возможна утечка данных: ${leaks.length}`, leaks) +
      notice('', 'circle-alert', 'Проверьте перед выгрузкой', w);
    renderInternalExportSummary();
    window.dispatchEvent(new Event('redact-snapshot'));
  }

  // ---------- Выгрузка ----------
  const baseName = () => S.fileName.replace(/\.[^.]+$/, '');
  function download(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }

  // Запись результата: result — из transformBook; opt.keep — листы, которые попадут в файл;
  // opt.clean — что очистить (свойства, примечания, колонтитулы); suffix — окончание имени файла
  async function writeResult(result, { keep, clean, suffix, external = false, revision=generation }) {
    const load=fileRevision;
    if (S.kind === 'csv') {
      const blob = await A.verifiedCsvBlob(S.grid, result.bySheet[S.sheets[0].name].changes, S.csv.delim, S.csv.decSep);
      if(revision!==generation || load!==fileRevision) return false;
      download(blob, baseName() + suffix + '.csv');
      return;
    }
    // Пишем в свежую копию исходной книги — так сохраняется всё оформление
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(S.buffer);
    // листы с методами обезличиваются; остальные удаляются или остаются как есть (флажок на шаге 3)
    const names = new Set(keep.map(st => st.name));
    const drop = wb.worksheets.filter(ws => !names.has(ws.name));
    if (drop.length) {
      drop.forEach(x => wb.removeWorksheet(x.id));
      wb.definedNames.model = []; // имена могли ссылаться на удалённые листы
    }
    if (external) A.prepareExternalWorkbook(wb);
    for (const ws of wb.worksheets) {
      A.applyToWorksheet(ws, result.bySheet[ws.name] ? result.bySheet[ws.name].changes : new Map());
      if (clean.notes) A.clearNotes(ws);
      if (clean.hf) A.clearHeaderFooter(ws);
    }
    if (clean.meta) A.clearWorkbookMeta(wb);
    wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
    // ExcelJS ссылается на тему оформления, даже если в исходной книге её не было, но сам файл темы не пишет —
    // Excel тогда предлагает «восстановить» книгу. Без своей темы записывается стандартная.
    if (!wb._themes || !Object.keys(wb._themes).length) wb._themes = undefined;
    const out = await A.writeWorkbook(wb, S.buffer, JSZip);
    if(revision!==generation || load!==fileRevision) return false;
    download(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), baseName() + suffix + '.xlsx');
  }

  $('btnDownload').addEventListener('click', async () => {
    if (!S.an || reading) return;
    const btn = $('btnDownload');
    btn.disabled = true;
    try {
      ensurePreview();
      if (!S.result.stats.columns && !S.result.stats.freeSheets) { toast('Не удалось обезличить: не выбран метод ни для одного столбца', 6000, 'error'); return; }
      const written=await writeResult(S.result, {
        keep: resultSheets(), suffix: '_redact',
        clean: { meta: $('clearMeta').checked, notes: $('clearNotes').checked, hf: $('clearHF').checked },
      });
      if(written===false) return;
      toast(`Обезличено ячеек: ${S.result.stats.changed.toLocaleString('ru-RU')}. Файл сохранён в «Загрузки»`);
    } catch (e) {
      toast('Не удалось сохранить файл: ' + e.message, 7000);
    } finally { btn.disabled = false; }
  });

  // ---------- Для внешней передачи ----------
  // Тот же файл, но без возможности вернуть данные: одноразовые секретная фраза, коэффициент и сдвиг дат
  // нигде не сохраняются и ключ не создаётся. Денежные столбцы и даты, оставленные как есть, тоже умножаются и сдвигаются;
  // свойства файла, примечания, колонтитулы и листы без методов удаляются независимо от флажков шага 3.
  $('btnExternal').addEventListener('click', async () => {
    if (!S.an || reading) return;
    ensurePreview();
    if (!S.result.stats.columns && !S.result.stats.freeSheets) { toast('Не удалось обезличить: не выбран метод ни для одного столбца', 6000, 'error'); return; }
    const sheets = usedSheets().filter(st => S.kind !== 'xlsx' || S.wb.getWorksheet(st.name).state === 'visible');
    if (!sheets.length) { toast('Нет видимых листов с выбранными методами. Сделайте нужный лист видимым в Excel.', 7000, 'error'); return; }
    const plan = sheets.map(st => ({ st, ...(st.mode === 'free' ? { columns: {}, scaled: [], shifted: [] } : A.externalColumns(st.an, st.cols)) }));
    const named = list => plan.flatMap(p => p[list].map(n => sheets.length > 1 ? `${p.st.name} · ${n}` : n));
    const listOf = names => `${names.slice(0, 6).map(n => `«${n}»`).join(', ')}${names.length > 6 ? ` и ещё ${names.length - 6}` : ''}`;
    const scaled = named('scaled'), shifted = named('shifted');
    const leaks = S.result.leaks.length;
    const items = [
      'Секретная фраза, коэффициент для сумм и сдвиг дат — одноразовые: они нигде не показываются и не сохраняются. Псевдонимы будут другими, чем в файлах с вашей фразой.',
      scaled.length ? `Суммы, оставленные на шаге 2 как есть, тоже будут умножены: ${listOf(scaled)}.` : null,
      shifted.length ? `Даты, оставленные на шаге 2 как есть, тоже будут сдвинуты: ${listOf(shifted)}.` : null,
      S.kind === 'xlsx' ? 'Свойства файла, примечания и колонтитулы очищаются, листы без методов удаляются.' : 'Результат сохранится в формате .csv.',
      S.kind === 'xlsx' ? 'Скрытые листы удаляются. Формулы заменяются сохранёнными результатами, к которым применяются выбранные методы. Результаты могли устареть: сначала пересчитайте и сохраните книгу в Excel. Без сохранённого результата выгрузка остановится.' : 'Текстовые значения CSV, которые Excel может принять за формулы, получат апостроф в начале. Это меняет текст ячеек.',
      S.kind === 'xlsx' ? 'Гиперссылки, именованные диапазоны, проверки данных, условное форматирование и определения таблиц удаляются; значения ячеек сохраняются. Картинки и названия листов проверьте отдельно.' : null,
      leaks ? `В предпросмотре есть предупреждения об утечке (${leaks}) — проверьте их до выгрузки.` : null,
    ].filter(Boolean);
    const revision=generation, load=fileRevision;
    const ok = await window.RedactUI.confirm({
      title: 'Скачать без ключа для внешней передачи?',
      text: 'Ключа соответствий не будет. Восстановить исходные данные по этому файлу будет нельзя, в том числе вам.',
      items, confirm: 'Да, скачать без ключа', iconName: 'shield-check',
    });
    if (!ok || revision!==generation || load!==fileRevision) return;
    const btn = $('btnExternal');
    btn.disabled = true;
    try {
      const once = A.randomSeed();
      const cfg = { ...config(), seed: once, factor: A.factorFromSeed(A.randomSeed()), shiftDays: A.shiftFromSeed(A.randomSeed()) };
      const cols = new Map(plan.map(p => [p.st, p.columns]));
      const result = computeResult(cfg, sheets, st => cols.get(st), true);
      const written=await writeResult(result, { keep: sheets, suffix: '_external', external: true, clean: { meta: true, notes: true, hf: true }, revision });
      if(written===false) return;
      toast(`Файл для внешней передачи сохранён: обезличено ячеек ${result.stats.changed.toLocaleString('ru-RU')}. Ключа нет — данные по нему не восстановить`, 6000);
    } catch (e) {
      toast('Не удалось сохранить файл: ' + e.message, 7000);
    } finally { btn.disabled = false; }
  });

  // ---------- Ключ соответствий ----------
  // Без пароля — таблица Excel (листы для чтения + скрытый лист с ключом для восстановления).
  // С паролем — зашифрованный файл .redactkey (AES-256-GCM, ключ из пароля через PBKDF2).
  $('btnKey').addEventListener('click', async () => {
    if (!S.an || reading) return;
    const keyGeneration=generation, load=fileRevision;
    const pass = $('keyPass').value;
    if (pass && pass.length < 8) { toast('Не удалось сохранить ключ: пароль должен быть не короче 8 символов', 6000, 'error'); return; }
    const btn = $('btnKey');
    const stillCurrent=()=>keyGeneration===generation && load===fileRevision && $('keyPass').value===pass;
    btn.disabled = true;
    try {
      ensurePreview();
      const cfg = config();
      const key = A.buildKeyBook({
        sheets: bookForEngine((S.kind === 'xlsx' ? resultSheets() : S.sheets).filter(st => st.mode !== 'free')), config: cfg, result: S.result,
        sourceFile: S.fileName, appVersion: A.VERSION,
      });
      // свободные листы: пары «исходное → замена» и точные числа — отдельным словарём
      if (S.result.free) {
        key.freeSheets = S.result.free.names;
        key.dictionaries.push({ name: F.FREE_DICT, method: 'doc', prefix: '', columns: S.result.free.names, pairs: S.result.free.plan.keyPairs });
        key.numbers[F.FREE_DICT] = S.result.free.applied.numberPairs;
      }
      if (S.kind !== 'xlsx') key.sheet = null;
      key.seed = cfg.seed;
      if (pass) {
        const env = await A.encryptKey(key, pass);
        if(!stillCurrent()) return;
        download(new Blob([JSON.stringify(env)], { type: 'application/json' }), baseName() + '_KEY.redactkey');
        toast('Ключ сохранён и зашифрован паролем. Без пароля его не открыть — запомните или сохраните пароль отдельно', 6000);
      } else {
        const out = await keyWorkbook(key, cfg).xlsx.writeBuffer();
        if(!stillCurrent()) return;
        download(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), baseName() + '_KEY.xlsx');
        toast('Ключ соответствий сохранён без пароля. Храните его отдельно от обезличенного файла', 5000);
      }
    } catch (e) {
      toast('Не удалось сохранить ключ: ' + e.message, 7000, 'error');
    } finally { btn.disabled = false; }
  });

  function keyWorkbook(key, cfg) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Соответствия');
    ws.columns = [
      { header: 'Группа замен', key: 'dict', width: 14 },
      { header: 'Столбцы', key: 'columns', width: 28 },
      { header: 'Метод', key: 'method', width: 10 },
      { header: 'Было', key: 'orig', width: 45 },
      { header: 'Стало', key: 'repl', width: 45 },
    ];
    ws.getRow(1).font = { bold: true };
    ws.addRows(S.result.mapping);
    if (S.result.free) ws.addRows(S.result.free.plan.keyPairs.map(([orig, repl]) => ({ dict: F.FREE_DICT, columns: S.result.free.names.join(', '), method: 'doc', orig, repl })));
    // ФИО с инициалами, найденные внутри текста («Смирнов А. В.»)
    ws.addRows((key.smartNames || []).map(([orig, repl]) => ({ dict: 'ФИО в тексте', columns: '', method: 'smart', orig, repl })));
    ws.autoFilter = 'A1:E1';
    const ps = wb.addWorksheet('Параметры');
    ps.columns = [{ header: 'Параметр', key: 'k', width: 34 }, { header: 'Значение', key: 'v', width: 40 }];
    ps.getRow(1).font = { bold: true };
    ps.addRows([
      { k: 'Исходный файл', v: S.fileName },
      { k: 'Дата обработки', v: new Date().toLocaleString('ru-RU') },
      { k: 'Секретная фраза', v: cfg.seed },
      { k: 'Коэффициент для сумм (исходное = обезличенное ÷ коэффициент)', v: cfg.factor },
      { k: 'Сдвиг дат, дней (исходная дата = обезличенная − сдвиг)', v: cfg.shiftDays },
      ...S.sheets.filter(st => st.mode === 'free').map(st => ({ k: st.name, v: 'Свободный лист' })),
      ...S.sheets.filter(st => st.mode !== 'free').flatMap(st => st.an.columns.filter(col => isActive(st.cols[col.c])).map(col => ({
        k: `${S.sheets.length > 1 ? st.name + ' · ' : ''}${col.letter} · ${col.name}`,
        v: A.METHODS[st.cols[col.c].type].find(([k]) => k === st.cols[col.c].method)[1],
      }))),
    ]);
    // ключ для восстановления: JSON частями (в ячейке Excel не больше 32 767 символов), лист скрыт
    const ks = wb.addWorksheet(KEY_SHEET, { state: 'veryHidden' });
    const json = JSON.stringify(key);
    ks.getCell(1, 1).value = 'redact-key';
    for (let i = 0, row = 2; i < json.length; i += 30000, row++) ks.getCell(row, 1).value = json.slice(i, i + 30000);
    return wb;
  }

  // общие помощники для режима восстановления (restore.js)
  function exportSnapshot() {
    if(reading||!S.result) return null;
    const included=new Set(resultSheets());
    return {sourceKind:S.kind,config:snapshotConfig,sheets:profileSheets().map(entry=>({
      ...entry,
      changes:S.result.bySheet[entry.state.name]?.changes||new Map(),included:included.has(entry.state)
    }))};
  }
  function profileSheets() {
    return S.sheets.map(state=>{
      const worksheet=S.wb?.getWorksheet(state.name);
      return {state,worksheet,id:worksheet?.id ?? 1,visible:!worksheet || worksheet.state==='visible'};
    });
  }
  window.RedactUI = { ensurePreview, exportSnapshot, setExportPreview, showSource, profileSheets, $, icon, esc, fmt, toast, download, baseName, store, KEY_SHEET, renderSheetOptions, currentSheet:()=>S.sheets[S.sheetIndex], currentBook:()=>S.wb, currentFile:()=>S.fileName, sourceFile:()=>sourceFile, fileLoading:()=>reading, fileRevision:()=>fileRevision };
})();

