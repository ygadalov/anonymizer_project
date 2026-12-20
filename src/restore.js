
/* Режим «Восстановить по ключу»: обезличенный (или присланный в ответ) файл + ключ → исходные данные. */
(function () {
  'use strict';
  const A = window.Anon;
  const { $, icon, esc, fmt, toast, download, KEY_SHEET } = window.RedactUI;

  const R = {
    fileName: '', kind: null, buffer: null, wb: null, csv: null,
    sheetIndex: 0, grid: null, an: null, notes: [],
    key: null, keyName: '', keyNotes: [], prep: null,
    actions: {}, result: null,
    sheetActions: new Map(),   // действия, изменённые вручную, по листам: имя → { headerRow, actions }
  };
  let selectedFile, selectedKey, aiRestore;
  let pairRevision=0, fileRevision=0, keyRevision=0, loadRevision=0;
  let readingFile, readingKey, fileLoadError='', keyLoadError='';
  const reading=()=>Boolean(readingFile || readingKey);
  function showRestoreLoading() {
    $('rLoadStatus').textContent=[
      readingFile ? 'Читаем файл «'+readingFile.name+'»…' : fileLoadError,
      readingKey ? 'Читаем ключ «'+readingKey.name+'»…' : keyLoadError,
    ].filter(Boolean).join(' ');
    for(const id of ['rPassRow','r2','r3','rAIResult','rAIReply']) $(id).inert=reading();
    $('rAIOptions').inert=reading() || $('rAIDownload').disabled;
  }
  const pairStatus = text => { $('rPairStatus').textContent = text; };
  const curName = () => R.kind === 'xlsx' && R.wb ? R.wb.worksheets[R.sheetIndex].name : null;
  // лист есть в ключе — он был обезличен вместе с книгой и восстанавливается полностью
  const inKey = name => !!(R.prep && name != null && R.prep.keySheets.has(name));
  // листы, которые обезличивались как «свободные» (по ячейкам)
  const inFree = name => !!(R.prep && name != null && (R.prep.key.freeSheets || []).includes(name));

  // ---------- Переключение режимов ----------
  // вкладки по порядку: Таблица Excel · Документ Word · Восстановить по ключу
  const MODES = [['redact', 'tabRedact', 'modeRedact'], ['doc', 'tabDoc', 'modeDoc'], ['restore', 'tabRestore', 'modeRestore']];
  function setMode(mode) {
    if(mode!=='restore') showPassword(false);
    for (const [m, tab, panel] of MODES) {
      $(panel).classList.toggle('hidden', m !== mode);
      $(tab).setAttribute('aria-selected', String(m === mode));
    }
  }
  for (const [m, tab] of MODES) $(tab).addEventListener('click', () => setMode(m));
  $('tabRedact').parentElement.addEventListener('keydown', ev => {
    if (ev.key !== 'ArrowLeft' && ev.key !== 'ArrowRight') return;
    const i = MODES.findIndex(([, tab]) => $(tab).getAttribute('aria-selected') === 'true');
    const next = MODES[(i + (ev.key === 'ArrowRight' ? 1 : MODES.length - 1)) % MODES.length];
    setMode(next[0]);
    $(next[1]).focus();
  });

  // ---------- Загрузка файлов ----------
  function wireDrop(dropId, inputId, handler) {
    const drop = $(dropId);
    ['dragenter', 'dragover'].forEach(e => drop.addEventListener(e, ev => { ev.preventDefault(); drop.classList.add('over'); }));
    ['dragleave', 'drop'].forEach(e => drop.addEventListener(e, ev => { ev.preventDefault(); drop.classList.remove('over'); }));
    drop.addEventListener('drop', ev => { const f = ev.dataTransfer.files[0]; if (f) handler(f); });
    $(inputId).addEventListener('change', ev => { const f = ev.target.files[0]; ev.target.value = ''; if (f) handler(f); });
  }
  wireDrop('rDropFile', 'rFile', loadData);
  wireDrop('rDropKey', 'rKey', loadKey);

  const ext = name => (name.split('.').pop() || '').toLowerCase();

  function showPassword(visible) {
    const label=visible?'Скрыть пароль':'Показать пароль';
    $('rPass').type=visible?'text':'password';
    $('rPassEye').setAttribute('aria-label',label);
    $('rPassEye').title=label;
    $('rPassEye').querySelector('use').setAttribute('href',visible?'#i-eye-off':'#i-eye');
  }
  $('rPassEye').addEventListener('click',()=>showPassword($('rPass').type==='password'));

  function resetPair() {
    pairRevision++;
    aiRestore=null;
    $('rAIOptions').inert=false;
    $('rAIDownload').disabled=false;
    $('rPass').value='';
    showPassword(false);
    $('btnUnlock').disabled=false;
    $('btnRestore').disabled=false;
    ['rPassRow','rAIOptions','rAIResult','rAIReply','r2','r3'].forEach(id=>$(id).classList.add('hidden'));
    for(const id of ['rPreview','rWarnings','rStats','rAISheet','rAIResultInfo']) $(id).replaceChildren();
    $('rColsTable').tBodies[0].replaceChildren();
    $('rAICols').tBodies[0].replaceChildren();
    $('rAIReplyInput').value='';
    resetReplyResult();
    pairStatus('');
  }

  const replyDictionary = () => aiRestore?.reply ?? (selectedFile && R.prep?.reply);

  function syncPair() {
    const ai=selectedKey?.kind==='ai';
    $('rAIFileHint').classList.toggle('hidden',!ai);
    const csv=selectedFile && ['csv','txt'].includes(ext(selectedFile.name));
    $('modeRestore').classList.toggle('csv-source',!!csv);
    $('rFileCaption').textContent=ai?'Выгрузка .xlsx для ИИ':csv?'Файл .csv для восстановления':'Файл для восстановления';
    $('restoreDownloadLabel').textContent=csv?'Восстановить и скачать .csv':'Восстановить и скачать';
    $('rClearRow').classList.toggle('hidden',!selectedFile&&!selectedKey);
    const mismatched=ai && selectedFile && ext(selectedFile.name)!=='xlsx';
    const encrypted=selectedKey && (ai?!aiRestore:!R.prep);
    $('rPassRow').classList.toggle('hidden',!selectedFile||!encrypted||mismatched);
    $('rAIReply').classList.toggle('hidden',!replyDictionary()?.size);
    resetReplyResult();
    if(mismatched) { pairStatus('Для этого ключа выберите выгрузку в формате .xlsx.');return; }
    if(selectedFile && selectedKey && !ai && R.prep) setup(true);
  }

  async function loadData(file) {
    const revision=++fileRevision;
    loadRevision++;
    readingFile=file;
    fileLoadError='';
    showRestoreLoading();
    try {
      window.RedactLimits.checkFile(file.size);
      const buf = await file.arrayBuffer();
      if(revision!==fileRevision) return;
      const e = ext(file.name);
      const docx = e === 'docx';
      const xls = !docx && window.RedactXls.isXls(buf, file.name);
      const data={fileName:file.name,buffer:buf,notes:[],wb:null,grid:null,an:null,docParts:null,csv:null,sheetIndex:0};
      if (docx) {
        await window.RedactLimits.preflight(buf, JSZip);
        // документ Word: столбцов нет, восстанавливается весь текст по словарю ключа
        data.kind = 'docx';
        data.docParts = (await window.RedactDocx.analyzeDocx(await JSZip.loadAsync(buf), { types: {} })).parts;
      } else if (!xls && (e === 'csv' || e === 'txt')) {
        data.kind = 'csv';
        let text = new TextDecoder('utf-8').decode(buf);
        if (text.includes('�')) text = new TextDecoder('windows-1251').decode(buf);
        const parsed = A.parseCsv(text);
        data.grid = parsed.grid;
        data.csv = { delim: parsed.delim, decSep: parsed.decSep };
      } else {
        data.kind = 'xlsx';
        // .xls (Excel 97–2003) сначала преобразуется в .xlsx
        const conv = xls ? await window.RedactXls.toXlsx(buf) : null;
        const fixed = await A.repairXlsx(conv?.buffer ?? buf, JSZip);
        data.buffer = fixed.buffer;
        data.notes = [...(conv ? conv.notes : []), ...fixed.notes];
        data.wb = new ExcelJS.Workbook();
        await data.wb.xlsx.load(data.buffer);
        if (!data.wb.worksheets.length) throw new Error('в книге нет листов');
      }
      if(revision!==fileRevision) return;
      if(data.wb) {
        data.sheetIndex=pickSheet(data.wb,R.key);
        data.grid=A.gridFromWorksheet(data.wb.worksheets[data.sheetIndex]);
      }
      resetPair();
      selectedFile=file;
      Object.assign(R,data,{sheetActions:new Map(),actions:{},result:null});
      $('rFileInfo').innerHTML = `${icon(docx?'file-text':'file-spreadsheet','i i20')}<b>${esc(file.name)}</b><span class="muted">${(file.size/1024).toFixed(0)} КБ</span>`;
      syncPair();
    } catch (e) {
      if(revision===fileRevision) {
        fileLoadError='Не удалось прочитать файл «'+file.name+'»: '+e.message;
        if(selectedFile) fileLoadError+=' Предыдущий файл остался открыт.';
      }
    } finally {
      if(revision===fileRevision) {
        readingFile=null;
        showRestoreLoading();
      }
    }
  }
  // первый лист из ключа, если он есть в файле; иначе самый большой
  function pickSheet(wb,key) {
    const wss = wb.worksheets;
    const names = key ? (key.sheets || []).map(x => x.name).concat(key.sheet ? [key.sheet] : []) : [];
    for (const n of names) {
      const i = wss.findIndex(ws => ws.name === n);
      if (i >= 0) return i;
    }
    let best = 0;
    wss.forEach((ws, i) => { if (ws.rowCount * ws.columnCount > wss[best].rowCount * wss[best].columnCount) best = i; });
    return best;
  }

  async function loadKey(file) {
    const revision=++keyRevision;
    loadRevision++;
    readingKey=file;
    keyLoadError='';
    showRestoreLoading();
    try {
      window.RedactLimits.checkFile(file.size);
      const e = ext(file.name);
      let key;
      const notes=[];
      if (e === 'xlsx') {
        const wb = new ExcelJS.Workbook();
        const buffer = await file.arrayBuffer();
        await window.RedactLimits.preflight(buffer, JSZip);
        await wb.xlsx.load(buffer);
        const ks = wb.worksheets.find(ws => ws.name === KEY_SHEET);
        if (ks) {
          const parts = [];
          for (let r = 2; r <= ks.rowCount; r++) { const v = ks.getCell(r, 1).value; if (v) parts.push(String(v)); }
          key=JSON.parse(parts.join(''));
        } else {
          // ключ версии до 2.1: только таблица соответствий и параметры
          const map = wb.getWorksheet('Соответствия'), par = wb.getWorksheet('Параметры');
          if (!map || !par) throw new Error('в файле нет листов «Соответствия» и «Параметры» — это не ключ Redact');
          const rows = (ws, n) => { const out = []; ws.eachRow((row, r) => { if (r > 1) out.push(Array.from({ length: n }, (_, i) => row.getCell(i + 1).value)); }); return out; };
          notes.push('Ключ сохранён версией до 2.1: названия и коды вернутся, но номера внутри текста не восстанавливаются, а суммы делятся на коэффициент с точностью до копейки.');
          key=A.legacyKeyFromRows(rows(map, 5), rows(par, 2));
        }
      } else {
        const text=await file.text();
        key=JSON.parse(text);
        if(revision!==keyRevision) return;
        const ai=SafeKey.isEnvelope(key);
        if(ai || key?.kind==='redact-key-encrypted') {
          resetPair();
          R.key=R.prep=null;
          selectedKey={kind:ai?'ai':'internal',envelope:ai?text:key};
          R.keyName=file.name;
          R.keyNotes=[];
          $('rKeyInfo').innerHTML = `${icon('lock','i i20')}<b>${esc(file.name)}</b><span class="muted">${ai?'.xlsx для ИИ':'Внутренний файл'} · зашифрован паролем</span>`;
          syncPair();
          return;
        }
      }
      if(revision!==keyRevision) return;
      if(key?.kind!=='redact-key') throw new Error('это не ключ Redact');
      setKey(key,false,file.name,notes,true);
    } catch (e) {
      if(revision===keyRevision) {
        keyLoadError='Не удалось прочитать ключ «'+file.name+'»: '+e.message;
        if(selectedKey) keyLoadError+=' Предыдущий ключ остался выбран.';
      }
    } finally {
      if(revision===keyRevision) {
        readingKey=null;
        showRestoreLoading();
      }
    }
  }

  // ---------- Очистить ----------
  function clearRestore() {
    resetPair();
    keyRevision++;
    fileRevision++;
    loadRevision++;
    readingFile=readingKey=null;
    fileLoadError=keyLoadError='';
    showRestoreLoading();
    selectedFile=selectedKey=null;
    Object.assign(R, {
      fileName: '', kind: null, buffer: null, wb: null, csv: null, sheetIndex: 0, grid: null, an: null, notes: [],
      key: null, keyName: '', keyNotes: [], prep: null, actions: {}, result: null,
      sheetActions: new Map(), docParts: null,
    });
    ['r2', 'r3', 'rPassRow', 'rClearRow'].forEach(id => $(id).classList.add('hidden'));
    for (const id of ['rFileInfo', 'rKeyInfo', 'rRowsInfo', 'rStats', 'rPreview', 'rWarnings', 'rSheet']) $(id).innerHTML = '';
    $('rColsTable').tBodies[0].innerHTML = '';
    syncPair();
    window.scrollTo({ top: 0, behavior: 'smooth' });
    toast('Готово к новому файлу и ключу');
  }
  $('btnRClear').addEventListener('click', async () => {
    const ok = await window.RedactUI.confirm({
      title: 'Очистить и начать заново?',
      text: 'Будут убраны выбранный файл, ключ соответствий и предпросмотр. Сами файлы на компьютере не затрагиваются.',
      confirm: 'Да, очистить',
    });
    if (ok) clearRestore();
  });

  async function unlock() {
    const btn = $('btnUnlock');
    const pass=$('rPass').value;
    if(reading()||!selectedFile||!selectedKey?.envelope||btn.disabled||$('rPassRow').classList.contains('hidden')) return;
    if(!pass) { pairStatus('Введите пароль ключа.');$('rPass').focus();return; }
    const revision=pairRevision, load=loadRevision;
    const {kind,envelope}=selectedKey;
    const file=selectedFile;
    const isCurrent=()=>revision===pairRevision && load===loadRevision && pass===$('rPass').value;
    btn.disabled = true;
    pairStatus('Открываем ключ…');
    try {
      if(kind==='ai') {
        const bytes=await file.arrayBuffer();
        const recovered=await SafeKey.open(envelope,bytes,pass);
        const records=SafePlan.recoverySheets(recovered);
        if(recovered.version===2) await SafeXlsx.verify(new Uint8Array(bytes),{
          sheets:records.map(record=>({outputName:record.outputSheet,cells:record.original.map(entry=>({
            address:entry.output,type:entry.publishedType,value:entry.published
          }))}))
        });
        if(!isCurrent()) return;
        setupAIRestore(records);
        $('rKeyInfo').innerHTML=`${icon('lock-open','i i20')}<b>${esc(R.keyName)}</b><span class="muted">.xlsx для ИИ · ключ открыт</span>`;
        pairStatus('');
        syncPair();
      } else {
        const key=await A.decryptKey(envelope,pass);
        if(!isCurrent()) return;
        pairStatus('');
        setKey(key,true);
      }
      $('rPass').value='';
      showPassword(false);
    } catch (e) {
      if(isCurrent()) pairStatus(kind==='ai'
        ?'Не удалось открыть ключ. Проверьте пароль и выберите исходную выгрузку .xlsx с её ключом.'
        :'Не удалось открыть ключ: '+e.message);
    } finally { if(revision===pairRevision) btn.disabled=false; }
  }
  $('btnUnlock').addEventListener('click', unlock);
  $('rPass').addEventListener('keydown', ev => { if (ev.key === 'Enter') { ev.preventDefault();unlock(); } });
  $('rPass').addEventListener('input',()=>pairStatus(''));
  const publishedType=entry=>entry.publishedType ?? entry.type;
  const restoreValue=(type,value)=>type==='date'?new Date(value):value;
  const formatExample=(type,value)=>type==='number'?String(value):fmt(restoreValue(type,value));

  function hasPublishedValue(entry) {
    const type=publishedType(entry), value=entry.published;
    if(type==='date') {
      const date=new Date(value);
      return typeof value==='string' && Number.isFinite(date.getTime()) && date.toISOString()===value;
    }
    if(type==='number') return Number.isFinite(value);
    return (type==='string'||type==='boolean') && typeof value===type;
  }

  function setupAIRestore(records) {
    let total=0, selectable=true;
    const sheets=records.map(record=>{
      const columns=new Map();
      for(const entry of record.original) {
        const {r,c}=SafePlan.position(entry.address);
        if(!columns.has(c)) columns.set(c,{letter:A.colLetter(c),name:'',entries:[],examples:[],changed:0,keep:false});
        const column=columns.get(c);
        column.entries.push(entry);
        total++;
        if(r===record.headerRow && entry.type==='string') column.name=entry.value;
        if(!hasPublishedValue(entry)) {selectable=false;continue;}
        if(publishedType(entry)!==entry.type || entry.published!==entry.value) {
          column.changed++;
          if(column.examples.length<3) column.examples.push(entry);
        }
      }
      return {name:record.sheet,columns};
    });
    aiRestore={sheets,total,selectable,reply:SafePlan.replyDictionary(records)};
    $('rAISheet').innerHTML=sheets.map(({name},index)=>`<option value="${index}">${esc(name)}</option>`).join('');
    $('rAISheet').disabled=sheets.length<2;
    $('rAIOptions').classList.toggle('hidden',!selectable);
    $('rAIResultStep').textContent=selectable?'3':'2';
    $('rAIResult').classList.remove('hidden');
    if(selectable) renderAIColumns();
    updateAIResult();
  }

  function resetReplyResult() {
    $('rAIReplyOutput').value='';
    $('rAIReplyResult').classList.add('hidden');
    $('rAIReplyStatus').textContent='';
    $('rAIReplyReplace').disabled=!replyDictionary()?.size || !$('rAIReplyInput').value.trim();
  }

  $('rAIReplyInput').addEventListener('input',resetReplyResult);
  $('rAIReplyReplace').addEventListener('click',()=>{
    if(reading() || $('rAIReplyReplace').disabled) return;
    try {
      const result=SafePlan.restoreReply($('rAIReplyInput').value,replyDictionary());
      $('rAIReplyOutput').value=result.text;
      $('rAIReplyResult').classList.remove('hidden');
      $('rAIReplyStatus').textContent=[
        'Заменено вхождений: '+result.replaced.toLocaleString('ru-RU'),
        result.ambiguous?'Неоднозначных совпадений оставлено: '+result.ambiguous.toLocaleString('ru-RU'):'',
      ].filter(Boolean).join(' · ');
    } catch {
      $('rAIReplyStatus').textContent='Не удалось обработать текст ответа.';
    }
  });
  $('rAIReplyCopy').addEventListener('click',async ()=>{
    if(reading() || !replyDictionary()?.size || $('rAIReplyResult').classList.contains('hidden')) return;
    const output=$('rAIReplyOutput');
    try {
      await navigator.clipboard.writeText(output.value);
      toast('Ответ скопирован');
    } catch {
      output.focus();
      output.select();
      toast('Текст выделен. Нажмите Ctrl+C, чтобы скопировать.',4000,'warn');
    }
  });

  function renderAIColumns() {
    const {columns}=aiRestore.sheets[+$('rAISheet').value];
    $('rAICols').tBodies[0].innerHTML=[...columns].sort(([a],[b])=>a-b).map(([c,column])=>{
      const examples=column.examples.length?column.examples:column.entries.slice(0,3);
      const sample=(type,value)=>{
        const label=esc(formatExample(type,value));
        return `<span title="${label}">${label}</span>`;
      };
      return `<tr data-c="${c}"${column.changed&&!column.keep?' class="active"':''}>
        <td class="colname"><b>${column.letter}</b>${esc(column.name)}</td>
        <td class="samples">${examples.map(entry=>sample(publishedType(entry),entry.published)).join('')}</td>
        <td class="samples">${examples.map(entry=>sample(entry.type,entry.value)).join('')}</td>
        <td>${column.changed?`<select aria-label="Действие для столбца ${column.letter}">
          <option value="restore">Вернуть исходные значения</option>
          <option value="keep"${column.keep?' selected':''}>Оставить как в выгрузке</option>
        </select>`:'<span class="small muted">Значения совпадают</span>'}</td>
      </tr>`;
    }).join('');
  }

  function updateAIResult() {
    const {sheets,total,selectable}=aiRestore;
    if(!selectable) {
      $('rAIResultInfo').textContent=`Ячеек из ключа: ${total.toLocaleString('ru-RU')} · листов: ${sheets.length}. Этот ключ поддерживает полное восстановление.`;
      return;
    }
    let restoring=0, kept=0;
    for(const {columns} of sheets) for(const column of columns.values()) {
      if(column.keep) kept+=column.changed;
      else restoring+=column.changed;
    }
    $('rAIResultInfo').textContent=`Вернуть исходные: ${restoring.toLocaleString('ru-RU')} · оставить как в выгрузке: ${kept.toLocaleString('ru-RU')} · ячеек из ключа: ${total.toLocaleString('ru-RU')} · листов: ${sheets.length}`;
  }

  $('rAISheet').addEventListener('change',renderAIColumns);
  $('rAICols').addEventListener('change',event=>{
    const row=event.target.closest('tr[data-c]');
    if(!row||!aiRestore) return;
    const column=aiRestore.sheets[+$('rAISheet').value].columns.get(+row.dataset.c);
    column.keep=event.target.value==='keep';
    row.classList.toggle('active',!column.keep);
    updateAIResult();
  });
  $('rAIDownload').addEventListener('click',async ()=>{
    const btn=$('rAIDownload');
    if(reading()||!aiRestore||btn.disabled) return;
    const revision=pairRevision, load=loadRevision;
    btn.disabled=true;
    $('rAIOptions').inert=true;
    try {
      const restored=new ExcelJS.Workbook();
      for(const record of aiRestore.sheets) {
        const sheet=restored.addWorksheet(record.name);
        for(const {entries,keep} of record.columns.values()) for(const entry of entries) {
          sheet.getCell(entry.address).value=keep
            ?restoreValue(publishedType(entry),entry.published)
            :restoreValue(entry.type,entry.value);
        }
      }
      const data=await restored.xlsx.writeBuffer();
      if(revision===pairRevision && load===loadRevision)
        download(new Blob([data],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),'Restored.xlsx');
    } catch (e) {
      if(revision===pairRevision && load===loadRevision) toast('Не удалось сохранить файл: '+e.message,7000,'error');
    } finally {
      if(revision===pairRevision) {btn.disabled=false;showRestoreLoading();}
    }
  });

  function setKey(key,locked,name=R.keyName,notes=R.keyNotes,replacing=false) {
    const prep=A.prepareRestore(key);
    prep.reply=SafePlan.internalReplyDictionary(key);
    const pairs = (key.dictionaries || []).reduce((n, d) => n + d.pairs.length, 0);
    const sheetIndex=R.wb ? pickSheet(R.wb,key) : R.sheetIndex;
    const grid=sheetIndex===R.sheetIndex ? R.grid : A.gridFromWorksheet(R.wb.worksheets[sheetIndex]);
    if(replacing) resetPair();
    selectedKey={kind:'internal'};
    Object.assign(R,{key,prep,keyName:name,keyNotes:notes,sheetIndex,grid,sheetActions:new Map()});
    $('rClearRow').classList.remove('hidden');
    $('rKeyInfo').innerHTML = `${icon(locked ? 'lock-open' : 'key-round', 'i i20')}<b>${esc(R.keyName)}</b>` +
      `<span class="muted">Внутренний файл · ${key.sourceFile ? `для «${esc(key.sourceFile)}» · ` : ''}замен в ключе: ${pairs.toLocaleString('ru-RU')} · коэффициент ${esc(key.factor)} · сдвиг дат ${esc(key.shiftDays)} дн.</span>`;
    syncPair();
  }

  // ---------- Структура ----------
  function renderSheetOptions() {
    if (R.kind !== 'xlsx' || !R.wb) { $('rSheet').innerHTML = '<option>CSV</option>'; $('rSheet').disabled = true; return; }
    $('rSheet').innerHTML = R.wb.worksheets.map((ws, i) =>
      `<option value="${i}">${esc(ws.name)}${R.prep ? (inKey(ws.name) ? ' · из ключа' : ' · нет в ключе') : ''}</option>`).join('');
    $('rSheet').value = String(R.sheetIndex);
    $('rSheet').disabled = R.wb.worksheets.length < 2;
  }
  $('rSheet').addEventListener('change', () => {
    R.sheetIndex = +$('rSheet').value;
    R.grid = A.gridFromWorksheet(R.wb.worksheets[R.sheetIndex]);
    setup(true);
  });
  $('rHeaderRow').addEventListener('change', () => {
    const v = Math.max(1, Math.min(R.grid.maxRow, parseInt($('rHeaderRow').value, 10) || 1));
    $('rHeaderRow').value = v;
    setup(false, v);
  });
  $('rOtherSheets').addEventListener('change', preview);

  // ---------- Документ Word ----------
  // словарь «замена → исходное» из ключа (документа или таблицы): псевдонимы, коды, ФИО с инициалами
  const backMap = () => new Map([...R.prep.global, ...(R.prep.names || [])]);
  function setupDoc() {
    if (!R.docParts || !R.prep) { ['r2', 'r3'].forEach(id => $(id).classList.add('hidden')); return; }
    $('r2').classList.add('hidden');
    $('r3').classList.remove('hidden');
    const back = backMap();
    const finder = window.RedactDocx.dictFinder(back);
    let n = 0;
    for (const p of R.docParts) for (const sg of p.segs) n += finder(sg.text).length;
    $('rStats').textContent = n
      ? `Будет восстановлено вхождений: ${n.toLocaleString('ru-RU')} — в тексте, таблицах, колонтитулах и сносках документа`
      : 'В документе не найдено значений из ключа. Проверьте, что ключ от этого документа или от таблицы, по которой он написан.';
    const paras = window.RedactDocx.previewParagraphs(R.docParts, back, 30);
    $('rPreview').innerHTML = paras.length ? '<tbody>' + paras.map(p => `<tr><td class="doc-cell">${p.pieces.map(x => x.text !== undefined ? esc(x.text)
      : `<span class="pair-inline" title="${esc(x.orig)} → ${esc(x.repl)}"><span class="rv rv-token">${esc(x.orig)}</span><span class="rv-arrow" aria-hidden="true">→</span><span class="rv rv-original">${esc(x.repl)}</span></span>`).join('')}</td></tr>`).join('') + '</tbody>' : '';
    const info = [...R.keyNotes];
    if (R.key && !R.key.document) info.push('Ключ от таблицы: в документе вернутся названия, коды и ФИО из неё. Суммы и даты в тексте документа по такому ключу не меняются.');
    $('rWarnings').innerHTML = info.length ? `<div class="notice"><div class="notice-title">${icon('circle-alert', 'i i20')}Проверьте перед выгрузкой</div><ul>${info.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '';
  }

  function setup(autoHeader, headerRow) {
    if (R.kind === 'docx') { setupDoc(); return; }
    if (!R.grid || !R.prep) {
      ['r2', 'r3'].forEach(id => $(id).classList.add('hidden'));
      return;
    }
    const name = curName();
    const kept = R.sheetActions.get(name);
    // свободный лист (обезличивался по ячейкам): все строки — данные, действие одно на весь лист
    if (inFree(name)) {
      $('rHeaderRow').value = 1;
      R.an = A.analyze(R.grid, 0);
      R.actions = {};
      for (const col of R.an.columns) R.actions[col.c] = 'free';
      renderSheetOptions();
      $('rRowsInfo').textContent = `Свободный лист: обезличивался по ячейкам — вернутся названия, ФИО, номера, суммы и даты на всём листе`;
      renderCols();
      ['r2', 'r3'].forEach(id => $(id).classList.remove('hidden'));
      preview();
      return;
    }
    const hr = autoHeader ? (kept ? kept.headerRow : A.detectHeaderRow(R.grid)) : headerRow;
    $('rHeaderRow').value = hr;
    R.an = A.analyze(R.grid, hr);
    if (kept && kept.headerRow === hr) R.actions = kept.actions;
    else {
      R.actions = {};
      for (const col of R.an.columns) R.actions[col.c] = A.defaultRestoreAction(R.prep, col, name);
      R.sheetActions.set(name, { headerRow: hr, actions: R.actions });
    }
    renderSheetOptions();
    const known = R.an.columns.filter(col => A.matchKeyColumn(R.prep, col, name)).length;
    $('rRowsInfo').textContent = `Строк: ${R.an.dataRows.length} · столбцов: ${R.an.columns.length}, из них из исходного файла: ${known}`;
    renderCols();
    ['r2', 'r3'].forEach(id => $(id).classList.remove('hidden'));
    preview();
  }

  const methodLabel = m => {
    for (const list of Object.values(A.METHODS)) for (const [k, n] of list) if (k === m) return n;
    return m;
  };

  function renderCols() {
    $('rColsTable').tBodies[0].innerHTML = R.an.columns.map(col => {
      const kc = A.matchKeyColumn(R.prep, col, curName());
      const inKey = !kc ? '<span class="muted">нет — новый столбец</span>'
        : kc.method === 'keep' ? '<span class="muted">не обезличивался</span>'
        : `${esc(methodLabel(kc.method))}${A.REVERSE_OF[kc.method] ? '' : ' <span class="text-danger">· необратимо</span>'}`;
      const action = R.actions[col.c];
      const opts = A.RESTORE_ACTIONS.map(([k, n]) => `<option value="${k}" title="${esc(A.RESTORE_HINTS[k])}"${k === action ? ' selected' : ''}>${n}</option>`).join('');
      const samples = col.samples.map(v => `<span title="${esc(fmt(v))}">${esc(fmt(v))}</span>`).join('');
      return `<tr data-c="${col.c}" class="${action !== 'keep' ? 'active' : ''}">
        <td class="colname"><b>${col.letter}</b>${esc(col.name)}</td>
        <td class="samples">${samples}</td>
        <td class="small">${inKey}</td>
        <td><select data-k="action" title="${esc(A.RESTORE_HINTS[action])}">${opts}</select></td>
      </tr>`;
    }).join('');
  }
  $('rColsTable').addEventListener('change', ev => {
    const tr = ev.target.closest('tr[data-c]');
    if (!tr || ev.target.dataset.k !== 'action') return;
    R.actions[+tr.dataset.c] = ev.target.value;
    tr.classList.toggle('active', ev.target.value !== 'keep');
    ev.target.title = A.RESTORE_HINTS[ev.target.value];
    preview();
  });

  // ---------- Предпросмотр ----------
  function preview() {
    if (!R.an || !R.prep) return;
    R.result = A.restoreTransform(R.grid, R.an, R.prep, R.actions, curName());
    const { changes, stats, leftovers } = R.result;
    $('rStats').textContent = stats.restored
      ? `Будет восстановлено значений: ${stats.restored.toLocaleString('ru-RU')} в ${stats.columns} ${A.plural(stats.columns, 'столбце', 'столбцах', 'столбцах')}` +
        (R.kind === 'xlsx' && R.wb.worksheets.length > 1 ? ` на листе «${curName()}»` : '')
      : 'В файле не найдено значений из ключа. Проверьте, что ключ от этого файла и строка заголовков выбрана верно.';
    const active = R.an.columns.filter(col => R.result.perColumn.some(p => p.col.c === col.c && p.restored));
    const rows = R.an.dataRows.filter(r => active.some(col => changes.has(r + ':' + col.c))).slice(0, 15);
    $('rPreview').innerHTML = active.length ? `<thead><tr><th class="r">Строка</th>${active.map(col => `<th>${esc(col.letter)} · ${esc(col.name)}</th>`).join('')}</tr></thead><tbody>` +
      rows.map(r => `<tr><td class="r rownum">${r}</td>${active.map(col => {
        const cell = R.grid.rows[r][col.c];
        const old = cell && !cell.slave ? cell.v : null;
        const k = r + ':' + col.c;
        if (!changes.has(k)) return `<td>${old === null ? '' : `<span class="rv rv-original">${esc(fmt(old))}</span>`}</td>`;
        const nv = changes.get(k);
        return `<td title="${esc(fmt(old))} → ${esc(fmt(nv))}"><div class="pair"><span class="rv rv-token">${esc(fmt(old))}</span><span class="line"><span class="rv-arrow" aria-hidden="true">→</span><span class="rv rv-original">${esc(fmt(nv))}</span></span></div></td>`;
      }).join('')}</tr>`).join('') + '</tbody>' : '';

    const danger = [], info = [...R.notes, ...R.keyNotes];
    if (leftovers.length) {
      const ex = [...new Set(leftovers.map(x => x.text))].slice(0, 5).map(t => `«${t}»`).join(', ');
      danger.push(`Не найдено в ключе: ${leftovers.length} ${A.plural(leftovers.length, 'значение', 'значения', 'значений')} (${ex}). Возможно, файл обезличен другим ключом или значения добавлены вручную.`);
    }
    const irreversible = R.an.columns.map(col => A.matchKeyColumn(R.prep, col, curName())).filter(kc => kc && kc.method !== 'keep' && !A.REVERSE_OF[kc.method]);
    if (irreversible.length) info.push(`Необратимые методы: ${irreversible.map(kc => `«${kc.name}» — ${methodLabel(kc.method).toLowerCase()}`).join('; ')}. Эти значения не восстановить.`);
    if (R.prep.ambiguous) info.push(`Замен, которые совпали в разных группах: ${R.prep.ambiguous}. Внутри текста они не заменяются; в своих столбцах восстанавливаются по группе столбца.`);
    if (R.kind === 'xlsx' && R.wb.worksheets.length > 1) {
      const others = R.wb.worksheets.filter((_, i) => i !== R.sheetIndex);
      const fromKey = others.filter(ws => inKey(ws.name) || inFree(ws.name)).map(ws => `«${ws.name}»`);
      const rest = others.filter(ws => !inKey(ws.name) && !inFree(ws.name)).map(ws => `«${ws.name}»`);
      if (fromKey.length) info.push(fromKey.length > 1
        ? `Листы ${fromKey.join(', ')} из ключа тоже будут восстановлены полностью — названия, коды, суммы и даты. Чтобы проверить или изменить действия, выберите лист в списке «Лист».`
        : `Лист ${fromKey[0]} из ключа тоже будет восстановлен полностью — названия, коды, суммы и даты. Чтобы проверить или изменить действия, выберите его в списке «Лист».`);
      if (rest.length) info.push($('rOtherSheets').checked
        ? `На ${rest.length > 1 ? 'листах' : 'листе'} ${rest.join(', ')} (нет в ключе) будут возвращены названия и коды. Числа и даты там не меняются.`
        : `${rest.length > 1 ? 'Листы' : 'Лист'} ${rest.join(', ')} (нет в ключе) останутся без изменений.`);
    }
    const notice = (cls, ic, title, items) => items.length
      ? `<div class="notice ${cls}"><div class="notice-title">${icon(ic, 'i i20')}${title}</div><ul>${items.map(x => `<li>${esc(x)}</li>`).join('')}</ul></div>` : '';
    $('rWarnings').innerHTML = notice('danger', 'triangle-alert', 'Восстановлено не всё', danger) + notice('', 'circle-alert', 'Проверьте перед выгрузкой', info);
  }

  // ---------- Выгрузка ----------
  $('btnRestore').addEventListener('click', async () => {
    if(reading()) return;
    const revision=pairRevision, load=loadRevision;
    if (R.kind === 'docx' && R.prep && R.docParts) {
      const btn = $('btnRestore');
      btn.disabled = true;
      try {
        const zip = await JSZip.loadAsync(R.buffer);
        if(revision!==pairRevision || load!==loadRevision) return;
        const { restored } = await window.RedactDocx.restoreDocx(zip, backMap());
        const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
        if(revision!==pairRevision || load!==loadRevision) return;
        download(blob, R.fileName.replace(/\.[^.]+$/, '').replace(/_redact$/, '') + '_restored.docx');
        toast(`Восстановлено вхождений: ${restored.toLocaleString('ru-RU')}. Документ сохранён в «Загрузки»`);
      } catch (e) {
        if(revision===pairRevision && load===loadRevision) toast('Не удалось сохранить документ: ' + e.message, 7000, 'error');
      } finally { if(revision===pairRevision) btn.disabled = false; }
      return;
    }
    if (!R.an || !R.prep) return;
    const btn = $('btnRestore');
    btn.disabled = true;
    try {
      preview();
      const base = R.fileName.replace(/\.[^.]+$/, '').replace(/_redact$/, '') + '_restored';
      let total = R.result.stats.restored;
      if (R.kind === 'csv') {
        const blob = await A.verifiedCsvBlob(R.grid, R.result.changes, R.csv.delim, R.csv.decSep);
        if(revision!==pairRevision || load!==loadRevision) return;
        download(blob, base + '.csv');
      } else {
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(R.buffer);
        if(revision!==pairRevision || load!==loadRevision) return;
        wb.worksheets.forEach((ws, i) => {
          if (i === R.sheetIndex) { A.applyToWorksheet(ws, R.result.changes); return; }
          const g = A.gridFromWorksheet(ws);
          let an, acts = {};
          if (inFree(ws.name)) {
            an = A.analyze(g, 0);
            for (const col of an.columns) acts[col.c] = 'free';
          } else if (inKey(ws.name)) {
            // лист из ключа — полностью, с действиями, выбранными для него (или по умолчанию)
            const kept = R.sheetActions.get(ws.name);
            an = A.analyze(g, kept ? kept.headerRow : A.detectHeaderRow(g));
            if (kept) acts = kept.actions;
            else for (const col of an.columns) acts[col.c] = A.defaultRestoreAction(R.prep, col, ws.name);
          } else {
            if (!$('rOtherSheets').checked) return;
            // лист не из ключа — только названия и коды (числа и даты там могут быть уже своими)
            an = A.analyze(g, 0);
            for (const col of an.columns) acts[col.c] = 'text';
          }
          const res = A.restoreTransform(g, an, R.prep, acts, ws.name);
          A.applyToWorksheet(ws, res.changes);
          total += res.stats.restored;
        });
        wb.calcProperties = { ...(wb.calcProperties || {}), fullCalcOnLoad: true };
        if (!wb._themes || !Object.keys(wb._themes).length) wb._themes = undefined;
        const out = await A.writeWorkbook(wb, R.buffer, JSZip);
        if(revision!==pairRevision || load!==loadRevision) return;
        download(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), base + '.xlsx');
      }
      toast(`Восстановлено значений: ${total.toLocaleString('ru-RU')}. Файл сохранён в «Загрузки»`);
    } catch (e) {
      if(revision===pairRevision && load===loadRevision) toast('Не удалось сохранить файл: ' + e.message, 7000, 'error');
    } finally { if(revision===pairRevision) btn.disabled = false; }
  });
})();

