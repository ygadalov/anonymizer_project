/* Approved values and local recovery data are deliberately returned separately. */
const SafePlan = (() => {
  function scalar(value) {
    if(value===null || value===undefined) return {type:'blank',value:null};
    if(value instanceof Date && Number.isFinite(value.getTime())) return {type:'date',value:value.toISOString()};
    if(typeof value==='number' && Number.isFinite(value) || typeof value==='string' || typeof value==='boolean')
      return {type:typeof value,value};
    return null;
  }

  function position(address) {
    const match=/^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(address);
    if(!match) return null;
    const c=[...match[1]].reduce((n,ch)=>n*26+ch.charCodeAt(0)-64,0), r=Number(match[2]);
    return r<=1048576 && c<=16384?{r,c}:null;
  }
  function parseRange(text) {
    if(!text.trim()) return null;
    const parts=text.trim().toUpperCase().split(':');
    const start=position(parts[0]),end=position(parts.at(-1));
    if(parts.length>2||!start||!end||start.r>end.r||start.c>end.c)
      throw new Error('Укажите диапазон в формате A1:D20');
    return {start,end};
  }

  function eachInputRow(entry, visit) {
    const {worksheet,state}=entry;
    if(worksheet) {
      worksheet.eachRow((row,r)=>{
        if(!row.hidden) visit(r, callback=>row.eachCell((cell,c)=>callback(c,cell)));
      });
    } else {
      const {rows}=state.grid;
      for(let r=1;r<rows.length;r++) {
        visit(r, callback=>rows[r].forEach((value,c)=>{ if(value) callback(c); }));
      }
    }
  }

  function build(snapshot, selected, ranges=new Map(), rules=new Map()) {
    const sheets=[], records=[], retained=[], formulas=[], unsupported=[], originals=new Map();
    const headers=[], excluded=[];
    const transformedDates=new Map();
    for(const entry of snapshot.sheets) {
      const {state:st,worksheet:ws,changes,id:sheetId,visible}=entry;
      if(!visible || !selected.has(sheetId)) continue;
      const range=ranges.get(sheetId);
      const rule=rules.get(sheetId);
      const outputName='Лист '+(sheets.length+1), cells=[], original=[], groups=new Map();
      const names=new Map(st.an.columns.map(col=>[col.c,col.name]));
      const dateCells=new Set();
      let outputRow=0;
      eachInputRow(entry,(r,eachCell)=>{
        if(range && (r<range.start.r || r>range.end.r)) return;
        const rowValues=[];
        eachCell((c,cell)=>{
          if((range && (c<range.start.c || c>range.end.c)) || ws?.getColumn(c).hidden || (cell?.isMerged && cell.master!==cell) ||
            (st.mode==='table' && r<st.an.headerRow)) return;
          const column=window.Anon.colLetter(c), address=column+r;
          const source=st.grid.rows[r]?.[c];
          const location={sheet:st.name,sheetId,address,column};
          if(source?.f || cell?.formula!==undefined) {formulas.push(location);return;}
          const raw=source?.v ?? null;
          const before=scalar(raw);
          const id=r+':'+c;
          let after=scalar(changes.has(id)?changes.get(id):raw);
          if(!before || !after || (!source && cell?.value!=null)) {unsupported.push(location);return;}
          if(after.type==='blank') return;
          if(rule?.columns.has(column) || rule?.cells.has(address)) {
            excluded.push({...location,byColumn:rule.columns.has(column)});
            return;
          }
          const kind=st.mode!=='table'?'data':r===st.an.headerRow?'header':st.an.totalsRows.has(r)?'total':'data';
          if(kind==='header') {
            const header=rule?.headers.get(column);
            if(header?.action==='neutral') after=scalar('Столбец '+column);
            if(header?.action==='custom') after=scalar(header.value);
            headers.push({...location,before,after,action:header?.action||'keep'});
          }
          const unchanged=before.type===after.type && before.value===after.value;
          // Header aliases are validated against the approved cell values. Common header
          // labels can also appear on other sheets or inside data pseudonyms.
          if(kind!=='header' && !unchanged && before.type==='string' && before.value.trim()) {
            const secret=before.value.trim().toLocaleLowerCase('ru-RU');
            if(!originals.has(secret)) originals.set(secret,{sheet:st.name,address});
          }
          const changedDate=!unchanged && before.type==='string' && after.type==='string' &&
            st.mode==='table' && ['shift','month','drandom'].includes(st.cols[c]?.method) &&
            window.Anon.parseTextDate(before.value) && window.Anon.parseTextDate(after.value);
          rowValues.push({c,address,column,before,after,unchanged,changedDate,kind});
        });
        if(!rowValues.some(entry=>entry.after.value!=='')) return;
        outputRow++;
        for(const {c,address,column,before,after,unchanged,changedDate,kind} of rowValues) {
          const output=column+outputRow;
          if(changedDate) dateCells.add(output);
          if(unchanged) {
            const key=c+':'+before.type+':'+kind;
            if(!groups.has(key)) groups.set(key,{sheet:st.name,sheetId,column,
              name:st.mode==='table'?names.get(c):null,type:before.type,kind,count:0,examples:[],addresses:[]});
            const group=groups.get(key);
            group.count++;
            group.addresses.push(address);
            if(group.examples.length<3) group.examples.push({address,value:before.value});
          }
          cells.push({address:output,type:after.type,value:after.value});
          original.push({address,output,type:before.type,value:before.value,publishedType:after.type,published:after.value});
        }
      });
      if(cells.length) {
        sheets.push({outputName,cells});
        if(dateCells.size) transformedDates.set(outputName,dateCells);
        const methods=st.mode==='table'
          ?Object.fromEntries(st.an.columns.map(col=>[col.letter,{...st.cols[col.c]}])):{};
        records.push({sheet:st.name,outputSheet:outputName,mode:st.mode,
          headerRow:st.mode==='table'?st.an.headerRow:undefined,methods,original});
        retained.push(...groups.values());
      }
    }
    return {approved:{sheets}, recovery:{version:2,sheets:records,parameters:snapshot.config},
      retained,headers,excluded,formulas,unsupported,originals,transformedDates};
  }

  function recoverySheets(records) {
    const entries=records?.version===2?records.sheets:[records];
    if(!Array.isArray(entries)||!entries.length) throw Error();
    const sheetNames=new Set();
    for(const [index,entry] of entries.entries()) {
      if(typeof entry?.sheet!=='string'||!entry.sheet||entry.sheet.length>31||/[\\/*?:\[\]]/.test(entry.sheet)
        ||sheetNames.has(entry.sheet.toLowerCase())||!Array.isArray(entry.original)) throw Error();
      sheetNames.add(entry.sheet.toLowerCase());
      if(records.version===2 && entry.outputSheet!=='Лист '+(index+1)) throw Error();
      const addresses=new Set();
      for(const row of entry.original) {
        if(!position(row.address)||addresses.has(row.address)) throw Error();
        addresses.add(row.address);
        const value=row.type==='date'?new Date(row.value):row.value;
        if(scalar(value)?.type!==row.type) throw Error();
        if(row.type==='date' && value.toISOString()!==row.value) throw Error();
        if(records.version===2 && (!position(row.output)||!['string','number','date','boolean'].includes(row.publishedType))) throw Error();
      }
    }
    return entries;
  }
  function isTextAlias(original, alias) {
    return typeof original==='string' && typeof alias==='string' &&
      alias.trim()!==original.trim() && /\p{L}/u.test(original) && /\p{L}/u.test(alias);
  }

  function markReplyCollision(replacements, original, alias) {
    if(typeof alias!=='string') return;
    const match=alias.trim();
    if(replacements.has(match) && original!==replacements.get(match)) replacements.set(match,null);
  }

  function internalReplyDictionary(key) {
    const replacements=new Map();
    const pairs=[...(key.dictionaries || []).map(dictionary=>dictionary.pairs),key.smartNames || []];
    for(const list of pairs) for(const [original,alias] of list) {
      if(isTextAlias(original,alias)) replacements.set(alias.trim(),original);
    }
    for(const list of pairs) for(const [original,alias] of list) markReplyCollision(replacements,original,alias);
    return replacements;
  }

  function replyDictionary(records) {
    const replacements=new Map();
    for(const record of records) for(const entry of record.original) {
      if(entry.type!=='string' || entry.publishedType!=='string' || !isTextAlias(entry.value,entry.published)) continue;
      const {r,c}=position(entry.address);
      const type=record.methods?.[window.Anon.colLetter(c)]?.type;
      if(r===record.headerRow || type==='date' || type==='number') continue;
      replacements.set(entry.published.trim(),entry.value);
    }
    for(const record of records) for(const entry of record.original) {
      if(entry.publishedType==='string') markReplyCollision(replacements,entry.type==='string'?entry.value:null,entry.published);
    }
    return replacements;
  }

  function restoreReply(text, replacements) {
    let result='', end=0, replaced=0, ambiguous=0;
    for(const match of window.RedactDocx.dictFinder(replacements)(text)) {
      result+=text.slice(end,match.start);
      if(match.repl===null) {
        result+=text.slice(match.start,match.end);
        ambiguous++;
      } else {
        result+=match.repl;
        replaced++;
      }
      end=match.end;
    }
    return {text:result+text.slice(end),replaced,ambiguous};
  }

  return {build,parseRange,position,recoverySheets,replyDictionary,internalReplyDictionary,restoreReply};
})();
