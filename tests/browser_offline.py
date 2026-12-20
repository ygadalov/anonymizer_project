import asyncio,csv,json,os,re
from io import StringIO
from pathlib import Path
from playwright.async_api import async_playwright
root=Path(__file__).resolve().parents[1]
version=re.search(r"ANON_VERSION\s*=\s*'([\d.]+)'",(root/'src/version.js').read_text(encoding='utf-8'))[1]
artifacts=root/'dist'/'browser-validation'
artifacts.mkdir(parents=True,exist_ok=True)
async def main():
 async with async_playwright() as p:
  browser=await p.chromium.launch(executable_path=os.getenv('CHROMIUM_PATH'),args=['--no-sandbox'])
  ctx=await browser.new_context(offline=True)
  page=await ctx.new_page(); errors=[]; requests=[]
  page.on('pageerror',lambda e:errors.append(str(e)))
  page.on('request',lambda r:requests.append(r.url))
  await page.goto((root/f'dist/Redact_v{version}.html').as_uri()); await page.wait_for_timeout(700)
  result=await page.evaluate('''async () => {
    const z=new JSZip();z.file('word/document.xml','<root><text>Offline</text></root>');
    const auxiliaryXml='<?xml version="1.0" encoding="UTF-16"?><root>Пример</root>';
    const utf16=new Uint8Array(2+auxiliaryXml.length*2);
    const utf16View=new DataView(utf16.buffer);
    utf16View.setUint16(0,0xfeff,true);
    for(let i=0;i<auxiliaryXml.length;i++) utf16View.setUint16(2+i*2,auxiliaryXml.charCodeAt(i),true);
    z.file('customXml/item1.xml',utf16);
    const b=await z.generateAsync({type:'arraybuffer'});
    const zip=await RedactLimits.preflight(b);
    return {version:window.ANON_VERSION, title:document.title, zipWorker:zip, fonts:document.fonts.status, buttons:document.querySelectorAll('button').length};
  }''')
  fixture='Контрагент;Сумма\nООО «Вересков»;12000\nАО «Нордлиния»;24000\n'
  await page.locator('#file').set_input_files({'name':'sample.csv','mimeType':'text/csv','buffer':fixture.encode()})
  await page.locator('#step2').wait_for(state='visible')
  assert await page.locator('#internalDownloadLabel').inner_text()=='Скачать внутренний .csv'
  for selector in ('#sheet','#clearMeta','#clearNotes','#clearHF','#dropUnused'):
   assert not await page.locator(selector).is_visible()
  await page.locator('#btnAll').click()
  async with page.expect_download() as download_info:
   await page.locator('#btnDownload').click()
  download=await download_info.value; await download.save_as(artifacts/'anonymous.csv')
  red=(artifacts/'anonymous.csv').read_text(encoding='utf-8-sig')
  assert 'Вересков' not in red and 'Нордлиния' not in red
  async with page.expect_download() as key_info:
   await page.locator('#btnKey').click()
  key=await key_info.value; await key.save_as(artifacts/'key.xlsx')
  await page.locator('#tabRestore').click()
  await page.locator('#rFile').set_input_files(artifacts/'anonymous.csv')
  await page.locator('#rFileInfo').filter(has_text='anonymous.csv').wait_for()
  await page.locator('#rKey').set_input_files(artifacts/'key.xlsx')
  await page.locator('#rKeyInfo').filter(has_text='key.xlsx').wait_for()
  await page.locator('#btnRestore').wait_for()
  assert await page.locator('#restoreDownloadLabel').inner_text()=='Восстановить и скачать .csv'
  assert not await page.locator('#rSheet').is_visible()
  assert not await page.locator('#rOtherSheets').is_visible()
  alias=list(csv.reader(StringIO(red),delimiter=';'))[1][0]
  await page.locator('#rAIReplyInput').fill('Контрагент: '+alias)
  await page.locator('#rAIReplyReplace').click()
  assert await page.locator('#rAIReplyOutput').input_value()=='Контрагент: ООО «Вересков»'
  async with page.expect_download() as restored_info:
   await page.locator('#btnRestore').click()
  restored=await restored_info.value; await restored.save_as(artifacts/'restored.csv')
  back=(artifacts/'restored.csv').read_text(encoding='utf-8-sig')
  assert back.strip()==fixture.strip(),repr(back)
  result['ui_csv_roundtrip']=True
  await page.locator('#tabRedact').click()
  await page.locator('#file').set_input_files(root/'tests/fixtures/csv-safe.csv')
  await page.locator('#fileInfo').filter(has_text='csv-safe.csv').wait_for()
  await page.locator('#btnReset').click()
  await page.locator('#colsTable tr[data-c="2"] select[data-k="type"]').select_option('text')
  await page.locator('#colsTable tr[data-c="2"] select[data-k="method"]').select_option('fake')
  for selector in ('#btnDownload','#btnExternal'):
   async with page.expect_download() as downloaded:
    await page.locator(selector).click()
    if selector=='#btnExternal':
     dialog=page.get_by_role('dialog')
     await dialog.wait_for()
     assert 'формате .csv' in await dialog.inner_text()
     assert 'колонтитулы' not in await dialog.inner_text()
     await page.get_by_role('button',name='Да, скачать без ключа',exact=True).click()
   path=await (await downloaded.value).path()
   csv_rows=list(csv.reader(StringIO(path.read_text(encoding='utf-8-sig')),delimiter=';'))
   assert csv_rows[1][0]=='000123' and csv_rows[2][0]=='123456789012345678'
   assert csv_rows[1][3]=="'=1+1" and csv_rows[2][3]=="'  =2+2"
   assert float(csv_rows[1][2].replace(',','.'))<0
   if selector=='#btnDownload':
    assert float(csv_rows[1][2].replace(',','.'))==-1250.5
   assert csv_rows[3][3]=='В строке есть ; и "кавычки"\nВторая строка поля'
  result['ui_csv_safe_exports']=True
  # Exercise the updated SheetJS in its real Blob Worker, then the XLS UI roundtrip.
  fixture_xls=root/'tests/fixtures/biff8.xls'
  baseline=await page.evaluate('''async bytes => {
    const converted=await RedactXls.toXlsx(new Uint8Array(bytes).buffer);
    const wb=new ExcelJS.Workbook();await wb.xlsx.load(converted.buffer);
    return wb.worksheets[0].getSheetValues();
  }''',list(fixture_xls.read_bytes()))
  await page.locator('#tabRedact').click()
  await page.locator('#file').set_input_files(fixture_xls)
  await page.locator('#fileInfo').filter(has_text='biff8.xls').wait_for()
  await page.locator('#step2').wait_for(state='visible')
  assert await page.locator('#sheet').is_visible()
  assert await page.locator('#dropUnused').is_visible()
  assert await page.locator('#internalDownloadLabel').inner_text()=='Скачать внутренний файл'
  await page.locator('#btnAll').click()
  # Boolean cells are imported as booleans; keep this column out of textual pseudonymization.
  await page.locator('#colsTable tr[data-c="6"] select[data-k="method"]').select_option('keep')
  async with page.expect_download() as info:
   await page.locator('#btnDownload').click()
  anon=await info.value; await anon.save_as(artifacts/'anonymous.xlsx')
  async with page.expect_download() as info:
   await page.locator('#btnKey').click()
  key=await info.value; await key.save_as(artifacts/'xls-key.xlsx')
  async def workbook_values(path):
   return await page.evaluate('''async bytes => {
    const wb=new ExcelJS.Workbook();await wb.xlsx.load(new Uint8Array(bytes).buffer);
    return wb.worksheets[0].getSheetValues();
   }''',list(path.read_bytes()))
  anon_values=await workbook_values(artifacts/'anonymous.xlsx')
  assert 'Вересков' not in json.dumps(anon_values,ensure_ascii=False,default=str)
  assert 'Нордлиния' not in json.dumps(anon_values,ensure_ascii=False,default=str)
  await page.locator('#tabRestore').click()
  await page.locator('#rFile').set_input_files(artifacts/'anonymous.xlsx')
  await page.locator('#rFileInfo').filter(has_text='anonymous.xlsx').wait_for()
  await page.locator('#rKey').set_input_files(artifacts/'xls-key.xlsx')
  await page.locator('#rKeyInfo').filter(has_text='xls-key.xlsx').wait_for()
  async with page.expect_download() as info:
   await page.locator('#btnRestore').click()
  restored=await info.value; await restored.save_as(artifacts/'restored.xlsx')
  restored_values=await workbook_values(artifacts/'restored.xlsx')
  assert restored_values==baseline,(restored_values,baseline)
  result['ui_xls_roundtrip']=True
  # Legacy byte encodings must also work inside the new full library in a Worker.
  for cp in [1251,866]:
   values=await page.evaluate('''async bytes => {
    const converted=await RedactXls.toXlsx(new Uint8Array(bytes).buffer);
    const wb=new ExcelJS.Workbook();await wb.xlsx.load(converted.buffer);
    return [wb.worksheets[0].getCell('A2').value, wb.worksheets[0].getCell('B2').value];
   }''',list((root/f'tests/fixtures/biff5-cp{cp}.xls').read_bytes()))
   assert values==['ООО "Вересков"','000154'],values
  result['worker_codepages']=[1251,866]
  # Excel's default table filters have no per-column flags.
  table_filters=await page.evaluate(r"""async () => {
    const book=new ExcelJS.Workbook(), sheet=book.addWorksheet('Tables');
    for (const [name,ref] of [['DefaultFilter','A1'],['CustomButtons','D1'],['NoFilter','G1']]) {
      sheet.addTable({name,ref,headerRow:true,columns:[{name:'Name'},{name:'Value'}],rows:[['Example',42]]});
    }
    const source=await JSZip.loadAsync(await book.xlsx.writeBuffer());
    const parts=['xl/tables/table1.xml','xl/tables/table2.xml','xl/tables/table3.xml'];
    const flags=['','<filterColumn colId="0" showButton="0"><filters><filter val="Example"/></filters></filterColumn>',null];
    for (const [i,part] of parts.entries()) {
      const xml=await source.file(part).async('string');
      source.file(part,xml.replace(/<autoFilter\b[^>]*>[\s\S]*?<\/autoFilter>/,
        tag=>flags[i]===null?'':tag.replace(/<filterColumn\b[^>]*\/>/g,'').replace('</autoFilter>',flags[i]+'</autoFilter>'))
        .replace(/ headerRowCount="[^"]*"/,'').replace(/ totalsRowShown="[^"]*"/,' totalsRowShown="0"'));
    }
    const sourceBytes=await source.generateAsync({type:'uint8array'});
    const edited=new ExcelJS.Workbook();
    await edited.xlsx.load(sourceBytes);
    edited.worksheets[0].getCell('A2').value='Replacement';
    const output=await JSZip.loadAsync(await Anon.writeWorkbook(edited,sourceBytes,JSZip));
    return Promise.all(parts.map(async part=>{
      const xml=new DOMParser().parseFromString(await output.file(part).async('string'),'application/xml');
      if(xml.documentElement.hasAttribute('headerRowCount') || xml.documentElement.getAttribute('totalsRowShown')!=='0')
        throw new Error('Excel table header or total flags changed');
      const filter=xml.querySelector('autoFilter');
      if(!filter) return null;
      return [filter.getAttribute('ref'),[...filter.children].map(c=>[
        c.getAttribute('colId'),c.getAttribute('showButton'),c.childElementCount
      ])];
    }));
  }""")
  assert table_filters==[['A1:B2',[]],['D1:E2',[['0','0',0]]],None],table_filters
  result['excel_table_filters']=True

  # Hold browser reads explicitly so the first selected file completes last.
  await page.evaluate("""() => {
    window.heldReads = new Map();
    for (const method of ['arrayBuffer', 'text']) {
      const read = File.prototype[method];
      File.prototype[method] = async function (...args) {
        const bytes = await read.apply(this, args);
        if (!this.name.startsWith('slow-')) return bytes;
        await new Promise(resolve => heldReads.set(this.name, resolve));
        return bytes;
      };
    }
  }""")
  async def upload(selector, name, data):
   await page.locator(selector).set_input_files({'name':name,'mimeType':'application/octet-stream','buffer':data})
  async def active(info, name):
   await page.wait_for_function("args => document.querySelector(args[0]+' b')?.textContent === args[1]",arg=[info,name])
  async def hold(selector, name, data):
   await upload(selector,name,data)
   await page.wait_for_function("name => heldReads.has(name)",arg=name)
  async def release(name):
   await page.evaluate("""async name => {
     heldReads.get(name)();
     heldReads.delete(name);
     await new Promise(resolve => setTimeout(resolve,0));
   }""",name)

  first=fixture.encode()
  last=fixture.replace('Вересков','Последний').encode()
  await page.locator('#tabRedact').click()
  await upload('#file','previous.csv',first)
  await active('#fileInfo','previous.csv')
  await page.locator('#btnAll').click()
  await page.locator('#btnPrepareAI').click()
  await page.locator('#safeReview').wait_for()
  old_preview=await page.locator('#previewTable').inner_text()
  await upload('#file','broken.xlsx',b'broken workbook')
  await page.locator('#toast').filter(has_text='broken.xlsx').wait_for()
  await active('#fileInfo','previous.csv')
  assert await page.locator('#previewTable').inner_text()==old_preview
  assert await page.locator('#safeReview').is_visible()
  async with page.expect_download() as downloaded:
   await page.locator('#btnDownload').click()
  assert (await downloaded.value).suggested_filename=='previous_redact.csv'
  await hold('#file','slow-older.csv',first)
  assert await page.locator('#step4').evaluate('el => el.inert')
  assert await page.locator('#modeSafe').evaluate('el => el.inert')
  await active('#fileInfo','previous.csv')
  await upload('#file','latest.csv',last)
  await active('#fileInfo','latest.csv')
  await release('slow-older.csv')
  await active('#fileInfo','latest.csv')
  assert not await page.locator('#step4').evaluate('el => el.inert')
  assert 'Последний' in await page.locator('#colsTable').inner_text()
  await hold('#file','slow-valid.csv',first)
  await upload('#file','latest-broken.xlsx',b'invalid zip')
  await page.locator('#fileLoadStatus').filter(has_text='latest-broken.xlsx').wait_for()
  await release('slow-valid.csv')
  await active('#fileInfo','latest.csv')
  assert not await page.locator('#step4').evaluate('el => el.inert')

  def docx(label):
   from io import BytesIO
   from zipfile import ZipFile
   buffer=BytesIO()
   with ZipFile(buffer,'w') as archive:
    archive.writestr('word/document.xml',f'<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>{label}</w:t></w:r></w:p></w:body></w:document>')
   return buffer.getvalue()

  await page.locator('#tabDoc').click()
  await upload('#dFile','previous.docx',docx('ООО «Вересков»'))
  await active('#dFileInfo','previous.docx')
  await upload('#dFile','broken.docx',b'broken document')
  await page.locator('#toast').filter(has_text='broken.docx').wait_for()
  await active('#dFileInfo','previous.docx')
  async with page.expect_download() as downloaded:
   await page.locator('#btnDDownload').click()
  assert (await downloaded.value).suggested_filename=='previous_redact.docx'
  await hold('#dFile','slow-older.docx',docx('ООО «Старый»'))
  assert await page.locator('#d3').evaluate('el => el.inert')
  await upload('#dFile','latest.docx',docx('ООО «Последний»'))
  await active('#dFileInfo','latest.docx')
  await release('slow-older.docx')
  await active('#dFileInfo','latest.docx')
  assert 'Последний' in await page.locator('#dFound').inner_text()
  assert not await page.locator('#d3').evaluate('el => el.inert')

  await page.locator('#tabRestore').click()
  original_key=(artifacts/'key.xlsx').read_bytes()
  anonymous=(artifacts/'anonymous.csv').read_bytes()
  await upload('#rFile','previous.csv',anonymous)
  await upload('#rKey','previous_KEY.xlsx',original_key)
  await active('#rFileInfo','previous.csv')
  await active('#rKeyInfo','previous_KEY.xlsx')
  await page.locator('#r3').wait_for()
  for selector,name in (('#rFile','broken.xlsx'),('#rKey','broken_KEY.xlsx')):
   await upload(selector,name,b'invalid zip')
   await page.locator('#rLoadStatus').filter(has_text=name).wait_for()
   await active('#rFileInfo','previous.csv')
   await active('#rKeyInfo','previous_KEY.xlsx')
   assert await page.locator('#r3').is_visible()
  async with page.expect_download() as downloaded:
   await page.locator('#btnRestore').click()
  assert (await downloaded.value).suggested_filename=='previous_restored.csv'
  await hold('#rFile','slow-restore.csv',first)
  await hold('#rKey','slow-older_KEY.xlsx',original_key)
  assert await page.locator('#r3').evaluate('el => el.inert')
  await upload('#rFile','latest_restore.csv',anonymous)
  await upload('#rKey','latest_KEY.xlsx',original_key)
  await active('#rFileInfo','latest_restore.csv')
  await active('#rKeyInfo','latest_KEY.xlsx')
  await release('slow-restore.csv')
  await release('slow-older_KEY.xlsx')
  await active('#rFileInfo','latest_restore.csv')
  await active('#rKeyInfo','latest_KEY.xlsx')
  assert not await page.locator('#r3').evaluate('el => el.inert')
  result['transactional_file_replacement']=True

  result.update(errors=errors,network_requests=[x for x in requests if x.startswith(('http:','https:'))],offline=True)
  await page.screenshot(path=str(artifacts/'offline.png'),full_page=True)
  (artifacts/'browser-results.json').write_text(json.dumps(result,ensure_ascii=False,indent=2));print(json.dumps(result,ensure_ascii=False))
  assert not errors and not result['network_requests'] and result['version']==version
  await browser.close()
asyncio.run(main())
