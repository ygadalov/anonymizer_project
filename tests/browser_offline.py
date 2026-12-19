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
  result.update(errors=errors,network_requests=[x for x in requests if x.startswith(('http:','https:'))],offline=True)
  await page.screenshot(path=str(artifacts/'offline.png'),full_page=True)
  (artifacts/'browser-results.json').write_text(json.dumps(result,ensure_ascii=False,indent=2));print(json.dumps(result,ensure_ascii=False))
  assert not errors and not result['network_requests'] and result['version']==version
  await browser.close()
asyncio.run(main())
