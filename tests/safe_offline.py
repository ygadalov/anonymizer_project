"""Run against the built HTML with Playwright, optionally set CHROMIUM_PATH."""
import os
from pathlib import Path
from playwright.sync_api import sync_playwright

root = Path(__file__).resolve().parents[1]
with sync_playwright() as pw:
    browser = pw.chromium.launch(executable_path=os.getenv("CHROMIUM_PATH"))
    context = browser.new_context(offline=True)
    page = context.new_page()
    requests, errors = [], []
    page.on("request", lambda r: requests.append(r.url))
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.goto((root / "Redact_v6.4.html").as_uri())
    tip=page.get_by_role("button",name="О режимах экспорта")
    tip.focus()
    page.locator(".tt-body").filter(has_text="Внутренний режим").wait_for(state="visible")
    page.keyboard.press("Tab")
    assert page.locator("#safeSettings").is_hidden()
    page.locator("#file").set_input_files(dict(name="broken.xlsx", mimeType="application/octet-stream", buffer=b"broken"))
    page.wait_for_function("document.querySelector('#fileInfo').textContent.includes('Не удалось прочитать')")
    assert page.locator("#safeSettings").is_hidden()
    book = page.evaluate("""async () => {
      const w=new ExcelJS.Workbook(), s=w.addWorksheet('Private');
      s.getCell('B2').value='Контрагент';s.getCell('C2').value='Сумма';s.getCell('D2').value='Дни просрочки';s.getCell('D3').value=14;
      s.getCell('B3').value='000123'; s.getCell('C3').value=false;
      s.getCell('B4').value={richText:[{text:'ООО '},{text:'«Тест»',font:{bold:true}}]}; s.getCell('C4').value=123;
      s.getCell('B5').value=new Date('2024-01-01T00:00:00Z');
      s.getCell('C5').value={formula:'1+1',result:2};
      s.getCell('B3').note='Private note';
      w.addWorksheet('Invisible',{state:'veryHidden'}).getCell('A1').value='Secret';
      return Array.from(await w.xlsx.writeBuffer());
    }""")
    page.locator("#file").set_input_files(dict(name="source.xlsx", mimeType="application/octet-stream", buffer=bytes(book)))
    page.locator("#aiColumns select").first.wait_for()
    assert page.get_by_role("tab",name="Таблица Excel").count()==1
    assert "скрытый" in page.locator("#sheet").inner_text()
    page.locator("#headerRow").fill("2")
    page.locator("#headerRow").dispatch_event("change")
    assert page.locator("#safeExport").is_visible()
    assert page.locator("#safeSave").is_disabled() and page.locator("#safeSaveKey").is_disabled()
    page.locator("#aiAll").click()
    assert page.get_by_label("Действие для Сумма",exact=True).input_value()=="alias"
    page.locator("#aiReset").click()
    assert page.get_by_label("Действие для Контрагент",exact=True).input_value()==""
    page.locator("#aiSuggest").click()
    assert page.get_by_label("Действие для Контрагент",exact=True).input_value()=="alias"
    assert page.get_by_label("Действие для Сумма",exact=True).input_value()=="skip"
    assert page.get_by_label("Действие для Дни просрочки",exact=True).input_value()=="keep"
    assert page.get_by_label("Заголовок для Контрагент",exact=True).input_value()=="keep"
    page.locator("#safeResult").wait_for(state="visible")
    assert page.locator("#safeBuild").is_enabled()
    assert page.locator("#safeResult .legend").get_by_text("найдено", exact=True).is_visible()
    assert page.locator("#safeResult .legend").get_by_text("замена", exact=True).is_visible()
    assert "без изменений:" in page.locator("#aiPreviewStats").inner_text()
    page.locator("#safePassword").fill("long local test phrase")
    page.locator("#safeBuild").click()
    with page.expect_download() as quick_file:
        page.locator("#safeSave").click()
    assert quick_file.value.path().read_bytes().startswith(b"PK")
    assert page.locator("#safeSaveKey").is_enabled()
    page.get_by_label("Действие для Сумма",exact=True).select_option("")
    assert page.locator("#aiColumns select[data-column]").first.bounding_box()["width"]==264
    assert page.locator("#aiArea").is_hidden()
    page.locator("#safePreview").click()
    page.wait_for_function("document.querySelector('#aiExportStatus').textContent.includes('Сумма')")
    assert page.locator("#safeExport").is_visible() and page.locator("#safeSave").is_disabled()
    assert page.locator("#aiColumns tr.active").count()==1
    assert page.locator("#aiColumns .samples span").count()>1
    page.get_by_label("Действие для Контрагент",exact=True).select_option("alias")
    page.get_by_label("Действие для Сумма",exact=True).select_option("skip")
    counterparty=page.get_by_label("Действие для Контрагент",exact=True)
    for action, expected in [('keep','ООО «Тест»'),('skip','Исключено'),('alias','Объект ')]:
        counterparty.select_option(action)
        page.locator("#safePreview").click()
        row=page.locator("#safeRows tr").filter(has=page.get_by_role('cell',name='4',exact=True))
        page.locator("#safeResult").wait_for(state="visible")
        assert expected in row.locator("td").nth(1).inner_text()
    page.get_by_label("Заголовок для Контрагент",exact=True).select_option("keep")
    page.get_by_label("Действие для Дни просрочки",exact=True).select_option("keep")
    page.get_by_label("Заголовок для Дни просрочки",exact=True).select_option("custom")
    page.locator("#safePreview").click()
    page.wait_for_function("document.querySelector('#aiExportStatus').textContent.includes('Укажите новый заголовок')")
    assert page.locator("#safeBuild").is_disabled()
    page.get_by_label("Новое название для Дни просрочки",exact=True).fill("Просрочка, дни")
    with page.expect_download() as profile_download:
        page.locator("#aiSaveProfile").click()
    profile=profile_download.value.path().read_bytes()
    assert "Контрагент" not in profile.decode() and "000123" not in profile.decode()
    page.locator("#aiReset").click()
    page.locator("#aiLoadProfile").set_input_files(dict(name="rules.json",mimeType="application/json",buffer=profile))
    page.wait_for_function("document.querySelector('#aiRulesInfo').textContent.includes('применены')")
    assert page.get_by_label("Действие для Сумма",exact=True).input_value()=="skip"
    page.locator("#safePreview").click()
    page.locator("#safeExport").wait_for(state="visible")
    assert page.locator("#safeRows tr").first.locator("td").first.inner_text()=="3"
    assert "Контрагент" in page.locator("#aiPreviewHead").inner_text()
    assert "Сумма" in page.locator("#aiPreviewHead").inner_text()
    assert "Исключено" in page.locator("#safeRows").inner_text()
    assert "000123" in page.locator("#safeRows").inner_text()
    def saved(button):
        with page.expect_download() as info:
            page.locator(button).click(timeout=5000)
        return info.value.path().read_bytes()
    if os.getenv("REDACT_SCREENSHOT"):
        page.screenshot(path=os.environ["REDACT_SCREENSHOT"], full_page=True)
    page.locator("#safePassword").fill("long local test phrase")
    page.locator("#safeBuild").click()
    table_file=saved("#safeSave")
    table_key=saved("#safeSaveKey")
    table_check=page.evaluate("""async ([raw,key])=>{
      const bytes=Uint8Array.from(raw);
      const records=await SafeKey.open(key,bytes,'long local test phrase');
      const w=new ExcelJS.Workbook(); await w.xlsx.load(bytes);
      const sheet=w.worksheets[0];
      return [records.original.map(c=>c.address),sheet.getCell('A2').value,sheet.getCell('B2').value,sheet.getCell('A1').value,sheet.getCell('C1').value,sheet.getCell('C2').value];
    }""",[list(table_file),table_key.decode()])
    assert table_check[0]==['B2','D2','B3','D3','B4','B5'] and table_check[1].startswith('Объект ')
    assert table_check[2:]==[None,'Контрагент','Просрочка, дни',14]
    page.locator("label:has(#destInternal)").click()
    assert page.locator("#colsTable").is_visible()
    assert page.locator("#safeExport").is_hidden()
    page.locator("label:has(#destAI)").click()
    assert page.get_by_label("Действие для Контрагент",exact=True).input_value()=="alias"
    page.locator('label:has(input[name=sheetMode][value=free])').click()
    assert page.locator("#aiFree").is_visible()
    page.locator("#safeRange").fill("B3:C5")
    page.locator("#safeValues").select_option("keep")
    page.locator("#safePreview").click()
    page.wait_for_function("document.querySelector('#safeRows').textContent.includes('C5')")
    assert page.locator("#aiPreviewHead th").all_text_contents()==["Ячейка","Было","Стало","В выгрузке"]
    assert page.locator("#safeBuild").is_disabled()
    page.locator("#safeExclude").fill("C5")
    page.locator("#safePreview").click()
    page.locator("#safeExport").wait_for(state="visible")
    page.locator("#safeValues").click()
    page.locator(".dd-opt").filter(has_text="Исключить").click()
    assert page.locator("#safeExport").is_visible() and page.locator("#safeSave").is_disabled()
    page.locator("#safeValues").select_option("keep")
    page.locator("#safePreview").click()
    page.locator("#safeExport").wait_for(state="visible")
    page.locator("#aiOnlyChanged").check()
    assert page.locator("#safeRows").get_by_text("C3",exact=True).count()==0
    assert page.locator("#safeRows").get_by_text("C5",exact=True).is_visible()
    assert page.locator("#safeBuild").is_enabled()
    page.locator("#safePassword").fill("long local test phrase")
    page.locator("#safeBuild").click()
    page.locator("#safeSave").wait_for()
    exported=saved("#safeSave")
    key=saved("#safeSaveKey")
    from zipfile import ZipFile
    from io import BytesIO
    with ZipFile(BytesIO(exported)) as archive:
        assert len(archive.namelist()) == 5
        sheet=archive.read("xl/worksheets/sheet1.xml")
        assert b"000123" not in sheet and b"<f>" not in sheet
    page.locator("#tabRestore").click()
    def upload(selector, name, data):
        page.locator(selector).set_input_files(dict(name=name,mimeType="application/octet-stream",buffer=data))
    upload("#safeReturn","Export.xlsx",exported)
    upload("#safeKeyFile","Export.redactkey",key)
    page.locator("#safeUnlock").fill("long local test phrase")
    restored=saved("#safeRestore")
    values=page.evaluate("""async b=>{
      const w=new ExcelJS.Workbook(); await w.xlsx.load(Uint8Array.from(b));
      const s=w.getWorksheet('Private');return ['B3','C3','B4','C4','B5','C5'].map(a=>{const v=s.getCell(a).value;return v instanceof Date?v.toISOString():v});
    }""",list(restored))
    assert values == ['000123',False,'ООО «Тест»',123,'2024-01-01T00:00:00.000Z',None],values
    rejection=page.evaluate("""async ()=>{
      const cells=[{address:'A1',type:'number',value:1250}];
      const bytes=await SafeXlsx.write(cells);
      async function rejected(input,secrets) {
        try {await SafeXlsx.verify(input,cells,secrets);return false;}catch{return true;}
      }
      const zip=await JSZip.loadAsync(bytes);
      const path='xl/worksheets/sheet1.xml';
      const sheet=await zip.file(path).async('string');
      zip.file(path,sheet.replace('1250','1251'),{createFolders:false});
      const wrong=await rejected(await zip.generateAsync({type:'uint8array'}),[]);
      zip.file(path,sheet,{createFolders:false});zip.file('docProps/custom.xml','<p/>');
      return [wrong,await rejected(await zip.generateAsync({type:'uint8array'}),[]),await rejected(bytes,['1.25e3'])];
    }""")
    assert all(rejection),rejection
    page.locator("#tabRedact").click()
    large=page.evaluate("""async()=>{const w=new ExcelJS.Workbook(),s=w.addWorksheet('Тест');
      s.addRow(['Контрагент']); for(let i=1;i<=30;i++) s.addRow(['Компания '+i]);
      return Array.from(await w.xlsx.writeBuffer());}""")
    upload("#file","many.xlsx",bytes(large))
    page.wait_for_function("document.querySelector('#sheet').textContent.includes('Тест')")
    page.locator("#aiAll").click()
    page.locator("#safePreview").click()
    page.locator("#safeNext").wait_for(state="visible")
    assert page.locator("#safeRows tr").count()==25
    page.locator("#safeNext").click()
    assert page.locator("#safeRows tr").count()==5
    page.reload()
    assert page.get_by_role("button",name="О настройках для ИИ").is_visible()
    upload("#aiLoadProfileFirst","rules.json",profile)
    page.wait_for_function("document.querySelector('#aiPendingProfile').textContent.includes('rules.json')")
    upload("#file","source.xlsx",bytes(book))
    page.wait_for_function("document.querySelector('#aiPendingProfile').textContent.includes('применены')")
    assert page.get_by_label("Действие для Сумма",exact=True).input_value()=="skip"
    assert page.get_by_label("Новое название для Дни просрочки",exact=True).input_value()=="Просрочка, дни"
    page.get_by_label("Действие для Сумма",exact=True).select_option("alias")
    upload("#aiLoadProfileFirst","rules.json",profile)
    page.wait_for_function("document.querySelector('#aiPendingProfile').textContent.includes('применены')")
    assert page.get_by_label("Действие для Сумма",exact=True).input_value()=="skip"
    typed=page.evaluate("""async()=>{const w=new ExcelJS.Workbook(),s=w.addWorksheet('Типы');
      s.addRow(['Компания','Сумма','Количество','Месяц','Квартал','Дата оплаты','Флаг','Дата сверки']);
      s.addRow(['00077',1250,10,'13.02.2024',new Date('2024-05-12Z'),new Date('2024-07-12Z'),false,'31.02.2024']);
      s.addRow(['00077',1750,20,'2024-02-16',new Date('2024-05-19Z'),new Date('2024-07-19Z'),true,'19.07.2024']);
      s.addRow(['Итого',{formula:'SUM(B2:B3)',result:3000},30,'Итого']);
      s.getCell('A918').value='Всего'; s.getCell('D918').value='Всего';
      return Array.from(await w.xlsx.writeBuffer());}""")
    upload("#file","typed.xlsx",bytes(typed))
    page.get_by_label("Действие для Флаг",exact=True).wait_for()
    def action(name):
        return page.get_by_label("Действие для "+name,exact=True)
    page.locator("#aiSuggest").click()
    assert action("Сумма").input_value()=="keep"
    assert action("Флаг").locator("option").evaluate_all("opts=>opts.map(o=>o.value)")==["","keep","skip"]
    for column,method in [("Компания","code"),("Сумма","round"),("Количество","synthetic"),("Месяц","month"),
                          ("Квартал","quarter"),("Дата оплаты","entityShift"),("Флаг","keep")]:
        action(column).select_option(method)
    assert "Даты" in page.get_by_label("Тип данных для Месяц",exact=True).locator("option").first.inner_text()
    manual_type=page.get_by_label("Тип данных для Дата сверки",exact=True)
    manual_type.select_option("date")
    action("Дата сверки").select_option("quarter")
    page.get_by_label("Столбец сущности для Дата оплаты",exact=True).select_option("1")
    page.locator("#safePreview").click()
    page.wait_for_function("document.querySelector('#aiExportStatus').textContent.includes('Не удалось прочитать дату')")
    assert page.locator("#safeBuild").is_disabled()
    action("Дата сверки").select_option("skip")
    with page.expect_download() as typed_profile_download:
        page.locator("#aiSaveProfile").click()
    typed_profile=typed_profile_download.value.path().read_bytes()
    manual_type.select_option("")
    upload("#aiLoadProfileFirst","typed-rules.json",typed_profile)
    page.wait_for_function("document.querySelector('#aiPendingProfile').textContent.includes('применены')")
    assert manual_type.input_value()=="date"

    page.get_by_label("Столбец сущности для Дата оплаты",exact=True).select_option("")
    page.get_by_label("Шаг округления для Сумма",exact=True).fill("500")
    page.locator("#safePreview").click()
    page.wait_for_function("document.querySelector('#aiExportStatus').textContent.includes('Выберите столбец сущности')")
    page.get_by_label("Столбец сущности для Дата оплаты",exact=True).select_option("1")
    page.locator("#safePreview").click()
    page.locator("#safePassword").fill("long local test phrase")
    page.locator("#safeBuild").click()
    assert "итоговых строк исключено: 2" in page.locator("#aiPreviewStats").inner_text()
    assert "Итоговая строка исключена" in page.locator("#safeRows").inner_text()
    typed_xlsx=saved("#safeSave")
    typed_key=saved("#safeSaveKey")
    values=page.evaluate("""async ([raw,key])=>{
      const bytes=Uint8Array.from(raw);
      const data=await SafeKey.open(key,bytes,'long local test phrase');
      const zip=await JSZip.loadAsync(bytes);
      const xml=await zip.file('xl/worksheets/sheet1.xml').async('string');
      const doc=new DOMParser().parseFromString(xml,'application/xml');
      return {cells:Object.fromEntries([...doc.querySelectorAll('c')].map(c=>[c.getAttribute('r'),c.textContent])),
        original:Object.fromEntries(data.original.map(c=>[c.address,c.value]))};
    }""",[list(typed_xlsx),typed_key.decode()])
    from datetime import date
    cells=values["cells"]
    assert "A4" not in cells and "B4" not in cells and "A918" not in cells and "D918" not in cells
    assert "A918" not in values["original"]
    assert cells["A2"].startswith("CODE-") and cells["A2"]==cells["A3"]
    assert cells["B2"]=="1500" and cells["B3"]=="2000"
    assert 0<=int(cells["C2"])<=100000 and cells["C2"]!="10"
    assert cells["D2"].startswith("2024-02-01") and cells["E2"].startswith("2024-04-01")
    shifted=[date.fromisoformat(cells[c][:10]) for c in ["F2","F3"]]
    assert 1<=abs((shifted[0]-date(2024,7,12)).days)<=30 and (shifted[1]-shifted[0]).days==7
    assert cells["G2"]=="0" and values["original"]["B2"]==1250
    assert values["original"]["F2"].startswith("2024-07-12")
    page.locator("#tabRestore").click()
    upload("#safeReturn","Export.xlsx",typed_xlsx)
    upload("#safeKeyFile","Export.redactkey",typed_key)
    page.locator("#safeUnlock").fill("long local test phrase")
    exact=saved("#safeRestore")
    checked=page.evaluate("""async raw=>{
      const w=new ExcelJS.Workbook(); await w.xlsx.load(Uint8Array.from(raw));
      const s=w.getWorksheet('Типы');
      return [s.getCell('A2').value,s.getCell('B2').value,s.getCell('C2').value,
        s.getCell('D2').value,s.getCell('F3').value.toISOString(),s.getCell('G2').value];
    }""",list(exact))
    assert checked==['00077',1250,10,'13.02.2024','2024-07-19T00:00:00.000Z',False]
    assert not errors,errors
    assert not any(url.startswith(('https:', 'http:')) for url in requests),requests
    print('Offline browser export and exact XLSX restoration passed')
    browser.close()
