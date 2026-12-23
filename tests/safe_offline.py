"""Offline regression for the shared preview, both exporters and exact recovery."""
import json
import os
import re
from pathlib import Path
from playwright.sync_api import sync_playwright

root = Path(__file__).resolve().parents[1]
version = re.search(r"ANON_VERSION\s*=\s*'([\d.]+)'", (root / "src/version.js").read_text(encoding="utf-8"))[1]
password = "local synthetic password"
with sync_playwright() as pw:
    browser = pw.chromium.launch(executable_path=os.getenv("CHROMIUM_PATH"))
    page = browser.new_page(offline=True)
    page.context.grant_permissions(["clipboard-read","clipboard-write"])
    requests, errors = [], []
    page.on("request", lambda r: requests.append(r.url))
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.goto((root / f"dist/Redact_v{version}.html").as_uri())

    def upload(selector, name, data):
        page.locator(selector).set_input_files(dict(name=name, mimeType="application/octet-stream", buffer=data))

    def fill_restore_password(value):
        # Finishing the file or key load resets the password, even if the row is already visible.
        page.wait_for_function("""() => {
            const row = document.querySelector('#rPassRow');
            const unlock = document.querySelector('#btnUnlock');
            return row && unlock && row.getClientRects().length > 0 &&
                !row.closest('[inert]') && !unlock.disabled;
        }""")
        field = page.locator("#rPass")
        field.fill(value)
        assert field.input_value() == value, "The restore password was cleared after filling"

    def saved(selector, expected_name=None):
        with page.expect_download() as info:
            page.locator(selector).click()
        download=info.value
        if expected_name:
            assert download.suggested_filename==expected_name
        return download.path().read_bytes()

    def change(selector, value):
        page.locator(selector).fill(str(value))
        page.locator(selector).dispatch_event("change")

    def generate_password(field):
        controls=page.locator(f'[data-password="{field}"]')
        password_input=page.locator(f"#{field}")
        button=controls.get_by_role("button",name="Сгенерировать пароль")
        previous=password_input.input_value()
        button.click()
        generated=password_input.input_value()
        assert len(generated)==24 and generated!=previous
        assert password_input.get_attribute("type")=="password"
        controls.get_by_role("button",name="Показать пароль",exact=True).click()
        assert password_input.get_attribute("type")=="text"
        controls.get_by_role("button",name="Скрыть пароль",exact=True).click()
        controls.get_by_role("button",name="Скопировать пароль",exact=True).click()
        page.locator("#toast").filter(has_text="Пароль скопирован").wait_for()
        assert page.evaluate("navigator.clipboard.readText()")==generated
        return generated

    source=page.evaluate("""async () => {
      const w=new ExcelJS.Workbook(), s=w.addWorksheet('Продажи');
      const headers=['Контрагент','Сумма','Дата','Код','Длинный код','Флаг','Примечание','Расчёт'];
      s.getRow(2).values=headers;
      s.getRow(3).values=['ООО «Ромашка»',1000,new Date('2026-01-01Z'),'000123','123456789012345678',false,'  А & Б  ',{formula:'1000+1',result:1001}];
      s.getRow(4).values=['ООО «Ромашка»',2000,new Date('2026-01-11Z'),'000123','123456789012345678',true,{text:'Ссылка',hyperlink:'https://example.invalid'},null];
      s.getCell('A3').note='Закрытое примечание';
      s.getCell('A918').value='Итого';s.getCell('B918').value=3000;s.getCell('D918').value='Всего';
      s.getCell('G5').value='Скрытая строка';s.getRow(5).hidden=true;
      s.getCell('I3').value='Скрытый столбец';s.getColumn(9).hidden=true;
      const t=w.addWorksheet('Поставки');t.getRow(1).values=headers;t.getRow(2).values=s.getRow(3).values.slice(0,9);
      w.addWorksheet('Секрет',{state:'hidden'}).getCell('A1').value='Скрытые данные';
      w.addWorksheet('Другой секрет',{state:'veryHidden'}).getCell('A1').value='Глубоко скрытые данные';
      const zip=await JSZip.loadAsync(await w.xlsx.writeBuffer());
      const part='xl/worksheets/sheet1.xml';
      const xml=await zip.file(part).async('string');
      zip.file(part,xml.replace('<row r="918"','<row r="6" hidden="1"/><row r="918"'));
      return Array.from(await zip.generateAsync({type:'uint8array'}));
    }""")
    upload("#file","broken.xlsx",b"broken")
    page.wait_for_function("document.querySelector('#fileLoadStatus').textContent.includes('Не удалось прочитать')")
    upload("#file","ДЗ_30.09.2026.xlsx",bytes(source))
    page.locator("#colsTable tr").first.wait_for()
    overview=page.locator("#workbookOverview")
    assert overview.evaluate("el=>el.previousElementSibling.id==='step1' && el.nextElementSibling.id==='step2'")
    assert [title.strip() for title in overview.locator("thead th").all_inner_texts()]==["Лист","Вид листа","Скрытые области"]
    sheet_tip=overview.get_by_role("button",name="Как открыть настройки листа")
    sheet_hint=page.locator(".tt-body").filter(has_text="Нажмите на название в столбце")
    sheet_tip.scroll_into_view_if_needed()
    page.evaluate("() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))")
    sheet_tip.hover()
    sheet_hint.wait_for(state="visible")
    page.mouse.move(0,0)
    sheet_tip.focus()
    sheet_hint.wait_for(state="visible")
    page.keyboard.press("Escape")
    overview_rows=page.locator("#workbookOverviewBody tr")
    overview_rows.nth(3).wait_for()
    assert overview_rows.count()==4
    sales_overview=overview_rows.filter(has_text="Продажи")
    sales_hidden=sales_overview.locator("details")
    assert "Строк: 2 · столбцов: 1" in sales_hidden.inner_text()
    sales_hidden.locator("summary").click()
    assert "Строки: 5–6" in sales_hidden.inner_text() and "Столбцы: I" in sales_hidden.inner_text()
    assert "Глубоко скрыт" in overview_rows.filter(has_text="Другой секрет").inner_text()
    page.locator("#workbookMode").select_option("free")
    page.locator("#workbookApplyMode").click()
    page.wait_for_function("[...document.querySelectorAll('#workbookOverviewBody select')].every(field=>field.value==='free')")
    assert sales_hidden.get_attribute("open") is not None
    sales_mode=overview.get_by_role("combobox",name="Вид листа Продажи",exact=True)
    delivery_mode=overview.get_by_role("combobox",name="Вид листа Поставки",exact=True)
    apply_sheet_modes=page.locator("#workbookApplySheetModes")
    assert apply_sheet_modes.is_disabled()
    sales_mode.select_option("table")
    assert apply_sheet_modes.is_enabled()
    overview.get_by_role("button",name="Продажи",exact=True).click()
    assert page.locator('input[name=sheetMode][value=free]').is_checked()
    assert sales_mode.input_value()=="table"
    apply_sheet_modes.click()
    assert page.locator('input[name=sheetMode][value=table]').is_checked()
    assert delivery_mode.input_value()=="free"
    assert apply_sheet_modes.is_disabled()
    assert "Изменения применены" in page.locator("#workbookSheetModeStatus").inner_text()
    page.locator("#workbookMode").select_option("table")
    page.locator("#workbookApplyMode").click()
    page.wait_for_function("[...document.querySelectorAll('#workbookOverviewBody select')].every(field=>field.value==='table')")
    mode_button=page.locator("#workbookApplyMode").bounding_box()
    mode_status=page.locator("#workbookModeStatus").bounding_box()
    assert mode_status and abs((mode_button["y"]+mode_button["height"]/2)-(mode_status["y"]+mode_status["height"]/2))<=1
    delivery_link=overview.get_by_role("button",name="Поставки",exact=True)
    assert delivery_link.locator("span").evaluate("el=>getComputedStyle(el).textDecorationLine")=="none"
    assert delivery_link.locator("svg").count()==0
    delivery_link.click()
    assert page.locator("#sheet").input_value()=="1"
    change("#seed","synthetic fixed test seed")
    change("#factor",0.663)
    change("#shiftDays",10)
    for sheet_name,header in [("Продажи",2),("Поставки",1)]:
        page.locator("#sheet").select_option(label=next(x for x in page.locator("#sheet option").all_text_contents() if x.startswith(sheet_name)))
        change("#headerRow",header)
        for column,kind,method in [(1,"text","fake"),(2,"number","scale"),(3,"date","shift"),(5,"id","keep")]:
            row=page.locator(f'#colsTable tr[data-c="{column}"]')
            row.locator('select[data-k="type"]').select_option(kind)
            row.locator('select[data-k="method"]').select_option(method)
        page.locator('#colsTable tr[data-c="1"] input[data-p="group"]').fill("Тестовая группа")
        page.locator('#colsTable tr[data-c="1"] input[data-p="group"]').dispatch_event("change")

    profile=saved("#btnSaveProfile")
    assert all(value not in profile.decode() for value in ["ДЗ_30.09.2026.xlsx","Продажи","Контрагент","000123","synthetic fixed test seed"])
    upload("#profileFile","rules.json",profile)
    page.wait_for_function("document.querySelector('#settingsInfo').textContent.includes('по порядку')")
    assert page.locator("#modeSafe").is_hidden()
    assert page.locator("#btnPrepareAI").is_visible()
    assert page.locator("#btnDownload").is_visible()
    assert "Листов: 2 из 4 · листы целиком" in page.locator("#internalExportScope").inner_text()
    page.locator("#internalExportDetails summary").click()
    assert page.locator("#internalExportSheets").inner_text()=="Продажи, Поставки"
    internal=saved("#btnDownload")
    assert page.get_by_role("heading",name="Ключ внутреннего файла").is_visible()
    assert page.locator("#btnKey").is_visible()
    assert page.locator("#btnDownload + #btnExternal + #btnPrepareAI").count()==1
    page.locator("#keyPass").fill("A123456")
    page.locator("#btnKey").click()
    assert "не короче 8 символов" in page.locator("#toast").inner_text()
    page.locator("#keyPass").fill("A1234567")
    saved("#btnKey","ДЗ_30.09.2026_KEY.redactkey")
    legacy_password=generate_password("keyPass")
    assert page.locator('[data-password="keyPass"] input').count()==1
    legacy_key=saved("#btnKey")

    ai_button=page.locator("#btnPrepareAI")
    assert ai_button.get_attribute("aria-expanded")=="false"
    assert ai_button.evaluate("(button)=>getComputedStyle(button).backgroundColor")=="rgba(0, 0, 0, 0)"
    ai_button.click()
    assert page.locator("#modeSafe").is_visible()
    assert ai_button.get_attribute("aria-expanded")=="true"
    assert ai_button.evaluate("(button)=>getComputedStyle(button).backgroundColor")!="rgba(0, 0, 0, 0)"
    ai_button.click()
    assert page.locator("#modeSafe").is_hidden()
    assert ai_button.get_attribute("aria-expanded")=="false"
    ai_button.click()
    assert page.locator("#modeSafe").is_visible()
    assert page.locator("#safeBuild").is_disabled()
    range_tip=page.get_by_role("button",name="О листах и диапазонах")
    range_tip.focus()
    page.locator(".tt-body").filter(has_text="A3:H100").wait_for(state="visible")
    page.keyboard.press("Escape")
    control_tip=page.get_by_role("button",name="О контрольных словах и значениях")
    control_tip.focus()
    page.locator(".tt-body").filter(has_text="лист и адрес ячейки").wait_for(state="visible")
    assert page.locator("#safeSecrets").is_hidden()
    page.keyboard.press("Escape")
    review=page.locator("#safeReviewTable")
    def review_tab(tab):
        page.locator(f'label:has(input[name=safeReviewTab][value={tab}])').click()
    review_tab("excluded")
    assert "H3" in review.inner_text()
    review_tab("total")
    assert "D918" in review.inner_text() and "Всего" in review.inner_text()
    review_tab("header")
    assert "C2" in review.inner_text() and "Дата" in review.inner_text()
    review_tab("data")
    assert "C2" not in review.inner_text()
    assert "G3" in review.inner_text()
    confirmation_hint=page.locator("#safeConfirmationHint")
    assert confirmation_hint.is_visible()
    assert "включение исходных значений и исключение перечисленных ячеек" in confirmation_hint.inner_text()
    page.locator("#safeKeepConfirm").check()
    assert page.locator("#safeBuild").is_disabled()
    assert "включение исходных значений" not in confirmation_hint.inner_text()
    assert "исключение перечисленных ячеек" in confirmation_hint.inner_text()
    page.locator("#safeExcludeConfirm").check()
    assert confirmation_hint.is_hidden()
    page.locator("#safePassword").fill("A1234567890123")
    assert page.locator("#safeBuild").is_disabled()
    assert "от 15 символов" in page.locator("#safeBlockText").inner_text()
    page.locator("#safeBlockAction").click()
    assert page.locator("#safePassword").evaluate("el=>el===document.activeElement")
    assert page.locator("#safeSave").is_disabled()
    password=generate_password("safePassword")
    page.get_by_text("Контрольные слова и значения",exact=True).click()
    page.locator("#safeSecrets").fill("000123")
    page.locator("#safeBuild").click()
    page.wait_for_function("document.querySelector('#aiVerificationCells').textContent.includes('контрольное значение')")
    assert "«Продажи» · D3" in page.locator("#aiVerificationCells").inner_text()
    assert page.locator("#safeSave").is_disabled()
    page.locator("#safeSecrets").fill("")
    page.locator("#safeBuild").click()
    external=saved("#safeSave","ДЗ_30.09.2026_redact_AI.xlsx")
    key=saved("#safeSaveKey","ДЗ_30.09.2026_KEY_AI.redactkey")
    parity=page.evaluate("""async ([inside,outside,key,password])=>{
      const a=new ExcelJS.Workbook(); await a.xlsx.load(Uint8Array.from(inside));
      const bytes=Uint8Array.from(outside), k=await SafeKey.open(key,bytes,password);
      const zip=await JSZip.loadAsync(bytes);
      const read=async n=>{
        const xml=await zip.file('xl/worksheets/sheet'+n+'.xml').async('string');
        return new DOMParser().parseFromString(xml,'application/xml');
      };
      for(const [index,s] of k.sheets.entries()) {
        const xml=await read(index+1);
        for(const entry of s.original) {
          const obj=a.getWorksheet(s.sheet).getCell(entry.address).value;
          const canonical=obj instanceof Date?obj.toISOString():obj?.text??obj;
          const cell=xml.querySelector('c[r="'+entry.output+'"]');
          const type=cell.getAttribute('t'), raw=cell.textContent;
          const actual=type==='n'?Number(raw):type==='b'?raw==='1':raw;
          if(actual!==canonical || actual!==entry.published) throw Error(entry.address);
        }
      }
      const parts=await Promise.all(Object.values(zip.files).map(f=>f.async('string')));
      const first=k.sheets[0].original, next=k.sheets[1].original;
      const get=(rows,address)=>rows.find(x=>x.address===address)?.published;
      return {names:k.sheets.map(s=>s.sheet),parts:parts.length,
        forbidden:parts.some(t=>/Ромашка|Закрытое|Продажи|Скрытый|example.invalid|<f>/.test(t)),
        sums:[get(first,'B3'),get(first,'B4'),get(first,'B918')],
        name:get(first,'A3'),repeat:get(first,'A3')===get(first,'A4')&&get(first,'A3')===get(next,'A2'),
        totals:[get(first,'A918'),get(first,'D918')],
        addresses:['A2','A3','A4','A918'].map(addr=>first.find(x=>x.address===addr)?.output),
        date:get(first,'C3'),formula:a.worksheets[0].getCell('H3').formula,
        code:[get(first,'D3'),get(first,'E3'),get(first,'F3'),get(first,'G3')]};
    }""",[list(internal),list(external),key.decode(),password])
    assert parity["names"]==["Продажи","Поставки"] and parity["parts"]==6 and not parity["forbidden"],parity
    assert parity["repeat"] and "ООО" in parity["name"] and parity["formula"]=="1000+1"
    assert parity["sums"]==[663,1326,1989] and parity["totals"]==["Итого","Всего"]
    assert parity["addresses"]==["A1","A2","A3","A4"]
    assert parity["date"]=="2026-01-11T00:00:00.000Z"
    assert parity["code"]==["000123","123456789012345678",False,"  А & Б  "]
    review_tab("header")
    first_sheet='[data-sheet="1"]'
    review.locator(f'[data-change=header]{first_sheet}[data-value=A]').select_option("custom")
    assert page.locator("#safeBuild").is_disabled()
    assert "название" in page.locator("#safeBlockText").inner_text()
    page.locator("#safeBlockAction").click()
    title=review.locator(f'[data-change=header-text]{first_sheet}[data-value=A]')
    assert title.evaluate("el=>el===document.activeElement")
    title.fill("Организация-покупатель")
    title.dispatch_event("change")
    review.locator(f'[data-change=header]{first_sheet}[data-value=B]').select_option("neutral")
    page.locator('label:has(input[name=previewView][value=export])').click()
    assert "Организация-покупатель" in page.locator("#previewTable thead").inner_text()
    assert "Столбец B" in page.locator("#previewTable thead").inner_text()
    review_tab("data")
    note_row=review.locator("tr").filter(has_text="G3").first
    note_row.get_by_role("button",name="Показать ячейки").click()
    note_row.get_by_role("checkbox",name="Исключить G3",exact=True).check()
    note_row.get_by_role("button",name="Исключить отмеченные").click()
    review_tab("total")
    review.locator("tr").filter(has_text="D918").get_by_role("button",name="Исключить из выгрузки").click()
    assert not page.locator("#safeKeepConfirm").is_checked()
    review_tab("excluded")
    assert "G3" in review.inner_text() and "D918" in review.inner_text()
    review.locator("tr").filter(has_text="D918").get_by_role("button",name="Отменить исключение").click()
    assert "D918" not in review.inner_text()
    profile=saved("#safeSaveProfile")
    assert json.loads(profile)["ai"]["sheets"][0]["cells"]==["G3"]
    assert b"000123" not in profile and "Ромашка" not in profile.decode()
    assert not page.locator("#safeExcludeConfirm").is_checked()
    page.locator("#safeKeepConfirm").check()
    page.locator("#safeExcludeConfirm").check()
    page.locator("#safeBuild").click()
    page.wait_for_function("!document.querySelector('#safeBuild').disabled")
    assert page.locator("#safeSave").is_enabled(),page.locator("#aiExportStatus").inner_text()
    edited, edited_key=saved("#safeSave"),saved("#safeSaveKey")
    edited_cells=page.evaluate("""async ([bytes,key,password])=>{
      const {sheets}=await SafeKey.open(key,Uint8Array.from(bytes),password);
      return sheets[0].original;
    }""",[list(edited),edited_key.decode(),password])
    by_address={cell["address"]:cell for cell in edited_cells}
    assert by_address["A2"]["published"]=="Организация-покупатель"
    assert by_address["A2"]["value"]=="Контрагент"
    assert "G3" not in by_address and "D918" in by_address
    upload("#profileFile","settings.json",profile)
    page.wait_for_function("document.querySelector('#safeProfileInfo').textContent.includes('загружены')")
    page.locator("#safeReview").wait_for()
    assert "G3" in review.inner_text() and not page.locator("#safeKeepConfirm").is_checked()
    sales_range=page.get_by_label("Диапазон листа Продажи",exact=True)
    sales_range.fill("A3:C4")
    page.locator("#safeScopeDetails summary").click()
    scope_sales=page.locator("#safeScopeList li").filter(has_text="Продажи")
    assert "A3:C4 · ячеек: 6" in scope_sales.inner_text()
    assert "листов с заданным диапазоном: 1" in page.locator("#safeScope").inner_text()
    assert "Другой секрет · исключён: скрытый лист" in page.locator("#safeScopeList").inner_text()
    assert "A3:C4" not in sales_overview.inner_text()
    assert page.locator("#safeSave").is_disabled()
    review_tab("total")
    assert "Всего" not in review.inner_text()
    sales_range.fill("invalid")
    assert "некорректный диапазон" in scope_sales.inner_text()
    assert page.locator("#safeBuild").is_disabled()
    page.locator("#safeBlockAction").click()
    assert sales_range.evaluate("el=>el===document.activeElement")
    page.locator("#safeSheets input").first.uncheck()
    assert "исключён из выгрузки" in scope_sales.inner_text()
    page.locator("#safeGoWorkbook").click()
    assert overview.locator("summary").first.evaluate("el=>el===document.activeElement")
    assert page.locator("#safeSave").is_disabled() and not page.locator("#safeKeepConfirm").is_checked()
    change("#factor",0.7)
    assert page.locator("#safeSaveKey").is_disabled()
    page.locator("#safeReview").wait_for()
    assert not page.locator("#safeKeepConfirm").is_checked()
    assert not page.locator("#safeExcludeConfirm").is_checked()

    checks=page.evaluate("""async ()=>{
      const cells=[{address:'B2',type:'string',value:'А & Б'},{address:'D4',type:'number',value:1250}];
      const plan={sheets:[{outputName:'Лист 1',cells}]};
      const bytes=await SafeXlsx.write(plan), path='xl/worksheets/sheet1.xml';
      async function reject(workbook, expected=plan, controls=[], originals=[]) {
        try {await SafeXlsx.verify(workbook,expected,controls,originals);return false;}catch{return true;}
      }
      async function alter(name,fn) {
        const zip=await JSZip.loadAsync(bytes);
        zip.file(name,fn(zip.file(name)?await zip.file(name).async('string'):''),{createFolders:false});
        return zip.generateAsync({type:'uint8array'});
      }
      const attempts=[
        [path,s=>s.replace('1250','1251')],[path,s=>s.replace('t="n"','t="b"')],
        [path,s=>s.replace('D4','C4')],[path,s=>s.slice(0,-3)],[path,s=>s.replace('</sheetData>','<row r="999"/></sheetData>')],
        ['xl/workbook.xml',s=>s.replace('</sheets>','<sheet name="Extra" sheetId="2"/></sheets>')],
        ['xl/comments1.xml',()=>'<comments/>'],
        ['xl/_rels/workbook.xml.rels',s=>s.replace('</Relationships>','<Relationship TargetMode="External"/></Relationships>')],
        ['custom.xml',()=>'<x/>'],
      ];
      const blocked=[];
      for(const [name,fn] of attempts) blocked.push(await reject(await alter(name,fn)));
      blocked.push(await reject(await alter(path,s=>s.replace('А &amp; Б','<r>Рома</r><r>шка</r>')),plan,['Ромашка']));
      blocked.push(await reject(bytes,plan,['1.25e3']));
      const date={sheets:[{outputName:'Лист 1',cells:[{address:'C9',type:'date',value:'2024-01-01T00:00:00.000Z'}]}]};
      const dateBytes=await SafeXlsx.write(date);
      blocked.push(await reject(dateBytes,date,['01.01.2024']));
      blocked.push(await reject(dateBytes,date,['45292']));
      blocked.push(await reject(dateBytes,date,['43830']));
      const leak={sheets:[{outputName:'Лист 1',cells:[{address:'A1',type:'string',value:'Оплата от ООО «Ромашка» по договору'}]}]};
      blocked.push(await reject(await SafeXlsx.write(leak),leak,[],['ооо «ромашка»']));
      const invalid=[...cells,{...cells[0]}];
      try {await SafeXlsx.write(invalid);blocked.push(false);}catch{blocked.push(true);}
      return blocked;
    }""")
    assert all(checks),checks

    page.locator("#tabRestore").click()
    assert page.locator("#rPassRow").is_hidden()
    assert page.locator("#rAIReply").is_hidden()
    upload("#rKey","ДЗ_30.09.2026_KEY_AI.redactkey",key)
    page.get_by_text(".xlsx для ИИ · зашифрован паролем",exact=True).wait_for()
    assert page.locator("#rPassRow").is_hidden()
    assert page.locator("#rAIReply").is_hidden()
    assert page.locator("#btnRClear").is_visible()
    upload("#rFile","wrong.csv",b"data\n123")
    page.locator("#rPairStatus").filter(has_text="формате .xlsx").wait_for()
    assert page.locator("#rPassRow").is_hidden()
    upload("#rFile","ДЗ_30.09.2026_redact_AI.xlsx",external)
    fill_restore_password(password)
    restore_controls=[page.locator(selector).bounding_box() for selector in ("#rPass","#btnUnlock","#btnRClear")]
    assert len({control["y"] for control in restore_controls})==1
    desktop_viewport=page.viewport_size
    page.set_viewport_size({"width":390,"height":800})
    for selector in ("#rPass","#btnUnlock","#btnRClear"):
        control=page.locator(selector).bounding_box()
        assert 0<=control["x"] and control["x"]+control["width"]<=390
    page.set_viewport_size(desktop_viewport)
    eye=page.locator("#rPassEye")
    eye.hover()
    assert eye.evaluate("el=>getComputedStyle(el).backgroundColor")=="rgba(0, 0, 0, 0)"
    page.get_by_role("button",name="Показать пароль",exact=True).click()
    assert page.locator("#rPass").get_attribute("type")=="text"
    assert eye.evaluate("el=>getComputedStyle(el).backgroundColor")=="rgba(0, 0, 0, 0)"
    page.get_by_role("button",name="Скрыть пароль",exact=True).click()
    assert page.locator("#rPass").get_attribute("type")=="password"
    page.locator("#btnUnlock").click()
    page.locator("#rAIResult").wait_for()
    assert page.locator("#rAIOptions").is_visible()
    assert page.locator("#rPassRow").is_hidden() and page.locator("#rPass").input_value()==""
    assert page.locator("#r2").is_hidden() and page.locator("#r3").is_hidden()
    reply=page.locator("#rAIReply")
    assert reply.is_visible()
    assert reply.locator("select").count()==0
    assert page.locator("#rAIReplyReplace").is_disabled()
    alias=parity["name"]
    text=f"У {alias} сумма 1250.\n<em>{alias}</em>; {alias}9; Контрагент 9999."
    page.locator("#rAIReplyInput").fill(text)
    page.locator("#rAIReplyReplace").click()
    restored_text=f"У ООО «Ромашка» сумма 1250.\n<em>ООО «Ромашка»</em>; {alias}9; Контрагент 9999."
    assert page.locator("#rAIReplyOutput").input_value()==restored_text
    assert "Заменено вхождений: 2" in page.locator("#rAIReplyStatus").inner_text()
    page.locator("#rAIReplyCopy").click()
    page.locator("#toast").filter(has_text="Ответ скопирован").wait_for()
    clipped=page.evaluate("navigator.clipboard.readText()").replace("\r\n","\n")
    assert clipped==restored_text, repr(clipped)
    assert page.evaluate("""() => {
      const cell=(address,value,published)=>({address,type:'string',publishedType:'string',value,published});
      const records=[
        {headerRow:1,methods:{D:{type:'date'}},original:[
          cell('A1','Исходный заголовок','Нейтральный заголовок'),
          cell('A2','Компания А','Контрагент 01'),
          cell('B2','Компания В','Контрагент 02'),
          cell('D2','1 янв 2026','2 янв 2026')
        ]},
        {headerRow:1,original:[
          cell('B2','Компания Б','Контрагент 01'),
          cell('C2','Первый проект','Проект 03')
        ]}
      ];
      return SafePlan.restoreReply('Контрагент 01 и Контрагент 02, Проект 03, Нейтральный заголовок, 2 янв 2026',SafePlan.replyDictionary(records));
    }""")=={"text":"Контрагент 01 и Компания В, Первый проект, Нейтральный заголовок, 2 янв 2026","replaced":2,"ambiguous":1}
    restored=saved("#rAIDownload")
    checked=page.evaluate("""async raw=>{
      const w=new ExcelJS.Workbook();await w.xlsx.load(Uint8Array.from(raw));
      return [w.worksheets.map(s=>s.name),w.worksheets[0].getCell('A3').value,w.worksheets[0].getCell('B3').value,
        w.worksheets[0].getCell('C3').value.toISOString(),w.worksheets[0].getCell('F3').value,
        w.worksheets[0].getCell('H3').value,w.worksheets[0].getCell('A918').value,w.worksheets[0].getCell('A1').value];
    }""",list(restored))
    assert checked==[["Продажи","Поставки"],"ООО «Ромашка»",1000,"2026-01-01T00:00:00.000Z",False,None,"Итого",None],checked
    columns=page.locator("#rAICols")
    org_action=columns.get_by_role("combobox",name="Действие для столбца A",exact=True)
    date_action=columns.get_by_role("combobox",name="Действие для столбца C",exact=True)
    assert "Контрагент" in columns.locator('tr[data-c="1"] .colname').inner_text()
    assert org_action.input_value()=="restore"
    org_action.select_option("keep")
    date_action.select_option("keep")
    page.locator("#rAISheet").select_option(label="Поставки")
    assert org_action.input_value()=="restore"
    page.locator("#rAISheet").select_option(label="Продажи")
    assert org_action.input_value()=="keep" and date_action.input_value()=="keep"
    partial=saved("#rAIDownload")
    partial_values=page.evaluate("""async raw=>{
      const w=new ExcelJS.Workbook();await w.xlsx.load(Uint8Array.from(raw));
      const [sales,delivery]=w.worksheets;
      return [sales.getCell('A3').value,sales.getCell('B3').value,sales.getCell('C3').value.toISOString(),
        sales.getCell('D3').value,sales.getCell('H3').value,sales.getCell('A1').value,delivery.getCell('A2').value];
    }""",list(partial))
    assert partial_values==[parity["name"],1000,parity["date"],"000123",None,None,"ООО «Ромашка»"],partial_values

    page.evaluate("""() => {
      window.recoveryWrites=0;
      const add=ExcelJS.Workbook.prototype.addWorksheet;
      ExcelJS.Workbook.prototype.addWorksheet=function(...args){window.recoveryWrites++;return add.apply(this,args);};
    }""")
    def reject_recovery(book, envelope, phrase):
        upload("#rFile","Export.xlsx",book)
        upload("#rKey","Export.redactkey",envelope)
        fill_restore_password(phrase)
        page.locator("#btnUnlock").click()
        page.wait_for_function("document.querySelector('#rPairStatus').textContent.includes('Проверьте')")
        assert page.locator("#rAIResult").is_hidden() and page.locator("#rAIOptions").is_hidden()
        assert page.locator("#rAIReply").is_hidden()
        assert page.locator("#rAIReplyInput").input_value()==""
        assert page.locator("#rAIReplyOutput").input_value()==""
        assert page.evaluate("window.recoveryWrites")==0

    reject_recovery(external,key,"wrong password")
    for field in ["data","salt","wrapIv","dataIv","wrapped"]:
        edited=json.loads(key)
        value=edited[field]
        edited[field]=("B" if value[0]=="A" else "A")+value[1:]
        reject_recovery(external,json.dumps(edited).encode(),password)
    upload("#rFile","Broken-export.xlsx",external[:-1]+bytes([external[-1]^1]))
    page.locator("#rLoadStatus").filter(has_text="Не удалось прочитать файл").wait_for()
    assert "Export.xlsx" in page.locator("#rFileInfo").inner_text()
    assert page.locator("#rAIResult").is_hidden()
    assert page.evaluate("window.recoveryWrites")==0
    foreign=page.evaluate("""async ([bytes,phrase])=>SafeKey.seal({version:2,sheets:[]},Uint8Array.from(bytes),phrase)""",
                          [list(external+b"x"),password])
    reject_recovery(external,foreign.encode(),password)
    repacked=page.evaluate("""async raw=>Array.from(await (await JSZip.loadAsync(Uint8Array.from(raw))).generateAsync({type:'uint8array',compression:'STORE'}))""",list(external))
    reject_recovery(bytes(repacked),key,password)
    cell_changed=page.evaluate("""async raw=>{
      const zip=await JSZip.loadAsync(Uint8Array.from(raw)),p='xl/worksheets/sheet1.xml';
      zip.file(p,(await zip.file(p).async('string')).replace('663','664'),{createFolders:false});
      return Array.from(await zip.generateAsync({type:'uint8array'}));
    }""",list(external))
    reject_recovery(bytes(cell_changed),key,password)

    # Real v6.3-style encrypted key through the existing restore UI.
    upload("#rFile","internal.xlsx",internal)
    upload("#rKey","old-format.redactkey",legacy_key)
    fill_restore_password("wrong password")
    page.locator("#rPass").press("Enter")
    page.locator("#rPairStatus").filter(has_text="Не удалось открыть ключ").wait_for()
    assert page.locator("#rAIReply").is_hidden()
    fill_restore_password(legacy_password)
    page.locator("#rPass").press("Enter")
    page.locator("#rAIReply").wait_for()
    page.locator("#rAIReplyInput").fill(f'Участник: {parity["name"]}. Сумма 1250.')
    page.locator("#rAIReplyReplace").click()
    assert page.locator("#rAIReplyOutput").input_value()=="Участник: ООО «Ромашка». Сумма 1250."
    assert page.evaluate("""() => {
      const key={dictionaries:[
        {pairs:[['Название А','Контрагент 01'],['Название В','Контрагент 02'],['12345','54321']]},
        {pairs:[['Название Б','Контрагент 01']]}
      ],smartNames:[['Иванов А. Б.','Участник 03']]};
      return SafePlan.restoreReply('Контрагент 01, Контрагент 02, Участник 03, 54321',SafePlan.internalReplyDictionary(key));
    }""")=={"text":"Контрагент 01, Название В, Иванов А. Б., 54321","replaced":2,"ambiguous":1}
    legacy_restored=saved("#btnRestore")
    assert legacy_restored.startswith(b"PK")
    assert page.locator("#rAIResult").is_hidden() and page.locator("#rPassRow").is_hidden()
    word=page.evaluate("""async value=>{
      const zip=new JSZip();
      const xml=document.implementation.createDocument('http://schemas.openxmlformats.org/wordprocessingml/2006/main','w:document');
      let node=xml.documentElement;
      for(const name of ['body','p','r','t'])
        node=node.appendChild(xml.createElementNS(xml.documentElement.namespaceURI,'w:'+name));
      node.textContent=value;
      zip.file('word/document.xml',new XMLSerializer().serializeToString(xml));
      return Array.from(await zip.generateAsync({type:'uint8array'}));
    }""",parity["name"])
    upload("#rFile","returned.docx",bytes(word))
    restored_word=saved("#btnRestore")
    word_xml=page.evaluate("""async bytes=>{
      const zip=await JSZip.loadAsync(Uint8Array.from(bytes));
      return zip.file('word/document.xml').async('string');
    }""",list(restored_word))
    assert "Ромашка" in word_xml and parity["name"] not in word_xml
    page.locator("#tabRedact").click()
    paged=page.evaluate("""async()=>{
      const workbook=new ExcelJS.Workbook(),sheet=workbook.addWorksheet('Проверка');
      sheet.addRow(['Название контрагента по договору','Комментарий']);
      sheet.addRow(['Компания '+ 'ДлинныйИдентификатор'.repeat(4),'Примечание '+ 'КонтрольныйКод'.repeat(4)]);
      for(let i=2;i<=53;i++) sheet.addRow(['Компания '+i,'Строка '+i]);
      return Array.from(await workbook.xlsx.writeBuffer());
    }""")
    upload("#file","many.xlsx",bytes(paged))
    for mode,total,last in [('table',53,3),('free',54,4)]:
        page.locator('label:has(input[name=sheetMode][value='+mode+'])').click()
        page.wait_for_function("(total)=>document.querySelector('#previewPageLabel').textContent==='Строки 1–25 из '+total",arg=total)
        assert page.locator("#previewTable tbody tr").count()==25
        assert page.locator("#previewPrev").is_disabled()
        if mode=="table":
            first_column=page.locator('#colsTable tr[data-c="1"]')
            first_column.locator('select[data-k="type"]').select_option("text")
            first_column.locator('select[data-k="method"]').select_option("pseudo")
            change('#colsTable tr[data-c="1"] input[data-p="prefix"]',"ЗаменяющийИдентификатор"*4)
            page.locator('#colsTable tr[data-c="2"] select[data-k="method"]').select_option("keep")
            page.locator("#btnPreview").click()
            row_handle=page.get_by_role("separator",name="Ширина столбца Строка",exact=True)
            row_heading=page.locator("#previewTable th").first
            row_width=row_heading.bounding_box()["width"]
            assert row_heading.evaluate("""heading=>{
              const label=document.createRange();
              label.selectNode(heading.firstChild);
              return label.getClientRects().length===1;
            }""")
            row_handle.press("ArrowRight")
            assert row_heading.bounding_box()["width"]==row_width+12
            handle=page.locator("#previewTable .preview-resize").nth(1)
            heading=page.locator("#previewTable th").nth(1)
            table=page.locator("#previewTable")
            handle.scroll_into_view_if_needed()
            box=handle.bounding_box()
            original_width=heading.bounding_box()["width"]
            original_height=heading.bounding_box()["height"]
            original_table_width=table.bounding_box()["width"]
            x=box["x"]+box["width"]/2
            y=box["y"]+box["height"]/2
            page.mouse.move(x,y)
            page.mouse.down()
            page.mouse.move(x-56,y,steps=4)
            page.mouse.up()
            assert heading.bounding_box()["width"]==original_width-56, (
                original_width, heading.bounding_box(), handle.get_attribute("aria-valuenow"), box,
            )
            assert heading.bounding_box()["height"]>original_height
            assert table.bounding_box()["width"]==original_table_width-56
            row=table.locator("tbody tr").first
            values=[
                (row.locator(".rv-detected"), "Компания "+"ДлинныйИдентификатор"*4),
                (row.locator(".rv-token"), "ЗаменяющийИдентификатор"*4),
                (row.locator("td").nth(2), "Примечание "+"КонтрольныйКод"*4),
            ]
            for value, full_text in values:
                assert full_text in value.text_content()
                assert value.evaluate("""element=>{
                  const style=getComputedStyle(element);
                  return style.whiteSpace==='nowrap' && style.textOverflow==='ellipsis'
                    && element.scrollWidth>element.clientWidth;
                }""")
            for index in range(2):
                grip=table.locator(".preview-resize").nth(index+1)
                grip.scroll_into_view_if_needed()
                before=int(grip.get_attribute("aria-valuenow"))
                grip_box=grip.bounding_box()
                grip_x=grip_box["x"]+grip_box["width"]/2
                grip_y=grip_box["y"]+grip_box["height"]/2
                page.mouse.move(grip_x,grip_y)
                page.mouse.down()
                page.mouse.move(grip_x+900-before,grip_y,steps=6)
                page.mouse.up()
                assert int(grip.get_attribute("aria-valuenow"))==900
                revealed=values[:2] if index==0 else values[2:]
                for value,_ in revealed:
                    assert value.evaluate("element=>element.scrollWidth<=element.clientWidth")
                grip.press("Home")
            handle.press("ArrowLeft")
            resized_width=original_width-12
        page.locator("#previewNext").click()
        assert page.locator("#previewPageLabel").inner_text()==f"Строки 26–50 из {total}"
        if mode=="table":
            assert row_heading.bounding_box()["width"]==row_width+12
            row_handle.dblclick()
            assert row_heading.bounding_box()["width"]==row_width
            assert heading.bounding_box()["width"]==resized_width
            handle.press("ArrowRight")
            assert heading.bounding_box()["width"]==resized_width+12
            handle.dblclick()
            assert heading.bounding_box()["width"]==original_width
        if mode=="table" and os.getenv("REDACT_SCREENSHOT"):
            page.locator("#step4").screenshot(path=os.environ["REDACT_SCREENSHOT"])
        page.locator("#previewNext").click()
        assert page.locator("#previewTable tbody tr").count()==last
        assert "Строка 53" in page.locator("#previewTable").inner_text()
        assert page.locator("#previewNext").is_disabled()
        page.locator("#previewPrev").click()
        assert page.locator("#previewPageLabel").inner_text()==f"Строки 26–50 из {total}"

    leak_source=page.evaluate("""async()=>{
      const workbook=new ExcelJS.Workbook(),sheet=workbook.addWorksheet('Проверка совпадений');
      sheet.addRow(['Контрагент','Комментарий']);
      sheet.addRow(['ООО «Ромашка»','Оплата от ООО «Ромашка» по договору']);
      sheet.addRow(['ООО «Ромашка»','Счёт для ООО «Ромашка»']);
      return Array.from(await workbook.xlsx.writeBuffer());
    }""")
    upload("#file","leak.xlsx",bytes(leak_source))
    page.wait_for_function("document.querySelector('#fileInfo').textContent.includes('leak.xlsx') && document.querySelectorAll('#colsTable tr[data-c]').length===2")
    page.locator('label:has(input[name=sheetMode][value=table])').click()
    page.locator('#colsTable tr[data-c="1"] select[data-k="method"]').select_option("fake")
    page.locator('#colsTable tr[data-c="2"] select[data-k="method"]').select_option("keep")
    page.locator("#btnPrepareAI").click()
    page.locator("#safeKeepConfirm").check()
    page.locator("#safePassword").fill(password)
    page.locator("#safeBuild").click()
    page.locator("#aiVerificationDetails").wait_for()
    diagnostics=page.locator("#aiVerificationCells").inner_text()
    assert "«Проверка совпадений» · B2" in diagnostics and "«Проверка совпадений» · B3" in diagnostics,diagnostics
    assert "из «Проверка совпадений» · A2" in diagnostics and "Ромашка" not in diagnostics
    assert page.locator("#safeSave").is_disabled() and page.locator("#safeSaveKey").is_disabled()
    if os.getenv("REDACT_DIAGNOSTICS"):
        page.locator("#aiVerificationDetails").screenshot(path=os.environ["REDACT_DIAGNOSTICS"])

    date_source=page.evaluate("""async()=>{
      const workbook=new ExcelJS.Workbook(),sheet=workbook.addWorksheet('Даты');
      sheet.addRow(['Дата отчёта']);
      sheet.addRow(['01.01.2026']);
      sheet.addRow(['02.01.2026']);
      return Array.from(await workbook.xlsx.writeBuffer());
    }""")
    upload("#file","dates.xlsx",bytes(date_source))
    page.wait_for_function("document.querySelector('#fileInfo').textContent.includes('dates.xlsx')")
    page.locator('label:has(input[name=sheetMode][value=table])').click()
    change("#headerRow",1)
    page.locator('#colsTable tr[data-c="1"] select[data-k="type"]').select_option("date")
    page.locator('#colsTable tr[data-c="1"] select[data-k="method"]').select_option("shift")
    change("#shiftDays",1)
    page.locator("#btnPrepareAI").click()
    page.locator("#safeKeepConfirm").check()
    page.locator("#safePassword").fill(password)
    page.locator("#safeBuild").click()
    dates_export=saved("#safeSave")
    from io import BytesIO
    from zipfile import ZipFile
    with ZipFile(BytesIO(dates_export)) as archive:
        sheet=archive.read("xl/worksheets/sheet1.xml").decode()
        assert "02.01.2026" in sheet and "03.01.2026" in sheet
    if not page.locator("#safeSecrets").is_visible():
        page.get_by_text("Контрольные слова и значения",exact=True).click()
    page.locator("#safeSecrets").fill("02.01.2026")
    page.locator("#safeBuild").click()
    page.locator("#aiVerificationDetails").wait_for()
    assert "«Даты» · A2" in page.locator("#aiVerificationCells").inner_text()
    assert page.locator("#safeSave").is_disabled()

    similar=page.evaluate("""async bytes=>{
      const archive=await JSZip.loadAsync(Uint8Array.from(bytes));
      archive.comment='Новый файл с такой же структурой';
      return Array.from(await archive.generateAsync({type:'uint8array'}));
    }""",source)
    upload("#file","similar.xlsx",bytes(similar))
    page.wait_for_function("document.querySelector('#fileInfo').textContent.includes('similar.xlsx')")
    upload("#profileFile","settings.json",profile)
    page.wait_for_function("document.querySelector('#safeProfileInfo').textContent.includes('исходный файл отличается')")
    page.locator("#btnPrepareAI").click()
    review_tab("header")
    assert review.locator(f'[data-change=header-text]{first_sheet}[data-value=A]').input_value()=="Организация-покупатель"
    review_tab("excluded")
    assert not review.locator('tr').filter(has_text="G3").count()

    csv='Код,Внешний номер,Сумма,Текст,Поле X\n000123,123456789012345678,-12.5,"Первая строка\nВторая, ""в кавычках""",ООО «Маяк Синтетический»\n000124,123456789012345679,0.25,=1+1,ООО «Маяк Синтетический»\n'
    upload("#file","sample.csv",csv.encode())
    page.wait_for_function("document.querySelector('#fileInfo').textContent.includes('sample.csv')")
    page.locator("#btnReset").click()
    company=page.locator('#colsTable tr[data-c="5"]')
    company.locator('select[data-k="type"]').select_option("text")
    company.locator('select[data-k="method"]').select_option("fake")
    page.locator("#btnPrepareAI").click()
    page.locator("#safeReview").wait_for()
    panel=page.locator("#modeSafe")
    assert "Исходный файл в формате .csv." in panel.inner_text()
    assert "соберёт файл .xlsx" in panel.inner_text()
    assert "Скрытые строки и столбцы" not in panel.inner_text()
    assert page.get_by_placeholder("Весь CSV").is_visible()
    assert page.locator("#safeScope").inner_text().startswith("Ячеек в выгрузке:")
    assert page.locator("#safeSave").inner_text()=="Скачать файл для ИИ"
    page.locator('label:has(input[name=previewView][value=export])').click()
    assert "123456789012345678" in page.locator("#previewTable").inner_text()
    assert not page.locator("#previewExportSheet").is_visible()
    page.locator("#safePassword").fill(password)
    assert page.locator("#safeBuild").is_disabled()
    assert "включение исходных значений" in confirmation_hint.inner_text()
    page.locator("#safeKeepConfirm").check()
    assert confirmation_hint.is_hidden()
    assert page.locator("#safeBuild").is_enabled()
    page.locator("#safeBuild").click()
    csv_export=saved("#safeSave","sample_redact_AI.xlsx")
    csv_key=saved("#safeSaveKey","sample_KEY_AI.redactkey")
    with ZipFile(BytesIO(csv_export)) as archive:
        xml=archive.read("xl/worksheets/sheet1.xml").decode()
        assert '<c r="A2" t="inlineStr"><is><t xml:space="preserve">000123</t>' in xml
        assert '<c r="B2" t="inlineStr"><is><t xml:space="preserve">123456789012345678</t>' in xml
        assert '<c r="C2" t="n"><v>-12.5</v>' in xml and '<c r="C3" t="n"><v>0.25</v>' in xml
        assert 'Первая строка\nВторая, "в кавычках"' in xml and '=1+1' in xml and '<f>' not in xml
        assert 'Маяк Синтетический' not in xml
        from xml.etree import ElementTree as ET
        csv_alias=''.join(ET.fromstring(xml).find('.//{*}c[@r="E2"]').itertext())
    page.locator("#tabRestore").click()
    upload("#rFile","sample_redact_AI.xlsx",csv_export)
    upload("#rKey","sample_KEY_AI.redactkey",csv_key)
    fill_restore_password(password)
    page.locator("#btnUnlock").click()
    page.locator("#rAIReplyInput").fill(f"Участник: {csv_alias}")
    page.locator("#rAIReplyReplace").click()
    assert page.locator("#rAIReplyOutput").input_value()=="Участник: ООО «Маяк Синтетический»"
    csv_restore=saved("#rAIDownload")
    restored_csv=page.evaluate("""async raw=>{
      const book=new ExcelJS.Workbook(); await book.xlsx.load(Uint8Array.from(raw));
      const sheet=book.getWorksheet('CSV');
      return sheet.getRow(2).values.slice(1);
    }""",list(csv_restore))
    assert restored_csv==["000123","123456789012345678",-12.5,'Первая строка\nВторая, "в кавычках"',"ООО «Маяк Синтетический»"]
    assert not errors,errors
    assert not any(url.startswith(('https:','http:')) for url in requests),requests
    print("Offline parity, totals, OOXML verification, protected restoration and legacy key passed")
    browser.close()
