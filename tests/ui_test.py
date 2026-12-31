"""Автотест стійки реєстрації (index.html): шлях гостя від Excel-файлу до відмітки в ньому.

Запуск із кореня репозиторію:
    pip install playwright openpyxl && python -m playwright install chromium
    python tests/ui_test.py            # або CHROME=/usr/bin/google-chrome python tests/ui_test.py

Файл Excel створюється тут же з вигаданими гостями й лежить у сховищі браузера, тож програма пише в нього
так само, як у файл на ноутбуці. Записане перечитує openpyxl, а не бібліотека самої програми.
Друк підмінено: перевіряється, що і скільки разів пішло б на принтер, а не сама етикетка.
Код виходу 0 – усі перевірки пройшли, 1 – є провали.
"""
import base64, datetime, functools, http.server, io, os, re, sys, threading
from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
T = datetime.datetime(2026, 10, 1, 14, 5)
HEAD = ['Позначка часу', '№', 'ПІБ', 'Компанія', 'Посада', 'Email', 'Мобільний телефон']
GUESTS = [
    [T, 1, 'Тестенко Олена', 'ТОВ «Приклад»', 'Інженер', 'olena@example.com', '+380670000001'],
    [T, 2, 'Зразок Іван Петрович', 'ФОП Зразок', 'Директор', 'ivan@example.com', '0670000002'],
    [T, 3, 'Пробна Марія', 'ТОВ «Проба»', '', 'maria@example.com', '+380670000003'],
]
EVENT = 'Тестовий захід · Київ'
R = []


def ok(name, cond, info=''):
    R.append(bool(cond))
    print('OK  ' if cond else 'FAIL', name, '' if cond else f'– {info}')


class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self, *a): pass


srv = http.server.ThreadingHTTPServer(('127.0.0.1', 0), functools.partial(Quiet, directory=ROOT))
threading.Thread(target=srv.serve_forever, daemon=True).start()
URL = f'http://127.0.0.1:{srv.server_address[1]}/index.html'

INIT = """
window.__prints = [];
window.print = () => window.__prints.push([...document.querySelectorAll('#badgeArea .badge')].map(b => b.innerText));
window.__pick = 'guests.xlsx';
window.showOpenFilePicker = async () => [await (await navigator.storage.getDirectory()).getFileHandle(window.__pick)];
// «файл відкрито в Excel»: запис відхиляється, поки __locked = true
const cw = FileSystemFileHandle.prototype.createWritable;
FileSystemFileHandle.prototype.createWritable = function (o) {
  return window.__locked ? Promise.reject(new DOMException('locked', 'NoModificationAllowedError')) : cw.call(this, o);
};
"""


def xlsx(rows, extra=False):
    wb = Workbook()
    for r in rows: wb.active.append(r)
    if extra:
        ws = wb.create_sheet('Програма')
        for r in (['Початок', 'Тема', 'Хвилин'], [T, 'Відкриття', 30], [T, 'Доповідь', 45], ['', 'Разом', '=SUM(C2:C3)']): ws.append(r)
        ws.column_dimensions['B'].width = 40
    out = io.BytesIO(); wb.save(out)
    return out.getvalue()


def put(pg, name, data):
    pg.evaluate("""async ([n, b]) => {
        const h = await (await navigator.storage.getDirectory()).getFileHandle(n, {create: true});
        const w = await h.createWritable(); await w.write(Uint8Array.from(atob(b), c => c.charCodeAt(0))); await w.close(); }""",
                [name, base64.b64encode(data).decode()])


def saved_book(pg):
    """Файл після запису, прочитаний openpyxl."""
    pg.wait_for_function("document.querySelector('#saveState').textContent.startsWith('✓')", timeout=10000)
    b = pg.evaluate("""async () => { const f = await (await (await navigator.storage.getDirectory()).getFileHandle('guests.xlsx')).getFile();
        return btoa(Array.from(new Uint8Array(await f.arrayBuffer()), c => String.fromCharCode(c)).join('')); }""")
    return load_workbook(io.BytesIO(base64.b64decode(b)))


def saved(pg):
    """Рядки списку з файлу: словники за назвами колонок."""
    rows = list(saved_book(pg).worksheets[0].iter_rows(values_only=True))
    return [dict(zip(rows[0], ['' if v is None else v for v in r])) for r in rows[1:]]


def extra_ok(pg):
    """Другий аркуш цілий: дати, тексти й формула."""
    wb = saved_book(pg)
    return wb.sheetnames == ['Sheet', 'Програма'] and [c.value for c in wb['Програма'][2]] == [T, 'Відкриття', 30] and wb['Програма']['C4'].value == '=SUM(C2:C3)'


def guest(rows, name):
    return next((r for r in rows if r['ПІБ'] == name), {})


def prints(pg):
    pg.wait_for_timeout(200)
    return pg.evaluate('window.__prints')


def fill_phone(pg, phone):
    # при фокусі програма ставить курсор у кінець поля; без паузи текст дописався б замість заміни
    pg.focus('#fPhone'); pg.wait_for_timeout(100); pg.fill('#fPhone', phone)


def fill(pg, name, company, email, phone):
    pg.click('#btnWalkIn')
    for k, v in (('#fName', name), ('#fCompany', company), ('#fEmail', email)): pg.fill(k, v)
    fill_phone(pg, phone)


with sync_playwright() as p:
    b = p.chromium.launch(executable_path=os.environ.get('CHROME') or None, args=['--no-sandbox'])
    pg = b.new_context().new_page()
    errs, dialogs = [], []
    pg.on('pageerror', lambda e: errs.append(str(e)))
    pg.on('dialog', lambda d: (dialogs.append(d.message), d.accept()))
    pg.add_init_script(INIT)
    pg.goto(URL)
    put(pg, 'guests.xlsx', xlsx([HEAD] + GUESTS, extra=True))
    put(pg, 'other.xlsx', xlsx([['Товар', 'Ціна'], ['Кабель', 100]]))

    # 1 підготовка
    pg.click('#btnOpen'); pg.wait_for_selector('#st1.done')
    ok('список відкрито', 'учасників: 3' in pg.inner_text('#st1res'), pg.inner_text('#st1res'))
    if pg.locator('#btnPerm').is_visible(): pg.click('#btnPerm')
    pg.wait_for_selector('#st2.done')
    ok('без назви заходу почати не можна', pg.is_disabled('#btnStart'))
    pg.fill('#eventName', EVENT); pg.click('#btnTestSkip'); pg.click('#btnStart')
    ok('робочий екран показує всіх', pg.inner_text('#sTotal') == '3' and pg.locator('#list tbody tr').count() == 3)

    # 2 гість зі списку
    pg.fill('#search', 'тестен'); pg.press('#search', 'Enter')
    pg.click('#btnPrintGo')
    rows = saved(pg); g = guest(rows, 'Тестенко Олена')
    ok('«Прийшов» записано у файл', g.get('Присутність') == 'Так' and g.get('Джерело реєстрації') == 'Форма', g)
    ok('час прибуття записано', re.fullmatch(r'\d\d\.\d\d\.\d{4} \d\d:\d\d', str(g.get('Час прибуття'))), g)
    ok('інші гості без відмітки', [r['Присутність'] for r in rows] == ['Так', '', ''], rows)
    ok('дані з форми не змінилися', [[r[h] for h in HEAD] for r in rows] == GUESTS, rows)
    ok('дата з Google Forms лишається датою', saved_book(pg).worksheets[0]['A2'].is_date and g.get('Позначка часу') == T, g.get('Позначка часу'))
    ok('другий аркуш лишається у файлі', extra_ok(pg))
    pr = prints(pg)
    ok('на друк пішли 2 етикетки з іменем, компанією і заходом', len(pr) == 1 and len(pr[0]) == 2 and
       all(s.lower() in pr[0][0].lower() for s in ('Тестенко Олена', 'ТОВ «Приклад»', EVENT)), pr)

    # 3 гість на місці
    fill(pg, 'новак андрій', 'ТОВ «Нова»', 'Andrii@Example.com', '0670000004'); pg.click('#btnSaveEdit')
    pg.wait_for_function("document.querySelector('#sWalk').textContent === '1'")
    g = guest(saved(pg), 'Новак Андрій')
    ok('гостя на місці додано з відміткою', g.get('Присутність') == 'Так' and g.get('Джерело реєстрації') == 'На місці', g)
    ok('номер, email і телефон у правильному вигляді',
       (g.get('№'), g.get('Email'), g.get('Мобільний телефон')) == (4, 'andrii@example.com', '+380670000004'), g)
    ok('бейдж гостя на місці надруковано', len(prints(pg)) == 2)

    # 4 дублі
    fill(pg, 'Інша Людина', 'ТОВ «Інша»', 'ivan@example.com', '0670000005'); pg.click('#btnSaveEdit')
    ok('той самий email блокує запис', pg.is_visible('#dupBox') and pg.locator('#dupOther').count() == 0)
    pg.fill('#fEmail', 'insha@example.com'); fill_phone(pg, '+38 067 000 00 02'); pg.click('#btnSaveEdit')
    ok('той самий телефон в іншому форматі блокує запис', pg.is_visible('#dupBox') and pg.locator('#dupOther').count() == 0)
    pg.fill('#fName', 'Іван Зразок'); fill_phone(pg, '0670000005'); pg.click('#btnSaveEdit')
    ok('те саме ім’я в іншому порядку: питає, чи це інша людина', pg.locator('#dupOther').count() == 1)
    n = len(prints(pg)); pg.click('#dupUse')
    pg.wait_for_function("document.querySelector('#sIn').textContent === '3'")
    rows = saved(pg)
    ok('«Це він» відмічає наявний запис, не створює новий', len(rows) == 4 and guest(rows, 'Зразок Іван Петрович').get('Присутність') == 'Так', rows)
    ok('«Це він» друкує бейдж', len(prints(pg)) == n + 1)

    # 5 гість прийде пізніше
    n = len(prints(pg))
    fill(pg, 'Пізній Гість', 'ТОВ «Згодом»', 'later@example.com', '0670000006'); pg.click('#btnSaveLater')
    pg.wait_for_function("document.querySelector('#sTotal').textContent === '5'")
    g = guest(saved(pg), 'Пізній Гість')
    ok('«Лише додати до списку»: без відмітки і без бейджа', g.get('Присутність') == '' and g.get('Джерело реєстрації') == 'Додано вручну' and len(prints(pg)) == n, g)

    # 6 скасування і видалення
    pg.fill('#search', 'новак'); pg.click('text=Скасувати відмітку')
    pg.wait_for_function("document.querySelector('#sIn').textContent === '2'")
    g = guest(saved(pg), 'Новак Андрій')
    ok('скасування стирає відмітку, запис лишається', g and g['Присутність'] == '' and g['Час прибуття'] == '', g)
    pg.click('#list >> text=Змінити'); pg.click('#btnDelete')
    pg.wait_for_function("document.querySelector('#sTotal').textContent === '4'")
    ok('видалений запис зникає з файлу', not guest(saved(pg), 'Новак Андрій') and 'Видалити запис' in dialogs[-1], dialogs[-1:])

    # 7 файл відкрито в Excel
    pg.evaluate('window.__locked = true')
    pg.fill('#search', 'пробна'); pg.press('#search', 'Enter')
    pg.wait_for_selector('#saveState.err')
    ok('файл зайнятий: є попередження, відмітка на екрані', 'Не вдалося записати' in pg.inner_text('#saveState') and pg.inner_text('#sIn') == '3')
    pg.evaluate('window.__locked = false')
    ok('файл звільнили: відмітка дописалася сама', guest(saved(pg), 'Пробна Марія').get('Присутність') == 'Так')

    # 8 перезапуск браузера і чужий файл
    pg.reload(); pg.wait_for_selector('#st1.done')
    ok('після перезапуску список і назва заходу на місці', 'учасників: 4' in pg.inner_text('#st1res') and pg.input_value('#eventName') == EVENT)
    pg.evaluate("window.__pick = 'other.xlsx'"); pg.click('#btnOpen'); pg.wait_for_timeout(500)
    ok('чужий файл відхилено, список лишився', 'не схожий на список' in dialogs[-1] and 'учасників: 4' in pg.inner_text('#st1res'), dialogs[-1:])
    ok('після перезапуску відмітки у файлі цілі', [r['Присутність'] for r in saved(pg)].count('Так') == 3)

    ok('після перезапуску дати й другий аркуш цілі', extra_ok(pg) and guest(saved(pg), 'Пробна Марія').get('Позначка часу') == T)

    # 9 реєстрацію почали у версії, яка ще не зберігала копію початкового файлу
    pg.evaluate("""() => new Promise(ok => { const q = indexedDB.open('elko_reg', 1); q.onsuccess = () => {
        const t = q.result.transaction('h', 'readwrite'); t.objectStore('h').delete('orig'); t.oncomplete = () => { q.result.close(); ok(); }; }; })""")
    pg.reload(); pg.wait_for_selector('#st1.done')
    ok('без копії в браузері аркуші беруться з файлу', extra_ok(pg))

    # 10 кінець заходу: дані гостей стираються з браузера, Excel-файл лишається
    pg.wait_for_selector('#btnEnd', state='visible')
    with pg.expect_navigation(): pg.click('#btnEnd')
    pg.wait_for_selector('#st1:not(.done)')
    store = pg.evaluate("localStorage.getItem('elko_reg_v1')") or ''
    left = pg.evaluate("""() => new Promise(ok => { const q = indexedDB.open('elko_reg', 1); q.onsuccess = () => {
        const c = q.result.transaction('h').objectStore('h').count(); c.onsuccess = () => { q.result.close(); ok(c.result); }; }; })""")
    ok('після заходу дані гостей стерто з браузера', 'Тестенко' not in store and 'example.com' not in store and left == 0 and 'Завершити захід' in dialogs[-1], [store[:120], left, dialogs[-1:]])
    ok('після заходу налаштування етикетки лишилися', '"badge"' in store and '"copies"' in store, store[:120])
    ok('після заходу кнопка схована, список порожній', not pg.is_visible('#btnEnd') and pg.locator('#list tbody tr').count() == 0)
    b64 = pg.evaluate("""async () => { const f = await (await (await navigator.storage.getDirectory()).getFileHandle('guests.xlsx')).getFile();
        return btoa(Array.from(new Uint8Array(await f.arrayBuffer()), c => String.fromCharCode(c)).join('')); }""")
    rows = list(load_workbook(io.BytesIO(base64.b64decode(b64))).worksheets[0].iter_rows(values_only=True))
    ok('після заходу Excel-файл з відмітками цілий', [r[rows[0].index('Присутність')] for r in rows[1:]].count('Так') == 3)

    ok('немає помилок JS', not errs, errs)
    b.close()
srv.shutdown()
print(f'\n{len(R)} перевірок, провалів: {R.count(False)}')
sys.exit(0 if all(R) else 1)
