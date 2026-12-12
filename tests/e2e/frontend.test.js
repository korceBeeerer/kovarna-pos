// E2E test frontendu pokladny v prohlížeči Edge (Playwright) proti serveru
// nad vygenerovaným testovacím Excelem. Nic nezapisuje do repozitáře.
//
//   cd tests/e2e && npm install && npm test
//   (PYTHON=cesta k pythonu s Flaskem, výchozí "python"; E2E_PORT, výchozí 5055)
const { chromium } = require('playwright');
const { spawn, execFileSync } = require('child_process');
const path = require('path');
const fs = require('fs');
const os = require('os');

const E2E = __dirname;
const PY = process.env.PYTHON || 'python';
const WORK = fs.mkdtempSync(path.join(os.tmpdir(), 'kovarna-e2e-'));
const XLSX = path.join(WORK, 'data', 'trzby.xlsx');
const PORT = Number(process.env.E2E_PORT || 5055);
const URL = `http://127.0.0.1:${PORT}`;
const PY_ENV = { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUNBUFFERED: '1' };

const results = [];
const sleep = ms => new Promise(r => setTimeout(r, ms));
const assert = (cond, msg) => { if (!cond) throw new Error(msg); };

function excel(...args) {
    const out = execFileSync(PY, [path.join(E2E, 'excel_tool.py'), XLSX, ...args], { env: PY_ENV })
        .toString('utf8').trim();
    return args[0] === 'qty' ? JSON.parse(out.split('\n').pop()) : out;
}

async function test(name, fn) {
    try { await fn(); results.push(['OK  ', name]); }
    catch (e) { results.push(['FAIL', name, e.message]); }
}

async function waitNotification(page, text, timeout = 10000) {
    const start = Date.now();
    let last = '';
    while (Date.now() - start < timeout) {
        last = await page.textContent('#notification');
        if (last.includes(text)) return last;
        await sleep(100);
    }
    throw new Error(`notifikace "${text}" se neobjevila (poslední: "${last}")`);
}

const card = (page, name, price) => page.locator('.product-card')
    .filter({ has: page.locator('.product-name', { hasText: new RegExp(`^${name}$`) }) })
    .filter({ has: page.locator('.product-price', { hasText: new RegExp(`^${price} Kč$`) }) });

const cartLines = page => page.$$eval('.cart-item', items => items.map(i => ({
    name: i.querySelector('.cart-item-name').textContent.trim(),
    price: i.querySelector('.cart-item-price').textContent.trim().split(' Kč')[0],
    qty: Number(i.querySelector('.quantity').textContent),
})));

const cartLine = async (page, name, price) =>
    (await cartLines(page)).find(l => l.name === name && l.price === String(price));

async function main() {
    const server = spawn(PY, [path.join(E2E, 'run_server.py'), WORK, String(PORT)], { env: PY_ENV });
    let serverLog = '';
    server.stdout.on('data', d => serverLog += d);
    server.stderr.on('data', d => serverLog += d);

    let up = false;
    for (let i = 0; i < 100 && !up; i++) {
        try { up = (await fetch(`${URL}/api/health`)).ok; } catch { await sleep(200); }
    }
    if (!up) { server.kill(); throw new Error('server se nespustil:\n' + serverLog); }

    const browser = await chromium.launch({ channel: 'msedge', headless: true });
    const page = await browser.newPage({ viewport: { width: 1280, height: 800 } });
    const jsErrors = [];
    page.on('pageerror', e => jsErrors.push(e.message));
    page.on('console', m => { if (m.type() === 'error') jsErrors.push(m.text()); });
    // Pokladna nesmí zobrazovat potvrzovací okna (přání obsluhy) - každé se zaznamená jako chyba
    const dialogs = [];
    page.on('dialog', d => { dialogs.push(d.message()); d.accept(); });

    try {
        await page.goto(URL);

        await test('stránka se načte a produkty jsou z dnešního dne', async () => {
            await page.waitForSelector('.product-card');
            const api = await (await fetch(`${URL}/api/products`)).json();
            assert(api.day === new Date().getDate(), `den ${api.day}`);
            const count = await page.locator('.product-card').count();
            assert(count === api.products.length, `karet ${count}, API ${api.products.length}`);
            await page.waitForFunction(() => document.querySelector('#statusText').textContent === 'Připojeno k serveru');
            assert(!(await page.locator('#monthWarning.active').count()), 'zobrazeno upozornění na měsíc');
        });

        await test('košík rozliší Náramek 750 a 500, funguje +/−', async () => {
            await card(page, 'Náramek', 750).click();
            await card(page, 'Náramek', 750).click();
            await card(page, 'Náramek', 500).click();
            assert((await cartLines(page)).length === 2, JSON.stringify(await cartLines(page)));
            assert((await cartLine(page, 'Náramek', 750)).qty === 2, 'qty 750');
            assert((await cartLine(page, 'Náramek', 500)).qty === 1, 'qty 500');
            assert((await page.textContent('#totalPrice')).startsWith('2000 Kč'), await page.textContent('#totalPrice'));

            const item500 = page.locator('.cart-item').filter({ hasText: '500 Kč / ks' });
            await item500.locator('.quantity-btn', { hasText: '+' }).click();
            assert((await cartLine(page, 'Náramek', 500)).qty === 2, '+ nefunguje');
            await item500.locator('.quantity-btn', { hasText: '-' }).click();
            await item500.locator('.quantity-btn', { hasText: '-' }).click();
            const lines = await cartLines(page);
            assert(lines.length === 1 && lines[0].price === '750', JSON.stringify(lines));
        });

        await test('zakázka přes formulář', async () => {
            await page.click('#customOrderBtn');
            await page.fill('#customName', 'Zakázková helma');
            await page.fill('#customPrice', '3000');
            await page.fill('#customQuantity', '1');
            await page.click('#customOrderForm button[type=submit]');
            assert((await cartLine(page, 'Zakázková helma', 3000)).qty === 1, 'zakázka chybí');
            assert(!(await page.locator('#customOrderModal.active').count()), 'modal zůstal otevřený');
        });

        await test('uložení objednávky zapíše do Excelu', async () => {
            await page.click('#saveBtn');
            await waitNotification(page, 'Objednávka byla uložena');
            assert((await cartLines(page)).length === 0, 'košík není prázdný');
            const q = excel('qty');
            assert(q['Náramek|750'] === 2 && !q['Náramek|500'], JSON.stringify(q));
            assert(q['Zakázková helma|3000'] === 1, JSON.stringify(q));
        });

        await test('storno odečte správný Náramek, nemožné storno odmítne', async () => {
            await page.click('#stornoModeBtn');
            assert((await page.textContent('#cartTitle')) === 'Storno', 'není režim storna');
            await card(page, 'Náramek', 750).click();
            await page.click('#saveBtn');
            await waitNotification(page, 'Položky byly stornovány');
            assert(excel('qty')['Náramek|750'] === 1, 'storno neodečetlo');

            await card(page, 'Náramek', 600).click();
            await page.click('#saveBtn');
            const msg = await waitNotification(page, 'Chyba při ukládání');
            assert(msg.includes('600'), msg);
            assert((await cartLines(page)).length === 1, 'košík se po chybě vyprázdnil');
            await page.click('#stornoModeBtn'); // zpět na prodej - vyprázdní košík bez ptaní
            assert((await page.textContent('#cartTitle')) === 'Košík', 'nevrátilo se na prodej');
            assert((await cartLines(page)).length === 0, 'košík po přepnutí není prázdný');
        });

        await test('Vymazat vše vyprázdní košík', async () => {
            await card(page, 'Prsten', 75).click();
            await card(page, 'Náramek', 500).click();
            await page.click('#clearBtn');
            await waitNotification(page, 'Košík byl vyprázdněn');
            assert((await cartLines(page)).length === 0, 'košík není prázdný');
        });

        await test('hlášky: dlouhá je celá vidět, zůstane déle, schová se celá', async () => {
            const long = 'Storno nelze provést: ' + "'Náramek' za 600 Kč: dnes prodáno jen 0 ks, nelze stornovat 1 ks; ".repeat(3);
            await page.evaluate(m => showNotification(m, 'error'), long);
            await sleep(400);
            const box = await page.locator('#notification').boundingBox();
            const vw = page.viewportSize().width;
            assert(box.x >= 0 && box.x + box.width <= vw, `hláška přečnívá: x=${box.x}, šířka=${box.width}, okno=${vw}`);

            await sleep(3200); // dřív by po 3 s zmizela
            assert(await page.locator('#notification.show').count() === 1, 'chyba zmizela příliš brzy');

            await page.click('#notification'); // kliknutím se zavře
            await sleep(400);
            assert(!(await page.locator('#notification').isVisible()), 'po kliknutí je pořád vidět');
            const hidden = await page.locator('#notification').boundingBox();
            assert(!hidden || hidden.x >= vw, `schovaná hláška trčí do obrazovky: x=${hidden && hidden.x}`);
        });

        await test('starý časovač neschová novou hlášku', async () => {
            await page.evaluate(() => showNotification('První', 'success'));
            await sleep(2000);
            await page.evaluate(() => showNotification('Objednávka byla uložena!', 'success'));
            await sleep(1500); // první hlášku by časovač schoval po 2,5 s
            assert(await page.locator('#notification.show').count() === 1, 'nová hláška zmizela předčasně');
            assert((await page.textContent('#notification')) === 'Objednávka byla uložena!', 'jiný text');
        });

        await test('žádná potvrzovací okna', async () => {
            assert(dialogs.length === 0, `zobrazila se okna: ${dialogs.join(' | ')}`);
        });

        await test('nový produkt v Excelu se objeví po obnovení, zakázka ne, košík zůstane správně', async () => {
            await card(page, 'Prsten', 75).click();
            const before = await page.locator('.product-card').count();
            excel('add', 'Vánoční zvonek', '350');
            await page.evaluate(() => refreshProducts()); // místo čekání 5 minut
            await card(page, 'Vánoční zvonek', 350).waitFor({ timeout: 5000 });
            const after = await page.locator('.product-card').count();
            assert(after === before + 1, `před ${before}, po ${after}`);
            assert(await card(page, 'Zakázková helma', 3000).count() === 0, 'zakázka se ukazuje mezi produkty');

            // pořadí produktů se změnilo - klik na Prsten musí navýšit stejný řádek košíku
            await card(page, 'Prsten', 75).click();
            await card(page, 'Vánoční zvonek', 350).click();
            const lines = await cartLines(page);
            assert(lines.length === 2, JSON.stringify(lines));
            assert((await cartLine(page, 'Prsten', 75)).qty === 2, JSON.stringify(lines));

            await page.click('#saveBtn');
            await waitNotification(page, 'Objednávka byla uložena');
            const q = excel('qty');
            assert(q['Prsten|75'] === 2 && q['Vánoční zvonek|350'] === 1, JSON.stringify(q));
        });

        await test('výpadek při obnovení nechá dosavadní seznam', async () => {
            const before = await page.locator('.product-card').count();
            await page.route('**/api/products', r => r.abort());
            await page.evaluate(() => refreshProducts());
            await sleep(300);
            await page.unroute('**/api/products');
            assert(await page.locator('.product-card').count() === before, 'seznam se změnil');
            assert(await card(page, 'Mečík', 1200).count() === 0, 'načetly se výchozí produkty');
        });

        await test('nahrání Excelu přes Nastavení', async () => {
            const source = path.join(WORK, 'upload', 'trzby.xlsx');
            fs.mkdirSync(path.dirname(source));
            execFileSync(PY, [path.join(E2E, '..', 'fixture_excel.py'), source], { env: PY_ENV });
            await page.click('#settingsBtn');
            await page.setInputFiles('#excelFile', source);
            await page.click('#uploadExcelBtn');
            await waitNotification(page, 'byl nahrán');
            await card(page, 'Vánoční zvonek', 350).waitFor({ state: 'detached', timeout: 10000 });
            const api = await (await fetch(`${URL}/api/products`)).json();
            assert(await page.locator('.product-card').count() === api.products.length, 'seznam neodpovídá novému souboru');
            assert(fs.readdirSync(path.join(WORK, 'data', 'archiv')).length === 1, 'starý soubor nebyl archivován');
        });

        await test('žádné JS chyby v konzoli', async () => {
            // očekávané: abort v testu výpadku (ERR_FAILED) a 400 z úmyslně nemožného storna
            const expected400 = jsErrors.filter(e => e.includes('status of 400')).length;
            assert(expected400 <= 1, `${expected400}× odpověď 400`);
            const real = jsErrors.filter(e => !e.includes('net::ERR_FAILED') && !e.includes('status of 400'));
            assert(real.length === 0, real.join(' | '));
        });
    } finally {
        await browser.close();
        server.kill();
    }

    for (const [s, n, d] of results) console.log(`${s} ${n}${d ? '\n     ' + d : ''}`);
    const failed = results.filter(r => r[0] === 'FAIL').length;
    console.log(`\n${results.length - failed}/${results.length} testů prošlo`);
    if (failed) {
        console.log('\n--- log serveru (konec) ---\n' + serverLog.slice(-3000));
        process.exitCode = 1;
    } else {
        fs.rmSync(WORK, { recursive: true, force: true });
    }
}

main().catch(e => { console.error(e); process.exit(1); });
