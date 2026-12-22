/**
 * One-shot browser check of the preview, so each check needs no new script.
 * Starts its own preview server (it reads apps-script/ at start, so edits are
 * always picked up), opens the page, runs the steps asked, prints a JSON
 * summary and any page errors, then stops. Exit code 1 on a page error.
 *
 *   node preview/check.mjs [--path=/classic] [--width=1440] [--height=860]
 *     [--edit] [--fold=ES-0001] [--open=ES-0001] [--metric=BUDGET_TYPE:NRC OPEX]
 *     [--eval="JS expression"] [--shot=file.png] [--scale=1] [--delay=ms]
 *
 * --edit      turns on Edit table      --fold  unfolds a topic's BUDGET lines
 * --open      opens a topic's view     --metric picks a k€ View value
 * --eval      prints the value of an expression run in the page (after the steps)
 * --shot      saves a screenshot (scale 1 by default; 2 for one a person will see)
 * --delay     makes every server call take this long (slow Airbus sheet)
 */
import { spawn } from 'node:child_process';
import { createRequire } from 'node:module';

const args = Object.fromEntries(process.argv.slice(2).map(arg => {
  const m = arg.match(/^--([^=]+)(?:=(.*))?$/);
  return m ? [m[1], m[2] === undefined ? true : m[2]] : [arg, true];
}));
const port = 8800 + Math.floor(Math.random() * 900);
const { chromium } = createRequire(import.meta.url)('playwright');

const server = spawn(process.execPath, [new URL('./server.mjs', import.meta.url).pathname], {
  env: { ...process.env, PORT: String(port), RPC_DELAY_MS: String(args.delay || 0) }, stdio: ['ignore', 'pipe', 'inherit']
});
await new Promise((resolve, reject) => {
  server.stdout.on('data', chunk => { if (String(chunk).includes('listening')) resolve(); });
  server.on('exit', code => reject(new Error('preview server stopped: ' + code)));
});

const errors = [];
const browser = await chromium.launch();
try {
  const page = await browser.newPage({
    viewport: { width: Number(args.width || 1440), height: Number(args.height || 860) },
    deviceScaleFactor: Number(args.scale || 1)
  });
  page.on('pageerror', e => errors.push('pageerror: ' + e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push('console: ' + m.text()); });
  await page.goto('http://127.0.0.1:' + port + (args.path || '/'));
  await page.waitForFunction(() => window.__APP_BOOTED__ && !STATE.isSyncingLive && !STATE.rowsLoading &&
    !['idle', 'loading'].includes(STATE.budget.status), null, { timeout: 20000 + 20 * Number(args.delay || 0) });
  if (args.metric) await page.selectOption('#metricSelect', String(args.metric));
  if (args.edit) { await page.locator('#btnGridEdit').click(); await page.waitForTimeout(300); }
  if (args.fold) { await page.locator('.budget-toggle[data-budget-id="' + args.fold + '"]').click(); await page.waitForTimeout(200); }
  if (args.open) {
    await page.locator('tr[data-row-id="' + args.open + '"] td').nth(3).click();
    await page.waitForSelector('#pmBudgetBody', { timeout: 10000 });
  }
  const summary = await page.evaluate(() => ({
    rows: (STATE.filteredRows || []).length,
    amountSource: STATE.amountSource,
    years: STATE.years,
    metric: document.getElementById('metricSelect').value,
    budget: STATE.budget.status,
    gridEdit: Boolean(STATE.gridEdit),
    modalOpen: Boolean(STATE.modal && STATE.modal.isOpen),
    firstRow: (() => {
      const tr = document.querySelector('#tableBody tr');
      return tr ? [...tr.children].map(td => td.innerText.trim().replace(/\s+/g, ' ')).join(' | ') : null;
    })()
  }));
  console.log(JSON.stringify(summary));
  if (args.eval) console.log('eval:', JSON.stringify(await page.evaluate(String(args.eval))));
  if (args.shot) { await page.screenshot({ path: String(args.shot) }); console.log('shot:', args.shot); }
} finally {
  await browser.close();
  server.kill();
}
if (errors.length) { console.log(errors.join('\n')); process.exitCode = 1; }
else console.log('no page errors');
