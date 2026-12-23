/**
 * Browser preview of the Apps Script page.
 * Serves the real Index.html (Styles inlined by doGet) and answers
 * google.script.run from the in-memory stand-in workbook.
 * The executed source is the repo file apps-script/Code.gs, never the request.
 */
import http from 'node:http';
import fs from 'node:fs';
import vm from 'node:vm';
import { buildAirbusWorkbook, buildWorkbook, createRuntime, SAMPLE_PROJECTS } from '../test/gas-runtime.mjs';

const appDir = new URL('../apps-script/', import.meta.url);
const port = Number(process.env.PORT || 8767);
const RPC_DELAY_MS = Math.max(0, Number(process.env.RPC_DELAY_MS || 0));

const RPC_FUNCTIONS = [
  'apiBootstrap',
  'apiLoadMoreRows',
  'apiSyncLiveState',
  'apiSetDemoScope',
  'apiGetTabData',
  'apiSaveProject',
  'apiAdminMilestoneAction',
  'apiAdminUsersAction',
  'apiSetCategoryAccess',
  'apiSearchPeople',
  'apiGetBudgetLines',
  'apiSaveBudgetLines',
  'apiGetFootprintLines',
  'apiSaveFootprintLines',
  'apiGetFaq',
  'apiFaqAction'
];

function loadApp(workbook) {
  const files = {
    Index: fs.readFileSync(new URL('Index.html', appDir), 'utf8'),
    Styles: fs.readFileSync(new URL('Styles.html', appDir), 'utf8')
  };
  const code = fs.readFileSync(new URL('Code.gs', appDir), 'utf8');
  const runtime = createRuntime(files, {
    workbook,
    console: { log() {}, info() {}, warn() {}, error() {} }
  });
  const context = vm.createContext(runtime.sandbox);
  const exports = RPC_FUNCTIONS.map(name => `${name}: ${name}`).join(',\n  ');
  vm.runInContext(code, context, { filename: 'Code.gs' });
  vm.runInContext(`this.__app = {\n  doGet: doGet,\n  ${exports}\n};`, context, { filename: 'preview-exports.js' });
  return runtime.sandbox.__app;
}

const apps = {
  airbus: loadApp(buildAirbusWorkbook()),
  classic: loadApp(buildWorkbook({ withSystemSheets: true, projects: SAMPLE_PROJECTS }))
};

function shim(base) {
  return `<script>
window.google = window.google || {};
window.google.script = { run: (function () {
  // Like Apps Script, each with…Handler call gives a new runner, so calls
  // running at the same time keep their own handlers.
  function chain(handlers) {
    var runner = new Proxy({}, {
      get: function (_t, prop) {
        if (prop === 'withSuccessHandler') return function (fn) { return chain({ success: fn, failure: handlers.failure }); };
        if (prop === 'withFailureHandler') return function (fn) { return chain({ success: handlers.success, failure: fn }); };
        return function (payload) {
          var body = { fn: String(prop) };
          if (arguments.length) body.payload = payload;
          fetch(${JSON.stringify(base)} + '/rpc', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(body)
          }).then(function (res) { return res.json(); }).then(function (data) {
            handlers.success(data);
          }).catch(function (err) { handlers.failure(err); });
        };
      }
    });
    return runner;
  }
  return chain({ success: function () {}, failure: function () {} });
})() };
</script>
<div style="position:sticky;top:0;z-index:80;display:flex;gap:16px;align-items:center;justify-content:space-between;padding:8px 16px;background:#10243E;color:#F4F7FB;font:13px/1.4 Inter,Segoe UI,sans-serif;">
  <span>Classeur d’exemple en mémoire : colonnes du Sheet Airbus, topics fictifs. Ce n’est pas le Google Sheet Airbus. Les saisies restent dans cette session.</span>
  <span style="white-space:nowrap;"><a href="/" style="color:#D6E4FF;">Structure Airbus</a> · <a href="/classic" style="color:#D6E4FF;">Sans colonne Type</a></span>
</div>`;
}

function page(kind) {
  const html = apps[kind].doGet().getContent();
  const base = kind === 'classic' ? '/classic' : '';
  return html.replace('<body>', '<body>' + shim(base));
}

function sendJson(res, status, body) {
  res.writeHead(status, { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(JSON.stringify(body));
}

const server = http.createServer((req, res) => {
  const url = new URL(req.url || '/', 'http://127.0.0.1');
  const kind = url.pathname === '/classic' || url.pathname === '/classic/' || url.pathname === '/classic/rpc'
    ? 'classic'
    : 'airbus';

  if (req.method === 'POST' && (url.pathname === '/rpc' || url.pathname === '/classic/rpc')) {
    const chunks = [];
    let size = 0;
    req.on('data', (chunk) => {
      size += chunk.length;
      if (size > 1_000_000) {
        res.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      let body;
      try {
        body = JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}');
      } catch (_) {
        sendJson(res, 400, { ok: false, error: 'Invalid JSON.' });
        return;
      }
      if (!body || typeof body !== 'object' || !RPC_FUNCTIONS.includes(body.fn)) {
        sendJson(res, 400, { ok: false, error: 'Unknown server function.' });
        return;
      }
      // RPC_DELAY_MS makes every call as slow as the Airbus sheet can be.
      setTimeout(() => {
        try {
          const fn = apps[kind][body.fn];
          const result = Object.prototype.hasOwnProperty.call(body, 'payload') ? fn(body.payload) : fn();
          sendJson(res, 200, result);
        } catch (err) {
          sendJson(res, 500, { ok: false, error: 'The preview server could not complete that action.' });
        }
      }, RPC_DELAY_MS);
    });
    return;
  }

  if (req.method === 'GET' && (url.pathname === '/' || url.pathname === '/classic' || url.pathname === '/classic/')) {
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store' });
    res.end(page(kind));
    return;
  }

  res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' });
  res.end('Not found');
});

server.listen(port, '0.0.0.0', () => {
  console.log('Topics preview listening on ' + port);
});
