const { app, BrowserWindow, screen, dialog } = require('electron');
const http = require('http'), fs = require('fs'), path = require('path'), os = require('os');
const crypto = require('crypto');
const { execFile } = require('child_process');
const { WebSocketServer, WebSocket } = require('ws');

const PORT = 4747;
const KEY = crypto.randomBytes(4).toString('hex');
const PDFJS = path.dirname(require.resolve('pdfjs-dist/package.json'));
let dir;
const state = { doc: null, board: false, view: { page: 1, zoom: 1, x: .5, y: .5 }, locked: false, strokes: {} };

const run = (cmd, args, env) => new Promise((ok, no) =>
  execFile(cmd, args, { env: { ...process.env, ...env }, timeout: 180000, windowsHide: true },
    e => e ? no(e) : ok()));

async function toPdf(input, output) {
  const script = `$ErrorActionPreference='Stop'
$a = New-Object -ComObject PowerPoint.Application
$p = $a.Presentations.Open($env:SP_IN, -1, 0, 0)
$p.SaveAs($env:SP_OUT, 32)
$p.Close()
if ($a.Presentations.Count -eq 0) { $a.Quit() }`;
  try {
    await run('powershell', ['-NoProfile', '-Command', script], { SP_IN: input, SP_OUT: output });
  } catch {
    const soffice = ['C:\\Program Files\\LibreOffice\\program\\soffice.exe',
      'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe'].find(fs.existsSync);
    if (!soffice) throw new Error('Install PowerPoint or LibreOffice to open PPT files.');
    await run(soffice, ['--headless', '--convert-to', 'pdf', '--outdir', dir, input]);
  }
  if (!fs.existsSync(output)) throw new Error('This presentation could not be converted.');
}

const send = (res, code, type, body) => { res.writeHead(code, { 'Content-Type': type }); res.end(body); };
const file = (res, p, type) => fs.readFile(p, (e, d) => e ? send(res, 404, 'text/plain', 'Not found') : send(res, 200, type, d));

const server = http.createServer((req, res) => {
  const url = new URL(req.url, 'http://x');
  if (url.pathname === '/') return file(res, path.join(__dirname, 'app.html'), 'text/html; charset=utf-8');
  const lib = url.pathname.match(/^\/lib\/(pdf\.min\.mjs|pdf\.worker\.min\.mjs)$/);
  if (lib) return file(res, path.join(PDFJS, 'legacy', 'build', lib[1]), 'text/javascript');
  if (url.searchParams.get('key') !== KEY) return send(res, 403, 'text/plain', 'Wrong pairing code');
  const doc = url.pathname.match(/^\/doc\/([a-f0-9]+)$/);
  if (doc) return file(res, path.join(dir, doc[1] + '.pdf'), 'application/pdf');
  if (url.pathname === '/upload' && req.method === 'POST') {
    const name = url.searchParams.get('name') || '';
    const ext = path.extname(name).toLowerCase();
    if (!['.pdf', '.ppt', '.pptx'].includes(ext)) return send(res, 400, 'text/plain', 'Choose a PDF or PowerPoint file.');
    const id = crypto.randomBytes(8).toString('hex');
    const input = path.join(dir, id + ext);
    const out = fs.createWriteStream(input);
    req.pipe(out);
    out.on('finish', async () => {
      try {
        if (ext !== '.pdf') await toPdf(input, path.join(dir, id + '.pdf'));
        Object.assign(state, { doc: { id, name }, board: false, view: { page: 1, zoom: 1, x: .5, y: .5 } });
        broadcast({ t: 'init', state });
        send(res, 200, 'text/plain', 'ok');
      } catch (e) { send(res, 500, 'text/plain', e.message); }
    });
    return;
  }
  send(res, 404, 'text/plain', 'Not found');
});

const wss = new WebSocketServer({ server, verifyClient: ({ req }) =>
  new URL(req.url, 'http://x').searchParams.get('key') === KEY });
const broadcast = (m, skip) => wss.clients.forEach(c =>
  c !== skip && c.readyState === WebSocket.OPEN && c.send(JSON.stringify(m)));

wss.on('connection', ws => {
  ws.send(JSON.stringify({ t: 'init', state }));
  ws.on('message', raw => {
    let m; try { m = JSON.parse(raw); } catch { return; }
    const list = m.key ? (state.strokes[m.key] ||= []) : null;
    if (m.t === 'begin') list.push(m.stroke);
    else if (m.t === 'pt') list.find(s => s.id === m.id)?.p.push(m.p);
    else if (m.t === 'del') state.strokes[m.key] = list.filter(s => s.id !== m.id);
    else if (m.t === 'clear') state.strokes[m.key] = [];
    else if (m.t === 'view') { state.view = m.view; state.board = m.board; }
    else if (m.t === 'lock') state.locked = m.locked;
    else return;
    broadcast(m, ws);
  });
});

app.whenReady().then(() => {
  dir = path.join(app.getPath('temp'), 'stagepen');
  fs.mkdirSync(dir, { recursive: true });
  server.on('error', e => { dialog.showErrorBox('StagePen could not start', e.message); app.quit(); });
  server.listen(PORT, '0.0.0.0', () => {
    const ips = Object.values(os.networkInterfaces()).flat()
      .filter(n => n.family === 'IPv4' && !n.internal).map(n => `http://${n.address}:${PORT}/?key=${KEY}`);
    const base = `http://localhost:${PORT}/?key=${KEY}`;
    const teacher = new BrowserWindow({ width: 1200, height: 800, autoHideMenuBar: true });
    teacher.loadURL(base + '&links=' + encodeURIComponent(ips.join('  or  ')));
    const other = screen.getAllDisplays().find(d => d.id !== screen.getPrimaryDisplay().id);
    const audience = new BrowserWindow({ width: 960, height: 540, autoHideMenuBar: true, title: 'Audience',
      ...(other ? { x: other.bounds.x, y: other.bounds.y, fullscreen: true } : {}) });
    audience.loadURL(base + '&view=audience');
    teacher.on('closed', () => app.quit());
  });
});
app.on('window-all-closed', () => app.quit());
