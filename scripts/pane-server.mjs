import https from 'node:https';
import { readFile } from 'node:fs/promises';

const files = new Map([
  ['index.html','text/html'], ['window.html','text/html'], ['window.css','text/css'], ['help.html','text/html'], ['shortcuts.json','application/json'], ['pane.css','text/css'], ['mac-pane.css','text/css'],
  ...['excel','navigation','pane','expression','map','rows','tint','preview','grid-check','floating','dialog','mac-panel'].map(name => ['build/' + name + '.js','application/javascript']),
  ...[16,32,80].map(size => ['icon-' + size + '.png','image/png'])
]);

async function updateOverlay(request,overlay) {
  const host='localhost:'+request.socket.localPort;
  if (request.method!=='POST') return 405;
  if (request.headers.host!==host || request.headers.origin!=='https://'+host) return 403;
  if (request.headers['content-type']!=='application/json') return 415;
  if (!overlay) return 501;
  const size=Number(request.headers['content-length']);
  if (!Number.isInteger(size) || size<=0 || size>4096) return 413;
  let json='',frame;
  try {
    for await (const chunk of request) {
      json+=chunk;
      if (json.length>4096) return 413;
    }
    frame=JSON.parse(json);
  } catch { return 400; }
  // A renderer can disappear before an asynchronous reply arrives.
  // Respond as unavailable and keep serving the pane.
  try { return await overlay.update(frame); }
  catch { return 503; }
}

export function createPaneServer(options,overlay,{strictLocal=false,panel,cells}={}) {
  return https.createServer(options, async (request, response) => {
    if (strictLocal) {
      if (request.headers.host!=='localhost:'+request.socket.localPort) {
        response.writeHead(403).end(); return;
      }
      if (request.url==='/panel' && panel) {
        try { await panel.handle(request,response); }
        catch { if (!response.headersSent) response.writeHead(500); response.end(); }
        return;
      }
      if (request.url==='/cell-preview') {
        const status=await updateOverlay(request,cells);
        if (status?.status===425 && typeof status.viewport==='string' &&
            /^-?\d{1,6},-?\d{1,6},\d{2,5},\d{2,5}$/.test(status.viewport)) {
          response.writeHead(425,{'Cache-Control':'no-store','X-Trace-Viewport':status.viewport}).end();
          return;
        }
        response.writeHead(status,{'Cache-Control':'no-store'}).end();
        return;
      }
      if (request.url!=='/highlight' && !['GET','HEAD'].includes(request.method)) {
        response.writeHead(405).end(); return;
      }
      response.setHeader('X-Content-Type-Options','nosniff');
    }
    if (request.url==='/highlight') {
      const status=await updateOverlay(request,overlay);
      response.writeHead(status,{'Cache-Control':'no-store'}).end();
      return;
    }
    const path = request.url?.split('?')[0].slice(1) || 'index.html';
    if (!files.has(path)) { response.writeHead(404).end(); return; }
    try {
      const body = await readFile(new URL('../public/' + path, import.meta.url));
      response.writeHead(200, { 'Content-Type': files.get(path), 'Cache-Control': 'no-store' }).end(body);
    } catch {
      response.writeHead(500).end('Build the add-in with npm run build.');
    }
  });
}
