import https from 'node:https';
import { readFile } from 'node:fs/promises';

const files = new Map([
  ['index.html','text/html'], ['help.html','text/html'], ['shortcuts.json','application/json'], ['pane.css','text/css'],
  ...['excel','navigation','pane','expression','map','rows','tint'].map(name => ['build/' + name + '.js','application/javascript']),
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
  let json='';
  try {
    for await (const chunk of request) {
      json+=chunk;
      if (json.length>4096) return 413;
    }
    return overlay.update(JSON.parse(json));
  } catch { return 400; }
}

export function createPaneServer(options,overlay) {
  return https.createServer(options, async (request, response) => {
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
