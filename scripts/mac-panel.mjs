// The browser can push the visible rows to the local Mac panel. The only
// responses are fixed actions, bounded indices and four numeric column widths.
// Each hidden pane uses a new 128-bit capability for each opening.
const tokenPattern=/^[a-f0-9]{32}$/;
const actions=new Set(['check-selection','shortcut-unavailable','pause-tint','resume-tint','inactive','escape','enter','sidebar','trace-inputs','trace-users','map',
  'ArrowUp','ArrowDown','ArrowLeft','ArrowRight','Home','tree','inputs','dependents',
  'back','list','highlight','tint','columns','prev-page','next-page','preview','toggle','drill','viewport']);
const isToken=token=>typeof token==='string' && tokenPattern.test(token);
const text=(s,limit)=>typeof s==='string' && s.length<=limit;
const widths=values=>Array.isArray(values) && values.length===4 &&
  values.every(value=>Number.isInteger(value) && value>=1 && value<=10000);
function validState(model) {
  return model && Array.isArray(model.rows) && model.rows.length<=100 &&
    model.rows.every(row=>row && Array.isArray(row.cells) && row.cells.length===4 &&
      row.cells.every(v=>text(v,1024)) && Number.isInteger(row.level) && row.level>=1 && row.level<4096 &&
      (row.operator===undefined || text(row.operator,2)) &&
      text(row.arrow,4) && [null,'true','false'].includes(row.expanded)) &&
    (model.widths===undefined || widths(model.widths)) &&
    ['inputs','dependents'].includes(model.mode) && Number.isSafeInteger(model.revision) &&
    (model.source===undefined || text(model.source,1024)) &&
    ['step','target','status','tint','list'].every(k=>text(model[k],32768)) &&
    Array.isArray(model.formula) && model.formula.length<=32769 &&
    model.formula.every(pair=>Array.isArray(pair) && pair.length===2 && text(pair[0],32768) && typeof pair[1]==='boolean');
}
function finish(res,status,payload) {
  if (!res || res.destroyed || res.writableEnded) return;
  res.writeHead(status,{'Cache-Control':'no-store','Content-Type':'application/json'});
  res.end(payload ? JSON.stringify(payload) : undefined);
}

export function createPanelBridge(send,{openWait=4800,pollWait=5000,idle=15000}={}) {
  let active;
  function relay(session,action,value) {
    send({event:'panel',token:session.token,action,value});
  }
  function close(status=410) {
    const prior=active;
    if (!prior) return;
    active=undefined;
    clearTimeout(prior.timer);
    clearTimeout(prior.poll);
    finish(prior.open,status);
    finish(prior.waiting,status);
    relay(prior,'close');
  }
  function expire(session,ms) {
    clearTimeout(session.timer);
    session.timer=setTimeout(()=>{if (active===session) close(504);},ms);
    session.timer.unref();
  }
  function respond(session) {
    if (!session.waiting || !session.events.length) return;
    const waiter=session.waiting;
    session.waiting=undefined;
    clearTimeout(session.poll);
    finish(waiter,200,session.events.splice(0,16));
  }
  function input({token,value}) {
    const session=active;
    if (!session || token!==session.token || !text(value,300)) return;
    let item;
    try { item=JSON.parse(value); } catch { return; }
    if (!item || typeof item.action!=='string') return;
    const {action,index,revision,repeat}=item;
    if (action==='unavailable') return close(503);
    if (session.open) {
      if (action!=='ready') return;
      const ready=session.open;
      session.open=undefined;
      finish(ready,204);
      expire(session,idle);
      return;
    }
    if (!actions.has(action)) return;
    if (index!==undefined && (!Number.isInteger(index) || index<0 || index>=100 || !Number.isSafeInteger(revision))) return;
    const event={action,repeat:repeat===true};
    if (action==='columns') {
      if (!Array.isArray(item.widths) || (item.widths.length && !widths(item.widths)) || index!==undefined) return;
      event.widths=item.widths;
      session.events=session.events.filter(e=>e.action!=='columns');
    }
    if (action==='viewport') {
      if (index===undefined || !Number.isInteger(item.last) || item.last<index || item.last>=100) return;
      event.last=item.last;
      // Only the newest visible interval matters while scrolling.
      session.events=session.events.filter(e=>e.action!=='viewport');
    }
    if (action==='check-selection' && item.probe!==undefined) {
      if (!Number.isInteger(item.probe) || item.probe<0 || item.probe>0xffffffff) return;
      event.probe=item.probe;
    }
    if (index!==undefined) Object.assign(event,{index,revision});
    // Losing focus must get through even after a long arrow-key burst.
    // Drop obsolete navigation, but never discard a pending close.
    if (action==='pause-tint') {
      if (session.events.some(e=>['escape','enter','inactive'].includes(e.action))) return;
      session.events=[];
    }
    if (action==='escape' || action==='enter' || action==='inactive') session.events=[];
    if (session.events.length<32) session.events.push(event);
    respond(session);
  }
  async function handle(req,res) {
    const host='localhost:'+req.socket.localPort;
    if (req.method!=='POST') return finish(res,405);
    if (req.headers.host!==host || req.headers.origin!=='https://'+host ||
        req.headers['x-formula-trace']!=='panel-1') return finish(res,403);
    if (req.headers['content-type']!=='application/json') return finish(res,415);
    const size=Number(req.headers['content-length']);
    if (!Number.isInteger(size) || size<=0 || size>2_000_000) return finish(res,413);
    let data;
    try {
      const chunks=[];
      let received=0;
      for await (const part of req) {
        received+=part.length;
        if (received>size) return finish(res,413);
        chunks.push(part);
      }
      data=JSON.parse(Buffer.concat(chunks).toString('utf8'));
    } catch { return finish(res,400); }
    if (!data || !isToken(data.token)) return finish(res,400);
    const {token,op,model}=data;
    if (op==='open') {
      if (active) return finish(res,409);
      const session=active={token,open:res,events:[]};
      expire(session,openWait);
      res.once('close',()=>{if (active===session && session.open===res) close();});
      relay(session,'open');
      return;
    }
    const session=active;
    if (!session || token!==session.token) return finish(res,410);
    if (op==='close') { close();return finish(res,204); }
    if (session.open) return finish(res,409);
    if (op==='events') {
      if (session.waiting) return finish(res,409);
      session.waiting=res;
      expire(session,idle);
      session.poll=setTimeout(()=>{
        if (active!==session || session.waiting!==res) return;
        session.waiting=undefined;
        relay(session,'check');
        finish(res,204);
      },pollWait);
      res.once('close',()=>{
        if (session.waiting===res) {
          session.waiting=undefined;
          clearTimeout(session.poll);
        }
      });
      respond(session);
      return;
    }
    if (op==='state') {
      if (!validState(model)) return finish(res,400);
      relay(session,'state',JSON.stringify(model));
    } else if (op==='grid-ready' || op==='grid-busy') {
      if (!Number.isInteger(data.probe) || data.probe<0 || data.probe>0xffffffff) return finish(res,400);
      relay(session,op,String(data.probe));
    } else if (op==='focus') {
      // Discard refocus requests from a pane left open during an upgrade.
      return finish(res,204);
    }
    else return finish(res,400);
    finish(res,204);
  }
  return {handle,input,close};
}
