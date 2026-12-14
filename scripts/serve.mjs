import { getHttpsServerOptions } from 'office-addin-dev-certs';
import { createPaneServer } from './pane-server.mjs';
import { createMacOverlay } from './mac-overlay.mjs';

createPaneServer(await getHttpsServerOptions(),process.platform==='darwin' ? createMacOverlay() : undefined).listen(3000, 'localhost', () => {
  console.log('Formula Trace is serving on https://localhost:3000');
});
