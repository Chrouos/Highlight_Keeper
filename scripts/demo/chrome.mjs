// Private Chrome with the real extension, driven over the DevTools pipe. Shared by screenshots.mjs and video.mjs.
import { spawn } from 'node:child_process';
import { createServer } from 'node:http';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

export const root = fileURLToPath(new URL('../../', import.meta.url));
export const wait = (ms) => new Promise((done) => setTimeout(done, ms));

// serve(request, response) answers every request to http://reading.example/.
export async function launch({ serve, locale = 'zh-TW', extension = true }) {
  const chromePath = [process.env.CHROME_BIN, '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome', '/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/chromium-browser'].filter(Boolean).find(existsSync);
  if (!chromePath) throw new Error('Chrome not found. Set CHROME_BIN to its executable path.');
  const server = createServer(serve).listen(0, '127.0.0.1');
  await new Promise((ready) => server.on('listening', ready));
  const profile = mkdtempSync(join(tmpdir(), 'hk-demo-'));
  const chrome = spawn(chromePath, [
    '--headless=new', '--remote-debugging-pipe', '--enable-unsafe-extension-debugging', '--no-first-run', '--no-default-browser-check',
    '--hide-scrollbars', `--lang=${locale}`, `--host-resolver-rules=MAP reading.example 127.0.0.1:${server.address().port}`,
    // Real articles are served over https, where crypto.randomUUID and the clipboard are available.
    '--unsafely-treat-insecure-origin-as-secure=http://reading.example',
    `--user-data-dir=${profile}`, '--window-size=1280,900', 'about:blank',
  ], { stdio: ['ignore', 'ignore', 'ignore', 'pipe', 'pipe'] });

  const waiting = new Map(), errors = [];
  let chunks = [], sequence = 0;
  chrome.stdio[4].on('data', (data) => {
    for (let end; (end = data.indexOf(0)) >= 0; data = data.subarray(end + 1)) {
      const message = JSON.parse(Buffer.concat([...chunks, data.subarray(0, end)]).toString());
      chunks = [];
      if (message.id) { waiting.get(message.id)?.(message); waiting.delete(message.id); }
      else if (message.method === 'Runtime.exceptionThrown') errors.push(message.params.exceptionDetails.exception?.description || message.params.exceptionDetails.text);
    }
    if (data.length) chunks.push(data);
  });
  const send = (method, params = {}, sessionId) => new Promise((done, fail) => {
    const id = ++sequence;
    const late = setTimeout(() => { waiting.delete(id); fail(new Error(`${method}: no answer in 20 seconds`)); }, 20000);
    waiting.set(id, (message) => { clearTimeout(late); message.error ? fail(new Error(`${method}: ${message.error.message}`)) : done(message.result); });
    chrome.stdio[3].write(JSON.stringify({ id, method, params, sessionId }) + '\0');
  });
  const attach = async (targetId) => (await send('Target.attachToTarget', { targetId, flatten: true })).sessionId;
  const evaluate = async (session, expression) => {
    const { result, exceptionDetails } = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true }, session);
    if (exceptionDetails) throw new Error(exceptionDetails.exception?.description || exceptionDetails.text);
    return result.value;
  };
  const openTab = async (url, { width = 1280, height = 800, dark = false, scale = 1, settle = 1800 } = {}) => {
    const { targetId } = await send('Target.createTarget', { url: 'about:blank' });
    const session = await attach(targetId);
    await send('Runtime.enable', {}, session);
    await send('Emulation.setDeviceMetricsOverride', { width, height, deviceScaleFactor: scale, mobile: false }, session);
    await send('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: dark ? 'dark' : 'light' }] }, session);
    await send('Page.navigate', { url }, session);
    await wait(settle);
    return { targetId, session };
  };
  const closeTab = ({ targetId }) => send('Target.closeTarget', { targetId });
  const capture = async (session, options = { format: 'png' }) => Buffer.from((await send('Page.captureScreenshot', options, session)).data, 'base64');
  const close = () => new Promise((done) => {
    // Chrome's helper processes keep writing to the profile for a moment after it exits.
    chrome.once('exit', () => setTimeout(() => {
      try { rmSync(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 }); }
      catch { console.error(`Could not remove the temporary profile: ${profile}`); }
      done();
    }, 1000));
    chrome.kill();
    server.close();
  });
  const browser = { send, evaluate, openTab, closeTab, capture, close, errors };
  if (!extension) return browser;

  try {
    const { id } = await send('Extensions.loadUnpacked', { path: root });
    await wait(1200);
    const { targetInfos } = await send('Target.getTargets');
    const worker = await attach(targetInfos.find((target) => target.type === 'service_worker' && target.url.includes(id)).targetId);
    // The worker target can appear a moment before its extension APIs do.
    for (let tries = 0; !await evaluate(worker, `Boolean(globalThis.chrome?.storage) && typeof openReadingDesk === 'function'`).catch(() => false); tries++) {
      if (tries > 40) throw new Error('The extension did not start.');
      await wait(250);
    }
    return Object.assign(browser, {
      store: (data) => evaluate(worker, `chrome.storage.local.set(${JSON.stringify(data)})`),
      openDesk: (url) => evaluate(worker, `chrome.tabs.query({ url: ${JSON.stringify(url)} }).then(([tab]) => openReadingDesk(tab))`),
      extensionPage: (file) => `chrome-extension://${id}/${file}`,
    });
  } catch (error) { await close(); throw error; }
}
