// Retake the README and store screenshots (1280x800) with the real extension in a private Chrome.
// Usage: node scripts/screenshots.mjs [output folder]
import { spawn } from 'node:child_process';
import { createServer } from 'node:http';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const output = resolve(process.argv[2] || join(root, 'docs/images'));
mkdirSync(output, { recursive: true });
const chromePath = [process.env.CHROME_BIN, '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome', '/usr/bin/google-chrome', '/usr/bin/chromium', '/usr/bin/chromium-browser'].filter(Boolean).find(existsSync);
if (!chromePath) { console.error('Chrome not found. Set CHROME_BIN to its executable path.'); process.exit(1); }

const server = createServer((_request, response) => {
  response.setHeader('content-type', 'text/html; charset=utf-8');
  response.end(readFileSync(join(root, 'scripts/screenshots/article.html')));
}).listen(0, '127.0.0.1');
await new Promise((ready) => server.on('listening', ready));
const profile = mkdtempSync(join(tmpdir(), 'hk-screenshots-'));
const chrome = spawn(chromePath, [
  '--headless=new', '--remote-debugging-pipe', '--enable-unsafe-extension-debugging', '--no-first-run', '--no-default-browser-check',
  '--hide-scrollbars', '--lang=zh-TW', `--host-resolver-rules=MAP reading.example 127.0.0.1:${server.address().port}`,
  `--user-data-dir=${profile}`, '--window-size=1280,900', 'about:blank',
], { stdio: ['ignore', 'ignore', 'ignore', 'pipe', 'pipe'] });
const finish = (code) => {
  // Chrome's helper processes keep writing to the profile for a moment after it exits.
  chrome.once('exit', () => setTimeout(() => {
    try { rmSync(profile, { recursive: true, force: true, maxRetries: 10, retryDelay: 300 }); }
    catch { console.error(`Could not remove the temporary profile: ${profile}`); }
    process.exit(code);
  }, 1000));
  chrome.kill();
  server.close();
};
setTimeout(() => { console.error('Screenshots timed out'); finish(1); }, 55000);

const waiting = new Map();
const errors = [];
let buffer = '', sequence = 0;
chrome.stdio[4].on('data', (data) => {
  buffer += data;
  for (let end; (end = buffer.indexOf('\0')) >= 0; buffer = buffer.slice(end + 1)) {
    const message = JSON.parse(buffer.slice(0, end));
    if (message.id) { waiting.get(message.id)(message); waiting.delete(message.id); }
    else if (message.method === 'Runtime.exceptionThrown') errors.push(message.params.exceptionDetails.exception?.description || message.params.exceptionDetails.text);
  }
});
const send = (method, params = {}, sessionId) => new Promise((done, fail) => {
  const id = ++sequence;
  waiting.set(id, (message) => message.error ? fail(new Error(`${method}: ${message.error.message}`)) : done(message.result));
  chrome.stdio[3].write(JSON.stringify({ id, method, params, sessionId }) + '\0');
});
const wait = (ms) => new Promise((done) => setTimeout(done, ms));
const attach = async (targetId) => (await send('Target.attachToTarget', { targetId, flatten: true })).sessionId;
const evaluate = async (session, expression) => {
  const { result, exceptionDetails } = await send('Runtime.evaluate', { expression, awaitPromise: true, returnByValue: true }, session);
  if (exceptionDetails) throw new Error(exceptionDetails.exception?.description || exceptionDetails.text);
  return result.value;
};
const openTab = async (url, { width = 1280, height = 800, dark = false } = {}) => {
  const { targetId } = await send('Target.createTarget', { url: 'about:blank' });
  const session = await attach(targetId);
  await send('Runtime.enable', {}, session);
  await send('Emulation.setDeviceMetricsOverride', { width, height, deviceScaleFactor: 1, mobile: false }, session);
  await send('Emulation.setEmulatedMedia', { features: [{ name: 'prefers-color-scheme', value: dark ? 'dark' : 'light' }] }, session);
  await send('Page.navigate', { url }, session);
  await wait(1800);
  return { targetId, session };
};
const capture = async (session) => (await send('Page.captureScreenshot', { format: 'png' }, session)).data;
const save = async (name, session) => { writeFileSync(join(output, name), Buffer.from(await capture(session), 'base64')); console.log(name); };

const page = 'http://reading.example/margin-notes';
const colors = { yellow: '#fff5b8', blue: '#dfeefc', purple: '#ece3fa', green: '#e2f3e4' };
const highlight = (id, text, note, color, url) => ({ id, text, note, color, range: { text }, url, title: '把想法寫在原文旁邊', createdAt: Date.now() });
const highlightsFor = (url) => [
  highlight('context', '筆記離開了上下文', '這就是我的舊筆記看不懂的原因。\n=> 以後直接寫在原文旁邊。', colors.yellow, url),
  highlight('reaction', '摘要是作者說了什麼，反應是你怎麼看', 'AI: 區分「作者的話」和「自己的話」。\n例子：摘要寫論點，反應寫你同不同意。', colors.blue, url),
  highlight('future', '讓未來的自己知道，當時為什麼停在這一句', '可以加上日期和當時在做的事。', colors.purple, url),
];
const now = Date.now(), day = 864e5;
const library = [
  ['https://design.example/quiet-tools', '安靜的工具：讓介面退到內容後面', ['設計', '閱讀'], 6],
  ['https://web.example/popover', '用原生 Popover 做選單與提示', ['前端', 'CSS'], 4],
  ['https://ai.example/agent-memory', '代理人的記憶該放在哪裡', ['AI 代理人', '系統設計'], 9],
  ['https://ai.example/eval', '先寫評測，再調整 Prompt', ['模型評測', '提示詞工程'], 7],
  ['https://team.example/reviews', '程式碼審查要看什麼', ['軟體工程', 'Code Review'], 5],
  ['https://ai.example/rag', '檢索結果為什麼不準', ['RAG', '資訊檢索'], 8],
  ['https://ai.example/agents', '多個代理人如何分工', ['AI代理人', 'Benchmark'], 3],
];
const seed = {
  hkLang: 'zh',
  hkReadingPreferences: { mode: 'auto', fontSize: 14, width: 320 },
  [page]: highlightsFor(page),
  __hk_page_meta__: { [page]: { title: '把想法寫在原文旁邊', tags: ['閱讀', '筆記方法'], updatedAt: now } },
};
library.forEach(([url, title, tags, count], index) => {
  seed.__hk_page_meta__[url] = { title, tags, updatedAt: now - (index + 1) * day };
  seed[url] = Array.from({ length: count }, (_, item) => ({ id: `${index}-${item}`, text: `${title}（重點 ${item + 1}）`, note: '', color: Object.values(colors)[item % 4], url, title, createdAt: now - index * day }));
});
const guide = {
  hkGeneratedNotes: { [page]: {
    generatedAt: now,
    context: '1. 問題\n筆記和原文分開後，只剩結論，想不起當時的理由。\n2. 做法\n把反應寫在句子旁邊，讓原文和想法一起出現。\n3. 取捨\n先寫反應，再寫摘要。反應不必完整，但要說明為什麼停在這裡。',
    guideTerms: [{ id: 'term', text: '頁邊筆記', explanation: '寫在原文旁邊的短註記。' }],
    guideHighlights: [{ id: 'point', text: '先寫反應，也比較不會變成抄書', reason: '全文的主要建議', color: colors.yellow }],
  } },
  hkMindmaps: { [page]: { outline: '# 把想法寫在原文旁邊\n- 筆記為什麼失效\n  - 離開了上下文\n- 先寫反應\n  - 摘要是作者的話\n  - 反應是自己的話\n- 回頭整理\n  - 用標籤找回文章', updatedAt: now } },
};
const desk = { hkReadingDesks: { [page]: { version: 1, updatedAt: now, cards: [{ id: 'note:1', type: 'note', text: '讀書會可以用這篇開場：\n大家的筆記，三個月後還看得懂嗎？', x: 24, y: 120 }] } } };

try {
  const extension = await send('Extensions.loadUnpacked', { path: root });
  await wait(1200);
  const { targetInfos } = await send('Target.getTargets');
  const worker = await attach(targetInfos.find((target) => target.type === 'service_worker' && target.url.includes(extension.id)).targetId);
  const store = (data) => evaluate(worker, `chrome.storage.local.set(${JSON.stringify(data)})`);
  const extensionPage = (file) => `chrome-extension://${extension.id}/${file}`;
  await store(seed);

  const article = await openTab(page);
  await evaluate(worker, `chrome.tabs.query({ url: ${JSON.stringify(page)} }).then(([tab]) => openReadingDesk(tab))`);
  await wait(1200);
  await save('margin-notes.png', article.session);

  await store(desk);
  await wait(1000);
  // The desk uses a closed shadow root, so press 本頁劃線 by its position in the centred dock.
  for (const type of ['mousePressed', 'mouseReleased']) await send('Input.dispatchMouseEvent', { type, x: 568, y: 760, button: 'left', clickCount: 1 }, article.session);
  await wait(600);
  await save('reading-desk.png', article.session);
  await send('Target.closeTarget', { targetId: article.targetId });

  await store({ hkReadingPreferences: { mode: 'hover', fontSize: 14, width: 320 } });
  const dark = await openTab(`${page}?dark`, { dark: true });
  const target = await evaluate(dark.session, `(() => { const box = document.querySelector('[data-highlight-id=reaction]').getBoundingClientRect(); return { x: box.x + 60, y: box.y + box.height / 2 }; })()`);
  for (const offset of [40, 3, 0]) await send('Input.dispatchMouseEvent', { type: 'mouseMoved', x: target.x - offset, y: target.y }, dark.session);
  await wait(900);
  await save('hover-note.png', dark.session);
  await send('Target.closeTarget', { targetId: dark.targetId });

  // Headless Chrome cannot show the side panel, so place both real captures side by side as the browser does.
  await store(guide);
  const reading = await openTab(page, { width: 880 });
  const panel = await openTab(extensionPage('sidepanel.html'), { width: 400 });
  await send('Target.activateTarget', { targetId: reading.targetId });
  await send('Page.reload', {}, panel.session);
  await wait(1800);
  await evaluate(panel.session, `document.querySelector('[data-main-view=reading]').click(); document.querySelector('#aiControls').open = false;`);
  await wait(500);
  const [left, right] = [await capture(reading.session), await capture(panel.session)];
  const frame = await openTab('about:blank');
  await evaluate(frame.session, `document.body.style.cssText = 'margin:0;display:flex'; Promise.all(${JSON.stringify([left, right])}.map((data) => { const image = new Image(); image.src = 'data:image/png;base64,' + data; document.body.append(image); return image.decode(); })).then(() => {})`);
  await save('ai-guide.png', frame.session);

  const manager = await openTab(extensionPage('manager.html'), { dark: true });
  await save('library.png', manager.session);
  await evaluate(manager.session, `document.querySelector('#tagManagerBtn').click()`);
  await wait(500);
  const reply = JSON.stringify({ merges: [
    { from: 'Benchmark', to: '模型評測', type: 'same' }, { from: 'CSS', to: '前端', type: 'broader' },
    { from: 'Code Review', to: '軟體工程', type: 'broader' }, { from: 'RAG', to: '資訊檢索', type: 'broader' },
  ] });
  await evaluate(manager.session, `(() => { const box = document.querySelector('.hk-tag-assistant textarea'); box.value = ${JSON.stringify(reply)}; box.dispatchEvent(new Event('input')); })()`);
  await wait(500);
  await save('tags.png', manager.session);

  if (errors.length) throw new Error('The extension reported errors:\n' + errors.join('\n'));
  finish(0);
} catch (error) {
  console.error(error.message);
  finish(1);
}
