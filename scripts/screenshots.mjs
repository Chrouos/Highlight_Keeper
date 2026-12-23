// Retake the README and store screenshots (1280x800) with the real extension in a private Chrome.
// Usage: node scripts/screenshots.mjs [zh|en] [output folder]
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { launch, root, wait } from './demo/chrome.mjs';
import { demo, page } from './demo/content.mjs';

const lang = process.argv[2] || 'zh';
if (!['zh', 'en'].includes(lang)) { console.error('Usage: node scripts/screenshots.mjs [zh|en] [output folder]'); process.exit(1); }
const output = resolve(process.argv[3] || join(root, 'docs/images', lang === 'en' ? 'en' : ''));
mkdirSync(output, { recursive: true });
const { locale, article: articleFile, seed, guide, desk, tagReply } = demo(lang);
const browser = await launch({ locale, serve: (_request, response) => {
  response.setHeader('content-type', 'text/html; charset=utf-8');
  response.end(readFileSync(join(root, 'scripts/screenshots', articleFile)));
} });
const { send, evaluate, openTab, closeTab, store, openDesk, extensionPage, errors } = browser;
const finish = async (code) => { await browser.close(); process.exit(code); };
setTimeout(() => { console.error('Screenshots timed out'); finish(1); }, 55000);
const capture = async (session) => (await browser.capture(session)).toString('base64');
const save = async (name, session) => { writeFileSync(join(output, name), await browser.capture(session)); console.log(name); };

try {
  await store(seed);

  const article = await openTab(page);
  await openDesk(page);
  await wait(1200);
  await save('margin-notes.png', article.session);

  await store(desk);
  await wait(1000);
  // The desk uses a closed shadow root, so press 本頁劃線 by its position in the centred dock.
  for (const type of ['mousePressed', 'mouseReleased']) await send('Input.dispatchMouseEvent', { type, x: 568, y: 760, button: 'left', clickCount: 1 }, article.session);
  await wait(600);
  await save('reading-desk.png', article.session);
  await closeTab(article);

  await store({ hkReadingPreferences: { mode: 'hover', fontSize: 14, width: 320 } });
  const dark = await openTab(`${page}?dark`, { dark: true });
  const target = await evaluate(dark.session, `(() => { const box = document.querySelector('[data-highlight-id=reaction]').getBoundingClientRect(); return { x: box.x + 60, y: box.y + box.height / 2 }; })()`);
  for (const offset of [40, 3, 0]) await send('Input.dispatchMouseEvent', { type: 'mouseMoved', x: target.x - offset, y: target.y }, dark.session);
  await wait(900);
  await save('hover-note.png', dark.session);
  await closeTab(dark);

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
  await evaluate(manager.session, `(() => { const box = document.querySelector('.hk-tag-assistant textarea'); box.value = ${JSON.stringify(tagReply)}; box.dispatchEvent(new Event('input')); })()`);
  await wait(500);
  await save('tags.png', manager.session);

  if (errors.length) throw new Error('The extension reported errors:\n' + errors.join('\n'));
  finish(0);
} catch (error) {
  console.error(error.message);
  finish(1);
}
