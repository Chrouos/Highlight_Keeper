// Film the real extension as stop motion: every step is a sharp 2x capture placed on a clip timeline.
// While an interface animation runs, Chrome plays it slowly so that each captured frame lands at the right moment.
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { launch, root, wait } from '../demo/chrome.mjs';
import { demo, page } from '../demo/content.mjs';

const SLOW = 0.12;

// Two browsers film the two halves at the same time.
export async function record(lang, folder) {
  mkdirSync(folder, { recursive: true });
  const parts = await Promise.all(['reading', 'collection'].map((part) => film(lang, folder, part)));
  const clips = Object.assign({}, ...parts);
  writeFileSync(join(folder, 'clips.json'), JSON.stringify(clips, null, 1));
  return clips;
}

export async function film(lang, folder, part) {
  const data = demo(lang);
  const browser = await launch({ locale: data.locale, serve: (_request, response) => {
    response.setHeader('content-type', 'text/html; charset=utf-8');
    response.end(readFileSync(join(root, 'scripts/screenshots', data.article)));
  } });
  const { send, evaluate, openTab, closeTab, capture, store, openDesk, extensionPage, errors } = browser;
  const clips = {};

  // One clip: frames, cursor path and named moments, all in milliseconds.
  const start = async (name, tab, from = { x: 1000, y: 700 }) => {
    const { session } = tab;
    const clip = clips[name] = { frames: [], cursor: [{ t: 0, ...from }], clicks: [], typed: [], marks: {}, length: 0 };
    let t = 0, at = from;
    await send('Animation.enable', {}, session);
    await send('DOM.enable', {}, session);
    const mouse = (type, extra = {}) => send('Input.dispatchMouseEvent', { type, x: at.x, y: at.y, ...extra }, session);
    const snap = async () => {
      const file = `${name}-${String(clip.frames.length).padStart(3, '0')}.png`;
      writeFileSync(join(folder, file), await capture(session, { format: 'png', optimizeForSpeed: true }));
      clip.frames.push({ t, file });
    };
    const api = {
      mark: (label) => { clip.marks[label] = t; },
      snap,
      hold: (ms) => { t += ms; clip.length = t; },
      // Run an action and film the animation it starts.
      act: async (action, ms = 360) => {
        await send('Animation.setPlaybackRate', { playbackRate: SLOW }, session);
        const base = t, started = performance.now();
        await action();
        for (;;) {
          t = Math.round(base + (performance.now() - started) * SLOW);
          if (t - base >= ms) break;
          await snap();
        }
        await send('Animation.setPlaybackRate', { playbackRate: 1 }, session);
        await wait(700);
        t = base + ms; await snap(); clip.length = t;
      },
      move: async (to, ms = 700, steps = 0) => {
        const from = at;
        clip.cursor.push({ t, ...from }, { t: t + ms, ...to });
        const count = steps || 3;
        for (let step = 1; step <= count; step++) {
          const p = step / count, eased = p < .5 ? 2 * p * p : 1 - (-2 * p + 2) ** 2 / 2;
          at = { x: from.x + (to.x - from.x) * eased, y: from.y + (to.y - from.y) * eased };
          await mouse('mouseMoved', { buttons: api.dragging ? 1 : 0, button: api.dragging ? 'left' : 'none' });
          t += ms / count;
          if (steps) await snap();
        }
        clip.length = t;
      },
      press: async () => { clip.clicks.push(t); await mouse('mousePressed', { button: 'left', buttons: 1, clickCount: 1 }); },
      release: () => mouse('mouseReleased', { button: 'left', clickCount: 1 }),
      click: (ms = 300) => api.act(async () => { await api.press(); await api.release(); }, ms),
      type: async (text, each = 70) => {
        // Latin text is typed two letters per frame.
        for (const letter of text.match(/[\x20-\x7e]{1,2}|[^]/g)) {
          if (letter === '\n') { for (const type of ['keyDown', 'keyUp']) await send('Input.dispatchKeyEvent', { type, key: 'Enter', code: 'Enter', windowsVirtualKeyCode: 13, text: type === 'keyDown' ? '\r' : undefined }, session); }
          else await send('Input.insertText', { text: letter }, session);
          clip.typed.push(t); t += each * letter.length; await snap();
        }
        clip.length = t;
      },
      // Centre of the first visible element with this label or text, including closed shadow roots.
      find: async (label) => {
        const { root: tree } = await send('DOM.getDocument', { depth: -1, pierce: true }, session);
        const hits = [];
        const walk = (node, parent) => {
          const attributes = node.attributes || [];
          for (let i = 0; i < attributes.length; i += 2) if (['aria-label', 'id', 'placeholder'].includes(attributes[i]) && attributes[i + 1] === label) hits.push(node.nodeId);
          if (node.nodeType === 3 && node.nodeValue.trim() === label && parent) hits.push(parent.nodeId);
          for (const child of [...(node.children || []), ...(node.shadowRoots || [])]) walk(child, node);
        };
        walk(tree);
        for (const nodeId of hits) try {
          const [x1, y1, , , x3, y3] = (await send('DOM.getBoxModel', { nodeId }, session)).model.border;
          if (x3 - x1 > 2 && y3 > 0 && y1 < 800) return { x: (x1 + x3) / 2, y: (y1 + y3) / 2 };
        } catch { /* not rendered */ }
        throw new Error(`${name}: cannot find "${label}"`);
      },
      box: (selector) => evaluate(session, `(() => { const b = document.querySelector(${JSON.stringify(selector)}).getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2, w: b.width, h: b.height }; })()`),
    };
    clip.api = api;
    return api;
  };

  try {
    const say = (zh, en) => lang === 'zh' ? zh : en;
    const [first] = data.highlights;

    let tab, c;
    if (part === 'reading') {
    // 1. Select, highlight, write a thought.
    await store({ ...data.seed, [page]: [], hkColorPalette: ['#fff5b8', '#dfeefc', '#ece3fa', '#e2f3e4'] });
    tab = await openTab(page, { scale: 2 });
    c = await start('write', tab, { x: 900, y: 560 });
    await c.snap(); c.hold(300);
    const span = await evaluate(tab.session, `(() => {
      const text = ${JSON.stringify(first.text)}, walker = document.createTreeWalker(document.querySelector('article'), 4);
      for (let node; (node = walker.nextNode());) { const at = node.data.indexOf(text); if (at < 0) continue;
        const range = document.createRange(); range.setStart(node, at); range.setEnd(node, at + text.length);
        const boxes = [...range.getClientRects()], a = boxes[0], b = boxes.at(-1);
        return { from: { x: a.left + 1, y: a.top + a.height / 2 }, to: { x: b.right - 1, y: b.top + b.height / 2 }, wraps: boxes.length > 1 }; }
    })()`);
    await c.move(span.from, 800);
    c.mark('select');
    await c.press(); c.dragging = true;
    await c.move(span.to, 900, 14);
    c.dragging = false;
    await c.act(() => c.release(), 300);
    c.hold(350);
    await c.move(await c.box('.hk-floating-btn'), 500);
    c.mark('highlight');
    await c.click(300); c.hold(500);
    c.mark('note');
    const mark = await evaluate(tab.session, `(() => { const b = document.querySelector('[data-highlight-id]').getClientRects()[0]; return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; })()`);
    await c.move(mark, 450);
    await c.click(300); c.hold(200);
    await c.move(await c.box('.hk-menu-note'), 450);
    await c.click(150);
    await c.type(first.note, say(85, 38));
    c.hold(350);
    await c.move(await c.box('.hk-menu-btn-primary'), 450);
    c.mark('save');
    await c.click(400);
    await c.move({ x: 1110, y: 420 }, 500);
    await c.act(async () => { await c.press(); await c.release(); }, 500);
    c.hold(1200);
    await closeTab(tab);

    // 2. Come back later: all notes beside the text. 3. The reading desk.
    await store({ [page]: data.highlights });
    tab = await openTab(page, { scale: 2 });
    c = await start('margin', tab, { x: 1150, y: 640 });
    await c.snap(); c.hold(1000);
    for (const id of ['reaction', 'future']) {
      const passage = await evaluate(tab.session, `(() => { const b = document.querySelector('[data-highlight-id=${id}]').getClientRects()[0]; return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; })()`);
      await c.move(passage, 750);
      await c.act(async () => {}, 300);
      c.hold(900);
    }

    c = await start('desk', tab, { x: 760, y: 560 });
    await openDesk(page); await wait(1500);
    await c.snap(); c.hold(500);
    await c.move(await c.find(say('新增便條', 'New note')), 650);
    await c.click(350); c.hold(200);
    await c.type(data.freeNote, say(75, 32));
    c.hold(400);
    c.mark('list');
    await c.move(await c.find(say('本頁劃線', 'Page highlights')), 700);
    await c.click(350);
    c.hold(1700);
    await closeTab(tab);

    } else {
    await store(data.seed);
    // 4. AI guide in the side panel. Headless Chrome has no side panel, so film both pages and join them later.
    await store({ ...data.guide, hkReadingDesks: {} , hkReadingPreferences: { mode: 'hover', fontSize: 14, width: 320 } });
    tab = await openTab(page, { width: 880, scale: 2 });
    c = await start('article', tab); await c.snap(); c.hold(100);
    const panel = await openTab(extensionPage('sidepanel.html'), { width: 400, scale: 2 });
    await send('Target.activateTarget', { targetId: tab.targetId });
    await send('Page.reload', {}, panel.session);
    await wait(1800);
    await evaluate(panel.session, `document.querySelector('[data-main-view=reading]').click(); document.querySelector('#aiControls').open = false;`);
    await wait(500);
    c = await start('panel', panel, { x: 120, y: 640 });
    await c.snap(); c.hold(2000);
    await c.move({ x: 200, y: 520 }, 500);
    const bottom = await evaluate(panel.session, `Math.min(document.scrollingElement.scrollHeight - innerHeight, 520)`);
    for (let step = 1; step <= 30; step++) {
      const p = step / 30, eased = p < .5 ? 4 * p ** 3 : 1 - (-2 * p + 2) ** 3 / 2;
      await evaluate(panel.session, `scrollTo({ top: ${bottom * eased}, behavior: 'instant' })`);
      c.hold(40); await c.snap();
    }
    c.hold(1900);
    await closeTab(panel); await closeTab(tab);

    // 5. Library search, then tag clean-up.
    tab = await openTab(extensionPage('manager.html'), { dark: true, scale: 2 });
    c = await start('library', tab, { x: 900, y: 620 });
    await c.snap(); c.hold(500);
    await c.move(await c.box('#managerSearch'), 650);
    await c.click(200);
    await c.type(say('代理人', 'agent'), say(190, 130));
    await wait(600); await c.snap();
    c.hold(1700);
    await evaluate(tab.session, `document.querySelector('#clearFiltersBtn').click()`); await wait(500);
    await evaluate(tab.session, `document.querySelector('#tagManagerBtn').click()`); await wait(500);
    await evaluate(tab.session, `(() => { const box = document.querySelector('.hk-tag-assistant textarea'); box.value = ${JSON.stringify(data.tagReply)}; box.dispatchEvent(new Event('input')); })()`);
    await wait(700);
    c = await start('tags', tab, { x: 900, y: 420 });
    await c.snap();
    c.hold(1500);
    const merge = await evaluate(tab.session, `(() => { const b = [...document.querySelectorAll('button')].find((b) => /^(合併勾選|Merge selected)/.test(b.textContent.trim())).getBoundingClientRect(); return { x: b.x + b.width / 2, y: b.y + b.height / 2 }; })()`);
    await c.move(merge, 650);
    await c.click(350); await wait(500); await c.snap();
    c.hold(1500);

    }
    if (errors.length) throw new Error('The extension reported errors:\n' + errors.join('\n'));
    for (const clip of Object.values(clips)) delete clip.api;
    return clips;
  } finally { await browser.close(); }
}
