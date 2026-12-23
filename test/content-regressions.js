const assert = require('node:assert/strict'), fs = require('node:fs'), vm = require('node:vm');
const read = name => fs.readFileSync(require.resolve('../' + name), 'utf8');
const source = read('contentScript.js');
const cut = (text, from, to) => {
  const start = text.indexOf(from), end = text.indexOf(to, start + from.length);
  assert.ok(start >= 0 && end > start, `missing ${from}`);
  return text.slice(start, end);
};
const tick = () => new Promise(resolve => setImmediate(resolve));
const checks = {};

checks['changing language leaves a website\'s own data-i18n text alone'] = async () => {
  let changed;
  const own = { textContent: 'Site menu', getAttribute: () => 'nav.home' };
  const window = { navigator: { language: 'en' }, document: { querySelectorAll: selector => selector === '[data-i18n]' ? [own] : [] },
    chrome: { storage: { local: { get: async () => ({}) }, onChanged: { addListener: fn => { changed = fn; } } } } };
  vm.runInNewContext(read('i18n.js'), { window });
  await window.HkI18n.initI18n();
  let notified = 0;
  window.HkI18n.onLangChange(() => { notified++; });
  changed({ hkLang: { newValue: 'zh' } }, 'local');
  assert.equal(own.textContent, 'Site menu');
  assert.equal(notified, 1);
};

const translate = (replies, note, draft) => {
  const element = () => ({ style: {}, handlers: {}, children: [], className: '', appendChild(child) { this.children.push(child); }, setAttribute() {}, addEventListener(type, fn) { this.handlers[type] = fn; } });
  const card = element(), saved = [];
  const mark = { dataset: { hkNote: note }, style: {}, getAttribute: () => 'a' };
  const context = { document: { createElement: element }, window: { innerWidth: 900, innerHeight: 700 }, console,
    ensureTranslateCard: () => card, hideTranslateCard() {}, TRANSLATE_LANGS: [], translateTargetLang: 'en', langLabel: code => code,
    t: key => key === 'translate.noteMark' ? '[Translation]' : key, HIGHLIGHT_ATTR: 'id', DEFAULT_COLOR: '#fff',
    activeHighlightId: draft === undefined ? null : 'a', highlightMenuEls: draft === undefined ? null : { noteField: { value: draft } },
    setHighlightMetadata: (el, meta) => { el.dataset.hkNote = meta.note; },
    updateHighlightEntry: async (_id, changes) => { saved.push(changes.note); }, callGoogleTranslate: (_text, lang) => replies[lang] };
  vm.runInNewContext(cut(source, 'const showTranslateCard =', '\n// ── Floating toolbar') + ';globalThis.show=showTranslateCard', context);
  context.show('text', { bottom: 0, top: 0, left: 0 }, mark);
  const select = card.children[0].children[1].children[1];
  return { saved, result: card.children[1], choose: lang => { select.value = lang; select.handlers.change(); } };
};
checks['a new translation replaces every line of the old one'] = async () => {
  const run = translate({ en: Promise.resolve({ translated: 'One\nTwo', detected: 'zh' }), ja: Promise.resolve({ translated: 'Ichi', detected: 'zh' }) }, 'My thought');
  await tick(); run.choose('ja'); await tick();
  assert.equal(run.saved.at(-1), 'My thought\n\n[Translation] Ichi');
};
checks['translating keeps the thought still being typed'] = async () => {
  const run = translate({ en: Promise.resolve({ translated: 'Hi', detected: 'zh' }) }, 'old', 'unsaved words');
  await tick();
  assert.equal(run.saved.at(-1), 'unsaved words\n\n[Translation] Hi');
};
checks['a slow earlier translation cannot replace the chosen language'] = async () => {
  let slow;
  const run = translate({ en: new Promise(resolve => { slow = resolve; }), ja: Promise.resolve({ translated: 'Ichi', detected: 'zh' }) }, '');
  run.choose('ja'); await tick(); slow({ translated: 'Late', detected: 'zh' }); await tick();
  assert.equal(run.result.textContent, 'Ichi');
  assert.equal(run.saved.length, 1);
};

checks['deleting a highlight across paragraphs removes every mark, and none when it fails'] = async () => {
  for (const fails of [false, true]) {
    let marks = ['p1', 'p2'];
    const context = { activeHighlight: 'p1', activeHighlightId: 'a', pageKey: 'https://a.test/', HIGHLIGHT_ATTR: 'id', CSS: { escape: value => value }, console: { debug() {} },
      closeHighlightMenu() { context.activeHighlight = context.activeHighlightId = null; }, document: { querySelectorAll: () => [...marks] },
      unwrapHighlightElement: mark => { marks = marks.filter(item => item !== mark); }, deleteHighlightEntry: async () => { if (fails) throw Error('full'); } };
    vm.runInNewContext(cut(source, 'const handleDeleteHighlight =', '\nconst ensureHighlightMenu') + ';globalThis.run=handleDeleteHighlight', context);
    await context.run();
    assert.deepEqual(marks, fails ? ['p1', 'p2'] : []);
  }
};

checks['retired default models move on and chosen models stay'] = async () => {
  const root = {};
  vm.runInNewContext(read('shared.js'), { window: root, URL });
  const { resolve } = root.HkAiModels;
  assert.notEqual(resolve('geminiModel', 'gemini-2.0-flash'), 'gemini-2.0-flash');
  assert.notEqual(resolve('openaiModel', 'gpt-4o-mini'), 'gpt-4o-mini');
  assert.equal(resolve('openaiModel', 'my-model'), 'my-model');
};
checks['API requests suit current keys and models'] = async () => {
  const requests = [];
  const context = { aiSettings: { openaiModel: 'm', geminiModel: 'g' }, DEFAULT_OPENAI_MODEL: 'm', DEFAULT_GEMINI_MODEL: 'g', t: key => key, encodeURIComponent,
    fetch: async (url, options) => { requests.push({ url, ...options, body: JSON.parse(options.body) }); return { ok: true, json: async () => ({ choices: [{ message: { content: 'ok' } }], candidates: [{ content: { parts: [{ text: 'ok' }] } }] }) }; } };
  vm.runInNewContext(cut(source, 'const isLikelyProviderApiKey =', '\n// 「自動畫重點」') + cut(source, 'const callOpenAI =', '\nconst saveGeneratedNote') + ';Object.assign(globalThis,{callOpenAI,callGemini,isLikelyProviderApiKey})', context);
  assert.equal(context.isLikelyProviderApiKey('gemini', 'AQ.Ab8example'), true);
  assert.equal(context.isLikelyProviderApiKey('gemini', 'AIzaexample'), true);
  await context.callOpenAI('sk-x', 'p'); await context.callGemini('AQ.x', 'p');
  assert.equal('temperature' in requests[0].body, false);
  assert.equal(requests[1].headers['x-goog-api-key'], 'AQ.x');
  assert.ok(!requests[1].url.includes('AQ.x'));
};

checks['importing a GitHub share keeps its sticky notes'] = async () => {
  for (const [local, expected] of [[undefined, 1], [{ cards: [{ id: 'mine' }] }, 0]]) {
    const sent = [], buttons = [], url = 'https://a.test/';
    const node = () => ({ style: {}, setAttribute() {}, appendChild() {} });
    const context = { PAGE_META_KEY: 'meta', MINDMAP_STORAGE_KEY: 'maps', t: key => key, console: { debug() {} },
      document: { createElement: node, createTextNode: node, body: node() },
      createShareBanner: () => ({ bar: node(), msg: node(), setActions() {}, mkBtn: label => { const button = { label, addEventListener: (_type, fn) => { button.click = fn; } }; buttons.push(button); return button; } }),
      chrome: { storage: { local: { get: async () => ({ [url]: local ? [{ id: 'x' }] : [], hkReadingDesks: { [url]: local } }), set: async () => {} } }, runtime: { sendMessage: async message => { sent.push(message); return { success: true }; } } } };
    vm.runInNewContext(cut(source, 'const startRawShareImport =', '\n// 進入點') + ';globalThis.run=startRawShareImport', context);
    context.run({ url, title: '', tags: [], entries: [{ id: 'a' }], readingDesk: { cards: [{ id: 'n', type: 'note', text: 'hi' }] } });
    buttons[0].click(); await tick(); await tick();
    buttons.find(button => button.label === 'share.merge')?.click(); await tick(); await tick();
    assert.equal(sent.filter(message => message.type === 'HK_DESK_BATCH').length, expected);
  }
};

checks['removing the last highlight in the library keeps the page\'s notes'] = async () => {
  require('../parsers.js');
  const url = 'https://a.test/';
  for (const [extra, expected] of [[{ hkPersonalNotes: { [url]: { text: 'keep me' } } }, 0], [{}, 1]]) {
    const data = { [url]: [{ id: 'a' }], ...extra };
    let removed = 0;
    const context = { window: { HkParsers }, t: key => key, deletePage: async () => { removed++; },
      chrome: { storage: { local: { get: async () => structuredClone(data), set: async values => { Object.assign(data, values); } } }, runtime: { sendMessage: async () => { data[url] = []; return { success: true }; } } } };
    vm.runInNewContext(cut(read('manager.js'), 'const deleteHighlightEntry =', '\nconst pageToExportEntry') + ';globalThis.run=deleteHighlightEntry', context);
    assert.equal(await context.run(url, { id: 'a' }, 0), true);
    assert.equal(removed, expected);
  }
};

(async () => {
  let failed = 0;
  for (const [name, check] of Object.entries(checks)) {
    try { await check(); } catch (error) { failed++; console.error(`FAIL ${name}: ${error.message.split('\n')[0]}`); }
  }
  console.log(`Content regressions: ${Object.keys(checks).length - failed} passed, ${failed} failed`);
  process.exitCode = failed ? 1 : 0;
})();
