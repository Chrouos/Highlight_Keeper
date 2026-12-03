const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const { test } = require('node:test');
require('../reading-desk-model.js');
require('../reading-desk-store.js');
const source = fs.readFileSync(require.resolve('../contentScript.js'), 'utf8');
const a = 'https://example.test/a', b = 'https://example.test/b';
const preview = (url, id) => ({ data: { url, id } });
const extract = (start, end) => source.slice(source.indexOf(start), source.indexOf(end, source.indexOf(start)));
const confirmCode = extract('const confirmPreviewHighlights =', 'const restorePreviewUndo =');
const deferred = () => {
  let resolve;
  const promise = new Promise(done => { resolve = done; });
  return { promise, resolve };
};
function confirmContext(entries, options = {}) {
  const writes = [], titles = [], marks = [];
  const context = {
    pageKey: a, previewData: entries, confirmingPreviews: new Set(), applyingGuides: new Set(), previewUndo: { pageKey: a },
    document: { title: 'Article A', querySelectorAll: selector => [{ classList: { remove: () => marks.push(selector) } }] },
    HIGHLIGHT_ATTR: 'data-highlight-id', CSS: { escape: String }, panelRefreshSuppressed: false,
    getStoredHighlights: async () => [],
    setStoredHighlights: async (entries, key = context.pageKey) => { writes.push([key, entries.map(entry => entry.id)]); },
    appendStoredHighlights: async (entries, key) => { writes.push([key, entries.map(entry => entry.id)]); },
    ensurePageMetaTitle: async (key, title) => { titles.push([key, title]); },
    hidePreviewConfirmBar() {}, showPreviewConfirmBar() {}, refreshHighlightPanelIfVisible: async () => {},
    setAiPanelStatus() {}, t: key => key, notifyPageChanged() {}, ...options,
  };
  const confirm = vm.runInNewContext(confirmCode + ';confirmPreviewHighlights', context);
  return { confirm, context, writes, titles, marks };
}

test('confirm cannot save preview marks from a different article', async () => {
  const { confirm, context, writes, marks } = confirmContext([preview(a, 'old')]);
  context.pageKey = b;
  await confirm();
  assert.equal(writes.length, 0);
  assert.equal(marks.length, 0);
});

test('confirm pins writes and metadata to the original article while navigating', async () => {
  const gate = deferred();
  const { confirm, context, writes, titles, marks } = confirmContext([preview(a, 'one')]);
  const persist = context.appendStoredHighlights;
  context.appendStoredHighlights = async (entries, key) => { await gate.promise; return persist(entries, key); };
  context.getStoredHighlights = async () => { await gate.promise; return []; };
  const pending = confirm();
  context.pageKey = b;
  context.document.title = 'Article B';
  context.previewData.push(preview(b, 'two'));
  context.previewUndo = { pageKey: b };
  gate.resolve();
  await pending;
  assert.deepEqual(writes.map(([key, ids]) => [key, [...ids]]), [[a, ['one']]]);
  assert.deepEqual(titles, [[a, 'Article A']]);
  assert.deepEqual(Array.from(context.previewData, item => item.data.id), ['two']);
  assert.equal(context.previewUndo.pageKey, b);
  assert.equal(marks.length, 0, 'an old commit cannot update marks in the new article');
});

test('a rejected confirmation retains markers for a retry', async () => {
  const { confirm, context, writes, marks } = confirmContext([preview(a, 'one')]);
  const persist = context.appendStoredHighlights;
  const fail = async () => { throw new Error('Disk full'); };
  context.appendStoredHighlights = fail;
  context.setStoredHighlights = fail;
  await assert.rejects(confirm(), /Disk full/);
  assert.equal(context.previewData.length, 1);
  assert.equal(context.previewUndo.pageKey, a);
  assert.equal(marks.length, 0, 'preview styling remains after an unsuccessful write');
  context.appendStoredHighlights = persist;
  await confirm();
  assert.equal(writes.length, 1);
  assert.equal(context.previewData.length, 0);
});

test('queued direct AI work cannot build ranges on a different article', async () => {
  const gate = deferred();
  let reads = 0;
  const context = { pageKey: a, domainPolicyLoaded: gate.promise, domainAllowsHighlights: () => true,
    buildNormalizedSearchIndex: () => { reads++; return null; }, t: key => key };
  const apply = vm.runInNewContext(extract('const applyAutoHighlightTasksBatch =', 'const callOpenAI =') + ';applyAutoHighlightTasksBatch', context);
  const pending = apply([{ text: 'Original article excerpt' }], false);
  context.pageKey = b;
  gate.resolve();
  await assert.rejects(pending, /sourceMismatch/);
  assert.equal(reads, 0);
});

test('a direct AI batch can append without losing a mark added during the write', async () => {
  const gate = deferred(), writeStarted = deferred();
  let entries = [];
  const store = HkReadingDeskStore.createStore({
    get: async () => ({ [a]: structuredClone(entries) }),
    set: async data => { entries = structuredClone(data[a]); },
  });
  const range = { cloneRange: () => range };
  const context = {
    pageKey: a, domainPolicyLoaded: Promise.resolve(), domainAllowsHighlights: () => true, t: key => key,
    buildNormalizedSearchIndex: () => ({ nodes: [], normalizedText: 'guide highlight' }),
    findSpanForTextInIndex: () => ({ startRaw: 0, endRaw: 15 }), createRangeFromRawOffsets: () => range,
    HTMLElement: class {}, rangeTouchesExistingHighlight: () => false,
    serializeRange: () => ({ text: 'guide highlight' }), normalizeWhitespace: text => text,
    toHexColor: color => color, DEFAULT_COLOR: '#fff5b8', formatAiNote: () => 'guide note',
    wrapRangeWithHighlight() {}, setAllMarksMetadata() {}, panelRefreshSuppressed: false,
    getStoredHighlights: async () => { const snapshot = [...entries]; writeStarted.resolve(); await gate.promise; return snapshot; },
    setStoredHighlights: async list => { entries = [...list]; },
    appendStoredHighlights: async (list, key) => {
      writeStarted.resolve(); await gate.promise;
      return store.mutateHighlights(key, { type: 'append', entries: list });
    },
  };
  const apply = vm.runInNewContext(extract('const applyAutoHighlightTasksBatch =', 'const callOpenAI =') + ';applyAutoHighlightTasksBatch', context);
  const pending = apply([{ text: 'guide highlight' }], false);
  await writeStarted.promise;
  entries.push({ id: 'manual', text: 'manual highlight' });
  gate.resolve();
  await pending;
  assert.deepEqual(entries.map(item => item.text), ['manual highlight', 'guide highlight']);
});

test('cancelling a guide preview only undoes its own unchanged note and kind fields', async () => {
  const old = [{ id: 'edited', note: 'original', color: '#aaa' }, { id: 'deleted', note: 'original deleted' }, { id: 'unchanged', note: 'before' }];
  let entries = [
    { id: 'edited', note: 'later manual edit', color: '#bbb', kind: 'term' },
    { id: 'unchanged', note: 'guide note', color: '#ccc', kind: 'term' },
    { id: 'new', note: 'new from another tab' },
  ];
  const store = HkReadingDeskStore.createStore({
    get: async () => ({ [a]: structuredClone(entries) }),
    set: async data => { entries = structuredClone(data[a]); },
  });
  const edits = new Map(old.map(item => [item.id, {
    id: item.id, before: { note: item.note, kind: null }, after: { note: 'guide note', kind: 'term' },
  }]));
  const context = {
    pageKey: a, chrome: { storage: { local: { get: async () => ({}), set: async () => {} } } },
    highlightPanelState: {}, PAGE_META_KEY: 'meta', MINDMAP_STORAGE_KEY: 'maps', setAllMarksMetadata() {},
    setStoredHighlights: async values => { entries = [...values]; },
    writeHighlightMutation: async request => ({ edits: await store.guideHighlightNotes(request.pageKey, request.edits, request.restore) }),
  };
  const undo = vm.runInNewContext(extract('const restorePreviewUndo =', '// 側欄不一定收得到') + ';restorePreviewUndo', context);
  await undo({ pageKey: a, entries: old, highlightEdits: edits });
  assert.deepEqual(entries, [
    { id: 'edited', note: 'later manual edit', color: '#bbb' },
    { id: 'unchanged', note: 'before', color: '#ccc' },
    { id: 'new', note: 'new from another tab' },
  ]);
});

test('cancelling removes AI-added tags while keeping manual updates and unrelated metadata', async () => {
  const data = {
    __hk_page_meta__: { [a]: { title: 'Renamed manually', tags: ['prior', 'suggested', 'manual'] }, [b]: { tags: ['other'] } },
    hkGeneratedNotes: { [a]: { context: 'Later guide edit' } },
    maps: { [a]: { outline: 'Applied by AI' } },
  };
  const storage = { get: async () => structuredClone(data), set: async updates => Object.assign(data, structuredClone(updates)) };
  const store = HkReadingDeskStore.createStore(storage);
  const context = { pageKey: a, chrome: { storage: { local: storage } }, highlightPanelState: {},
    PAGE_META_KEY: '__hk_page_meta__', MINDMAP_STORAGE_KEY: 'maps',
    patchPageMetadata: store.patchPageMetadata, setStoredHighlights: async () => {}, setAllMarksMetadata() {} };
  const undo = vm.runInNewContext(extract('const restorePreviewUndo =', '// 側欄不一定收得到') + ';restorePreviewUndo', context);
  await undo({ pageKey: a, entries: [], highlightEdits: new Map(), addedTags: new Set(['suggested']),
    meta: { title: 'Old title', tags: ['prior'] }, note: { context: 'Old guide' }, noteApplied: { context: 'Applied by AI' },
    mindmap: { outline: 'Old map' }, mindmapApplied: { outline: 'Applied by AI' } });
  assert.deepEqual(data.__hk_page_meta__[a].tags, ['prior', 'manual']);
  assert.equal(data.__hk_page_meta__[a].title, 'Renamed manually');
  assert.deepEqual(data.__hk_page_meta__[b].tags, ['other']);
  assert.equal(data.hkGeneratedNotes[a].context, 'Later guide edit');
  assert.equal(data.maps[a].outline, 'Old map');
});

test('concurrent title and tag changes preserve both fields and other articles', async () => {
  const data = { __hk_page_meta__: { [a]: { tags: ['prior'] }, [b]: { title: 'Existing B' } } };
  const store = HkReadingDeskStore.createStore({ get: async () => structuredClone(data), set: async updates => Object.assign(data, structuredClone(updates)) });
  const [tagChange] = await Promise.all([
    store.patchPageMetadata(a, { type: 'add-tags', tags: ['prior', 'new'] }),
    store.patchPageMetadata(a, { type: 'title', title: 'Updated A' }),
    store.patchPageMetadata(b, { type: 'replace-tags', tags: ['b tag'] }),
  ]);
  assert.deepEqual(tagChange.added, ['new']);
  assert.deepEqual(data.__hk_page_meta__[a].tags, ['prior', 'new']);
  assert.equal(data.__hk_page_meta__[a].title, 'Updated A');
  assert.equal(data.__hk_page_meta__[b].title, 'Existing B');
  assert.deepEqual(data.__hk_page_meta__[b].tags, ['b tag']);
});

test('cancel is disabled until preview writes have finished and can then fully undo them', async () => {
  const saving = deferred(), noteStarted = deferred();
  const data = { hkGeneratedNotes: { [a]: { context: 'Previous note' } } };
  const context = {
    pageKey: a, previewData: [], previewUndo: null, confirmingPreviews: new Set(), applyingGuides: new Set(),
    domainPolicyLoaded: Promise.resolve(), domainAllowsHighlights: () => true, aiSettings: { categories: [], usePreview: true },
    DEFAULT_COLOR: '#fff5b8', toHexColor: value => value,
    HkParsers: { parseReadingGuideResponse: () => ({ context: 'AI draft', terms: [], highlights: [{ text: 'new' }] }),
      matchesReadingGuideSource: () => true, looseKey: value => value, getReadingGuideLimits: () => ({ highlightsMax: 1 }) },
    capturePreviewUndo: async () => ({ pageKey: a, note: { context: 'Previous note' }, addedTags: new Set(), highlightEdits: new Map() }),
    refreshPaletteFromStorage: async () => [], collectColorUsageCounts: async () => ({}), sortPaletteByUsage: value => value,
    collectPageHighlights: async () => [], getStoredHighlights: async () => [], getPagePlainText: () => 'new', normalizeWhitespace: value => value,
    applyAutoHighlightTasksBatch: async () => { context.previewData.push(preview(a, 'new')); return { unmatched: [], appliedCount: 1 }; },
    saveReadingGuideContext: async () => { noteStarted.resolve(); await saving.promise; return data.hkGeneratedNotes[a] = { context: 'AI draft' }; },
    document: { title: 'Article A', querySelectorAll: () => [] }, HIGHLIGHT_ATTR: 'data-id', MINDMAP_STORAGE_KEY: 'maps', PAGE_META_KEY: 'meta',
    chrome: { storage: { local: { get: async () => structuredClone(data), set: async updates => Object.assign(data, structuredClone(updates)) } } },
    hidePreviewConfirmBar() {}, showPreviewConfirmBar() {}, unwrapHighlightElement() {}, setAiPanelStatus() {}, highlightPanelState: {},
    ensurePageMetaTitle: async () => {}, refreshHighlightPanelIfVisible: async () => {}, notifyPageChanged() {}, t: key => key,
  };
  const guide = vm.runInNewContext(extract('const applyReadingGuideResponse =', '// 統計所有頁面的既有標籤') +
    extract('const restorePreviewUndo =', '// 側欄不一定收得到') + extract('const cancelPreviewHighlights =', '// AI 回傳的') +
    ';({applyReadingGuideResponse,cancelPreviewHighlights})', context);
  const pending = guide.applyReadingGuideResponse('reply');
  await noteStarted.promise;
  await guide.cancelPreviewHighlights();
  assert.equal(context.previewData.length, 1, 'the unfinished preview remains available');
  saving.resolve();
  await pending;
  await guide.cancelPreviewHighlights();
  assert.equal(data.hkGeneratedNotes[a].context, 'Previous note');
  assert.equal(context.previewData.length, 0);
});

test('sharing can finish after navigation without placing personal notes in the next article', async () => {
  const gate = deferred();
  const writes = {}, titles = [];
  const context = { pageKey: a, document: { title: 'Article A' },
    chrome: { storage: { local: { get: () => gate.promise, set: async values => Object.assign(writes, values) } } },
    ensurePageMetaTitle: async (key, title) => { titles.push([key, title]); }, t: key => key };
  const apply = vm.runInNewContext(extract('const applySharedPayload =', '// 貼上的是別人分享的筆記') + ';applySharedPayload', context);
  const pending = apply({ personalNote: 'Shared note for article A' });
  context.pageKey = b;
  context.document.title = 'Article B';
  gate.resolve({ hkPersonalNotes: { [b]: { text: 'Existing article B note' } } });
  await pending;
  assert.equal(writes.hkPersonalNotes[a].text, 'Shared note for article A');
  assert.equal(writes.hkPersonalNotes[b].text, 'Existing article B note');
  assert.deepEqual(titles, [[a, 'Article A']]);
});

test('clear removes saved highlights and their pins together', async () => {
  const data = { [a]: [{ id: 'selected' }], hkReadingDesks: { [a]: { cards: [
    { id: 'quote:selected', type: 'quote', highlightId: 'selected' }, { id: 'free', type: 'note', text: 'Keep' },
  ] } } };
  const store = HkReadingDeskStore.createStore({ get: async () => structuredClone(data), set: async updates => Object.assign(data, structuredClone(updates)) });
  const marks = ['selected', 'preview'];
  const removed = [];
  const context = { pageKey: a, HIGHLIGHT_CLASS: 'mark', document: { querySelectorAll: () => marks },
    previewData: [preview(a, 'preview')], previewUndo: { pageKey: a }, unwrapHighlightElement: value => removed.push(value),
    hidePreviewConfirmBar() {}, setAiPanelStatus() {}, t: key => key, refreshHighlightPanelIfVisible: async () => {},
    writeHighlightMutation: async ({ pageKey, ids }) => store.deleteHighlights(pageKey, ids),
    setStoredHighlights: async entries => { data[a] = entries; },
  };
  const clear = vm.runInNewContext(extract('const clearPageHighlights =', '// 刪除側欄的單一項目') + ';clearPageHighlights', context);
  await clear();
  assert.equal(data[a].length, 0);
  assert.deepEqual(data.hkReadingDesks[a].cards.map(card => card.id), ['free']);
  assert.deepEqual(removed, marks);
});

test('failed clear leaves the existing page and preview markers in place', async () => {
  const marks = ['selected', 'preview'];
  const removed = [];
  const fail = async () => { throw new Error('Disk full'); };
  const context = { pageKey: a, HIGHLIGHT_CLASS: 'mark', document: { querySelectorAll: () => marks },
    previewData: [preview(a, 'preview')], previewUndo: { pageKey: a }, unwrapHighlightElement: value => removed.push(value),
    hidePreviewConfirmBar() {}, setAiPanelStatus() {}, t: key => key, refreshHighlightPanelIfVisible: async () => {},
    writeHighlightMutation: fail, setStoredHighlights: fail,
  };
  const clear = vm.runInNewContext(extract('const clearPageHighlights =', '// 刪除側欄的單一項目') + ';clearPageHighlights', context);
  await assert.rejects(clear(), /Disk full/);
  assert.deepEqual(removed, []);
  assert.equal(context.previewData.length, 1);
  assert.equal(context.previewUndo.pageKey, a);
});
