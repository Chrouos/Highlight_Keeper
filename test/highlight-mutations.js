const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
require('../reading-desk-model.js');
require('../reading-desk-store.js');

const page = 'https://example.test/article';
const source = fs.readFileSync(require.resolve('../contentScript.js'), 'utf8');
const worker = fs.readFileSync(require.resolve('../background.js'), 'utf8');
const get = async key => Object.fromEntries([key].flat().map(name => [name, structuredClone(data[name])]));
let data, failWrite = false;
const set = async updates => {
  await new Promise(resolve => setImmediate(resolve));
  if (failWrite) { failWrite = false; throw new Error('Write failed'); }
  Object.assign(data, structuredClone(updates));
};
const deskStore = HkReadingDeskStore.createStore({ get, set });
let receive;
const listenerStart = worker.indexOf('chrome.runtime.onMessage.addListener((message, sender, respond) => {');
const listenerEnd = worker.indexOf('\n});', listenerStart);
vm.runInNewContext(worker.slice(listenerStart, listenerEnd + 4), {
  deskStore, chrome: { runtime: { onMessage: { addListener: listener => { receive = listener; } } } },
});

const bindTab = id => {
  const start = source.indexOf('const saveHighlight =');
  const end = source.indexOf('const findHighlightEntry =', start);
  return vm.runInNewContext(source.slice(start, end) + '\n({saveHighlight, updateHighlightEntry, deleteHighlightEntry})', {
    pageKey: page, storage: {}, colorUsageCache: null, t: key => key, reportHighlightWriteError() {},
    getStoredHighlights: async key => (await get(key))[key] || [],
    setStoredHighlights: (entries, key) => set({ [key]: entries }),
    chrome: { runtime: { sendMessage: message => new Promise((resolve, reject) => {
      if (!receive(structuredClone(message), { tab: { id } }, resolve)) reject(new Error('Worker did not accept the message'));
    }) } },
  });
};

const checkPartialSidebarEdit = async () => {
  const start = source.indexOf('if (message?.type === "UPDATE_PAGE_HIGHLIGHT" || message?.type === "DELETE_PAGE_HIGHLIGHT")');
  const end = source.indexOf('\n  if (message', start + 1);
  let changes;
  const handle = vm.runInNewContext(`(message, sendResponse) => {${source.slice(start, end)}}`, {
    pageKey: page, t: key => key, findHighlightEntry: async () => ({ id: 'a', color: '#aabbcc' }),
    updateHighlightEntry: async (_id, partial) => { changes = partial; return true; }, setAllMarksMetadata() {},
  });
  const result = await new Promise(resolve => handle({ type: 'UPDATE_PAGE_HIGHLIGHT', pageKey: page, id: 'a', note: 'new' }, resolve));
  assert.equal(result.success, true);
  assert.deepEqual({ ...changes }, { note: 'new' }, 'a note-only edit must not send the stale color it just read');
};

const checkColorMenuSource = async () => {
  const start = source.indexOf('const applyColorChange =');
  const end = source.indexOf('const handleSaveNote =', start);
  let releasePalette, enteredPalette;
  const paletteStarted = new Promise(resolve => { enteredPalette = resolve; });
  const writes = [], marks = [], statuses = [];
  const context = {
    activeHighlight: { dataset: {} }, activeHighlightId: 'first', pageKey: page, currentColor: '#aaaaaa',
    DEFAULT_COLOR: '#aaaaaa', colorPalette: ['#aaaaaa'], toHexColor: value => value, highlightMenuEls: {},
    updateHighlightEntry: async (id, changes, key = context.pageKey) => { writes.push([key, id, changes.color]); return true; },
    persistColorPalette: () => { enteredPalette(); return new Promise(resolve => { releasePalette = resolve; }); },
    setAllMarksMetadata: (id, changes) => marks.push([id, { ...changes }]),
    setHighlightMenuStatus: text => statuses.push(text), refreshHighlightPanelIfVisible: async () => {},
    chrome: { storage: { local: { set: async () => {} } } }, t: key => key,
  };
  const applyColor = vm.runInNewContext(source.slice(start, end) + ';applyColorChange', context);
  const saving = applyColor('#bbbbbb');
  await paletteStarted;
  context.activeHighlightId = 'second';
  context.pageKey = 'https://example.test/other-article';
  releasePalette();
  await saving;
  assert.deepEqual(writes, [[page, 'first', '#bbbbbb']], 'an asynchronous palette save cannot redirect a color edit to another highlight');
  assert.deepEqual(marks, [['first', { color: '#bbbbbb' }]], 'changing color leaves note metadata intact');
  assert.deepEqual(statuses, [], 'the completed edit cannot change a different highlight menu status');
};

const checkPendingNoteMenu = async () => {
  const start = source.indexOf('const handleSaveNote =');
  const end = source.indexOf('const handleDeleteHighlight =', start);
  const field = { value: ' first draft ' };
  let release;
  const statuses = [];
  const context = {
    activeHighlight: { dataset: { hkColor: '#aaaaaa' } }, activeHighlightId: 'first', pageKey: page,
    highlightMenuEls: { noteField: field }, updateHighlightEntry: () => new Promise(resolve => { release = resolve; }),
    setAllMarksMetadata() {}, setHighlightMenuStatus: text => statuses.push(text),
    refreshHighlightPanelIfVisible: async () => {}, t: key => key,
  };
  const saveNote = vm.runInNewContext(source.slice(start, end) + ';handleSaveNote', context);
  let saving = saveNote();
  field.value = 'new typing while save is pending';
  release(true);
  await saving;
  assert.equal(field.value, 'new typing while save is pending');
  saving = saveNote();
  const nextField = { value: 'other highlight draft' };
  context.activeHighlightId = 'second';
  context.highlightMenuEls = { noteField: nextField };
  release(true);
  await saving;
  assert.equal(nextField.value, 'other highlight draft');
  assert.deepEqual(statuses, [], 'an older save must not mark newly typed text or a different editor as saved');
};

(async () => {
  const first = bindTab(1), second = bindTab(2);
  data = { [page]: [{ id: 'a', note: 'old' }] };
  await Promise.all([first.saveHighlight({ id: 'b', url: page }), second.updateHighlightEntry('a', { note: 'new' })]);
  assert.deepEqual(data[page].map(entry => [entry.id, entry.note]), [['a', 'new'], ['b', undefined]], 'concurrent edits retain newly appended highlights');

  data = { [page]: [{ id: 'a', note: 'old' }], hkReadingDesks: { [page]: { cards: [{ id: 'quote:a', type: 'quote', highlightId: 'a' }] } } };
  const [deleted] = await Promise.all([first.deleteHighlightEntry('a'), second.saveHighlight({ id: 'c', url: page })]);
  assert.equal(deleted, true);
  assert.deepEqual(data[page].map(entry => entry.id), ['c'], 'adding a highlight must not resurrect a concurrently deleted one');
  assert.equal(data.hkReadingDesks[page].cards.length, 0, 'the deleted highlight cannot leave an orphaned pinned card');
  assert.equal(await first.updateHighlightEntry('a', { note: 'stale' }), false);

  failWrite = true;
  const [failed, succeeded] = await Promise.allSettled([
    first.saveHighlight({ id: 'failed', url: page }), second.saveHighlight({ id: 'after', url: page }),
  ]);
  assert.equal(failed.status, 'rejected');
  assert.equal(succeeded.status, 'fulfilled');
  assert.deepEqual(data[page].map(entry => entry.id), ['c', 'after'], 'failed writes do not poison the shared queue');

  const local = 'file:///Users/shared/reading.html';
  await first.saveHighlight({ id: 'file', url: local });
  const localDelete = await deskStore.deleteHighlights(local, ['file']);
  await deskStore.restoreDeleted(local, localDelete.undo);
  assert.equal(data[local][0].id, 'file', 'local-file deletion and undo accept the same page keys');
  assert.equal(await second.deleteHighlightEntry('file', local), true, 'the shared writer still supports local files');
  await checkPartialSidebarEdit();
  await checkColorMenuSource();
  await checkPendingNoteMenu();
  console.log('Highlight writes are serialized across tabs and preserve independent edits');
})().catch(error => { console.error(error); process.exitCode = 1; });
