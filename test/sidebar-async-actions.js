const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");

const source = fs.readFileSync(require.resolve("../sidepanel.js"), "utf8");
const between = (start, end) => source.slice(source.indexOf(start), source.indexOf(end, source.indexOf(start)));
const deferred = () => {
  let resolve;
  const promise = new Promise(done => { resolve = done; });
  return { promise, resolve };
};

const firstPage = "https://example.test/first";
const nextPage = "https://example.test/next";

const checkNoteWrites = async () => {
  const held = deferred();
  const writing = deferred();
  const storageData = {};
  const oldText = "First draft";
  const newText = "Second draft";
  const state = { pageKey: firstPage, noteDirty: true, page: {}, noteWrites: new Map() };
  const field = { value: oldText };
  const scope = {
    state,
    els: { personalNote: field },
    PERSONAL_NOTES_KEY: "notes",
    PAGE_META_KEY: "meta",
    window: { clearTimeout() {} },
    setNoteStatus() {},
    console,
    chrome: { storage: { local: {
      get: async () => structuredClone(storageData),
      set: async (updates) => {
        if (updates.notes[firstPage].text === oldText) {
          writing.resolve();
          await held.promise;
        }
        Object.assign(storageData, structuredClone(updates));
      },
    } } },
  };
  const flush = vm.runInNewContext(between("const saveNote =", "const breakLines =") + "flushNote", scope);
  const oldSave = flush();
  await writing.promise;
  field.value = newText;
  state.noteDirty = true;
  const newSave = flush();
  await new Promise(resolve => setImmediate(resolve));
  held.resolve();
  await Promise.all([oldSave, newSave]);
  assert.equal(storageData.notes[firstPage].text, newText, "a slow first write cannot overwrite the most recent sidebar note");
};

const checkImportSource = async () => {
  const held = deferred();
  const request = [];
  const statuses = [];
  const state = { tabId: 1, pageKey: firstPage };
  let handleFile;
  const scope = {
    state,
    els: { importPageFile: { addEventListener(_type, handler) { handleFile = handler; } } },
    sendToTab: async (tabId, message) => { request.push({ tabId, message }); return { success: true, count: 1 }; },
    loadActiveTab: async () => {},
    setStatus: value => statuses.push(value),
    t: key => key,
  };
  vm.runInNewContext(between("const importPageHighlights =", "const makePageHighlight =") +
    between('els.importPageFile.addEventListener("change"', 'els.clearPageHighlights.addEventListener("click"'), scope);
  const input = { files: [{ text: () => held.promise }], value: "old.json" };
  const importing = handleFile({ target: input });
  state.tabId = 2;
  state.pageKey = nextPage;
  held.resolve('[{"text":"first article"}]');
  await importing;
  assert.equal(request.length, 0, "switching articles during a file read cannot import into the new article");
  assert.equal(statuses.length, 0, "a canceled import cannot overwrite the new article status");

  input.files = [{ text: async () => '[{"text":"next article"}]' }];
  await handleFile({ target: input });
  assert.equal(request[0].tabId, 2);
  assert.equal(request[0].message.pageKey, nextPage);
  assert.equal(input.value, "");
};

const checkNoteNavigation = async () => {
  const held = deferred();
  const writing = deferred();
  const data = {};
  const state = {
    tabId: 1, loadToken: 0, pageKey: firstPage, loadedUrl: firstPage,
    page: { title: "First article" }, noteDirty: true, noteRevision: 1, noteWrites: new Map(),
  };
  const personalNote = { value: "Before switching" };
  const scope = {
    state,
    els: { personalNote, response: {}, noPage: {} },
    PERSONAL_NOTES_KEY: "notes",
    PAGE_META_KEY: "meta",
    window: { clearTimeout() {} },
    setNoteStatus() {},
    setStatus() {},
    render() {},
    t: key => key,
    isAIWebsite: () => false,
    console,
    chrome: {
      tabs: { query: async () => [{ id: 2, url: nextPage, status: "loading" }] },
      storage: { local: {
        get: async () => structuredClone(data),
        set: async (updates) => {
          if (updates.notes[firstPage].text === "Before switching") {
            writing.resolve();
            await held.promise;
          }
          Object.assign(data, structuredClone(updates));
        },
      } },
    },
  };
  const load = vm.runInNewContext(between("const saveNote =", "const breakLines =") +
    between("const loadActiveTab =", "// 標註變動時只更新清單") + "loadActiveTab", scope);
  const switching = load();
  await writing.promise;
  personalNote.value = "Late edit before the field changed";
  state.noteDirty = true;
  state.noteRevision++;
  held.resolve();
  await switching;
  assert.equal(state.tabId, 2);
  assert.equal(data.notes[firstPage].text, "Late edit before the field changed", "switching while saving preserves a last edit to the old article");
};

const checkDeletionDuringSave = async () => {
  const held = deferred();
  const writing = deferred();
  const data = { notes: {} };
  const requests = [];
  const state = { tabId: 1, pageKey: firstPage, noteDirty: true, noteRevision: 0, noteWrites: new Map() };
  const els = {
    personalNote: { value: "Old note" }, response: { value: "A's response" },
    deletePageNotes: { classList: { add() {}, remove() {} } }, aiControls: {}, moreTools: {},
  };
  const scope = {
    state, els, t: key => key,
    PERSONAL_NOTES_KEY: "notes", PAGE_META_KEY: "meta",
    window: { clearTimeout() {}, setTimeout: () => 1 },
    setNoteStatus() {}, setStatus() {},
    loadActiveTab: async () => {},
    sendToTab: async (tabId, message) => {
      requests.push({ tabId, pageKey: message.pageKey });
      delete data.notes[message.pageKey];
      return { success: true };
    },
    chrome: { storage: { local: {
      get: async () => structuredClone(data),
      set: async updates => {
        writing.resolve();
        await held.promise;
        Object.assign(data, structuredClone(updates));
      },
    } } },
    console,
  };
  const subject = vm.runInNewContext(between("const saveNote =", "const breakLines =") +
    between("let deleteArmTimer =", "/* ── 分享與匯出") + "({ flushNote, deletePageNotes })", scope);
  const oldSave = subject.flushNote();
  await writing.promise;
  await subject.deletePageNotes();
  const deletion = subject.deletePageNotes();
  await new Promise(resolve => setImmediate(resolve));
  state.tabId = 2;
  state.pageKey = nextPage;
  els.response.value = "B's response";
  held.resolve();
  await Promise.all([oldSave, deletion]);
  assert.equal(data.notes[firstPage], undefined, "an in-flight save cannot resurrect a personal note after deletion");
  assert.deepEqual(requests, [{ tabId: 1, pageKey: firstPage }]);
  assert.equal(els.response.value, "B's response", "a delayed deletion must not clear the next article's response");
};

const checkExportDraft = async () => {
  const state = { pageKey: firstPage, page: { title: "First article" }, noteDirty: true, noteWrites: new Map() };
  const personalNote = { value: "Visible draft" };
  const data = { notes: { [firstPage]: { text: "Saved version" } }, [firstPage]: [{ text: "Excerpt" }] };
  const scope = {
    state,
    els: { personalNote },
    t: key => key,
    PERSONAL_NOTES_KEY: "notes", PAGE_META_KEY: "meta", GENERATED_NOTES_KEY: "generated", MINDMAP_KEY: "maps",
    chrome: { storage: { local: { get: async () => structuredClone(data) } } },
  };
  const collect = vm.runInNewContext(between("const collectPageEntry =", "// 預設把筆記壓進") + "collectPageEntry", scope);
  assert.equal((await collect()).personalNote, "Visible draft", "export includes edits waiting for autosave");
  state.noteDirty = false;
  state.noteWrites.set(firstPage, Promise.resolve());
  personalNote.value = "";
  assert.equal((await collect()).personalNote, "", "an export does not resurrect a cleared note while autosave is running");
  state.noteWrites.clear();
  assert.equal((await collect()).personalNote, "Saved version", "an untouched note is loaded from storage");

  const pendingRead = deferred();
  scope.chrome.storage.local.get = () => pendingRead.promise;
  const pendingExport = collect();
  state.pageKey = nextPage;
  state.page = { title: "Next article" };
  pendingRead.resolve(structuredClone(data));
  const exported = await pendingExport;
  assert.equal(exported.url, firstPage);
  assert.equal(exported.title, "First article", "a pending export keeps the title associated with its source");
};

const checkClipboardReply = async () => {
  const clipboard = deferred();
  const submitted = [];
  const timers = [];
  const makeField = () => ({
    value: "", handlers: {},
    addEventListener(type, callback) { this.handlers[type] = callback; },
    focus() {},
  });
  const els = { applyResponse: makeField(), response: makeField() };
  const state = { tabId: 1, pageKey: firstPage };
  const scope = {
    els, state,
    navigator: { clipboard: { readText: () => clipboard.promise } },
    window: { setTimeout(callback) { timers.push(callback); } },
    applyGuideResponse: text => submitted.push({ source: state.pageKey, text }),
    setStatus() {}, t: key => key,
  };
  vm.runInNewContext(between('els.applyResponse.addEventListener("click"', 'els.startGuide.addEventListener("click"'), scope);
  const click = els.applyResponse.handlers.click;
  const readingClipboard = click();
  state.tabId = 2;
  state.pageKey = nextPage;
  els.response.value = "Next article's draft";
  clipboard.resolve("Clipboard response for the first article");
  await readingClipboard;
  assert.deepEqual(submitted, [], "an old clipboard request must not submit to a newly selected article");
  assert.equal(els.response.value, "Next article's draft");

  els.response.handlers.paste();
  state.tabId = 1;
  state.pageKey = firstPage;
  els.response.value = "First article's separate draft";
  timers.shift()();
  assert.deepEqual(submitted, [], "a delayed paste must not submit a draft from another article");
  await click();
  assert.deepEqual(submitted, [{ source: firstPage, text: "First article's separate draft" }]);

  const secondRead = deferred();
  scope.navigator.clipboard.readText = () => secondRead.promise;
  els.response.value = "";
  const whileTyping = click();
  els.response.value = "A newly typed response";
  secondRead.resolve("Older clipboard contents");
  await whileTyping;
  assert.equal(els.response.value, "A newly typed response");
  assert.equal(submitted.length, 1, "an old clipboard read must not submit while the user enters a newer response");
};

const checkTagDraft = async () => {
  const saving = deferred();
  const statuses = [];
  const makeField = () => ({
    value: "", handlers: {},
    addEventListener(type, callback) { this.handlers[type] = callback; },
  });
  const els = { refresh: makeField(), savePageTags: makeField(), pageTags: makeField(), personalNote: {}, response: {}, noPage: {}, aiControls: {} };
  const state = { tabId: 1, pageKey: firstPage, loadedUrl: firstPage, page: { url: firstPage }, loadToken: 0, tagDrafts: new Map() };
  let tab = { id: 1, url: firstPage };
  const scope = {
    state, els,
    chrome: {
      tabs: { query: async () => [tab] },
      storage: { local: { get: async () => ({
        meta: { [firstPage]: { tags: ["stored A"] }, [nextPage]: { tags: ["stored B"] } },
      }) } },
    },
    sendToTab: async (_id, message) => {
      if (message.type === "SET_PAGE_TAGS") return saving.promise;
      if (message.type === "GET_PAGE_HIGHLIGHTS") return { success: true, data: { url: tab.url } };
      return { success: true, pageKey: tab.url };
    },
    flushNote: async () => {}, isAIWebsite: () => false, hasGuide: () => false,
    render() {}, setNoteStatus() {}, setStatus: value => statuses.push(value), t: key => key, console,
    GENERATED_NOTES_KEY: "generated", PERSONAL_NOTES_KEY: "personal", MINDMAP_KEY: "maps", PAGE_META_KEY: "meta",
  };
  const load = vm.runInNewContext(between("const savePageTags =", "const importPageHighlights =") +
    between("const loadActiveTab =", "// 標註變動時只更新清單") +
    between('els.refresh.addEventListener("click"', 'els.importPageFile.addEventListener("change"') + "loadActiveTab", scope);
  await load();
  assert.equal(els.pageTags.value, "stored A");
  els.pageTags.value = "draft for A";
  els.pageTags.handlers.input?.();
  await load();
  assert.equal(els.pageTags.value, "draft for A", "a background refresh must not reset the active tag draft");
  const pendingSave = els.savePageTags.handlers.click();
  els.pageTags.value = "newer draft for A";
  els.pageTags.handlers.input?.();
  tab = { id: 2, url: nextPage };
  await load();
  assert.equal(els.pageTags.value, "stored B");
  statuses.length = 0;
  saving.resolve({ success: true });
  await pendingSave;
  assert.deepEqual(statuses, [], "a late save must not update status in article B");
  tab = { id: 1, url: firstPage };
  await load();
  assert.equal(els.pageTags.value, "newer draft for A", "a previous save must not clear later tag edits from that article");
};

const checkIndependentGuideRequests = async () => {
  const firstReply = deferred(), nextReply = deferred();
  const calls = [];
  const statuses = [];
  const scope = {
    els: { response: { value: "" }, aiControls: {} },
    render() {}, setStatus: value => statuses.push(value), t: key => key,
    sendToTab: (tabId, message) => {
      calls.push({ tabId, type: message.type });
      return tabId === 1 ? firstReply.promise : nextReply.promise;
    },
  };
  const api = vm.runInNewContext(between("const state =", "const isAIWebsite =") +
    between("let highlightsRefreshTimer =", "// 按下當下才重組 Prompt") +
    "({ state, applyGuideResponse, generateGuide })", scope);
  Object.assign(api.state, { tabId: 1, pageKey: firstPage });
  const first = api.applyGuideResponse("First article's reply");
  await api.generateGuide();
  assert.equal(calls.length, 1, "an in-flight guide request still blocks duplicate requests for its own article");

  Object.assign(api.state, { tabId: 2, pageKey: nextPage, loadToken: 1 });
  const next = api.generateGuide();
  assert.deepEqual(calls, [
    { tabId: 1, type: "APPLY_READING_GUIDE_RESPONSE" },
    { tabId: 2, type: "GENERATE_READING_GUIDE" },
  ], "waiting for A's result cannot block B's own guide request");
  firstReply.resolve({ success: true, context: "A's old context" });
  await first;
  assert.equal(api.state.applying, true, "A completing cannot unlock B's in-flight operation");
  assert.notEqual(api.state.context, "A's old context");
  nextReply.resolve({ manual: true, provider: "gemini-web" });
  await next;
  assert.equal(api.state.applying, false);
  assert.equal(api.state.provider, "gemini-web");
  assert.equal(statuses.at(-1), "sidebar.manualPasteHint");
};

(async () => {
  const check = process.argv[2];
  if (!check || check === "note") await checkNoteWrites();
  if (!check || check === "import") await checkImportSource();
  if (!check || check === "navigation") await checkNoteNavigation();
  if (!check || check === "delete") await checkDeletionDuringSave();
  if (!check || check === "export") await checkExportDraft();
  if (!check || check === "clipboard") await checkClipboardReply();
  if (!check || check === "tags") await checkTagDraft();
  if (!check || check === "guide") await checkIndependentGuideRequests();
  console.log("Sidebar asynchronous actions passed");
})().catch(error => { console.error(error); process.exitCode = 1; });
