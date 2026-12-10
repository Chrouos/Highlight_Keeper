const assert = require("node:assert/strict");
const fs = require("node:fs");
const test = require("node:test");
const vm = require("node:vm");
require("../parsers.js");
require("../auto-sync.js");
require("../reading-desk-model.js");

// 「覆蓋本機版本」要把整頁換成備份內容；之後再匯入同一份備份應判定為相同。
const source = fs.readFileSync(require.resolve("../manager.js"), "utf8");
const code = source.slice(source.indexOf("// 匯入時把整頁換成備份版本"), source.indexOf("const applyGithubBackupPages"));
const url = "https://example.com/a";

function load(initial) {
  const data = structuredClone(initial);
  const pick = (keys) => Object.fromEntries((Array.isArray(keys) ? keys : [keys]).filter((k) => k in data).map((k) => [k, structuredClone(data[k])]));
  const context = {
    PAGE_META_KEY: "__hk_page_meta__", GENERATED_NOTES_KEY: "hkGeneratedNotes", MINDMAP_KEY: "hkMindmaps", PERSONAL_NOTES_KEY: "hkPersonalNotes",
    JSON, Array, Date,
    window: { HkAutoSync: globalThis.HkAutoSync, HkReadingDesk: globalThis.HkReadingDesk },
    chrome: { storage: { local: { get: async (keys) => pick(keys), set: async (values) => Object.assign(data, structuredClone(values)) } } },
    writeDeskBatch: async (ops) => {
      const desks = { ...(data.hkReadingDesks || {}) };
      ops.forEach(({ pageKey, value }) => { if (value === null) delete desks[pageKey]; else desks[pageKey] = globalThis.HkReadingDesk.normalize(value); });
      data.hkReadingDesks = desks;
    },
  };
  vm.runInNewContext(`${code}\nthis.api = { applyImportedPageExtras, isSameAsLocal };`, context);
  return { data, api: context.api };
}

test("overwrite clears local-only fields so the page matches the backup afterwards", async () => {
  const { data, api } = load({
    [url]: [{ id: "h1", text: "old" }],
    __hk_page_meta__: { [url]: { title: "Local", tags: ["x"] } },
    hkGeneratedNotes: { [url]: { context: "local summary", prompt: "full text" } },
    hkMindmaps: { [url]: { outline: "local" } },
    hkPersonalNotes: { [url]: { text: "local note" } },
    hkReadingDesks: { [url]: { cards: [{ id: "n1", type: "note", text: "desk" }] } },
  });
  const page = { url, title: "", tags: [], entries: [{ id: "h1", text: "remote" }], note: null, mindmap: null,
    readingDesk: { version: 1, cards: [{ id: "n2", type: "note", text: "remote" }] } };
  assert.equal(api.isSameAsLocal(data, page), false);
  data[url] = page.entries;
  await api.applyImportedPageExtras([page]);
  assert.equal(data.hkGeneratedNotes[url], undefined);
  assert.equal(data.hkMindmaps[url], undefined);
  assert.equal(data.hkPersonalNotes[url], undefined);
  assert.deepEqual(data.__hk_page_meta__[url].tags, []);
  assert.equal(data.__hk_page_meta__[url].title, "Local");
  assert.equal(api.isSameAsLocal(data, page), true);
});

test("a backup without a desk removes the local desk", async () => {
  const { data, api } = load({ [url]: [], hkReadingDesks: { [url]: { cards: [{ id: "n1", type: "note" }] } } });
  const page = { url, title: "", tags: [], entries: [], note: null, mindmap: null, personalNote: "hi" };
  await api.applyImportedPageExtras([page]);
  assert.equal(data.hkReadingDesks[url], undefined);
  assert.equal(data.hkPersonalNotes[url].text, "hi");
  assert.equal(api.isSameAsLocal(data, page), true);
});
