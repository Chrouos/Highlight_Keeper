const assert = require("node:assert/strict");
const crypto = require("node:crypto").webcrypto;
const fs = require("node:fs");
const test = require("node:test");
const vm = require("node:vm");
require("../parsers.js");
require("../reading-desk-store.js");

const source = fs.readFileSync(require.resolve("../auto-sync.js"), "utf8");
const first = "https://example.com/a";
const second = "https://example.com/b";
const marks = (text) => [{ id: "one", text }];
const settings = { token: "test", repo: "me/backup", branch: "main", path: "backups/full.json", autoSync: true };

const fakeSync = ({ local, remote }) => {
  let head = "initial";
  let remotePages = remote;
  let refCheck, beforeCommit;
  const data = { hkGithubSyncSettings: settings, [first]: marks(local) };
  const localStorage = {
    get: async (keys) => structuredClone(keys === null ? data : Object.fromEntries([keys].flat().map((key) => [key, data[key]]))),
    set: async (patch) => Object.assign(data, structuredClone(patch)),
    remove: async (keys) => keys.forEach((key) => delete data[key]),
  };
  const missing = () => Object.assign(new Error("not found"), { status: 404 });
  const share = {
    validateGithubSettings: () => null,
    buildRepoApiBase: () => "https://github.test",
    isEmptyRepoError: () => false,
    githubApiRequest: async (_repo, path) => {
      if (path.startsWith("/git/ref/")) {
        await refCheck?.();
        return { object: { sha: head } };
      }
      if (path.startsWith("/contents/")) {
        if (remotePages === null) throw missing();
        return { content: Buffer.from(JSON.stringify({ pages: remotePages })).toString("base64") };
      }
      if (path.startsWith("/git/trees/")) return { tree: [] };
      throw new Error("Unexpected request " + path);
    },
    commitFilesToGithub: async (snapshot, files, _message, options) => {
      await beforeCommit?.();
      await options.beforeUpdateRef?.();
      remotePages = JSON.parse(files.find((file) => file.path === snapshot.path).content).pages;
      head = "after-push";
      return head;
    },
  };
  const context = {
    console, chrome: { storage: { local: localStorage } }, crypto, TextEncoder, TextDecoder, URL, atob,
    HkParsers: globalThis.HkParsers,
    HkShareLink: share,
    HkReadingDeskWriteLock: globalThis.HkReadingDeskStore.createStore(localStorage).exclusive,
  };
  vm.runInNewContext(source, context);
  return {
    data, sync: context.HkAutoSync,
    remote: () => remotePages,
    removeRemote: () => { head = "removed"; remotePages = null; },
    replaceRemote: (pages) => { head = "replaced"; remotePages = pages; },
    checkRefWith: (callback) => { refCheck = callback; },
    prepareCommitWith: (callback) => { beforeCommit = callback; },
  };
};

test("an absent remote backup cannot delete a small library without an explicit resolution", async () => {
  const device = fakeSync({ local: "saved", remote: [{ url: first, entries: marks("saved") }] });
  assert.equal((await device.sync.runCycle()).status, "ok");
  device.removeRemote();
  const missing = await device.sync.runCycle();
  assert.deepEqual(device.data[first], marks("saved"));
  assert.equal(missing.conflicts[0].kind, "remote-deleted");
  assert.equal((await device.sync.resolveConflicts({ [first]: "local" })).status, "ok");
  assert.deepEqual(device.remote()[0].entries, marks("saved"));
});

test("changing destinations mid-fetch cannot import an obsolete backup", async () => {
  const device = fakeSync({ local: "saved", remote: [{ url: second, entries: marks("from the old repo") }] });
  device.checkRefWith(() => {
    device.data.hkGithubSyncSettings = { ...settings, repo: "me/different-backup" };
  });
  const result = await device.sync.runCycle();
  assert.equal(result.status, "settings-changed");
  assert.equal(device.data[second], undefined);
  assert.equal(device.data.hkAutoSyncState, undefined);
});

test("disabling scheduled sync before ref publication cancels both outbound and inbound changes", async () => {
  const device = fakeSync({ local: "saved", remote: [{ url: second, entries: marks("remote") }] });
  device.prepareCommitWith(() => {
    device.data.hkGithubSyncSettings = { ...settings, autoSync: false };
  });
  const result = await device.sync.runCycle();
  assert.equal(result.status, "disabled");
  assert.deepEqual(device.remote(), [{ url: second, entries: marks("remote") }]);
  assert.equal(device.data[second], undefined);
  assert.equal(device.data.hkAutoSyncState, undefined);
});

test("resolving a stale conflict cannot start a cycle against a different backup", async () => {
  const device = fakeSync({ local: "local", remote: [{ url: first, entries: marks("conflicting old backup") }] });
  const old = await device.sync.runCycle();
  assert.equal(old.status, "conflict");
  device.data.hkGithubSyncSettings = { ...settings, path: "other/full.json" };
  device.replaceRemote([{ url: second, entries: marks("unrelated backup") }]);
  assert.equal((await device.sync.readState()).status, undefined);
  assert.equal((await device.sync.resolveConflicts({ [first]: "local" }, old.target)).status, "settings-changed");
  assert.equal(device.data[second], undefined);
  assert.deepEqual(device.remote(), [{ url: second, entries: marks("unrelated backup") }]);
  device.replaceRemote([{ url: first, entries: marks("conflicting new backup") }]);
  assert.equal((await device.sync.runCycle()).status, "conflict");
  assert.equal((await device.sync.resolveConflicts({ [first]: "remote" }, old.target)).status, "settings-changed");
  assert.deepEqual(device.data[first], marks("local"), "a confirmed choice for the old backup cannot apply the new backup's note");
});

test("a rejected outbound commit does not turn an uncommitted inbound copy into a later conflict", async () => {
  const pages = [first, second].map((url) => ({ url, entries: marks("base") }));
  const device = fakeSync({ local: "base", remote: pages });
  await device.sync.runCycle();
  device.data[first] = marks("outbound");
  device.replaceRemote([pages[0], { url: second, entries: marks("remote first update") }]);
  device.prepareCommitWith(() => { throw Object.assign(new Error("remote moved"), { status: 422 }); });
  const failed = await device.sync.runCycle();
  assert.equal(failed.errorCode, "remote-moved");
  assert.deepEqual(device.data[second], marks("base"));
  device.replaceRemote([pages[0], { url: second, entries: marks("remote second update") }]);
  device.prepareCommitWith(undefined);
  const recovered = await device.sync.runCycle();
  assert.equal(recovered.status, "ok");
  assert.deepEqual(device.data[second], marks("remote second update"));
});

test("switching away from and back to a backup path preserves its own three-way baseline", async () => {
  const pages = [{ url: first, entries: marks("saved") }];
  const device = fakeSync({ local: "saved", remote: pages });
  await device.sync.runCycle();
  device.data.hkGithubSyncSettings = { ...settings, path: "other/full.json" };
  device.replaceRemote(pages);
  await device.sync.runCycle();
  device.data.hkGithubSyncSettings = settings;
  device.replaceRemote(pages);
  delete device.data[first];
  const result = await device.sync.runCycle();
  assert.equal(result.deleted, 1);
  assert.equal(device.data[first], undefined);
  assert.deepEqual(device.remote(), []);
});

test("case-only GitHub repository edits retain an existing or legacy sync baseline", async () => {
  for (const legacy of [false, true]) {
    const device = fakeSync({ local: "saved", remote: [{ url: first, entries: marks("saved") }] });
    await device.sync.runCycle();
    if (legacy) device.data.hkAutoSyncState.target = "me/backup|main|backups/full.json";
    device.data.hkGithubSyncSettings = { ...settings, repo: "Me/Backup" };
    delete device.data[first];
    const result = await device.sync.runCycle();
    assert.equal(result.deleted, 1);
    assert.equal(device.data[first], undefined);
    assert.deepEqual(device.remote(), []);
  }
});

test("a partial recovery does not turn the still-missing pages into automatic deletions", async () => {
  const device = fakeSync({
    local: "one",
    remote: [{ url: first, entries: marks("one") }, { url: second, entries: marks("two") }],
  });
  await device.sync.runCycle();
  device.removeRemote();
  assert.equal((await device.sync.runCycle()).conflicts.length, 2);
  const partial = await device.sync.resolveConflicts({ [first]: "local" });
  assert.equal(partial.conflicts.length, 1);
  assert.equal(partial.conflicts[0].url, second);
  device.data[first] = marks("edited after recovery");
  const next = await device.sync.runCycle();
  assert.deepEqual(device.data[second], marks("two"));
  assert.equal(next.conflicts[0].url, second);
  assert.equal((await device.sync.resolveConflicts({ [second]: "remote" })).status, "ok");
  assert.equal(device.data[second], undefined);
});

test("resolving one mass-deletion conflict never silently resolves the rest", async () => {
  const pages = [first, second, "https://example.com/c", "https://example.com/d"]
    .map((url) => ({ url, entries: marks("saved") }));
  const device = fakeSync({ local: "saved", remote: pages });
  await device.sync.runCycle();
  device.replaceRemote([]);
  const wiped = await device.sync.runCycle();
  assert.equal(wiped.conflicts.length, 4);
  assert.ok(wiped.conflicts.every((entry) => entry.kind === "mass-delete"));
  const partial = await device.sync.resolveConflicts({ [first]: "local" });
  assert.equal(partial.conflicts.length, 3);
  assert.equal(partial.deleted, 0);
  assert.ok(pages.every((page) => device.data[page.url]), "every unresolved local page survives");
});

test("a reading desk context card round-trips through autosync", async () => {
  const writer = fakeSync({ local: "saved", remote: [] });
  const readingDesk = {
    version: 1,
    cards: [{ id: "article-context", type: "context", x: 75, y: 30, collapsed: true, text: "" }],
  };
  writer.data.hkReadingDesks = { [first]: readingDesk };
  assert.equal((await writer.sync.runCycle()).status, "ok");
  assert.deepEqual(writer.remote()[0].readingDesk, readingDesk);
  const reader = fakeSync({ local: "saved", remote: writer.remote() });
  delete reader.data[first];
  const pulled = await reader.sync.runCycle();
  assert.equal(pulled.status, "ok");
  assert.equal(pulled.pulled, 1);
  assert.deepEqual(reader.data.hkReadingDesks[first], readingDesk);
});

test("a conflict resolution submitted during the scheduled cycle is durable", async () => {
  const device = fakeSync({ local: "choose local", remote: [{ url: first, entries: marks("remote edit") }] });
  assert.equal((await device.sync.runCycle()).status, "conflict");
  let hitRef, releaseRef;
  const reachedRef = new Promise((resolve) => { hitRef = resolve; });
  const refGate = new Promise((resolve) => { releaseRef = resolve; });
  device.checkRefWith(() => {
    device.checkRefWith(undefined);
    hitRef();
    return refGate;
  });
  const scheduled = device.sync.runCycle();
  await reachedRef;
  const chosen = device.sync.resolveConflicts({ [first]: "local" });
  await new Promise(setImmediate);
  releaseRef();
  await scheduled;
  assert.equal((await chosen).status, "ok");
  assert.deepEqual(device.remote()[0].entries, marks("choose local"));
});

test("a configured index.json still gets the full backup data", () => {
  const { sync } = fakeSync({ local: "saved", remote: [] });
  const path = "backups/index.json";
  const { files } = sync.buildCategorizedFiles({ path }, { pages: [{ url: first, entries: marks("saved") }] });
  const tree = new Map(files.map((file) => [file.path, JSON.parse(file.content)]));
  assert.equal(tree.size, files.length, "the index and data must not target the same path");
  assert.equal(tree.get(path).pages[0].url, first);
  assert.equal(tree.get(sync.categoryIndexPath(path)).fullBackup, "index.json");
});

test("explicit tags that resemble the untagged sentinel remain real categories", () => {
  const { sync } = fakeSync({ local: "saved", remote: [] });
  const tags = ["__hk_untagged__", "_untagged"];
  const { files, index } = sync.buildCategorizedFiles(settings, { pages: [{ url: first, tags }, { url: second }] });
  for (const tag of [...tags, null]) {
    const category = index.categories.find((category) => category.tag === tag);
    assert.ok(category, "each explicit tag and the untagged group is represented");
    const path = "backups/" + category.file;
    const entry = JSON.parse(files.find((file) => file.path === path).content);
    assert.deepEqual(entry.pages.map((page) => page.url), [tag === null ? second : first]);
    if (tag === null) assert.equal(category.file, "categories/_untagged.json");
  }
});

test("duplicate tags on a single legacy page do not duplicate the category page", () => {
  const { sync } = fakeSync({ local: "saved", remote: [] });
  const { files, index } = sync.buildCategorizedFiles(settings, { pages: [{ url: first, tags: ["Topic", " Topic "] }] });
  assert.equal(index.categories[0].pageCount, 1);
  const entry = JSON.parse(files.find((file) => file.path === "backups/categories/Topic.json").content);
  assert.equal(entry.pages.length, 1);
});
