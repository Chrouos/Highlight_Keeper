const assert = require("node:assert/strict");
const fs = require("node:fs");
const test = require("node:test");
const vm = require("node:vm");
require("../parsers.js");
require("../auto-sync.js");

const source = fs.readFileSync(require.resolve("../manager.js"), "utf8");
const uploadCode = source.slice(source.indexOf("const commitFilesToGithub ="), source.indexOf("// 匯入時把整頁換成備份版本"));
const listCode = source.slice(source.indexOf("const fetchGithubIndex ="), source.indexOf("// 下載並匯入單一分類檔"));
const pages = [{ url: "https://example.com/local", entries: [{ text: "Local" }] }];
const otherPage = { url: "https://example.com/other", entries: [{ text: "Other device" }] };
const makeResponse = (status, { text = "", content, file } = {}) => ({
  status,
  ok: status >= 200 && status < 300,
  text: async () => text,
  json: async () => file || { content: Buffer.from(content).toString("base64") },
});

function makeManager({ backupPath = "backups/full.json", lookup, onConfirm, branchMissing = false, localPages = pages } = {}) {
  let head = "read-commit";
  let confirmationCount = 0;
  const writes = [], errors = [], requests = [];
  const settings = { repo: "me/backup", token: "test", branch: "main", path: backupPath };
  const share = {
    githubApiRequest: async () => {
      if (branchMissing) throw Object.assign(new Error("missing branch"), { status: 404 });
      return { object: { sha: head } };
    },
    commitFilesToGithub: async (_settings, files, _message, options) => {
      const parent = options?.parentSha === undefined ? head : options.parentSha;
      if (parent !== head && !(parent === null && branchMissing)) throw new Error("remote moved");
      writes.push({ files, options });
    },
    isEmptyRepoError: () => false,
  };
  const context = {
    t: (key) => key, describeGithubError: (_status, text) => text,
    window: { HkShareLink: share, HkAutoSync: globalThis.HkAutoSync },
    state: { pages: localPages }, buildFullExportPayload: () => ({ pages: localPages }),
    buildRepoApiBase: () => "https://github.test", buildContentPath: (value) => value,
    githubHeaders: () => ({}), decodeBase64ToText: (text) => Buffer.from(text, "base64").toString(),
    parseGithubBackupPayload: (text) => JSON.parse(text).pages,
    getGithubSettingsSnapshot: () => settings, validateGithubSettings: () => null,
    setGithubActionsDisabled() {}, fetchAllPages: async () => {},
    setGithubStatus: (message, error) => { if (error) errors.push(message); },
    getPageDisplayName: (page) => page.url,
    openConfirmDialog: async () => { confirmationCount++; onConfirm?.(() => { head = "another-device"; }); return "confirm"; },
    fetch: async (url) => { requests.push(url); return lookup(url); },
    githubSettings: {}, persistGithubSettings() {},
  };
  const { upload, list } = vm.runInNewContext(uploadCode + listCode + ";({upload: uploadHighlightsToGithub, list: fetchGithubIndex})", context);
  return { upload, list: () => list(settings), writes, errors, requests, confirmations: () => confirmationCount };
}

test("manual upload aborts after a failed or unreadable remote backup lookup", async () => {
  const failingLookups = [
    [() => { throw new Error("network failed"); }, "network failed"],
    [() => makeResponse(500, { text: "service unavailable" }), "service unavailable"],
    [() => makeResponse(200, { content: "broken JSON" }), "manager.errGithubBackupInvalid"],
    [() => makeResponse(200, { content: JSON.stringify({ pages: [otherPage, { url: "broken" }] }) }), "manager.errGithubBackupInvalid"],
  ];
  for (const [lookup, error] of failingLookups) {
    const manager = makeManager({ lookup });
    await manager.upload();
    assert.deepEqual(manager.errors, [error]);
    assert.equal(manager.writes.length, 0);
  }
});

test("manual upload permits an absent branch, an absent file, or a valid empty file", async () => {
  const missingBranch = makeManager({ branchMissing: true });
  await missingBranch.upload();
  assert.equal(missingBranch.writes[0].options.parentSha, null);
  assert.equal(missingBranch.requests.length, 0);
  const missing = makeManager({ lookup: () => makeResponse(404) });
  await missing.upload();
  assert.equal(missing.writes[0].options.parentSha, "read-commit");
  assert.match(missing.requests[0], /ref=read-commit$/);
  const empty = makeManager({ lookup: () => makeResponse(200, { content: '{"pages":[]}' }) });
  await empty.upload();
  assert.equal(empty.writes.length, 1);
  assert.equal(empty.confirmations(), 0);
});

test("manual merge considers the exact revision that the commit will use as its parent", async () => {
  const lookup = () => makeResponse(200, { content: JSON.stringify({ pages: [otherPage] }) });
  const changing = makeManager({ lookup, onConfirm: (advanceRemote) => advanceRemote() });
  await changing.upload();
  assert.deepEqual(changing.errors, ["remote moved"]);
  assert.equal(changing.writes.length, 0);
  const steady = makeManager({ lookup });
  await steady.upload();
  assert.equal(steady.confirmations(), 1);
  const full = steady.writes[0].files.find((file) => file.path === "backups/full.json");
  assert.deepEqual(JSON.parse(full.content).pages.map((page) => page.url), [...pages, otherPage].map((page) => page.url));
});

test("manual upload leaves out empty pages and can replace a backup that contains one", async () => {
  const blank = { url: "https://example.com/blank", title: "", tags: [], entries: [], note: null, mindmap: null };
  const manager = makeManager({ localPages: [...pages, blank], lookup: () => makeResponse(200, { content: JSON.stringify({ pages: [...pages, blank] }) }) });
  await manager.upload();
  assert.deepEqual(manager.errors, []);
  const full = manager.writes[0].files.find((file) => file.path === "backups/full.json");
  assert.deepEqual(JSON.parse(full.content).pages.map((page) => page.url), [pages[0].url]);
});

test("a large existing backup uses its immutable blob and preserves context cards", async () => {
  const readingDesk = { cards: [{ id: "context", type: "context", collapsed: true, x: 30, y: 50 }] };
  const withContext = { ...otherPage, readingDesk };
  const manager = makeManager({ lookup: (url) => {
    if (url.endsWith("/git/blobs/backup-blob")) return makeResponse(200, { content: JSON.stringify({ pages: [withContext] }) });
    if (url.includes("/contents/")) return makeResponse(200, { file: { sha: "backup-blob", download_url: "https://raw.test/mutable" } });
    throw new Error("Upload must not read a mutable raw URL");
  } });
  await manager.upload();
  assert.deepEqual(manager.errors, []);
  assert.equal(manager.confirmations(), 1);
  const backup = manager.writes[0].files.find((file) => file.path === "backups/full.json");
  assert.deepEqual(JSON.parse(backup.content).pages.find((page) => page.url === otherPage.url).readingDesk, readingDesk);
});

test("category import reads the alternative index if index.json is the backup name", async () => {
  const lookup = (url) => makeResponse(200, { content: url.includes("/category-index.json") ? '{"categories":[{"tag":"AI"}]}' : '{"pages":[]}' });
  const manager = makeManager({ backupPath: "backups/index.json", lookup });
  assert.equal((await manager.list()).categories[0].tag, "AI");
  assert.match(manager.requests[0], /\/backups\/category-index\.json\?/);
});
