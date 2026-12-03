const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
require("../shared.js");
const source = fs.readFileSync(require.resolve("../contentScript.js"), "utf8");
const resolverStart = source.indexOf("const normalizePageKey =");
const resolverEnd = source.indexOf("let pageKey = resolvePageKey();", resolverStart);
assert.ok(resolverStart >= 0 && resolverEnd > resolverStart);
const resolverContext = {
  window: { HkUrlKey: globalThis.HkUrlKey, location: { href: "https://ai.kitmori.com/zh/article/gemini-4-carbon-is-now-available" } },
  document: { querySelector: () => ({ href: "https://ai.kitmori.com/zh/daily" }) },
};
vm.createContext(resolverContext);
const initialKey = vm.runInContext(source.slice(resolverStart, resolverEnd) + "\nresolvePageKey()", resolverContext);
assert.equal(initialKey, resolverContext.window.location.href, "a stale canonical URL must not override the current article on first injection");
resolverContext.window.location.href = "https://ai.kitmori.com/zh/article/gemini-4-carbon-is-now-available?id=7&utm_source=mail";
assert.equal(vm.runInContext("resolvePageKey()", resolverContext), "https://ai.kitmori.com/zh/article/gemini-4-carbon-is-now-available?id=7", "known content parameters stay while tracking is removed");
const start = source.indexOf('const LOCATION_CHANGE_EVENT = "hk:locationchange"');
const end = source.indexOf("// ── 分享連結收件端", start);
assert.ok(start >= 0 && end > start);
const interval = [];
const stoppedIntervals = [];
const timeouts = [];
const notified = [];
const windowMock = {
  location: { href: "https://ai.kitmori.com/zh/daily" },
  setInterval: (fn) => interval.push(fn),
  setTimeout: (fn) => { timeouts.push(fn); return timeouts.length; },
  clearInterval: (id) => stoppedIntervals.push(id),
  clearTimeout() {}, addEventListener() {}, dispatchEvent() {},
};
const context = {
  chrome: { runtime: { id: "test" } }, window: windowMock, history: { pushState() {}, replaceState() {} }, Event: class {},
  pageKey: "https://ai.kitmori.com/zh/daily", highlightPanelState: {}, orphanHighlightCount: 0, orphanNotified: false,
  previewData: [{ data: { url: "https://ai.kitmori.com/zh/daily" } }], previewUndo: { pageKey: "https://ai.kitmori.com/zh/daily" },
  hidePreviewConfirmBar() {}, showPreviewConfirmBar() {},
  document: { querySelectorAll: () => [] }, HIGHLIGHT_CLASS: "hk-highlight", unwrapHighlightElement() {},
  updateOrphanNotice() {}, attemptRestoreHighlights() {}, refreshHighlightPanelIfVisible() {},
  notifyPageChanged: () => notified.push(context.pageKey), normalizePageKey: globalThis.HkUrlKey.normalizePageKey,
};
vm.createContext(context);
vm.runInContext(source.slice(start, end), context);
assert.ok(interval.length, "detect route changes made in the page's separate JavaScript world");
windowMock.location.href = "https://ai.kitmori.com/zh/article/gemini-4-carbon-is-now-available";
interval[0]();
while (timeouts.length) timeouts.shift()();
assert.equal(context.pageKey, windowMock.location.href, "article and daily list use different keys");
assert.equal(context.previewData.length, 0, "navigation discards invisible pending marks from the previous article");
assert.equal(context.previewUndo, null, "future previews cannot inherit undo history from the previous article");
assert.deepEqual(notified, [windowMock.location.href], "the sidebar is informed of the new page");
windowMock.location.href += "?utm_source=test";
interval[0]();
while (timeouts.length) timeouts.shift()();
assert.equal(notified.length, 1, "tracking parameters do not switch the article");
windowMock.location.href = "https://ai.kitmori.com/zh/daily";
interval[0]();
while (timeouts.length) timeouts.shift()();
assert.equal(context.pageKey, windowMock.location.href, "returning to the list restores its own key");
windowMock.location.href = "https://ai.kitmori.com/zh/article/another";
vm.runInContext("synchronizeCurrentLocation()", context);
assert.equal(context.pageKey, windowMock.location.href, "a request immediately after navigation uses the new page");
windowMock.location.href = "https://ai.kitmori.com/zh/article/after-reload";
interval[0]();
assert.equal(timeouts.length, 1, "route update is queued before reload");
delete context.chrome.runtime.id;
timeouts.shift()();
assert.equal(notified.length, 3, "a queued route update is skipped after extension reload");
interval[0]();
assert.deepEqual(stoppedIntervals, [1], "the stale content script stops polling");

context.chrome.runtime.id = "test";
windowMock.location.href = "https://ai.kitmori.com/zh/article/detached";
interval[0]();
assert.equal(timeouts.length, 1, "a route update is queued while the extension is available");
delete context.chrome;
assert.doesNotThrow(() => vm.runInContext("synchronizeCurrentLocation()", context));
assert.doesNotThrow(() => vm.runInContext("handleLocationChange()", context));
assert.doesNotThrow(() => timeouts.shift()());
assert.doesNotThrow(() => interval[0]());
assert.equal(notified.length, 3, "detached callbacks do not apply a route update");
assert.deepEqual(stoppedIntervals, [1, 1], "polling also stops when the Chrome global disappears");

const notifyStart = source.indexOf("const notifyPageChanged =");
const notifyEnd = source.indexOf("const cancelPreviewHighlights =", notifyStart);
assert.ok(notifyStart >= 0 && notifyEnd > notifyStart);
const staleContext = {
  pageKey: windowMock.location.href,
  chrome: { runtime: { id: "test", sendMessage() { throw Error("Extension context invalidated."); } } },
};
assert.doesNotThrow(() => vm.runInNewContext(
  source.slice(notifyStart, notifyEnd) + "\nnotifyPageChanged()", staleContext
), "a synchronous invalidation error must not escape a best-effort notification");
let invalidCalls = 0;
staleContext.chrome.runtime = {
  sendMessage() { invalidCalls++; throw Error("Extension context invalidated."); },
};
vm.runInNewContext(source.slice(notifyStart, notifyEnd) + "\nnotifyPageChanged()", { ...staleContext });
assert.equal(invalidCalls, 0, "a detached script must not call Chrome messaging");
delete staleContext.chrome;
assert.doesNotThrow(() => vm.runInNewContext(
  source.slice(notifyStart, notifyEnd) + "\nnotifyPageChanged()", { ...staleContext }
), "a late notification safely skips messaging when Chrome is absent");

const quotaStart = source.indexOf("const isQuotaError =");
const quotaEnd = source.indexOf("const setStoredHighlights =", quotaStart);
const quotaCheck = source.slice(quotaStart, quotaEnd) + "\nisQuotaError({})";
assert.equal(vm.runInNewContext(quotaCheck), false, "a storage error without a message remains classifiable after reload");
assert.equal(vm.runInNewContext(quotaCheck, { chrome: { runtime: { lastError: { message: "Quota exceeded" } } } }), true);

const panelClick = source.match(/openGuideBtn\.addEventListener\("click", ([\s\S]*?)\n  \}\);/)?.[1];
assert.ok(panelClick);
const runPanelClick = (context) => vm.runInNewContext(`(${panelClick}\n  })()`, context);
(async () => {
  const feedback = [];
  const context = { t: key => key, setAiPanelStatus: (message, isError) => feedback.push([message, isError]) };
  await runPanelClick(context);
  assert.deepEqual(feedback, [["sidebar.settingsError", true]], "a detached panel reports the failure");
  context.chrome = { runtime: { id: "test", sendMessage: async () => ({ success: false, error: "Panel unavailable" }) } };
  await runPanelClick(context);
  assert.deepEqual(feedback.at(-1), ["Panel unavailable", true], "a failed background response is shown");
  console.log("SPA navigation passed: route changes notify the sidebar and stale callbacks stop after reload.");
})().catch(error => { console.error(error); process.exitCode = 1; });
