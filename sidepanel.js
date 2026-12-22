/* 閱讀導覽側欄：文章導讀、筆記檢視與進階設定。 */
const PERSONAL_NOTES_KEY = "hkPersonalNotes";
const GENERATED_NOTES_KEY = "hkGeneratedNotes";
const MINDMAP_KEY = "hkMindmaps";
const PAGE_META_KEY = "__hk_page_meta__";
const GITHUB_SETTINGS_KEY = "hkGithubSyncSettings";
const SYNC_STATE_KEY = "hkAutoSyncState";
const AI_SETTINGS_KEY = "hkAISettings";
const WEB_PROVIDERS = ["chatgpt", "gemini-web"];

const els = {
  title: document.getElementById("pageTitle"),
  url: document.getElementById("pageUrl"),
  status: document.getElementById("status"),
  aiControls: document.getElementById("aiControls"),
  noPage: document.getElementById("noPage"),
  context: document.getElementById("contextText"),
  emptyContext: document.getElementById("emptyContext"),
  mapSection: document.getElementById("mapSection"),
  map: document.getElementById("readingMap"),
  startGuide: document.getElementById("startGuideBtn"),
  terms: document.getElementById("termsList"),
  emptyTerms: document.getElementById("emptyTerms"),
  highlights: document.getElementById("highlightsList"),
  emptyHighlights: document.getElementById("emptyHighlights"),
  termsCount: document.getElementById("termsCount"),
  highlightsCount: document.getElementById("highlightsCount"),
  personalNote: document.getElementById("personalNote"),
  noteStatus: document.getElementById("noteSaveStatus"),
  generate: document.getElementById("generateBtn"),
  copyPrompt: document.getElementById("copyPromptBtn"),
  openWebAI: document.getElementById("openWebAiBtn"),
  response: document.getElementById("aiResponse"),
  applyResponse: document.getElementById("applyResponseBtn"),
  refresh: document.getElementById("refreshBtn"),
  tabs: document.querySelector(".tabs"),
  moreTools: document.getElementById("moreTools"),
  shareLink: document.getElementById("shareLinkBtn"),
  copyNotes: document.getElementById("copyNotesBtn"),
  downloadNotes: document.getElementById("downloadNotesBtn"),
  openManager: document.getElementById("openManagerBtn"),
  langSelect: document.getElementById("langSelect"),
  syncNotice: document.getElementById("syncNotice"),
  deletePageNotes: document.getElementById("deletePageNotesBtn"),
  pageHighlights: document.getElementById("pageHighlights"),
  emptyPageHighlights: document.getElementById("emptyPageHighlights"),
  siteSwitchRow: document.getElementById("siteSwitchRow"),
  siteSwitch: document.getElementById("siteSwitch"),
  siteSwitchLabel: document.getElementById("siteSwitchLabel"),
  siteOff: document.getElementById("siteOff"),
  notePane: document.getElementById("pane-notes"),
  notesOverview: document.getElementById("articleNotesOverview"),
  legacyNotes: document.getElementById("legacyArticleNotes"),
  pageTags: document.getElementById("pageTags"),
  savePageTags: document.getElementById("savePageTags"),
  importPageFile: document.getElementById("importPageFile"),
  clearPageHighlights: document.getElementById("clearPageHighlights"),
  recolor: document.getElementById("sidebarRecolor"),
};

const t = (key, params) => window.HkI18n.t(key, params);
const state = {
  tabId: null,
  pageKey: "",
  page: null,
  loadedUrl: "",
  domainPolicy: {},
  context: "",
  guideTerms: [],
  guideHighlights: [],
  mindmapOutline: "",
  renderedOutline: null,
  provider: "chatgpt",
  configured: false,
  prompt: "",
  noteText: "",
  readingDesk: {cards:[]},
  noteDirty: false,
  noteTimer: 0,
  noteRevision: 0,
  noteWrites: new Map(),
  tagDrafts: new Map(),
  loadToken: 0,
  activeTab: "context",
  mainView: "page",
  preferredView: "page",
  renderedPageHighlights: "",
  guideRequests: new Map(),
  get applying() { return this.guideRequests.has(this.pageKey); },
};

const isAIWebsite = (url) => {
  try { return ["chatgpt.com", "gemini.google.com"].includes(new URL(url).hostname); }
  catch (_error) { return false; }
};

const guideStatus = (result) => {
  const summary = t(result.previewing ? "sidebar.guidePreview" : "sidebar.guideSummary", {
    terms: result.terms?.length || 0,
    highlights: result.highlights?.length || 0,
    count: result.previewing ? (result.previewCount ?? result.appliedCount ?? 0) : (result.appliedCount || 0),
  });
  return summary + (result.unmatchedCount ? t("sidebar.guideUnmatched", { count: result.unmatchedCount }) : "");
};

const setStatus = (message = "", isError = false) => {
  els.status.textContent = message;
  els.status.hidden = !message;
  els.status.classList.toggle("is-error", isError);
};

const setNoteStatus = (key) => {
  els.noteStatus.textContent = t(key);
};

const wait = (ms) => new Promise((resolve) => window.setTimeout(resolve, ms));

const tabConnections = new Map();
const missingTabReceiver = (error) => /receiving end does not exist/i.test(error?.message || "");
const sendToTab = async (tabId, message) => {
  try {
    return await chrome.tabs.sendMessage(tabId, message);
  } catch (firstError) {
    if (!missingTabReceiver(firstError)) throw firstError;
    const tab = await chrome.tabs.get(tabId).catch(() => null);
    if (!tab?.url || !/^https?:/i.test(tab.url)) throw firstError;
    // 等待瀏覽器在 document_idle 自動注入。
    await wait(300);
    const latest = await chrome.tabs.get(tabId).catch(() => null);
    if (latest?.url !== tab.url) throw firstError;
    const retried = await chrome.tabs.sendMessage(tabId, message).then(
      (response) => ({ response }),
      (error) => {
        if (!missingTabReceiver(error)) throw error;
        return null;
      }
    );
    if (retried) return retried.response;
    if (latest?.status !== "complete") throw firstError;
    let connection = tabConnections.get(tabId);
    if (!connection) {
      const { js, css } = chrome.runtime.getManifest().content_scripts[0];
      const target = { tabId };
      connection = (async () => {
        await chrome.scripting.insertCSS({ target, files: css });
        await chrome.scripting.executeScript({ target, files: js });
      })().finally(() => tabConnections.delete(tabId));
      tabConnections.set(tabId, connection);
    }
    await connection;
    return chrome.tabs.sendMessage(tabId, message);
  }
};

const saveNote = async (pageKey, text, title) => {
  if (!pageKey) return;
  const stored = await chrome.storage.local.get([PERSONAL_NOTES_KEY, PAGE_META_KEY]);
  const notes = { ...(stored[PERSONAL_NOTES_KEY] || {}) };
  notes[pageKey] = { text, updatedAt: Date.now() };
  const updates = { [PERSONAL_NOTES_KEY]: notes };
  if (title && !stored[PAGE_META_KEY]?.[pageKey]?.title) {
    updates[PAGE_META_KEY] = {
      ...(stored[PAGE_META_KEY] || {}),
      [pageKey]: { ...stored[PAGE_META_KEY]?.[pageKey], title, updatedAt: Date.now() },
    };
  }
  await chrome.storage.local.set(updates);
};

let noteWriteQueue = Promise.resolve();
const enqueueNoteWrite = (operation) => {
  const write = noteWriteQueue.then(operation);
  noteWriteQueue = write.catch(() => {});
  return write;
};
const flushNote = async () => {
  if (state.noteTimer) window.clearTimeout(state.noteTimer);
  state.noteTimer = 0;
  const pageKey = state.pageKey;
  if (!state.noteDirty || !pageKey) {
    await state.noteWrites.get(pageKey)?.catch(() => {});
    return;
  }
  const text = els.personalNote.value;
  const title = state.page?.title;
  const revision = state.noteRevision;
  state.noteDirty = false;
  setNoteStatus("sidebar.notesSaving");
  const write = enqueueNoteWrite(() => saveNote(pageKey, text, title));
  state.noteWrites.set(pageKey, write);
  const isCurrent = () => state.pageKey === pageKey && state.noteRevision === revision && state.noteWrites.get(pageKey) === write;
  try {
    await write;
    if (isCurrent() && !state.noteDirty) setNoteStatus("sidebar.notesSaved");
  } catch (error) {
    console.debug("儲存個人筆記失敗", error);
    if (isCurrent()) {
      state.noteDirty = true;
      setNoteStatus("sidebar.notesUnsaved");
    }
  } finally {
    if (state.noteWrites.get(pageKey) === write) state.noteWrites.delete(pageKey);
  }
};

const breakLines = (text) => window.HkParsers?.breakNoteLines(text) ?? String(text ?? "");

// 一行一個區塊；「例子：」這類開頭的小標加粗，掃一眼就知道每行在講什麼。
const fillNoteLines = (container, text) => {
  const addLine = (line) => {
    const content = line.trim();
    if (!content) return;
    const row = document.createElement("span");
    row.className = "note-line";
    const labeled = content.match(/^([^：:\s]{1,8}[：:])\s*(.*)$/);
    if (labeled && !/^https?:/i.test(content)) {
      const label = document.createElement("strong");
      label.textContent = labeled[1];
      row.append(label, labeled[2]);
    } else {
      row.textContent = content;
    }
    container.appendChild(row);
  };
  window.HkParsers.splitNoteBlocks(text).forEach((block) => {
    if (block.code) container.appendChild(window.HkParsers.createCodeBlock(block.text));
    else breakLines(block.text).split("\n").forEach(addLine);
  });
};

const makeItemButton = (item, kind) => {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "item-button";
  // 色條對應頁面上的標註顏色，讓清單與原文對得起來。
  if (item.color) button.style?.setProperty("--item-color", item.color);
  if (item.unavailable && !item.covered) {
    button.disabled = true;
    button.classList.add("is-unavailable");
  }
  if ((item.unavailable && !item.covered) || item.notOnPage) {
    const unavailable = document.createElement("span");
    // 名詞本來就可能只是概念，沒有標記仍有解釋，不用警示。
    const termOnly = kind === "term" && item.unavailable && !item.notApplied;
    unavailable.className = termOnly ? "item-kind is-quiet" : "item-kind";
    unavailable.textContent = t(item.notApplied ? "sidebar.notApplied" : termOnly ? "sidebar.termNotInArticle" : "sidebar.unavailable");
    button.appendChild(unavailable);
  }
  button.addEventListener("click", async () => {
    if (!state.tabId) return;
    try {
      const result = await sendToTab(state.tabId, {
        type: "FOCUS_SAVED_HIGHLIGHT",
        id: item.id,
        text: item.text,
        kind,
      });
      if (!result?.success) setStatus(result?.error || t("sidebar.noMatch"), true);
      else setStatus("");
    } catch (_error) {
      setStatus(t("sidebar.noMatch"), true);
    }
  });
  const text = document.createElement("span");
  text.className = "item-text";
  text.textContent = item.label || item.text || "";
  button.appendChild(text);
  const note = item.explanation || item.reason || item.note || "";
  if (note) {
    const description = document.createElement("span");
    description.className = "item-note";
    fillNoteLines(description, note);
    button.appendChild(description);
  }
  return button;
};

const deleteItem = async (item, kind) => {
  try {
    const result = await sendToTab(state.tabId, {
      type: "DELETE_GUIDE_ITEM",
      text: item.text,
      kind,
      pageKey: state.pageKey,
    });
    if (!result?.success) throw new Error(result?.error);
    await loadActiveTab();
  } catch (error) {
    setStatus(error?.message || t("sidebar.deleteError"), true);
  }
};

const makeItemRow = (item, kind) => {
  const row = document.createElement("div");
  row.className = "item-row";
  const remove = document.createElement("button");
  remove.type = "button";
  remove.className = "item-delete";
  remove.textContent = "×";
  remove.title = t("sidebar.deleteItem");
  remove.setAttribute("aria-label", t("sidebar.deleteItem"));
  remove.addEventListener("click", () => deleteItem(item, kind));
  row.append(makeItemButton(item, kind), remove);
  return row;
};

const renderItems = (container, empty, items, kind) => {
  container.replaceChildren();
  items.forEach((item) => container.appendChild(makeItemRow(item, kind)));
  empty.hidden = items.length > 0;
};

const changePageHighlight = async (id, changes) => {
  const pageKey = state.pageKey;
  const result = await sendToTab(state.tabId, { type: "UPDATE_PAGE_HIGHLIGHT", id, pageKey, ...changes });
  if (!result?.success) throw new Error(result?.error || t("sidebar.settingsError"));
  if (state.pageKey === pageKey) await loadActiveTab();
};

const savePageTags = async (tags, { tabId, pageKey } = state) => {
  const result = await sendToTab(tabId, { type: "SET_PAGE_TAGS", pageKey, tags });
  if (!result?.success) throw new Error(result?.error || t("sidebar.settingsError"));
};

const importPageHighlights = async (text, { tabId, pageKey } = state) => {
  const result = await sendToTab(tabId, { type: "IMPORT_PAGE_HIGHLIGHTS", pageKey, text });
  if (!result?.success) throw new Error(result?.error || t("ai.errImportFailed"));
  if (state.tabId === tabId && state.pageKey === pageKey) await loadActiveTab();
  return result;
};

const makePageHighlight = (item) => {
  const card = document.createElement("div");
  card.className = "page-highlight";
  const focus = makeItemButton(item, item.kind || "passage");
  const editor = document.createElement("details");
  const summary = document.createElement("summary");
  summary.textContent = t("sidebar.editHighlight");
  const note = document.createElement("textarea");
  note.value = item.note || "";
  note.rows = 2;
  note.setAttribute("aria-label", t("detail.noteLabel"));
  const color = document.createElement("input");
  color.type = "color";
  const shortColor = /^#([0-9a-f]{3})$/i.exec(item.color || "");
  color.value = /^#[0-9a-f]{6}$/i.test(item.color || "") ? item.color : shortColor ? `#${[...shortColor[1]].map((c) => c + c).join("")}` : "#fff5b8";
  let colorChanged = false;
  color.addEventListener("input", () => { colorChanged = true; });
  color.setAttribute("aria-label", t("sidebar.highlightColor"));
  const save = document.createElement("button");
  save.type = "button";
  save.className = "quiet-button";
  save.textContent = t("sidebar.saveHighlight");
  save.addEventListener("click", async () => {
    try { await changePageHighlight(item.id, { note: note.value, ...(colorChanged ? { color: color.value } : {}) }); }
    catch (error) { setStatus(error.message, true); }
  });
  const remove = document.createElement("button");
  remove.type = "button";
  remove.className = "text-button is-danger";
  remove.textContent = t("sidebar.deleteItem");
  remove.addEventListener("click", async () => {
    if (!window.confirm(t("sidebar.confirmDeleteHighlight"))) return;
    try {
      const result = await sendToTab(state.tabId, { type: "DELETE_PAGE_HIGHLIGHT", id: item.id, pageKey: state.pageKey });
      if (!result?.success) throw new Error(result?.error || t("sidebar.deleteError"));
      await loadActiveTab();
    } catch (error) { setStatus(error.message, true); }
  });
  const actions = document.createElement("div");
  actions.className = "action-row";
  actions.append(color, save, remove);
  editor.append(summary, note, actions);
  card.append(focus, editor);
  return card;
};

const buildMapList = (nodes, depth) => {
  const list = document.createElement("ul");
  list.className = "map-list";
  nodes.forEach((node) => {
    const item = document.createElement("li");
    item.className = "map-node";
    if (node.children.length) {
      const details = document.createElement("details");
      details.open = depth < 2;
      const summary = document.createElement("summary");
      summary.textContent = node.label;
      details.append(summary, buildMapList(node.children, depth + 1));
      item.appendChild(details);
    } else {
      item.textContent = node.label;
    }
    list.appendChild(item);
  });
  return list;
};

// 只有大綱變動才重建，重繪時不會把使用者收合的節點又展開。
const renderReadingMap = () => {
  if (state.renderedOutline === state.mindmapOutline) return;
  state.renderedOutline = state.mindmapOutline;
  els.map.replaceChildren();
  const tree = state.mindmapOutline
    ? window.HkParsers?.parseMindmapOutline(state.mindmapOutline, state.page?.title || "")
    : null;
  if (!tree) return;
  const rootTitle = document.createElement("p");
  rootTitle.className = "map-root";
  rootTitle.textContent = tree.title;
  els.map.append(rootTitle, buildMapList(tree.children, 0));
};

// 與內容腳本相同的寬鬆比對：AI 引用和實際標到的文字可能差在空白與標點。
const itemKey = (text) => window.HkParsers?.looseKey(text || "") ?? (text || "").trim().toLowerCase();

const mergeItems = (stored, extra) => {
  const items = stored.map((item) => ({ ...item, reason: item.note }));
  const indexes = new Map(items.map((item, index) => [itemKey(item.text), index]));
  extra.forEach((item) => {
    const key = itemKey(item.text);
    if (key && indexes.has(key)) {
      const index = indexes.get(key);
      items[index] = { ...items[index], ...item, unavailable: false };
    } else if (key) {
      indexes.set(key, items.length);
      // 當初有對到原文、現在卻沒標記：是預覽沒確認就離開，不是原文不存在。
      items.push({ ...item, notApplied: !item.unavailable && !item.covered, unavailable: true });
    }
  });
  // AI 依文章順序列出項目，照這個順序才能帶著讀；手動標註排在後面。
  const guideOrder = new Map(extra.map((item, index) => [itemKey(item.text), index]));
  const rank = (item) => guideOrder.get(itemKey(item.text)) ?? extra.length;
  return items.sort((a, b) => rank(a) - rank(b));
};

const renderNotesOverview = () => {
  els.notesOverview.replaceChildren();
  const items = window.HkSidebarLibrary?.articleNotes(state.page?.highlights, state.readingDesk) || [];
  els.legacyNotes.hidden = !state.noteText.trim() && !state.noteDirty;
  if (!items.length && els.legacyNotes.hidden) {
    const empty=document.createElement("p");empty.className="empty";empty.textContent=t("sidebar.notesEmpty");els.notesOverview.appendChild(empty);
  }
  for (const type of ["note","quote"]) {
    const group=items.filter(item=>item.type===type);
    if(!group.length)continue;
    const heading=document.createElement("h3");heading.textContent=t(type==="note"?"desk.freeNote":"sidebar.thoughtsHeading");els.notesOverview.appendChild(heading);
    group.forEach(item=>{
      const card=document.createElement("section");card.className="article-note";
      if(item.quote){const quote=document.createElement("blockquote");quote.textContent=item.quote;card.appendChild(quote);}
      const text=document.createElement("p");window.HkParsers.renderNote(text,item.text);card.appendChild(text);
      const edit=document.createElement("button");edit.type="button";edit.className="text-button";edit.textContent=t("sidebar.openNote");
      const source=state.pageKey, tabId=state.tabId;
      edit.addEventListener("click",async()=>{
        try {
          const result=await sendToTab(tabId,{type:"SHOW_DESK_CARD",pageKey:source,cardId:item.id,...(item.highlightId?{highlightId:item.highlightId}:{})});
          if(!result?.success)throw new Error(result?.error || t("sidebar.noMatch"));
        } catch(error){setStatus(error.message,true);}
      });
      card.appendChild(edit);els.notesOverview.appendChild(card);
    });
  }
};

const render = () => {
  const page = state.page;
  els.title.textContent = page?.title || t("sidebar.library");
  els.url.textContent = page?.url || "";
  window.HkParsers.renderNote(els.context, state.context || "", breakLines, { headings: true });
  els.emptyContext.hidden = Boolean(state.context);

  const storedHighlights = Array.isArray(page?.highlights) ? page.highlights : [];
  const highlightsSignature = JSON.stringify([state.pageKey, storedHighlights]);
  if (state.renderedPageHighlights !== highlightsSignature) {
    state.renderedPageHighlights = highlightsSignature;
    els.pageHighlights.replaceChildren();
    storedHighlights.forEach((item) => els.pageHighlights.appendChild(makePageHighlight(item)));
  }
  els.emptyPageHighlights.hidden = storedHighlights.length > 0;
  els.notePane.hidden = !page;
  els.pageTags.disabled = !page;
  els.savePageTags.disabled = !page;
  els.importPageFile.disabled = !page;
  els.clearPageHighlights.disabled = !page;
  els.recolor.disabled = !page;
  const visibleHighlights = [...storedHighlights, ...(page?.previewHighlights || [])];
  const terms = mergeItems(visibleHighlights.filter((item) => item.kind === "term"), state.guideTerms);
  const highlights = mergeItems(visibleHighlights.filter((item) => item.kind !== "term"), state.guideHighlights);
  renderItems(els.terms, els.emptyTerms, terms, "term");
  renderItems(els.highlights, els.emptyHighlights, highlights, "passage");
  els.termsCount.textContent = String(terms.length);
  els.termsCount.hidden = terms.length === 0;
  els.highlightsCount.textContent = String(highlights.length);
  els.highlightsCount.hidden = highlights.length === 0;

  renderReadingMap();
  els.mapSection.hidden = !state.mindmapOutline && visibleHighlights.length === 0;
  els.startGuide.disabled = visibleHighlights.length === 0;

  const isWebProvider = WEB_PROVIDERS.includes(state.provider);
  els.generate.hidden = isWebProvider;
  els.openWebAI.hidden = !isWebProvider;
  els.openWebAI.textContent = t(state.provider === "gemini-web" ? "sidebar.openGemini" : "sidebar.openChatgpt");
  els.applyResponse.disabled = state.applying;
  els.generate.disabled = state.applying;
  els.noPage.hidden = true;
  els.aiControls.hidden = !page;
  els.moreTools.hidden = false;
  els.shareLink.disabled = !page;
  els.copyNotes.disabled = !page;
  els.downloadNotes.disabled = !page;
  els.deletePageNotes.hidden = !page;
  els.tabs.hidden = !page;
  els.personalNote.disabled = !page;
  renderNotesOverview();
  renderSiteSwitch();
  activateTab(state.activeTab);
  activateMainView(state.preferredView, false);
};

// 以分頁實際網址判斷，與內容腳本一致；文章識別碼可能來自另一個網域的 canonical。
const loadedHostname = () => {
  try { return new URL(state.loadedUrl).hostname; } catch (_error) { return ""; }
};
const renderSiteSwitch = () => {
  const hostname = loadedHostname();
  const domain = window.HkDomainPolicy?.siteDomain(hostname);
  els.siteSwitchRow.hidden = !state.page || !domain;
  const enabled = !domain || window.HkDomainPolicy.domainAllowed(hostname, state.domainPolicy);
  els.siteSwitch.checked = enabled;
  els.siteSwitchLabel.textContent = domain ? t("sidebar.siteSwitch", { domain }) : "";
  els.siteOff.hidden = enabled;
  if (!enabled) els.emptyPageHighlights.hidden = true;
};
const setDomainPolicy = (policy) => {
  state.domainPolicy = policy || {};
  render();
};

const activateMainView = (name, remember = true) => {
  if (remember) state.preferredView = name;
  if (!state.page && ["page", "reading", "notes"].includes(name)) name = "library";
  state.mainView = name;
  for (const view of ["page", "reading", "notes", "library", "settings"]) {
    document.getElementById(`view-${view}`).hidden = view !== name;
  }
  document.querySelectorAll("[data-main-view]").forEach((button) => {
    button.setAttribute("aria-current", button.dataset.mainView === name ? "page" : "false");
  });
};

const activateTab = (name) => {
  state.activeTab = name;
  document.querySelectorAll("[role=tab]").forEach((tab) => {
    const selected = tab.dataset.tab === name;
    tab.setAttribute("aria-selected", String(selected));
    tab.tabIndex = selected ? 0 : -1;
  });
  document.querySelectorAll("[role=tabpanel]").forEach((pane) => {
    pane.hidden = !state.page || pane.id !== `pane-${name === "personal-notes" ? "notes" : name}`;
  });
};

// 背景同步有衝突或失敗時才出現；平常不佔位子。
const renderSyncNotice = (syncState) => {
  const conflicts = syncState?.conflicts?.length || 0;
  const failed = syncState?.status === "error" && syncState.errorCode !== "remote-moved";
  els.syncNotice.hidden = !conflicts && !failed;
  if (conflicts || !failed) {
    els.syncNotice.textContent = conflicts ? t("sidebar.syncConflicts", { count: conflicts }) : "";
    els.syncNotice.title = "";
    return;
  }
  // 失敗時一併說明原因，不必先打開設定才知道發生什麼事。
  const code = syncState.errorCode;
  const reason = ["network-error", "network-timeout"].includes(code) ? t("manager.syncNetworkError")
    : code === "remote-invalid" ? t("manager.syncRemoteInvalid")
    : code === "repo-empty" ? t("manager.syncRepoEmpty")
    : !syncState.errorMessage ? t("manager.syncNeedSettings")
    : syncState.errorMessage;
  const detail = document.createElement("span");
  detail.className = "sync-notice-detail";
  detail.textContent = reason.length > 120 ? `${reason.slice(0, 120)}…` : reason;
  els.syncNotice.replaceChildren(t("sidebar.syncError"), detail);
  els.syncNotice.title = reason;
};

const hasGuide = () => Boolean(state.context || state.guideTerms.length || state.guideHighlights.length);

const loadActiveTab = async () => {
  const token = ++state.loadToken;
  const previousPageKey = state.pageKey;
  let [tab] = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
  if(token!==state.loadToken)return;
  if (isAIWebsite(tab?.url)) {
    // Keep the source article while the user chats with an AI in another tab.
    if (state.page) return;
    const saved = await chrome.storage.session.get("hkReadingGuideSourceTabId");
    if(token!==state.loadToken)return;
    tab = Number.isInteger(saved.hkReadingGuideSourceTabId)
      ? await chrome.tabs.get(saved.hkReadingGuideSourceTabId).catch(() => null) : null;
  }
  if(token!==state.loadToken)return;
  let flushedRevision;
  do {
    flushedRevision = state.noteRevision;
    await flushNote();
    if (token !== state.loadToken) return;
  } while (state.noteDirty && flushedRevision !== state.noteRevision);
  if (state.tabId !== tab?.id) els.response.value = "";
  // 切回同一頁或重新整理：先留著畫面，資料回來再更新，不閃白也不擋按鈕。
  const samePage = Boolean(state.page) && state.tabId === tab?.id && state.loadedUrl === tab?.url;
  state.tabId = tab?.id ?? null;
  state.loadedUrl = tab?.url || "";
  if (!samePage) {
    state.pageKey = "";
    state.page = null;
    state.context = "";
    state.guideTerms = [];
    state.guideHighlights = [];
    state.mindmapOutline = "";
    state.prompt = "";
    state.noteText = "";
    state.readingDesk = {cards:[]};
    state.noteDirty = false;
    els.personalNote.value = "";
    setNoteStatus("sidebar.notesSaved");
    setStatus("");
    render();
  }
  if (!tab?.id || !/^https?:/i.test(tab.url || "")) {
    setStatus(t("sidebar.libraryFallback"));
    return;
  }

  setStatus(t("sidebar.loading"));
  if (!samePage) els.noPage.hidden = true;
  if (tab.status === "loading") return;
  try {
    const response = await sendToTab(tab.id, { type: "GET_PAGE_HIGHLIGHTS", checkText: true });
    if (token !== state.loadToken) return;
    if (!response?.success || !response.data?.url) throw new Error(response?.error || t("sidebar.extractError"));
    if (previousPageKey && previousPageKey !== response.data.url) els.response.value = "";
    state.page = response.data;
    state.pageKey = response.data.url;
    const noteRevision = state.noteRevision;
    const [stored, promptInfo] = await Promise.all([
      chrome.storage.local.get([GENERATED_NOTES_KEY, PERSONAL_NOTES_KEY, MINDMAP_KEY, PAGE_META_KEY, "hkReadingDesks"]),
      sendToTab(tab.id, { type: "BUILD_READING_GUIDE_PROMPT" }).catch(() => null),
    ]);
    if (token !== state.loadToken) return;
    const promptIsCurrent = promptInfo?.success && promptInfo.pageKey === state.pageKey;
    state.readingDesk = stored.hkReadingDesks?.[state.pageKey] || {cards:[]};
    const generated = stored[GENERATED_NOTES_KEY]?.[state.pageKey] || {};
    const personal = stored[PERSONAL_NOTES_KEY]?.[state.pageKey] || {};
    state.context = generated.context || generated.note || "";
    const savedTags = stored[PAGE_META_KEY]?.[state.pageKey]?.tags;
    els.pageTags.value = state.tagDrafts?.get(state.pageKey) ?? (Array.isArray(savedTags) ? savedTags.join(", ") : "");
    state.guideTerms = generated.guideTerms || generated.unlocatedTerms || [];
    state.guideHighlights = generated.guideHighlights || generated.unlocatedHighlights || [];
    state.mindmapOutline = stored[MINDMAP_KEY]?.[state.pageKey]?.outline || "";
    // 載入途中又打了字就不覆蓋，等下一次自動儲存。
    if (!state.noteDirty && !state.noteWrites?.has(state.pageKey) && noteRevision === state.noteRevision) {
      state.noteText = personal.text || "";
      els.personalNote.value = state.noteText;
    }
    state.provider = (promptIsCurrent && promptInfo.provider) || "chatgpt";
    state.configured = Boolean(promptIsCurrent && promptInfo.configured);
    state.prompt = (promptIsCurrent && promptInfo.prompt) || "";
    setStatus(promptIsCurrent ? "" : t("sidebar.extractError"), !promptIsCurrent);
    // 換文章時才決定收合：已整理過的把位子留給閱讀，沒整理過就直接看到 AI 步驟。
    // 同一篇文章因標註變動重新載入時，不動使用者正在操作的區塊。
    if (previousPageKey !== state.pageKey) els.aiControls.open = !hasGuide();
    render();
    if (response.data.hasText === false) setStatus(t("sidebar.extractError"), true);
  } catch (error) {
    if (token !== state.loadToken) return;
    console.debug("讀取側欄文章資料失敗", error);
    state.page = null;
    render();
    setStatus(t("sidebar.libraryFallback"));
  }
};

// 標註變動時只更新清單：不清空畫面，也不動使用者正在打的筆記、游標與狀態訊息。
let highlightsRefreshTimer = 0;
let highlightsRefreshSeq = 0;
const refreshHighlights = async () => {
  const { tabId, pageKey, loadToken } = state;
  const seq = ++highlightsRefreshSeq;
  const response = await sendToTab(tabId, { type: "GET_PAGE_HIGHLIGHTS" }).catch(() => null);
  if (seq !== highlightsRefreshSeq || loadToken !== state.loadToken || pageKey !== state.pageKey) return;
  if (response?.data?.url && response.data.url !== pageKey) {
    loadActiveTab();
    return;
  }
  if (!response?.success) return;
  state.page = response.data;
  render();
};
const scheduleHighlightsRefresh = () => {
  window.clearTimeout(highlightsRefreshTimer);
  highlightsRefreshTimer = window.setTimeout(refreshHighlights, 100);
};

const beginGuideRequest = () => {
  const { tabId, pageKey, provider } = state;
  if (tabId == null || !pageKey || state.applying) return null;
  const request = { tabId, pageKey, provider };
  state.guideRequests.set(pageKey, request);
  render();
  setStatus(t("sidebar.generating"));
  return request;
};
const isGuideSource = request => request.tabId === state.tabId && request.pageKey === state.pageKey;
const finishGuideRequest = (request) => {
  if (state.guideRequests.get(request.pageKey) !== request) return;
  state.guideRequests.delete(request.pageKey);
  if (state.pageKey === request.pageKey) render();
};

const applyGuideResponse = async (text) => {
  if (!text) return;
  const request = beginGuideRequest();
  if (!request) return;
  try {
    const result = await sendToTab(request.tabId, {
      type: "APPLY_READING_GUIDE_RESPONSE",
      text,
      provider: request.provider,
      pageKey: request.pageKey,
    });
    if (!isGuideSource(request)) return;
    if (!result?.success) throw new Error(result?.error || t("sidebar.parseError"));
    if (els.response.value.trim() === text.trim()) els.response.value = "";
    if (result.shared) {
      // 別人分享的筆記 Markdown：內容已寫入 storage，整頁重讀最單純。
      finishGuideRequest(request);
      await loadActiveTab();
      if (isGuideSource(request) && !state.applying) setStatus(result.summary);
      return;
    }
    const refreshed = await sendToTab(request.tabId, { type: "GET_PAGE_HIGHLIGHTS" }).catch(() => null);
    if (!isGuideSource(request)) return;
    if (refreshed?.success && refreshed.data?.url === request.pageKey) state.page = refreshed.data;
    state.context = result.context || state.context;
    state.guideTerms = result.terms || [];
    state.guideHighlights = result.highlights || [];
    els.aiControls.open = false;
    render();
    setStatus(guideStatus(result));
  } catch (error) {
    if (!isGuideSource(request)) return;
    setStatus(error?.message || t("sidebar.parseError"), true);
  } finally {
    finishGuideRequest(request);
  }
};

const generateGuide = async () => {
  const request = beginGuideRequest();
  if (!request) return;
  try {
    const result = await sendToTab(request.tabId, { type: "GENERATE_READING_GUIDE", pageKey: request.pageKey });
    if (!isGuideSource(request)) return;
    if (result?.manual) {
      state.provider = result.provider || "chatgpt";
      render();
      setStatus(t("sidebar.manualPasteHint"));
      return;
    }
    if (!result?.success) throw new Error(result?.error || t("sidebar.generateError"));
    const refreshed = await sendToTab(request.tabId, { type: "GET_PAGE_HIGHLIGHTS" }).catch(() => null);
    if (!isGuideSource(request)) return;
    if (refreshed?.success && refreshed.data?.url === request.pageKey) state.page = refreshed.data;
    state.context = result.context || state.context;
    state.guideTerms = result.terms || [];
    state.guideHighlights = result.highlights || [];
    els.aiControls.open = false;
    render();
    setStatus(guideStatus(result));
  } catch (error) {
    if (!isGuideSource(request)) return;
    setStatus(error?.message || t("sidebar.generateError"), true);
  } finally {
    finishGuideRequest(request);
  }
};

// 按下當下才重組 Prompt，新加的標註與目前選取的文字才會算進去。
const copyPromptToClipboard = async () => {
  const { tabId, pageKey } = state;
  const isCurrent = () => state.tabId === tabId && state.pageKey === pageKey;
  if (!pageKey) throw new Error(t("sidebar.promptCopyError"));
  const info = await sendToTab(tabId, { type: "BUILD_READING_GUIDE_PROMPT" }).catch(() => null);
  if (!isCurrent() || (info?.success && info.pageKey !== pageKey)) throw new Error(t("desk.wrongPage"));
  if (info?.success && info.prompt) state.prompt = info.prompt;
  if (!state.prompt) throw new Error(t("sidebar.promptCopyError"));
  await navigator.clipboard.writeText(state.prompt);
  if (!isCurrent()) throw new Error(t("desk.wrongPage"));
  await chrome.storage.session.set({ hkReadingGuideSourceTabId: tabId });
};

/* ── 刪除這篇文章的筆記 ─────────────────────────────── */
// 不可復原，所以要按第二次才執行；不用 confirm()，對話框會蓋住正在讀的文章。
let deleteArmTimer = 0;
let deleteArmPageKey = "";
const disarmDelete = () => {
  window.clearTimeout(deleteArmTimer);
  deleteArmTimer = 0;
  deleteArmPageKey = "";
  els.deletePageNotes.classList.remove("is-armed");
  els.deletePageNotes.textContent = t("sidebar.deletePageNotes");
};
const deletePageNotes = async () => {
  if (!deleteArmTimer || deleteArmPageKey!==state.pageKey) {
    window.clearTimeout(deleteArmTimer);
    deleteArmPageKey=state.pageKey;
    els.deletePageNotes.classList.add("is-armed");
    els.deletePageNotes.textContent = t("sidebar.deletePageNotesConfirm");
    deleteArmTimer = window.setTimeout(disarmDelete, 5000);
    return;
  }
  disarmDelete();
  const { tabId, pageKey } = state;
  const isCurrent = () => state.tabId === tabId && state.pageKey === pageKey;
  // 待存的個人筆記要先取消，否則刪完又被自動儲存寫回來。
  window.clearTimeout(state.noteTimer);
  state.noteTimer = 0;
  const hadDraft = state.noteDirty || state.noteWrites.has(pageKey);
  state.noteDirty = false;
  const revision = ++state.noteRevision;
  try {
    const result = await enqueueNoteWrite(() => sendToTab(tabId, { type: "DELETE_PAGE_NOTES", pageKey }));
    if (!result?.success) throw new Error(result?.error);
    if (!isCurrent()) return;
    els.response.value = "";
    await loadActiveTab();
    if (!isCurrent()) return;
    els.aiControls.open = true;
    els.moreTools.open = false;
    setStatus(t("sidebar.pageNotesDeleted"));
  } catch (error) {
    if (!isCurrent()) return;
    if (hadDraft && state.noteRevision === revision) {
      state.noteDirty = true;
      setNoteStatus("sidebar.notesUnsaved");
      state.noteTimer = window.setTimeout(flushNote, 450);
    }
    setStatus(error?.message || t("sidebar.deleteError"), true);
  }
};

/* ── 分享與匯出 ─────────────────────────────────────── */
// 讀出本頁的匯出格式資料 {url,title,tags,entries,note,mindmap}。
const collectPageEntry = async () => {
  const key = state.pageKey;
  if (!key) throw new Error(t("popup.errNoTabSimple"));
  const title = state.page?.title || "";
  const draft = state.noteDirty || state.noteWrites.has(key) ? els.personalNote.value : undefined;
  const stored = await chrome.storage.local.get([
    key, PAGE_META_KEY, GENERATED_NOTES_KEY, MINDMAP_KEY, PERSONAL_NOTES_KEY, "hkReadingDesks",
  ]);
  const entries = Array.isArray(stored[key]) ? stored[key] : [];
  const meta = stored[PAGE_META_KEY]?.[key] || {};
  const note = stored[GENERATED_NOTES_KEY]?.[key] || null;
  const mindmap = stored[MINDMAP_KEY]?.[key] || null;
  const personal = draft ?? stored[PERSONAL_NOTES_KEY]?.[key]?.text;
  if (!entries.length && !note && !mindmap && !personal && !stored.hkReadingDesks?.[key]) throw new Error(t("popup.errNoNotes"));
  return {
    url: key,
    title: meta.title || title,
    tags: Array.isArray(meta.tags) ? meta.tags : [],
    entries,
    note,
    mindmap,
    ...(typeof personal === "string" ? { personalNote: personal } : {}),
    ...(stored.hkReadingDesks?.[key] ? {readingDesk:stored.hkReadingDesks[key]} : {}),
  };
};

// 預設把筆記壓進「原文網址#hk=…」；放不下時改 commit 到 GitHub 備份 repo 分享 raw 連結。
const shareLink = async () => {
  els.shareLink.disabled = true;
  try {
    const pageEntry = await collectPageEntry();
    const fragmentLink = await window.HkShareLink.buildFragmentShareUrl(pageEntry);
    if (fragmentLink) {
      await navigator.clipboard.writeText(fragmentLink);
      setStatus(t("popup.statusLinkCopied"));
      return;
    }
    const stored = await chrome.storage.local.get(GITHUB_SETTINGS_KEY);
    const settings = stored[GITHUB_SETTINGS_KEY] || {};
    if (window.HkShareLink.validateGithubSettings(settings)) throw new Error(t("popup.errLinkTooLong"));
    setStatus(t("popup.statusLinkUploading"));
    const rawLink = await window.HkShareLink.commitPageToGithub(settings, pageEntry);
    await navigator.clipboard.writeText(rawLink);
    setStatus(t("popup.statusLinkCopiedGithub"));
  } catch (error) {
    setStatus(error?.message || t("popup.errLinkShare"), true);
  } finally {
    els.shareLink.disabled = false;
  }
};

const copyNotesMarkdown = async () => {
  try {
    const markdown = window.HkParsers.pageToMarkdown(await collectPageEntry(), {
      tags: t("notesMd.tags"),
      highlights: t("notesMd.highlights"),
      summary: t("notesMd.summary"),
      context: t("notesMd.context"),
      personalNote: t("notesMd.personalNote"),
      mindmap: t("notesMd.mindmap"),
    });
    await navigator.clipboard.writeText(markdown);
    setStatus(t("popup.statusNotesCopied"));
  } catch (error) {
    setStatus(error?.message || t("popup.errNotesCopy"), true);
  }
};

const downloadNotesJson = async () => {
  try {
    const pageEntry = await collectPageEntry();
    const payload = { type: "highlight-keeper-bulk", version: 2, exportedAt: Date.now(), pages: [pageEntry] };
    const name = (pageEntry.title || pageEntry.url)
      .replace(/[\/\\:*?"<>|]+/g, "-")
      .replace(/\s+/g, "-")
      .replace(/^-+|-+$/g, "")
      .slice(0, 60) || "notes";
    const href = URL.createObjectURL(new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" }));
    const link = document.createElement("a");
    link.href = href;
    link.download = `${name}.json`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(href);
    setStatus(t("popup.statusNotesDownloaded"));
  } catch (error) {
    setStatus(error?.message || t("popup.errNotesDownload"), true);
  }
};

document.querySelectorAll("[data-main-view]").forEach((button) => {
  button.addEventListener("click", () => activateMainView(button.dataset.mainView));
});
activateMainView("page");

document.querySelectorAll("[role=tab]").forEach((tab) => {
  tab.addEventListener("click", () => activateTab(tab.dataset.tab));
  tab.addEventListener("keydown", (event) => {
    if (!["ArrowLeft", "ArrowRight"].includes(event.key)) return;
    event.preventDefault();
    const tabs = [...document.querySelectorAll("[role=tab]")];
    const index = tabs.indexOf(tab);
    const next = tabs[(index + (event.key === "ArrowRight" ? 1 : tabs.length - 1)) % tabs.length];
    next.focus();
    activateTab(next.dataset.tab);
  });
});

els.refresh.addEventListener("click", loadActiveTab);
els.pageTags.addEventListener("input", () => {
  if (state.pageKey) state.tagDrafts.set(state.pageKey, els.pageTags.value);
});
els.savePageTags.addEventListener("click", async () => {
  const { tabId, pageKey } = state;
  if (!pageKey) return;
  const value = els.pageTags.value;
  const tags = value.split(/[,，、\n]+/).map((tag) => tag.trim()).filter(Boolean);
  const isCurrent = () => state.tabId === tabId && state.pageKey === pageKey;
  try {
    await savePageTags(tags, { tabId, pageKey });
    if (state.tagDrafts.get(pageKey) === value) state.tagDrafts.delete(pageKey);
    if (isCurrent()) setStatus(t("sidebar.tagsSaved"));
  } catch (error) {
    if (isCurrent()) setStatus(error.message, true);
  }
});
els.importPageFile.addEventListener("change", async (event) => {
  const file = event.target.files?.[0];
  if (!file) return;
  event.target.value = "";
  const { tabId, pageKey } = state;
  if (tabId == null || !pageKey) return;
  const isCurrent = () => state.tabId === tabId && state.pageKey === pageKey;
  try {
    const text = await file.text();
    if (!isCurrent()) return;
    const result = await importPageHighlights(text, { tabId, pageKey });
    if (!isCurrent()) return;
    setStatus(result.kind === "page" ? t("ai.bulkImported", { imported: result.count, skipped: result.skipped || 0 }) : t("ai.importedCount", { count: result.count }));
  } catch (error) {
    if (isCurrent()) setStatus(error.message, true);
  }
});
els.clearPageHighlights.addEventListener("click", async () => {
  if (!window.confirm(t("panel.clearConfirm"))) return;
  try {
    const result = await sendToTab(state.tabId, { type: "CLEAR_PAGE_HIGHLIGHTS", pageKey: state.pageKey });
    if (!result?.success) throw new Error(result?.error || t("sidebar.settingsError"));
    await loadActiveTab();
  } catch (error) { setStatus(error.message, true); }
});
els.recolor.addEventListener("click", async () => {
  if (!window.confirm(t("panel.recolorConfirm"))) return;
  try {
    const result = await sendToTab(state.tabId, { type: "RECOLOR_LEGACY_HIGHLIGHTS", pageKey: state.pageKey });
    if (!result?.success) throw new Error(result?.error || t("sidebar.settingsError"));
    setStatus(result.count ? t("panel.recolorDone", { count: result.count }) : t("panel.recolorNone"));
  } catch (error) { setStatus(error.message, true); }
});
els.generate.addEventListener("click", generateGuide);
els.copyPrompt.addEventListener("click", async () => {
  try {
    await copyPromptToClipboard();
    setStatus(t("sidebar.promptCopied"));
  } catch (_error) {
    setStatus(t("sidebar.promptCopyError"), true);
  }
});
// 開啟網站；與工作桌共用相同的文章 Prompt 流程。
els.openWebAI.addEventListener("click", () => {
  const url = state.provider === "gemini-web" ? "https://gemini.google.com/app" : "https://chatgpt.com/";
  chrome.tabs.create({ url }).catch(() => setStatus(t("sidebar.noMatch"), true));
});
els.applyResponse.addEventListener("click", async () => {
  const { tabId, pageKey } = state;
  if (!pageKey) return;
  const initialValue = els.response.value;
  let text = initialValue.trim();
  // 框內沒東西就直接讀剪貼簿，按一下即可帶入。
  if (!text) {
    text = (await navigator.clipboard.readText().catch(() => ""))?.trim() || "";
    if (state.tabId !== tabId || state.pageKey !== pageKey || els.response.value !== initialValue) return;
    els.response.value = text;
  }
  if (!text) {
    els.response.focus();
    setStatus(t("sidebar.pasteEmpty"), true);
    return;
  }
  applyGuideResponse(text);
});
// 貼上即自動套用（setTimeout 讓 textarea 先吃到剪貼簿內容）。
els.response.addEventListener("paste", () => {
  const { tabId, pageKey } = state;
  if (!pageKey) return;
  window.setTimeout(() => {
    if (state.tabId !== tabId || state.pageKey !== pageKey) return;
    const text = els.response.value.trim();
    if (text) applyGuideResponse(text);
  }, 30);
});
els.startGuide.addEventListener("click", async () => {
  try {
    const result = await sendToTab(state.tabId, { type: "START_GUIDED_READING" });
    setStatus(result?.success ? "" : t("sidebar.noGuideSteps"), !result?.success);
  } catch (_error) {
    setStatus(t("sidebar.noGuideSteps"), true);
  }
});
els.deletePageNotes.addEventListener("click", deletePageNotes);
els.shareLink.addEventListener("click", shareLink);
els.copyNotes.addEventListener("click", copyNotesMarkdown);
els.downloadNotes.addEventListener("click", downloadNotesJson);
const openManager = () => {
  chrome.tabs.create({ url: chrome.runtime.getURL("manager.html") });
};
els.openManager.addEventListener("click", openManager);
els.syncNotice.addEventListener("click", () => {
  activateMainView("settings");
  document.getElementById("syncSettings").open = true;
});
els.langSelect.addEventListener("change", (event) => window.HkI18n.setLang(event.target.value));
els.personalNote.addEventListener("input", () => {
  state.noteDirty = true;
  state.noteRevision++;
  state.noteText = els.personalNote.value;
  setNoteStatus("sidebar.notesUnsaved");
  if (state.noteTimer) window.clearTimeout(state.noteTimer);
  state.noteTimer = window.setTimeout(flushNote, 450);
});

chrome.runtime?.onMessage?.addListener((message, sender) => {
  if (message?.type === "HK_PAGE_CHANGED" && (message.pageKey === state.pageKey || sender?.tab?.id === state.tabId)) loadActiveTab();
});
els.siteSwitch.addEventListener("change", async () => {
  els.siteSwitch.disabled = true;
  try { await window.HkDomainPolicy.saveSite(loadedHostname(), els.siteSwitch.checked); }
  catch (_error) { renderSiteSwitch(); setStatus(t("sidebar.settingsError"), true); }
  finally { els.siteSwitch.disabled = false; }
});
chrome.tabs.onActivated.addListener(() => loadActiveTab());
chrome.tabs.onUpdated.addListener((tabId, changeInfo) => {
  if (tabId !== state.tabId) return;
  if (changeInfo.status === "complete" || changeInfo.url) loadActiveTab();
});
chrome.storage.onChanged.addListener((changes, area) => {
  if (area === "local" && changes[SYNC_STATE_KEY]) renderSyncNotice(changes[SYNC_STATE_KEY].newValue);
  if (area === "local" && changes.hkDomainPolicy) setDomainPolicy(changes.hkDomainPolicy.newValue);
  if (area !== "local" || !state.pageKey) return;
  if (changes.hkReadingDesks) {state.readingDesk=changes.hkReadingDesks.newValue?.[state.pageKey] || {cards:[]};renderNotesOverview();}
  if (changes[AI_SETTINGS_KEY]) {
    state.provider = changes[AI_SETTINGS_KEY].newValue?.provider || "chatgpt";
    render();
  }
  if (changes[MINDMAP_KEY]) {
    state.mindmapOutline = changes[MINDMAP_KEY].newValue?.[state.pageKey]?.outline || "";
    render();
  }
  if (state.applying && (changes[GENERATED_NOTES_KEY] || changes[state.pageKey])) return;
  if (changes[GENERATED_NOTES_KEY]) {
    const next = changes[GENERATED_NOTES_KEY].newValue || {};
    state.context = next[state.pageKey]?.context || next[state.pageKey]?.note || "";
    state.guideTerms = next[state.pageKey]?.guideTerms || next[state.pageKey]?.unlocatedTerms || [];
    state.guideHighlights = next[state.pageKey]?.guideHighlights || next[state.pageKey]?.unlocatedHighlights || [];
    render();
  }
  if (changes[PERSONAL_NOTES_KEY] && !state.noteDirty && !state.noteWrites.has(state.pageKey)) {
    const next = changes[PERSONAL_NOTES_KEY].newValue || {};
    state.noteText = next[state.pageKey]?.text || "";
    els.personalNote.value = state.noteText;
    setNoteStatus("sidebar.notesSaved");
    renderNotesOverview();
  }
  if (changes[state.pageKey]) scheduleHighlightsRefresh();
});

window.HkI18n.initI18n().then(() => {
  window.HkI18n.applyDOMTranslations();
  els.langSelect.value = window.HkI18n.getLang?.() || "zh";
  render();
  chrome.storage.local.get(SYNC_STATE_KEY).then((stored) => renderSyncNotice(stored[SYNC_STATE_KEY]));
  chrome.storage.local.get("hkDomainPolicy").then((stored) => setDomainPolicy(stored.hkDomainPolicy));
});
window.HkI18n.onLangChange(() => {
  window.HkI18n.applyDOMTranslations();
  state.renderedPageHighlights = "";
  render();
});
activateTab("context");
loadActiveTab();


let libraryPages = [];
let libraryLimit = 20;
let libraryLoadSeq = 0;
const librarySearch = document.getElementById("librarySearch");
const renderLibrary = () => {
  const results = document.getElementById("libraryResults");
  const matches = window.HkSidebarLibrary.search(libraryPages, librarySearch.value);
  results.replaceChildren();
  document.getElementById("libraryHint").textContent = t(matches.length ? "sidebar.libraryCount" : libraryPages.length ? "sidebar.libraryEmpty" : "sidebar.libraryFirst", { count: matches.length });
  matches.slice(0, libraryLimit).forEach((page) => {
    const link = document.createElement("a");
    link.className = "library-result";
    link.href = page.url; link.target = "_blank"; link.rel = "noopener";
    const title = document.createElement("strong"); title.textContent = page.title;
    const meta = document.createElement("span"); meta.textContent = [new URL(page.url).hostname, ...page.tags].join(" · ");
    link.append(title, meta); results.appendChild(link);
  });
  document.getElementById("libraryMore").hidden = matches.length <= libraryLimit;
};
const loadLibrary = async () => {
  const seq = ++libraryLoadSeq;
  try {
    const stored = await chrome.storage.local.get(null);
    if (seq !== libraryLoadSeq) return;
    libraryPages = window.HkSidebarLibrary.pages(stored);
    renderLibrary();
  } catch (error) { document.getElementById("libraryHint").textContent = t("sidebar.libraryLoadError"); }
};
librarySearch.addEventListener("input", () => { libraryLimit = 20; activateMainView("library"); renderLibrary(); });
document.getElementById("libraryMore").addEventListener("click", () => { libraryLimit += 20; renderLibrary(); });
let libraryRefreshTimer;
chrome.storage.onChanged.addListener((_changes, area) => {
  if (area !== "local") return;
  clearTimeout(libraryRefreshTimer);
  libraryRefreshTimer = setTimeout(loadLibrary, 200);
});
window.HkI18n.onLangChange(renderLibrary);
window.HkI18n.initI18n().then(loadLibrary);

document.getElementById("openReadingDesk").addEventListener("click", async () => {
  const { tabId, loadToken } = state;
  if (!tabId) return;
  if (!/^https?:/i.test(state.loadedUrl)) {
    setStatus(t("sidebar.libraryFallback"));
    return;
  }
  try {
    const result = await sendToTab(tabId, {type:"TOGGLE_READING_DESK"});
    if (!result?.success) throw new Error(result?.error);
    if (loadToken === state.loadToken) {
      setStatus("");
      if (!state.page) await loadActiveTab();
    }
  } catch (error) {
    if (loadToken !== state.loadToken) return;
    console.debug("開啟閱讀工作桌失敗", error);
    setStatus(t("sidebar.extractError"), true);
  }
});

// A desk settings shortcut also works when this panel was already open.
chrome.storage.session.get('hkOpenSettingsAt').then(stored=>{
 if(Date.now()-(stored.hkOpenSettingsAt||0)<10000)activateMainView('settings');
});
chrome.storage.onChanged.addListener((changes,area)=>{
 if(area==='session'&&changes.hkOpenSettingsAt)activateMainView('settings');
});
