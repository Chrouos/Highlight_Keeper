if (new URLSearchParams(window.location.search).get("embed") === "sync") {
  document.documentElement.classList.add("embedded-sync");
  const backup=document.querySelector(".hk-manager-backup");
  if(backup){backup.querySelector(":scope > summary")?.remove();backup.replaceWith(...backup.children);}

}
const PAGE_META_KEY = "__hk_page_meta__";
const DEFAULT_COLOR = "#fff5b8";
const GITHUB_SETTINGS_KEY = "hkGithubSyncSettings";
const GITHUB_DEFAULT_SETTINGS = {
  token: "",
  repo: "",
  branch: "main",
  path: "backups/highlight-keeper.json",
};

const MINDMAP_KEY = "hkMindmaps";
const GENERATED_NOTES_KEY = "hkGeneratedNotes";
const PERSONAL_NOTES_KEY = "hkPersonalNotes";

const state = {
  pages: [],
  meta: {},
  notes: {},
  mindmaps: {},
  personalNotes: {},
  readingDesks: {},
  searchTerm: "",
  sortBy: "updated",
  activeTags: new Set(),
  page: 1,
  pageSize: 20,
  activeDomain: "",
  selected: new Set(),
};
let detailCurrentPageUrl = "";
let githubSettings = { ...GITHUB_DEFAULT_SETTINGS };

const statusEl = document.getElementById("managerStatus");
const listEl = document.getElementById("pageList");
const pageCountEl = document.getElementById("pageCount");
const downloadBtn = document.getElementById("downloadAllBtn");
const mergeBtn = document.getElementById("mergeDuplicatesBtn");
const tagManagerBtn = document.getElementById("tagManagerBtn");
const importInput = document.getElementById("bulkImportInput");
const closeBtn = document.getElementById("closeManagerBtn");
const searchInput = document.getElementById("managerSearch");
const sortSelect = document.getElementById("managerSort");
const tagFilterEl = document.getElementById("managerTagFilter");
const domainFilterEl = document.getElementById("managerDomainFilter");
const categoryExportBtn = document.getElementById("exportCategoryBtn");
const langSelect = document.getElementById("managerLang");

// i18n（共用 i18n.js；以一般 script 在本模組前載入，window.HkI18n 可用）
const HkI18n = typeof window !== "undefined" ? window.HkI18n : null;
const t = (key, params) => (HkI18n ? HkI18n.t(key, params) : key);
const githubTokenInput = document.getElementById("githubToken");
const githubRepoInput = document.getElementById("githubRepo");
const githubBranchInput = document.getElementById("githubBranch");
const githubPathInput = document.getElementById("githubPath");
const githubDownloadBtn = document.getElementById("githubDownloadBtn");
const githubUploadBtn = document.getElementById("githubUploadBtn");
const githubBrowseBtn = document.getElementById("githubBrowseBtn");
const githubCategoryListEl = document.getElementById("githubCategoryList");
const githubStatusEl = document.getElementById("githubSyncStatus");
const detailOverlayId = "hk-manager-detail";
const confirmOverlayId = "hk-manager-confirm";

let statusTimer = 0;
// keep：進行中的提示，留到結果出來才換掉。
const setStatus = (message, isError = false, { keep = false } = {}) => {
  if (!statusEl) return;
  clearTimeout(statusTimer);
  if (message && !keep) statusTimer = setTimeout(() => { statusEl.textContent = ""; }, isError ? 12000 : 6000);
  statusEl.textContent = message || "";
  statusEl.classList.toggle("is-error", Boolean(isError));
};

const setGithubStatus = (message, isError = false) => {
  if (!githubStatusEl) return;
  githubStatusEl.textContent = message || "";
  githubStatusEl.classList.toggle("is-error", Boolean(isError));
};

const setGithubActionsDisabled = (disabled) => {
  if (githubUploadBtn) {
    githubUploadBtn.disabled = disabled;
  }
  if (githubDownloadBtn) {
    githubDownloadBtn.disabled = disabled;
  }
  if (githubBrowseBtn) {
    githubBrowseBtn.disabled = disabled;
  }
};

const getPageDisplayName = (url) => {
  try {
    const parsed = new URL(url);
    const path = parsed.pathname && parsed.pathname !== "/"
      ? parsed.pathname.replace(/\/$/, "")
      : "/";
    return `${parsed.hostname}${path}`;
  } catch (_error) {
    return url;
  }
};

const isValidPageKey = (key) => {
  if (typeof key !== "string") return false;
  try {
    const url = new URL(key);
    return url.protocol === "http:" || url.protocol === "https:";
  } catch (_error) {
    return false;
  }
};

const toHexColor = (value) => {
  if (!value) return DEFAULT_COLOR;
  if (value.startsWith("#")) return value.toLowerCase();
  const match = value.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (!match) return DEFAULT_COLOR;
  const [, r, g, b] = match;
  const toHex = (component) =>
    Number(component).toString(16).padStart(2, "0").toLowerCase();
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
};

const parseTags = (input) => {
  if (typeof input !== "string") return [];
  return Array.from(
    new Set(
      input
        .split(/[\s,]+/)
        .map((tag) => tag.trim())
        .filter(Boolean)
    )
  );
};

const applyGithubSettingsToFields = () => {
  if (githubTokenInput) {
    githubTokenInput.value = githubSettings.token || "";
  }
  if (githubRepoInput) {
    githubRepoInput.value = githubSettings.repo || "";
  }
  if (githubBranchInput) {
    githubBranchInput.value = githubSettings.branch || "";
  }
  if (githubPathInput) {
    githubPathInput.value = githubSettings.path || "";
  }
};

const persistGithubSettings = (updates = {}) => {
  const normalized = { ...updates };
  if (typeof normalized.repo === "string") {
    normalized.repo = normalized.repo.trim();
  }
  if (typeof normalized.branch === "string") {
    normalized.branch = normalized.branch.trim() || GITHUB_DEFAULT_SETTINGS.branch;
  }
  if (typeof normalized.path === "string") {
    normalized.path = normalized.path.replace(/^\/+/, "");
  }
  githubSettings = {
    ...githubSettings,
    ...normalized,
  };
  return chrome.storage.local
    .set({ [GITHUB_SETTINGS_KEY]: githubSettings })
    .catch((error) => {
      console.debug("儲存 GitHub 設定失敗", error);
    });
};

const loadGithubSettings = async () => {
  try {
    const stored = await chrome.storage.local.get(GITHUB_SETTINGS_KEY);
    const saved = stored?.[GITHUB_SETTINGS_KEY] || {};
    githubSettings = {
      ...GITHUB_DEFAULT_SETTINGS,
      ...saved,
    };
    githubSettings = {
      ...githubSettings,
      token: githubSettings.token || "",
      repo: githubSettings.repo?.trim() || "",
      branch: githubSettings.branch?.trim() || GITHUB_DEFAULT_SETTINGS.branch,
      path: (githubSettings.path || GITHUB_DEFAULT_SETTINGS.path).replace(
        /^\/+/,
        ""
      ),
    };
  } catch (error) {
    console.debug("讀取 GitHub 設定失敗", error);
    githubSettings = { ...GITHUB_DEFAULT_SETTINGS };
  } finally {
    applyGithubSettingsToFields();
  }
};

const bindGithubInput = (element, key) => {
  if (!element) return;
  element.addEventListener("input", (event) => {
    let value = event.target.value;
    if (key !== "token") {
      value = value.trim();
    }
    if (key === "path") {
      value = value.replace(/^\/+/, "");
      if (value !== event.target.value) {
        event.target.value = value;
      }
    } else if (key !== "token" && value !== event.target.value) {
      event.target.value = value;
    }
    persistGithubSettings({ [key]: value });
  });
};

const sanitizeImportedAnchors = (anchors) => {
  if (!anchors || typeof anchors !== "object") return undefined;
  const sanitizeBoundary = (boundary) => {
    if (!boundary || typeof boundary !== "object") return undefined;
    const css =
      typeof boundary.css === "string" && boundary.css.trim()
        ? boundary.css.trim()
        : undefined;
    const offset =
      typeof boundary.textOffset === "number" && Number.isFinite(boundary.textOffset)
        ? boundary.textOffset
        : undefined;
    if (!css && typeof offset === "undefined") return undefined;
    return { css, textOffset: offset };
  };
  const sanitized = {
    version:
      typeof anchors.version === "number" && Number.isFinite(anchors.version)
        ? anchors.version
        : undefined,
    start: sanitizeBoundary(anchors.start),
    end: sanitizeBoundary(anchors.end),
    quote:
      anchors.quote && typeof anchors.quote === "object"
        ? {
            exact: typeof anchors.quote.exact === "string" ? anchors.quote.exact : "",
            prefix: typeof anchors.quote.prefix === "string" ? anchors.quote.prefix : "",
            suffix: typeof anchors.quote.suffix === "string" ? anchors.quote.suffix : "",
          }
        : undefined,
  };
  if (!sanitized.start && !sanitized.end && !sanitized.quote) {
    return undefined;
  }
  return sanitized;
};

const normalizeImportedHighlightEntry = (entry, index) => {
  if (!entry || typeof entry !== "object") return null;
  const url = typeof entry.url === "string"
    ? entry.url
    : typeof entry.pageUrl === "string"
    ? entry.pageUrl
    : null;
  if (!url) return null;
  const range = entry.range;
  if (!range || typeof range.startXPath !== "string" || typeof range.endXPath !== "string") {
    return null;
  }
  const color = toHexColor(entry.color || DEFAULT_COLOR);
  return {
    id: `hk-import-${Date.now()}-${Math.floor(Math.random() * 100000)}-${index}`,
    color,
    text: typeof entry.text === "string" ? entry.text : range.text ?? "",
    note: typeof entry.note === "string" ? entry.note : "",
    range: {
      startXPath: range.startXPath,
      startOffset: Number(range.startOffset) || 0,
      endXPath: range.endXPath,
      endOffset: Number(range.endOffset) || 0,
      text: range.text ?? entry.text ?? "",
      anchors: sanitizeImportedAnchors(range.anchors),
    },
    url,
    createdAt:
      typeof entry.createdAt === "number" && Number.isFinite(entry.createdAt)
        ? entry.createdAt
        : Date.now(),
    tags: Array.isArray(entry.tags)
      ? entry.tags.map((tag) => String(tag).trim()).filter(Boolean)
      : parseTags(entry.tags ?? ""),
    title:
      typeof entry.title === "string" && entry.title.trim()
        ? entry.title.trim()
        : undefined,
    ...(entry.kind === "term" || entry.kind === "passage" ? { kind: entry.kind } : {}),
  };
};

const fetchAllPages = async () => {
  const all = await chrome.storage.local.get(null);
  const meta = all[PAGE_META_KEY] || {};
  const notes = all[GENERATED_NOTES_KEY] || {};
  const mindmaps = all[MINDMAP_KEY] || {};
  const personalNotes = all[PERSONAL_NOTES_KEY] || {};
  state.readingDesks = all.hkReadingDesks || {};
  const pageKeys = new Set([
    ...Object.entries(all)
      .filter(([key, value]) => isValidPageKey(key) && Array.isArray(value))
      .map(([key]) => key),
    // 只有標題、沒有標籤的紀錄不算一頁（舊版單純瀏覽時留下的）。
    ...Object.keys(meta).filter((url) => meta[url]?.tags?.length),
    ...Object.keys(notes),
    ...Object.keys(mindmaps),
    ...Object.keys(personalNotes),
    ...Object.keys(state.readingDesks),
  ].filter(isValidPageKey));
  const pages = [...pageKeys]
    .map((url) => {
      const entries = Array.isArray(all[url]) ? all[url] : [];
      const latest = entries.reduce(
        (max, entry) => Math.max(max, Number(entry?.createdAt) || 0),
        0
      );
      const updatedAt = Math.max(
        latest,
        Number(meta[url]?.updatedAt) || 0,
        Number(notes[url]?.generatedAt) || 0,
        Number(mindmaps[url]?.generatedAt) || 0,
        Number(personalNotes[url]?.updatedAt) || 0,
        Number(state.readingDesks[url]?.updatedAt) || 0
      );
      return {
        url,
        title: meta[url]?.title?.trim() || getPageDisplayName(url),
        total: entries.length,
        updatedAt,
        tags: Array.isArray(meta[url]?.tags) ? meta[url].tags : [],
        entries,
      };
    })
    .sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
  // 預先算好每頁的小寫搜尋字串，避免每次按鍵都重掃所有標註。
  pages.forEach((page) => {
    const parts = [page.title, page.url, ...(page.tags || [])];
    (page.entries || []).forEach((entry) => {
      if (entry?.text) parts.push(entry.text);
      if (entry?.note) parts.push(entry.note);
      if (Array.isArray(entry?.tags)) parts.push(...entry.tags);
    });
    if (notes[page.url]?.note) parts.push(notes[page.url].note);
    if (notes[page.url]?.context) parts.push(notes[page.url].context);
    if (personalNotes[page.url]?.text) parts.push(personalNotes[page.url].text);
    (state.readingDesks[page.url]?.cards || []).forEach(card => { if (card.text) parts.push(card.text); });
    page._searchText = parts.filter(Boolean).join("\n");
    page._search = page._searchText.toLowerCase();
  });
  state.pages = pages;
  state.meta = meta;
  state.notes = notes;
  state.mindmaps = mindmaps;
  state.personalNotes = personalNotes;
};

const matchesSearch = (page, term) => {
  if (!term) return true;
  const normalized = term.trim().toLowerCase();
  if (!normalized) return true;
  // 用 fetchAllPages 預算好的 _search 字串；舊資料保險用 fallback。
  const haystack =
    typeof page._search === "string"
      ? page._search
      : [page.title, page.url].filter(Boolean).join("\n").toLowerCase();
  return window.HkTagOrganizer.matches(haystack, normalized);
};

const sortPages = (pages) => {
  const sorted = [...pages];
  if (state.sortBy === "count") {
    sorted.sort((a, b) => (b.total || 0) - (a.total || 0));
  } else if (state.sortBy === "title") {
    sorted.sort((a, b) =>
      String(a.title).localeCompare(String(b.title), undefined, {
        sensitivity: "base",
      })
    );
  } else {
    sorted.sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0));
  }
  return sorted;
};

// 標籤分類晶片（含每類筆數、未分類），畫成可點選的篩選器。
const renderTagFilter = () => {
  if (!tagFilterEl) return;
  // 統計每個標籤的頁數，以及無標籤頁數。
  const tagCounts = new Map();
  let untaggedCount = 0;
  state.pages.forEach((page) => {
    const tags = (Array.isArray(page.tags) ? page.tags : [])
      .map((tag) => String(tag).trim())
      .filter(Boolean);
    if (!tags.length) {
      untaggedCount += 1;
      return;
    }
    tags.forEach((tag) => tagCounts.set(tag, (tagCounts.get(tag) || 0) + 1));
  });
  [...state.activeTags].forEach((tag) => { if (tag !== UNTAGGED_KEY && !tagCounts.has(tag)) state.activeTags.delete(tag); });
  const oldPicker = tagFilterEl.querySelector("details");
  const wasOpen = oldPicker?.open || false;
  const oldQuery = oldPicker?.querySelector("input[type=search]")?.value || "";
  tagFilterEl.innerHTML = "";
  if (!tagCounts.size && !untaggedCount) {
    tagFilterEl.style.display = "none";
    return;
  }
  tagFilterEl.style.display = "flex";
  const makeChip = (label, value, count) => {
    const chip = document.createElement("button");
    chip.type = "button";
    chip.className = "hk-manager-filter-chip";
    chip.textContent =
      typeof count === "number" ? `${label}（${count}）` : label;
    chip.classList.toggle("is-active", value ? state.activeTags.has(value) : !state.activeTags.size);
    chip.setAttribute("aria-pressed", String(value ? state.activeTags.has(value) : !state.activeTags.size));
    chip.addEventListener("click", () => {
      if (!value) state.activeTags.clear();
      else if (state.activeTags.has(value)) state.activeTags.delete(value);
      else state.activeTags.add(value);
      renderPageList();
    });
    return chip;
  };
  tagFilterEl.appendChild(makeChip(t("manager.filterAll"), ""));
  if (untaggedCount) tagFilterEl.appendChild(makeChip(t("manager.filterUntagged"), UNTAGGED_KEY, untaggedCount));
  const picker = document.createElement("details");
  picker.className = "hk-tag-picker";
  const summary = document.createElement("summary");
  summary.textContent = state.activeTags.size ? t("manager.tagsAny", { count: state.activeTags.size }) : t("manager.chooseTag", { count: tagCounts.size });
  picker.open = wasOpen;
  picker.appendChild(summary);
  const search = document.createElement("input");
  search.type = "search";
  search.value = oldQuery;
  search.className = "hk-manager-input";
  search.placeholder = t("manager.findTag");
  search.setAttribute("aria-label", t("manager.findTag"));
  picker.appendChild(search);
  const options = document.createElement("div");
  options.className = "hk-tag-options";
  picker.appendChild(options);
  const draw = () => {
    options.replaceChildren();
    [...tagCounts].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).filter(([tag]) => window.HkTagOrganizer.matches(tag, search.value)).forEach(([tag, count]) => {
      const label = document.createElement("label");
      label.className = "hk-tag-option";
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.checked = state.activeTags.has(tag);
      checkbox.addEventListener("change", () => {
        if (checkbox.checked) state.activeTags.add(tag); else state.activeTags.delete(tag);
        renderPageList();
        [...tagFilterEl.querySelectorAll(".hk-tag-option")].find((item) => item.dataset.tag === tag)?.querySelector("input")?.focus();
      });
      label.dataset.tag = tag;
      const text = document.createElement("span");
      text.textContent = `${tag}（${count}）`;
      label.append(checkbox, text);
      options.appendChild(label);
    });
    if (!options.childElementCount) options.textContent = t("manager.emptySearch");
  };
  search.addEventListener("input", draw);
  picker.addEventListener("toggle", () => { if (picker.open) search.focus(); });
  draw();
  tagFilterEl.appendChild(picker);
  state.activeTags.forEach((tag) => {
    if (tag !== UNTAGGED_KEY) tagFilterEl.appendChild(makeChip(`${tag} ×`, tag));
  });
};

// 網域下拉：把所有頁面依 hostname 統計，選一個就只看該網站（即時、不另存檔）。
const renderDomainFilter = () => {
  if (!domainFilterEl) return;
  const counts = new Map();
  state.pages.forEach((page) => {
    const host = pageDomain(page.url);
    if (host) counts.set(host, (counts.get(host) || 0) + 1);
  });
  // 目前選的網域若已不存在就清掉。
  if (state.activeDomain && !counts.has(state.activeDomain)) {
    state.activeDomain = "";
  }
  domainFilterEl.innerHTML = "";
  const allOpt = document.createElement("option");
  allOpt.value = "";
  allOpt.textContent = t("manager.domainAll");
  domainFilterEl.appendChild(allOpt);
  Array.from(counts.keys())
    .sort((a, b) => a.localeCompare(b))
    .forEach((host) => {
      const opt = document.createElement("option");
      opt.value = host;
      opt.textContent = `${host}（${counts.get(host)}）`;
      domainFilterEl.appendChild(opt);
    });
  domainFilterEl.value = state.activeDomain;
  domainFilterEl.style.display = counts.size > 1 ? "" : "none";
};

// 篩選有縮小範圍時顯示「匯出此分類」，匯出目前看到的這批頁面成小檔。
const renderCategoryExport = () => {
  if (!categoryExportBtn) return;
  const active = Boolean(
    state.activeTags.size || state.activeDomain || state.searchTerm
  );
  categoryExportBtn.hidden = !active;
  if (active) {
    categoryExportBtn.textContent = t("manager.exportCategory", {
      count: getFilteredPages().length,
    });
  }
};

const ensureSelectionBar = () => {
  let bar = document.getElementById("managerSelectionBar");
  if (bar) return bar;
  bar = document.createElement("div");
  bar.id = "managerSelectionBar";
  bar.className = "hk-manager-selection-bar";
  if (listEl?.parentNode) listEl.parentNode.insertBefore(bar, listEl);
  return bar;
};

// 把目前選取的頁面打包下載（沿用全部下載的流程，只是過濾頁面）。
const exportSelectedPages = () => {
  const urls = new Set(state.selected);
  const payload = buildFullExportPayload();
  payload.pages = payload.pages.filter((p) => urls.has(p.url));
  if (!payload.pages.length) return;
  downloadJson(payload, "highlight-keeper-selected.json");
  setStatus(t("manager.statusExportedSelected", { count: payload.pages.length }));
};

const bulkDeleteSelected = async () => {
  const urls = [...state.selected];
  if (!urls.length) return;
  const ok = await openConfirmDialog({
    title: t("manager.bulkDeleteTitle"), danger: true,
    message: t("manager.bulkDeleteConfirm", { count: urls.length }),
    confirmLabel: t("manager.deleteSelected"),
    cancelLabel: t("manager.btnCancel"),
  });
  if (!ok) return;
  try {
    await deletePages(urls);
  } catch (error) {
    console.debug("批次刪除失敗", error);
  }
  state.selected.clear();
  if (detailCurrentPageUrl && urls.includes(detailCurrentPageUrl)) {
    closePageDetail();
  }
  await refreshManager();
  setStatus(t("manager.statusBulkDeleted", { count: urls.length }));
};

const renderSelectionBar = (filtered) => {
  const bar = ensureSelectionBar();
  bar.innerHTML = "";
  if (!state.pages.length) {
    bar.style.display = "none";
    return;
  }
  bar.style.display = "";
  const filteredUrls = filtered.map((p) => p.url);
  const allChecked =
    filteredUrls.length > 0 && filteredUrls.every((u) => state.selected.has(u));
  const someChecked = filteredUrls.some((u) => state.selected.has(u));

  const allLabel = document.createElement("label");
  allLabel.className = "hk-manager-select-all";
  const cb = document.createElement("input");
  cb.type = "checkbox";
  cb.disabled = !filteredUrls.length;
  cb.checked = allChecked;
  cb.indeterminate = !allChecked && someChecked;
  cb.addEventListener("change", () => {
    if (cb.checked) filteredUrls.forEach((u) => state.selected.add(u));
    else filteredUrls.forEach((u) => state.selected.delete(u));
    renderPageList();
  });
  const labelText = document.createElement("span");
  labelText.textContent = state.selected.size
    ? t("manager.selectedCount", { count: state.selected.size })
    : t("manager.selectAllResults", { count: filtered.length });
  allLabel.appendChild(cb);
  allLabel.appendChild(labelText);
  bar.appendChild(allLabel);

  if (state.selected.size > 0) {
    const actions = document.createElement("div");
    actions.className = "hk-manager-selection-actions";
    const exportBtn = document.createElement("button");
    exportBtn.type = "button";
    exportBtn.className = "hk-manager-btn hk-manager-btn-ghost";
    exportBtn.textContent = t("manager.exportSelected");
    exportBtn.addEventListener("click", () => exportSelectedPages());
    const delBtn = document.createElement("button");
    delBtn.type = "button";
    delBtn.className = "hk-manager-btn hk-manager-btn-danger";
    delBtn.textContent = t("manager.deleteSelected");
    delBtn.addEventListener("click", () => bulkDeleteSelected());
    const clearBtn = document.createElement("button");
    clearBtn.type = "button";
    clearBtn.className = "hk-manager-btn hk-manager-btn-ghost";
    clearBtn.textContent = t("manager.clearSelection");
    clearBtn.addEventListener("click", () => {
      state.selected.clear();
      renderPageList();
    });
    const tagInput = document.createElement("input");
    tagInput.className = "hk-manager-input hk-bulk-tag-input";
    tagInput.placeholder = t("manager.bulkTagPlaceholder");
    tagInput.setAttribute("aria-label", t("manager.bulkTagPlaceholder"));
    const addTagsBtn = document.createElement("button");
    addTagsBtn.type = "button";
    addTagsBtn.className = "hk-manager-btn hk-manager-btn-muted";
    addTagsBtn.textContent = t("manager.bulkAddTags");
    addTagsBtn.addEventListener("click", async () => {
      const tags = [...new Set(tagInput.value.split(/[,，、\n]+/).map((tag) => tag.trim()).filter(Boolean))];
      if (!tags.length) { tagInput.focus(); return; }
      const urls = [...state.selected];
      addTagsBtn.disabled = true;
      try {
        const stored = await chrome.storage.local.get(PAGE_META_KEY);
        await chrome.storage.local.set({ [PAGE_META_KEY]: window.HkTagOrganizer.addTags(stored[PAGE_META_KEY] || {}, urls, tags) });
        await refreshManager();
        setStatus(t("manager.bulkTagsDone", { count: urls.length }));
      } catch (error) { setStatus(t("manager.errTagsUpdate"), true); }
      finally { addTagsBtn.disabled = false; }
    });
    actions.append(tagInput, addTagsBtn);
    actions.appendChild(exportBtn);
    actions.appendChild(delBtn);
    actions.appendChild(clearBtn);
    bar.appendChild(actions);
  }
};

const renderPagination = (result) => {
  let nav = document.getElementById("managerPagination");
  if (!nav) {
    nav = document.createElement("nav");
    nav.id = "managerPagination";
    nav.className = "hk-manager-pagination";
    listEl.after(nav);
  }
  nav.setAttribute("aria-label", t("manager.pagination"));
  nav.replaceChildren();
  const info = document.createElement("span");
  info.textContent = t("manager.pageRange", result);
  const label = document.createElement("label");
  label.textContent = t("manager.perPage");
  const size = document.createElement("select");
  size.className = "hk-manager-sort";
  [20, 50, 100].forEach((count) => {
    const option = document.createElement("option"); option.value = count; option.textContent = count;
    size.appendChild(option);
  });
  size.value = state.pageSize;
  size.addEventListener("change", () => { state.pageSize = Number(size.value); state.page = 1; renderPageList(); });
  label.appendChild(size);
  const makeButton = (text, page, disabled) => {
    const button = document.createElement("button"); button.type = "button";
    button.className = "hk-manager-btn hk-manager-btn-ghost";
    button.textContent = text; button.disabled = disabled;
    button.addEventListener("click", () => { state.page = page; renderPageList(); listEl.scrollIntoView({ block: "start" }); });
    return button;
  };
  const current = document.createElement("select");
  current.className = "hk-manager-sort";
  current.setAttribute("aria-label", t("manager.pagination"));
  for (let page = 1; page <= result.pages; page++) {
    const option = document.createElement("option");
    option.value = page; option.textContent = `${page} / ${result.pages}`;
    current.appendChild(option);
  }
  current.value = result.page;
  current.addEventListener("change", () => { state.page = Number(current.value); renderPageList(); listEl.scrollIntoView({ block: "start" }); });
  nav.append(info, label, makeButton(t("manager.previousPage"), result.page - 1, result.page <= 1), current, makeButton(t("manager.nextPage"), result.page + 1, result.page >= result.pages));
};

let lastFilterKey = "";
const renderPageList = () => {
  if (!listEl || !pageCountEl) return;
  listEl.innerHTML = "";
  renderTagFilter();
  renderDomainFilter();
  renderCategoryExport();
  // 清掉已不存在頁面的選取
  const existingUrls = new Set(state.pages.map((p) => p.url));
  [...state.selected].forEach((u) => {
    if (!existingUrls.has(u)) state.selected.delete(u);
  });
  let filtered = sortPages(getFilteredPages());
  pageCountEl.textContent = state.searchTerm.trim() || state.activeTags.size || state.activeDomain
    ? t("manager.filteredCount", { count: filtered.length, total: state.pages.length })
    : t("manager.statusPageCount", { count: filtered.length });
  const filterKey = JSON.stringify([state.searchTerm, [...state.activeTags].sort(), state.activeDomain, state.sortBy]);
  if (filterKey !== lastFilterKey) { state.page = 1; lastFilterKey = filterKey; }
  const pagination = window.HkTagOrganizer.paginate(filtered, state.page, state.pageSize);
  state.page = pagination.page;
  renderPagination(pagination);
  renderSelectionBar(filtered);
  if (!filtered.length) {
    const empty = document.createElement("p");
    empty.textContent =
      state.searchTerm || state.activeTags.size || state.activeDomain
        ? t("manager.emptySearch")
        : t("manager.emptyAll");
    empty.className = "hk-manager-meta";
    listEl.appendChild(empty);
    return;
  }
  pagination.items.forEach((page) => {
    const card = document.createElement("article");
    card.className = "hk-manager-card";
    if (state.selected.has(page.url)) card.classList.add("is-selected");
    card.addEventListener("click", () => openPageDetail(page));

    const selectCb = document.createElement("input");
    selectCb.type = "checkbox";
    selectCb.className = "hk-manager-card-select";
    selectCb.checked = state.selected.has(page.url);
    selectCb.title = t("manager.selectPage");
    selectCb.addEventListener("click", (event) => event.stopPropagation());
    selectCb.addEventListener("change", () => {
      if (selectCb.checked) state.selected.add(page.url);
      else state.selected.delete(page.url);
      card.classList.toggle("is-selected", selectCb.checked);
      renderSelectionBar(filtered);
    });
    card.appendChild(selectCb);

    const deletePageBtn = document.createElement("button");
    deletePageBtn.type = "button";
    deletePageBtn.className = "hk-manager-card-delete";
    deletePageBtn.textContent = t("manager.deletePage");
    deletePageBtn.title = t("manager.deletePageTitle");
    deletePageBtn.addEventListener("click", async (event) => {
      event.stopPropagation();
      const ok = await openConfirmDialog({
        title: t("manager.confirmDeletePageTitle"), danger: true,
        message: t("manager.confirmDeletePage", { title: page.title }),
        confirmLabel: t("manager.deletePage"),
        cancelLabel: t("manager.btnCancel"),
      });
      if (!ok) return;
      try {
        await deletePage(page.url);
        if (detailCurrentPageUrl === page.url) closePageDetail();
        await refreshManager();
        setStatus(t("manager.statusPageDeleted"));
      } catch (error) {
        console.debug("刪除整頁失敗", error);
        setStatus(t("manager.statusDeleteFail"), true);
      }
    });
    card.appendChild(deletePageBtn);

    const title = document.createElement("h3");
    // 點擊會冒泡到整張卡片；用按鈕是為了讓鍵盤也能開啟。
    const openBtn = document.createElement("button");
    openBtn.type = "button";
    openBtn.className = "hk-manager-card-open";
    openBtn.textContent = page.title;
    openBtn.dataset.url = page.url;
    title.appendChild(openBtn);
    card.appendChild(title);
    const urlLink = document.createElement("a");
    urlLink.href = page.url;
    urlLink.target = "_blank";
    urlLink.rel = "noopener";
    urlLink.className = "hk-manager-url";
    urlLink.textContent = page.url;
    urlLink.addEventListener("click", (event) => event.stopPropagation());
    card.appendChild(urlLink);
    if (state.searchTerm.trim()) {
      const excerpt = document.createElement("p");
      excerpt.className = "hk-manager-excerpt";
      excerpt.textContent = window.HkTagOrganizer.snippet(page._searchText || page._search, state.searchTerm);
      card.appendChild(excerpt);
    }
    if (page.tags?.length) {
      const tags = document.createElement("div");
      tags.className = "hk-manager-card-tags";
      page.tags.forEach((tag) => {
        const button = document.createElement("button");
        button.type = "button";
        button.textContent = tag;
        button.addEventListener("click", (event) => { event.stopPropagation(); state.activeTags.add(tag); renderPageList(); });
        tags.appendChild(button);
      });
      card.appendChild(tags);
    }
    const meta = document.createElement("div");
    meta.className = "hk-manager-meta";
    const updatedText = page.updatedAt
      ? new Intl.DateTimeFormat(window.HkI18n.getLang() === "zh" ? "zh-TW" : "en", {
          dateStyle: "medium",
          timeStyle: "short",
        }).format(new Date(page.updatedAt))
      : t("manager.unknownTime");
    meta.textContent = t("manager.pageMetaList", { total: page.total, updated: updatedText });
    card.appendChild(meta);
    listEl.appendChild(card);
  });
};

const refreshManager = async () => {
  await fetchAllPages();
  renderPageList();
};

// 刪除整頁：清掉標註、頁面 meta、AI 摘要與心智圖。無法復原。
// 這一頁在本機是否已有內容（只有標題不算）。existing 需含四份 map 與該頁標註。
const hasLocalPageData = (existing, url) =>
  (Array.isArray(existing[url]) && existing[url].length > 0) ||
  Boolean(existing[PAGE_META_KEY]?.[url]?.tags?.length) ||
  Boolean(existing[GENERATED_NOTES_KEY]?.[url]) ||
  Boolean(existing[MINDMAP_KEY]?.[url]) ||
  typeof existing[PERSONAL_NOTES_KEY]?.[url]?.text === "string" ||
  Boolean(existing.hkReadingDesks?.[url]?.cards?.length);

const deletePage = (url) => deletePages([url]);

const deletePages = async (urls) => {
  const stored = await chrome.storage.local.get([
    PAGE_META_KEY,
    GENERATED_NOTES_KEY,
    MINDMAP_KEY,
    PERSONAL_NOTES_KEY,
    "hkReadingDesks",
  ]);
  const meta = { ...(stored[PAGE_META_KEY] || {}) };
  const notes = { ...(stored[GENERATED_NOTES_KEY] || {}) };
  const maps = { ...(stored[MINDMAP_KEY] || {}) };
  const personalNotes = { ...(stored[PERSONAL_NOTES_KEY] || {}) };
  const readingDesks = { ...(stored.hkReadingDesks || {}) };
  urls.forEach((url) => {
    delete meta[url];
    delete notes[url];
    delete maps[url];
    delete personalNotes[url];
    delete readingDesks[url];
  });
  await chrome.storage.local.remove(urls);
  await chrome.storage.local.set({
    [PAGE_META_KEY]: meta,
    [GENERATED_NOTES_KEY]: notes,
    [MINDMAP_KEY]: maps,
    [PERSONAL_NOTES_KEY]: personalNotes,
  });
  const removedDesks = urls.filter(pageKey => stored.hkReadingDesks?.[pageKey]);
  if (removedDesks.length) await writeDeskBatch(removedDesks.map(pageKey => ({pageKey, value:null})));
};

// ── 整理重複頁面 ────────────────────────────────────────────────
// 同一條路徑只差網址參數（?ref=、追蹤碼、參數順序…）會被存成好幾筆，
// 這裡用 shared.js 的 normalizePageKey 收斂成「主頁面」再合併。
const canonicalPageKey = (url) =>
  window.HkUrlKey ? window.HkUrlKey.normalizePageKey(url) : url;

// 把多個頁面的標註陣列合成一份，依 id（沒有 id 才退回整筆 JSON）去重，
// 再依建立時間排序，避免合併後出現重複或亂序。
const mergeEntryArrays = (arrays) => {
  const seen = new Set();
  const merged = [];
  arrays.forEach((entries) => {
    (Array.isArray(entries) ? entries : []).forEach((entry) => {
      const sig = entry?.id ? `id:${entry.id}` : `raw:${JSON.stringify(entry)}`;
      if (seen.has(sig)) return;
      seen.add(sig);
      merged.push(entry);
    });
  });
  merged.sort(
    (a, b) => (Number(a?.createdAt) || 0) - (Number(b?.createdAt) || 0)
  );
  return merged;
};

// 只合併正規化後相同的網址；不同路徑即使標題相同也可能是不同頁面。
const findDuplicateGroups = () => {
  const byKey = new Map();
  state.pages.forEach((page) => {
    const canonical = canonicalPageKey(page.url);
    if (!byKey.has(canonical)) byKey.set(canonical, []);
    byKey.get(canonical).push(page);
  });

  const groups = [];
  byKey.forEach((pages, canonical) => {
    if (pages.length < 2) return;
    groups.push({
      canonical,
      byTitle: false,
      // 最後更新的排前面，標題／摘要／心智圖優先採用較新的那份。
      pages: [...pages].sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0)),
    });
  });
  return groups;
};

// 實際把群組合併寫回 storage：標註合一、meta/摘要/心智圖收斂到主頁面，
// 再移除其餘舊 key。一次寫入，避免每筆都觸發面板重繪。
const mergeDuplicateGroups = async (groups) => {
  const stored = await chrome.storage.local.get([
    PAGE_META_KEY,
    GENERATED_NOTES_KEY,
    MINDMAP_KEY,
    PERSONAL_NOTES_KEY,
    "hkReadingDesks",
  ]);
  const meta = { ...(stored[PAGE_META_KEY] || {}) };
  const notes = { ...(stored[GENERATED_NOTES_KEY] || {}) };
  const maps = { ...(stored[MINDMAP_KEY] || {}) };
  const personalNotes = { ...(stored[PERSONAL_NOTES_KEY] || {}) };
  const readingDesks = { ...(stored.hkReadingDesks || {}) };
  const entryUpdates = {};
  const keysToRemove = [];
  let mergedExtra = 0;
  let mergedGroups = 0;
  let skipped = 0;

  groups.forEach(({ canonical, pages }) => {
    const urls = pages.map((p) => p.url);
    // 不同版本的筆記或同 ID 標註不可由較新的版本靜默覆蓋。
    const hasConflict = [notes, maps, personalNotes, readingDesks].some((records) =>
      new Set(urls.map((url) => records[url]).filter((value) => value != null).map((value) => JSON.stringify(value))).size > 1
    );
    const entriesById = new Map();
    let conflictingEntry = false;
    pages.forEach((page) => (page.entries || []).forEach((entry) => {
      if (!entry?.id) return;
      const serialized = JSON.stringify(entry);
      if (entriesById.has(entry.id) && entriesById.get(entry.id) !== serialized) conflictingEntry = true;
      entriesById.set(entry.id, serialized);
    }));
    if (hasConflict || conflictingEntry) { skipped++; return; }
    entryUpdates[canonical] = mergeEntryArrays(pages.map((p) => p.entries));
    mergedExtra += pages.length - 1;
    mergedGroups++;

    // meta：title 取第一個非空（已依更新時間排序），tags 取聯集。
    const tagSet = new Set();
    let title;
    let note;
    let mindmap;
    let personalNote;
    let readingDesk;
    pages.forEach((p) => {
      const m = meta[p.url];
      if (m?.title && !title) title = m.title;
      (Array.isArray(m?.tags) ? m.tags : []).forEach((tag) => tagSet.add(tag));
      if (note === undefined && notes[p.url] != null) note = notes[p.url];
      if (mindmap === undefined && maps[p.url] != null) mindmap = maps[p.url];
      if (personalNote === undefined && personalNotes[p.url] != null) personalNote = personalNotes[p.url];
      if (readingDesk === undefined && readingDesks[p.url] != null) readingDesk = readingDesks[p.url];
    });

    // 先清掉群組內所有舊 key 的附屬資料，再把合併結果寫到主頁面。
    urls.forEach((u) => {
      delete meta[u];
      delete notes[u];
      delete maps[u];
      delete personalNotes[u];
      delete readingDesks[u];
      if (u !== canonical) keysToRemove.push(u);
    });
    const newMeta = {};
    if (title) newMeta.title = title;
    if (tagSet.size) newMeta.tags = [...tagSet];
    if (Object.keys(newMeta).length) meta[canonical] = newMeta;
    if (note !== undefined) notes[canonical] = note;
    if (mindmap !== undefined) maps[canonical] = mindmap;
    if (personalNote !== undefined) personalNotes[canonical] = personalNote;
    if (readingDesk !== undefined) readingDesks[canonical] = readingDesk;
  });

  if (!mergedGroups) return { mergedExtra, mergedGroups, skipped };
  await chrome.storage.local.set({
    ...entryUpdates,
    [PAGE_META_KEY]: meta,
    [GENERATED_NOTES_KEY]: notes,
    [MINDMAP_KEY]: maps,
    [PERSONAL_NOTES_KEY]: personalNotes,
  });
  const deskOperations = [...new Set([...Object.keys(stored.hkReadingDesks || {}), ...Object.keys(readingDesks)])].filter(pageKey => JSON.stringify(stored.hkReadingDesks?.[pageKey]) !== JSON.stringify(readingDesks[pageKey])).map(pageKey => ({pageKey,value:readingDesks[pageKey] || null}));
  if (deskOperations.length) await writeDeskBatch(deskOperations);
  if (keysToRemove.length) await chrome.storage.local.remove(keysToRemove);
  return { mergedExtra, mergedGroups, skipped };
};

// 點「整理重複頁面」：先預覽要合併哪些群組，確認後才動手。
const runMergeDuplicates = async () => {
  const groups = findDuplicateGroups();
  if (!groups.length) {
    setStatus(t("manager.mergeNoneFound"));
    return;
  }
  const extra = groups.reduce((sum, g) => sum + g.pages.length - 1, 0);
  const samples = groups.slice(0, 8).map(({ canonical, pages, byTitle }) => {
    const name = getPageDisplayName(canonical);
    const mark = byTitle ? t("manager.mergeByTitleMark") : "";
    return `• ${name}  (${pages.length} → 1)${mark}`;
  });
  const message = [
    t("manager.mergeConfirmIntro", { groups: groups.length, extra }),
    ...samples,
    groups.length > samples.length
      ? t("manager.mergeConfirmMore", { count: groups.length - samples.length })
      : null,
    "",
    t("manager.mergeConfirmHint"),
  ]
    .filter((line) => line !== null)
    .join("\n");
  const ok = await openConfirmDialog({
    title: t("manager.mergeConfirmTitle"),
    message,
    confirmLabel: t("manager.mergeConfirmBtn"),
    cancelLabel: t("manager.btnCancel"),
  });
  if (!ok) return;
  const result = await mergeDuplicateGroups(groups);
  if (detailCurrentPageUrl) closePageDetail();
  state.selected.clear();
  await refreshManager();
  setStatus(
    (result.mergedGroups ? t("manager.statusMerged", { groups: result.mergedGroups, extra: result.mergedExtra }) : "") +
    (result.skipped ? ` ${t("manager.mergeSkipped", { count: result.skipped })}` : "")
  );
};

// 跳到原文：寫入聚焦請求後開分頁，內容腳本載入時會捲動並閃爍該標註。
const openHighlightInPage = async (url, entryId) => {
  try {
    if (entryId) {
      await chrome.storage.local.set({
        hkFocusHighlight: { url, id: entryId, at: Date.now() },
      });
    }
  } catch (error) {
    console.debug("寫入聚焦請求失敗", error);
  }
  chrome.tabs.create({ url });
};

// 刪除單筆標註：優先用 id 比對，沒有 id 才退回索引。
const deleteHighlightEntry = async (url, entry, index) => {
  const stored = await chrome.storage.local.get(url);
  const entries = Array.isArray(stored[url]) ? stored[url] : [];
  const next = entry?.id
    ? entries.filter((item) => item?.id !== entry.id)
    : entries.filter((_, i) => i !== index);
  if (next.length === entries.length) return false;
  if (entry?.id) {
    // 與閱讀頁共用同一個寫入佇列，對應的釘選批註也會一起移除。
    const result = await chrome.runtime.sendMessage({ type: "HK_DELETE_PAGE_HIGHLIGHTS", pageKey: url, ids: [entry.id] });
    if (!result?.success) throw new Error(result?.error || t("manager.statusDeleteFail"));
  } else {
    await chrome.storage.local.set({ [url]: next });
  }
  // 頁面完全沒有內容才整頁清掉；摘要、筆記和便條不能跟著最後一筆劃線消失。
  if (!next.length && !window.HkParsers.pageHasContent(await chrome.storage.local.get(null), url)) await deletePage(url);
  return true;
};

const pageToExportEntry = (page) => ({
  url: page.url,
  title: state.meta[page.url]?.title || "",
  tags: Array.isArray(page.tags) ? page.tags : [],
  entries: page.entries,
  ...(state.readingDesks[page.url] ? { readingDesk: state.readingDesks[page.url] } : {}),
  note: window.HkAutoSync.exportNote(state.notes[page.url]),
  mindmap: state.mindmaps[page.url] || null,
  ...(typeof state.personalNotes[page.url]?.text === "string"
    ? { personalNote: state.personalNotes[page.url].text }
    : {}),
});

const buildExportPayloadForPages = (pages, extra = {}) => ({
  type: "highlight-keeper-bulk",
  version: 2,
  exportedAt: Date.now(),
  ...extra,
  pages: pages.map(pageToExportEntry),
});

const buildFullExportPayload = () => buildExportPayloadForPages(state.pages);

// 觸發瀏覽器下載一個 JSON 檔。
const downloadJson = (payload, filename) => {
  const blob = new Blob([JSON.stringify(payload, null, 2)], {
    type: "application/json",
  });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
};

// ── 分類（依標籤；無標籤→未分類）＋網域 ─────────────────────────
const UNTAGGED_KEY = "__hk_untagged__";

const pageDomain = (url) => {
  try {
    return new URL(url).hostname.replace(/^www\./, "");
  } catch (_e) {
    return "";
  }
};

// 把檔名裡不安全的字（路徑分隔字元、控制字元）換掉，保留中文等可讀字。
const safeFileSlug = (name) =>
  String(name)
    .replace(/[\/\\:*?"<>|\u0000-]+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 60) || "category";

// 目前清單套用搜尋／標籤／網域三個篩選後的頁面集合。
const getFilteredPages = () => {
  let pages = state.pages.filter((page) =>
    matchesSearch(page, state.searchTerm)
  );
  pages = pages.filter((page) => window.HkTagOrganizer.matchesTags(page.tags, [...state.activeTags]));
  if (state.activeDomain) {
    pages = pages.filter((page) => pageDomain(page.url) === state.activeDomain);
  }
  return pages;
};

// 把 bulk 備份的 pages 陣列正規化成 {url,title,tags,entries,note,mindmap}。
// 純解析邏輯共用自 parsers.js（manager.html 已先載入）。
const normalizeBulkPages = (pages) =>
  window.HkParsers ? window.HkParsers.normalizeBulkPages(pages) : [];

const parseGithubBackupPayload = (rawText) => {
  let parsed;
  try {
    parsed = JSON.parse(rawText);
  } catch (_error) {
    throw new Error(t("manager.errGithubBackupInvalid"));
  }
  const pages = Array.isArray(parsed?.pages)
    ? parsed.pages
    : Array.isArray(parsed)
    ? parsed
    : [];
  if (!pages.length) {
    throw new Error(t("manager.errGithubBackupEmpty"));
  }
  const normalized = normalizeBulkPages(pages);
  if (!normalized.length) {
    throw new Error(t("manager.errGithubBackupNoImport"));
  }
  return normalized;
};

const downloadAllPages = async () => {
  await fetchAllPages();
  if (!state.pages.length) {
    setStatus(t("manager.errNoNotesExport"), true);
    return;
  }
  downloadJson(buildFullExportPayload(), "highlight-keeper-all.json");
  setStatus(t("manager.statusAllDownloaded"));
};

// 匯出目前篩選（標籤／網域／關鍵字）後的頁面成單一小檔，方便分享某一類。
const exportFilteredPages = () => {
  const pages = getFilteredPages();
  if (!pages.length) {
    setStatus(t("manager.errNoNotesExport"), true);
    return;
  }
  const selectedTags = [...state.activeTags].map((tag) => tag === UNTAGGED_KEY ? t("manager.filterUntagged") : tag);
  const label = selectedTags.join(" + ") || state.activeDomain || "filtered";
  const payload = buildExportPayloadForPages(pages, {
    category: selectedTags.length ? selectedTags.join(" + ") : null,
    domain: state.activeDomain || null,
  });
  downloadJson(payload, `highlight-keeper-${safeFileSlug(label)}.json`);
  setStatus(t("manager.statusCategoryExported", { count: pages.length }));
};

// 複製單頁筆記成 Markdown（貼到聊天／筆記軟體都可讀）。
const copyPageNotesAsMarkdown = async (page) => {
  try {
    const markdown = window.HkParsers.pageToMarkdown(pageToExportEntry(page), {
      tags: t("notesMd.tags"),
      highlights: t("notesMd.highlights"),
      summary: t("notesMd.summary"),
      context: t("notesMd.context"),
      personalNote: t("notesMd.personalNote"),
      mindmap: t("notesMd.mindmap"),
    });
    await navigator.clipboard.writeText(markdown);
    setStatus(t("manager.statusNotesCopied"));
  } catch (error) {
    console.debug("複製頁面筆記失敗", error);
    setStatus(t("manager.errNotesCopy"), true);
  }
};

// 複製分享連結：預設 fragment（原文網址#hk=…）；太長改 GitHub raw（免 Pages）。
const sharePageLink = async (page) => {
  try {
    const pageEntry = pageToExportEntry(page);
    const fragmentLink = await window.HkShareLink.buildFragmentShareUrl(pageEntry);
    if (fragmentLink) {
      await navigator.clipboard.writeText(fragmentLink);
      setStatus(t("manager.statusLinkCopied"));
      return;
    }
    const settings = getGithubSettingsSnapshot();
    if (window.HkShareLink.validateGithubSettings(settings)) {
      setStatus(t("manager.errLinkTooLong"), true);
      return;
    }
    setStatus(t("manager.statusLinkUploading"), false, { keep: true });
    const rawLink = await window.HkShareLink.commitPageToGithub(settings, pageEntry);
    await navigator.clipboard.writeText(rawLink);
    setStatus(t("manager.statusLinkCopiedGithub"));
  } catch (error) {
    console.debug("複製分享連結失敗", error);
    setStatus(error?.message || t("manager.errLinkShare"), true);
  }
};

// 下載單頁筆記 JSON（給也用 Highlight Keeper 的人「匯入多個 JSON」）。
const downloadSinglePage = (page) => {
  const name = safeFileSlug(
    state.meta[page.url]?.title || getPageDisplayName(page.url)
  );
  downloadJson(buildExportPayloadForPages([page]), `${name}.json`);
  setStatus(t("manager.statusNotesDownloaded"));
};

// 詳情與標籤整理共用：開啟時焦點進視窗、背景不可操作，關閉後回到原本的位置。
let openDialog = null;
const showDialog = (overlay, close) => {
  openDialog = { overlay, close, returnTo: document.activeElement };
  document.querySelector(".hk-manager")?.setAttribute("inert", "");
  overlay.classList.remove("is-hidden");
  overlay.querySelector('[role="dialog"]').focus();
};
const hideDialog = (overlay) => {
  overlay.classList.add("is-hidden");
  if (openDialog?.overlay !== overlay) return;
  const { returnTo } = openDialog;
  openDialog = null;
  document.querySelector(".hk-manager")?.removeAttribute("inert");
  // 清單可能在視窗開啟時重繪過，改找同一頁的新按鈕。
  const target = returnTo?.isConnected ? returnTo : [...document.querySelectorAll(".hk-manager-card-open")]
    .find((button) => button.dataset.url === returnTo?.dataset?.url);
  target?.focus();
};
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !event.isComposing) openDialog?.close();
});

const ensureConfirmOverlay = () => {
  let overlay = document.getElementById(confirmOverlayId);
  if (overlay) return overlay;

  overlay = document.createElement("div");
  overlay.id = confirmOverlayId;
  overlay.className = "hk-manager-confirm is-hidden";
  overlay.setAttribute("role", "dialog");
  overlay.setAttribute("aria-modal", "true");
  overlay.setAttribute("aria-labelledby", "hk-manager-confirm-title");
  overlay.setAttribute("aria-describedby", "hk-manager-confirm-message");

  const backdrop = document.createElement("div");
  backdrop.className = "hk-manager-confirm-backdrop";

  const dialog = document.createElement("div");
  dialog.className = "hk-manager-confirm-dialog";
  dialog.tabIndex = -1;

  const title = document.createElement("h3");
  title.id = "hk-manager-confirm-title";

  const message = document.createElement("p");
  message.id = "hk-manager-confirm-message";
  message.className = "hk-manager-confirm-message";

  const actions = document.createElement("div");
  actions.className = "hk-manager-confirm-actions";

  const cancelBtn = document.createElement("button");
  cancelBtn.type = "button";
  cancelBtn.id = "hk-manager-confirm-cancel";
  cancelBtn.className = "hk-manager-btn hk-manager-btn-ghost";
  cancelBtn.textContent = t("manager.btnCancel");

  const thirdBtn = document.createElement("button");
  thirdBtn.type = "button";
  thirdBtn.id = "hk-manager-confirm-third";
  thirdBtn.className = "hk-manager-btn hk-manager-btn-muted";
  thirdBtn.hidden = true;

  const confirmBtn = document.createElement("button");
  confirmBtn.type = "button";
  confirmBtn.id = "hk-manager-confirm-ok";
  confirmBtn.className = "hk-manager-btn";
  confirmBtn.textContent = t("manager.btnConfirm");

  actions.appendChild(cancelBtn);
  actions.appendChild(thirdBtn);
  actions.appendChild(confirmBtn);

  dialog.appendChild(title);
  dialog.appendChild(message);
  dialog.appendChild(actions);

  overlay.appendChild(backdrop);
  overlay.appendChild(dialog);
  document.body.appendChild(overlay);
  return overlay;
};

// 預設兩鈕回傳 boolean（向後相容）。傳入 thirdLabel 時變三鈕，
// 回傳 "confirm" / "third" / "cancel"。
const openConfirmDialog = ({
  title,
  message,
  confirmLabel,
  cancelLabel,
  thirdLabel,
  danger = false,
}) =>
  new Promise((resolve) => {
    const overlay = ensureConfirmOverlay();
    const titleEl = overlay.querySelector("#hk-manager-confirm-title");
    const messageEl = overlay.querySelector("#hk-manager-confirm-message");
    const confirmBtn = overlay.querySelector("#hk-manager-confirm-ok");
    const cancelBtn = overlay.querySelector("#hk-manager-confirm-cancel");
    const thirdBtn = overlay.querySelector("#hk-manager-confirm-third");
    const backdrop = overlay.querySelector(".hk-manager-confirm-backdrop");

    if (!titleEl || !messageEl || !confirmBtn || !cancelBtn || !backdrop) {
      resolve(thirdLabel ? "cancel" : false);
      return;
    }

    const triState = Boolean(thirdLabel);
    titleEl.textContent = title || t("manager.dialogTitle");
    messageEl.textContent = message || "";
    confirmBtn.textContent = confirmLabel || t("manager.btnConfirm");
    cancelBtn.textContent = cancelLabel || t("manager.btnCancel");
    if (thirdBtn) {
      thirdBtn.hidden = !triState;
      if (triState) thirdBtn.textContent = thirdLabel;
    }

    confirmBtn.classList.toggle("hk-manager-btn-danger", danger);
    const returnTo = document.activeElement;
    const behind = [document.querySelector(".hk-manager"), openDialog?.overlay].filter((node) => node && !node.inert);

    let resolved = false;
    const cleanup = (result) => {
      if (resolved) return;
      resolved = true;
      overlay.classList.add("is-hidden");
      document.removeEventListener("keydown", onKeydown, true);
      behind.forEach((node) => { node.inert = false; });
      confirmBtn.onclick = null;
      cancelBtn.onclick = null;
      if (thirdBtn) thirdBtn.onclick = null;
      backdrop.onclick = null;
      if (returnTo?.isConnected) returnTo.focus();
      resolve(result);
    };

    const cancelValue = triState ? "cancel" : false;
    const onKeydown = (event) => {
      if (event.key !== "Escape" || event.isComposing) return;
      event.stopPropagation(); // 只關確認視窗，不連帶關掉底下的詳情
      cleanup(cancelValue);
    };

    confirmBtn.onclick = () => cleanup(triState ? "confirm" : true);
    cancelBtn.onclick = () => cleanup(cancelValue);
    if (thirdBtn) thirdBtn.onclick = () => cleanup("third");
    backdrop.onclick = () => cleanup(cancelValue);
    document.addEventListener("keydown", onKeydown, true);
    behind.forEach((node) => { node.inert = true; });

    overlay.classList.remove("is-hidden");
    (danger ? cancelBtn : confirmBtn).focus();
  });

const ensureDetailOverlay = () => {
  let overlay = document.getElementById(detailOverlayId);
  if (overlay) return overlay;

  overlay = document.createElement("div");
  overlay.id = detailOverlayId;
  overlay.className = "hk-manager-detail is-hidden";

  const backdrop = document.createElement("div");
  backdrop.className = "hk-manager-detail-backdrop";
  backdrop.addEventListener("click", () => closePageDetail());

  const dialog = document.createElement("div");
  dialog.className = "hk-manager-detail-dialog";
  dialog.tabIndex = -1;
  dialog.setAttribute("role", "dialog");
  dialog.setAttribute("aria-modal", "true");
  dialog.setAttribute("aria-labelledby", "hk-manager-detail-title");

  const header = document.createElement("header");
  header.className = "hk-manager-detail-header";

  const headingWrap = document.createElement("div");
  const titleEl = document.createElement("h3");
  titleEl.id = "hk-manager-detail-title";
  const urlEl = document.createElement("a");
  urlEl.id = "hk-manager-detail-url";
  urlEl.className = "hk-manager-detail-url";
  urlEl.target = "_blank";
  urlEl.rel = "noopener";
  const metaEl = document.createElement("div");
  metaEl.id = "hk-manager-detail-meta";
  metaEl.className = "hk-manager-detail-meta";
  headingWrap.appendChild(titleEl);
  headingWrap.appendChild(urlEl);
  headingWrap.appendChild(metaEl);

  const withCurrentDetailPage = (fn) => {
    const page = state.pages.find((p) => p.url === detailCurrentPageUrl);
    if (page) fn(page);
  };

  const shareLinkDetailBtn = document.createElement("button");
  shareLinkDetailBtn.type = "button";
  shareLinkDetailBtn.className =
    "hk-manager-btn hk-manager-btn-ghost hk-manager-detail-action";
  shareLinkDetailBtn.textContent = t("manager.shareLink");
  shareLinkDetailBtn.title = t("manager.shareLinkTitle");
  shareLinkDetailBtn.addEventListener("click", () =>
    withCurrentDetailPage((page) => sharePageLink(page))
  );

  const copyBtn = document.createElement("button");
  copyBtn.type = "button";
  copyBtn.className =
    "hk-manager-btn hk-manager-btn-ghost hk-manager-detail-action";
  copyBtn.textContent = t("manager.copyNotes");
  copyBtn.title = t("manager.copyNotesTitle");
  copyBtn.addEventListener("click", () =>
    withCurrentDetailPage((page) => copyPageNotesAsMarkdown(page))
  );

  const downloadBtn = document.createElement("button");
  downloadBtn.type = "button";
  downloadBtn.className =
    "hk-manager-btn hk-manager-btn-ghost hk-manager-detail-action";
  downloadBtn.textContent = t("manager.downloadNotes");
  downloadBtn.title = t("manager.downloadNotesTitle");
  downloadBtn.addEventListener("click", () =>
    withCurrentDetailPage((page) => downloadSinglePage(page))
  );

  const closeBtn = document.createElement("button");
  closeBtn.type = "button";
  closeBtn.className = "hk-manager-detail-close";
  closeBtn.textContent = "×";
  closeBtn.addEventListener("click", () => closePageDetail());

  header.appendChild(headingWrap);
  header.appendChild(shareLinkDetailBtn);
  header.appendChild(copyBtn);
  header.appendChild(downloadBtn);
  header.appendChild(closeBtn);

  const body = document.createElement("div");
  body.className = "hk-manager-detail-body";

  const entriesSection = document.createElement("section");
  entriesSection.className = "hk-manager-detail-section hk-manager-detail-section-notes";
  const entriesTitle = document.createElement("h4");
  entriesTitle.textContent = t("manager.notesSection");
  const tagsRow = document.createElement("div");
  tagsRow.className = "hk-manager-detail-tags";
  const tagsLabel = document.createElement("span");
  tagsLabel.textContent = t("manager.tagsLabel");
  const tagsChips = document.createElement("div");
  tagsChips.id = "hk-manager-detail-tags-chips";
  tagsChips.className = "hk-manager-tags-chips";
  const tagsInput = document.createElement("input");
  tagsInput.id = "hk-manager-detail-tags-input";
  tagsInput.className = "hk-manager-input";
  tagsInput.placeholder = t("manager.tagsPlaceholder");
  const tagsButton = document.createElement("button");
  tagsButton.type = "button";
  tagsButton.className = "hk-manager-btn hk-manager-btn-muted";
  tagsButton.textContent = t("manager.applyTags");
  tagsButton.addEventListener("click", () => savePageTagsFromDetail());
  tagsInput.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      savePageTagsFromDetail();
    }
  });
  tagsRow.appendChild(tagsLabel);
  tagsRow.appendChild(tagsChips);
  tagsRow.appendChild(tagsInput);
  tagsRow.appendChild(tagsButton);
  // 既有標籤建議列：點一下直接加到本頁，提高標籤重用率。
  const tagsSuggest = document.createElement("div");
  tagsSuggest.id = "hk-manager-detail-tags-suggest";
  tagsSuggest.className = "hk-manager-detail-tags-suggest";
  const entriesList = document.createElement("div");
  entriesList.id = "hk-manager-detail-entries";
  entriesList.className = "hk-manager-detail-list";
  entriesSection.appendChild(entriesTitle);
  entriesSection.appendChild(tagsRow);
  entriesSection.appendChild(tagsSuggest);
  entriesSection.appendChild(entriesList);

  const aiSection = document.createElement("section");
  aiSection.className = "hk-manager-detail-section hk-manager-detail-section-ai";
  aiSection.id = "hk-manager-detail-ai";
  const aiTitle = document.createElement("h4");
  aiTitle.textContent = t("manager.aiRecord");
  const aiContent = document.createElement("p");
  aiContent.id = "hk-manager-detail-ai-content";
  aiContent.className = "hk-manager-detail-ai";
  aiSection.appendChild(aiTitle);
  aiSection.appendChild(aiContent);

  const mindmapSection = document.createElement("section");
  mindmapSection.className =
    "hk-manager-detail-section hk-manager-detail-section-mindmap";
  mindmapSection.id = "hk-manager-detail-mindmap";
  const mindmapHead = document.createElement("div");
  mindmapHead.className = "hk-manager-detail-mindmap-head";
  const mindmapTitle = document.createElement("h4");
  mindmapTitle.textContent = t("manager.mindmapSection");
  const mindmapCopyBtn = document.createElement("button");
  mindmapCopyBtn.type = "button";
  mindmapCopyBtn.id = "hk-manager-detail-mindmap-copy";
  mindmapCopyBtn.className = "hk-manager-btn hk-manager-btn-muted";
  mindmapCopyBtn.textContent = t("manager.mindmapCopy");
  mindmapHead.appendChild(mindmapTitle);
  mindmapHead.appendChild(mindmapCopyBtn);
  const mindmapContent = document.createElement("pre");
  mindmapContent.id = "hk-manager-detail-mindmap-content";
  mindmapContent.className = "hk-manager-detail-mindmap";
  mindmapSection.appendChild(mindmapHead);
  mindmapSection.appendChild(mindmapContent);

  body.appendChild(entriesSection);
  body.appendChild(aiSection);
  body.appendChild(mindmapSection);

  dialog.appendChild(header);
  dialog.appendChild(body);

  overlay.appendChild(backdrop);
  overlay.appendChild(dialog);
  document.body.appendChild(overlay);
  return overlay;
};

const closePageDetail = () => {
  const overlay = document.getElementById(detailOverlayId);
  if (!overlay) return;
  hideDialog(overlay);
  detailCurrentPageUrl = "";
};

const renderPageDetail = (page) => {
  const overlay = ensureDetailOverlay();
  const titleEl = overlay.querySelector("#hk-manager-detail-title");
  const urlEl = overlay.querySelector("#hk-manager-detail-url");
  const metaEl = overlay.querySelector("#hk-manager-detail-meta");
  const entriesList = overlay.querySelector("#hk-manager-detail-entries");
  const aiContent = overlay.querySelector("#hk-manager-detail-ai-content");
  const aiSection = overlay.querySelector("#hk-manager-detail-ai");
  const tagsChips = overlay.querySelector("#hk-manager-detail-tags-chips");
  const tagsInput = overlay.querySelector("#hk-manager-detail-tags-input");
  if (
    !titleEl ||
    !urlEl ||
    !metaEl ||
    !entriesList ||
    !aiContent ||
    !aiSection ||
    !tagsChips ||
    !tagsInput
  )
    return;

  detailCurrentPageUrl = page.url;
  titleEl.textContent = page.title;
  urlEl.textContent = page.url;
  urlEl.href = page.url;
  metaEl.textContent = t("manager.pageMetaDetail", {
    total: page.total,
    updated: page.updatedAt
      ? new Intl.DateTimeFormat(window.HkI18n.getLang() === "zh" ? "zh-TW" : "en", {
          dateStyle: "medium",
          timeStyle: "short",
        }).format(new Date(page.updatedAt))
      : t("manager.unknownTime"),
  });

  entriesList.innerHTML = "";
  if (!page.entries?.length) {
    const empty = document.createElement("p");
    empty.className = "hk-manager-detail-empty";
    empty.textContent = t("manager.emptyNotes");
    entriesList.appendChild(empty);
  } else {
    page.entries.forEach((entry, index) => {
      const item = document.createElement("article");
      item.className = "hk-manager-detail-item";

      const itemHead = document.createElement("div");
      itemHead.className = "hk-manager-detail-item-head";
      if (entry.color) itemHead.style.setProperty("--item-color", entry.color);
      const text = document.createElement("p");
      text.className = "hk-manager-detail-text";
      text.textContent = entry.text || t("manager.emptyContent");
      itemHead.appendChild(text);
      const jumpBtn = document.createElement("button");
      jumpBtn.type = "button";
      jumpBtn.className = "hk-manager-detail-item-jump";
      jumpBtn.textContent = t("manager.jumpToSource");
      jumpBtn.title = t("manager.jumpToSourceTitle");
      jumpBtn.addEventListener("click", () =>
        openHighlightInPage(page.url, entry.id)
      );
      itemHead.appendChild(jumpBtn);
      const delEntryBtn = document.createElement("button");
      delEntryBtn.type = "button";
      delEntryBtn.className = "hk-manager-detail-item-delete";
      delEntryBtn.textContent = t("manager.deletePage");
      delEntryBtn.title = t("manager.deleteEntryTitle");
      delEntryBtn.addEventListener("click", async () => {
        const ok = await openConfirmDialog({
          title: t("manager.confirmDeleteEntryTitle"), danger: true,
          message: t("manager.confirmDeleteEntry"),
          confirmLabel: t("manager.deletePage"),
          cancelLabel: t("manager.btnCancel"),
        });
        if (!ok) return;
        try {
          await deleteHighlightEntry(page.url, entry, index);
          await fetchAllPages();
          const updated = state.pages.find((p) => p.url === page.url);
          if (updated) renderPageDetail(updated);
          else closePageDetail();
          renderPageList();
          setStatus(t("ai.statusHighlightDeleted"));
        } catch (error) {
          console.debug("刪除標註失敗", error);
          setStatus(t("manager.statusDeleteFail"), true);
        }
      });
      itemHead.appendChild(delEntryBtn);
      item.appendChild(itemHead);

      const trimmedNote = entry.note?.trim();
      if (trimmedNote) {
        const note = document.createElement("p");
        note.className = "hk-manager-detail-note is-clickable";
        window.HkParsers.renderNote(note, trimmedNote, window.HkParsers.breakNoteLines);
        note.setAttribute("title", t("manager.clickToCopyNote"));
        note.addEventListener("click", async () => {
          try {
            await navigator.clipboard.writeText(trimmedNote);
            setStatus(t("manager.statusNoteCopied"));
          } catch (error) {
            console.debug("複製註解失敗", error);
            setStatus(t("manager.errNoteCopy"), true);
          }
        });
        item.appendChild(note);
      }
      entriesList.appendChild(item);
    });
  }

  const sanitizedTags = Array.isArray(page.tags)
    ? Array.from(new Set(page.tags.map((tag) => tag.trim()).filter(Boolean)))
    : [];
  tagsChips.innerHTML = "";
  if (!sanitizedTags.length) {
    const emptyTag = document.createElement("span");
    emptyTag.className = "hk-manager-detail-empty";
    emptyTag.textContent = t("manager.emptyTags");
    tagsChips.appendChild(emptyTag);
  } else {
    sanitizedTags.forEach((tag) => {
      const chip = document.createElement("span");
      chip.className = "hk-manager-tag-chip";
      chip.textContent = tag;
      tagsChips.appendChild(chip);
    });
  }
  tagsInput.value = sanitizedTags.join(", ");

  // 既有標籤建議（依使用頁數排序、排除本頁已有的）：點一下直接加上並儲存。
  const tagsSuggest = overlay.querySelector("#hk-manager-detail-tags-suggest");
  if (tagsSuggest) {
    tagsSuggest.innerHTML = "";
    const counts = new Map();
    state.pages.forEach((p) => {
      (Array.isArray(p.tags) ? p.tags : []).forEach((tg) => {
        const name = String(tg).trim();
        if (name) counts.set(name, (counts.get(name) || 0) + 1);
      });
    });
    const current = new Set(sanitizedTags);
    const suggestions = [...counts.entries()]
      .filter(([name]) => !current.has(name))
      .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
      .slice(0, 15);
    if (suggestions.length) {
      tagsSuggest.style.display = "flex";
      const label = document.createElement("span");
      label.className = "hk-manager-detail-suggest-label";
      label.textContent = t("manager.tagSuggestLabel");
      tagsSuggest.appendChild(label);
      suggestions.forEach(([name, count]) => {
        const chip = document.createElement("button");
        chip.type = "button";
        chip.className = "hk-manager-suggest-chip";
        chip.textContent = `+ ${name}`;
        chip.title = t("manager.tagSuggestTitle", { count });
        chip.addEventListener("click", async () => {
          tagsInput.value = [...sanitizedTags, name].join(", ");
          await savePageTagsFromDetail();
        });
        tagsSuggest.appendChild(chip);
      });
    } else {
      tagsSuggest.style.display = "none";
    }
  }

  const aiNote = state.notes?.[page.url];
  if (aiNote?.context || aiNote?.note) {
    window.HkParsers.renderNote(aiContent, aiNote.context || aiNote.note, window.HkParsers.breakNoteLines, { headings: true });
    aiSection.style.display = "";
  } else {
    aiContent.textContent = t("manager.emptyAiNote");
    aiSection.style.display = "";
  }

  // 心智圖：有大綱才顯示這個區塊
  const mindmapSection = overlay.querySelector("#hk-manager-detail-mindmap");
  const mindmapContent = overlay.querySelector(
    "#hk-manager-detail-mindmap-content"
  );
  const mindmapCopyBtn = overlay.querySelector(
    "#hk-manager-detail-mindmap-copy"
  );
  if (mindmapSection && mindmapContent && mindmapCopyBtn) {
    const outline = state.mindmaps?.[page.url]?.outline?.trim();
    if (outline) {
      mindmapSection.style.display = "";
      mindmapContent.textContent = outline;
      mindmapCopyBtn.disabled = false;
      mindmapCopyBtn.onclick = async () => {
        try {
          await navigator.clipboard.writeText(outline);
          setStatus(t("manager.statusMindmapCopied"));
        } catch (error) {
          console.debug("複製心智圖大綱失敗", error);
          setStatus(t("mindmap.copyFail"), true);
        }
      };
    } else {
      mindmapSection.style.display = "none";
      mindmapContent.textContent = "";
      mindmapCopyBtn.onclick = null;
    }
  }
};

const openPageDetail = (page) => {
  renderPageDetail(page);
  showDialog(ensureDetailOverlay(), closePageDetail);
};

const normalizeTagsInput = (input) => {
  if (!input) return [];
  return Array.from(
    new Set(
      input
        .split(/[,，、\n]+/)
        .map((tag) => tag.trim())
        .filter(Boolean)
    )
  );
};


// ── 標籤整理：改名／併入／刪除，一次套用到所有頁面 ─────────────────
// mapping 的目標已存在＝合併（去重）；空字串＝從所有頁面移除。
const applyTagMapping = async (mapping, describe) => {
  const stored = await chrome.storage.local.get(PAGE_META_KEY);
  const { meta, changes } = window.HkTagOrganizer.remapTags(stored[PAGE_META_KEY] || {}, mapping);
  if (changes.length) await chrome.storage.local.set({ [PAGE_META_KEY]: meta });
  await refreshAfterTagChange();
  showTagNotice(describe(changes.length), changes);
};
const undoTagChange = async (changes) => {
  const stored = await chrome.storage.local.get(PAGE_META_KEY);
  const { meta, restored } = window.HkTagOrganizer.restoreTags(stored[PAGE_META_KEY] || {}, changes);
  if (restored) await chrome.storage.local.set({ [PAGE_META_KEY]: meta });
  await refreshAfterTagChange();
  showTagNotice(t("manager.tagUndone", { count: restored }));
  // 復原按鈕已移除，焦點留在結果訊息上。
  tagManagerOverlayEl.querySelector("#tagNotice").focus();
};
const reportTagError = (error) => {
  console.debug("更新標籤失敗", error);
  setStatus(t("manager.errTagsUpdate"), true);
};
const showTagNotice = (message = "", changes = []) => {
  const notice = ensureTagManagerOverlay().querySelector("#tagNotice");
  notice.replaceChildren(message);
  notice.classList.toggle("is-empty", !message);
  if (!changes.length) return;
  const undo = document.createElement("button");
  undo.type = "button";
  undo.className = "hk-manager-btn hk-manager-btn-ghost";
  undo.textContent = t("desk.undo");
  undo.addEventListener("click", () => {
    undo.disabled = true;
    undoTagChange(changes).catch(reportTagError);
  });
  notice.append(undo);
};
const countTags = () => {
  const counts = new Map();
  state.pages.forEach((page) => (Array.isArray(page.tags) ? page.tags : []).forEach((tag) => {
    const name = String(tag).trim();
    if (name) counts.set(name, (counts.get(name) || 0) + 1);
  }));
  return counts;
};
const listTagCounts = () => [...countTags()].map(([name, count]) => ({ name, count }));

let suggestedMerges = [];
// 使用者對每組建議的選擇，重繪後仍保留。
const groupChoices = new Map();
// 排除過的配對。合併後組成員會變，不記住的話又會預設勾選。
const declinedPairs = new Set();
const tagPair = (a, b) => JSON.stringify([a, b].sort());
const renderTagSuggestions = () => {
  const section = ensureTagManagerOverlay().querySelector("#tagSuggestions");
  const groups = window.HkTagOrganizer.suggestGroups(listTagCounts(), suggestedMerges).map((group) => {
    if (!groupChoices.has(group.key)) {
      const declined = group.tags.some((a) => group.tags.some((b) => declinedPairs.has(tagPair(a.name, b.name))));
      groupChoices.set(group.key, { keep: group.keep, checked: !declined, excluded: new Set() });
    }
    return { ...group, choice: groupChoices.get(group.key) };
  });
  section.hidden = !groups.length;
  section.querySelector("h4").textContent = t("manager.tagSuggestHeading", { count: groups.length });
  const merging = groups.filter(({ choice }) => choice.checked);
  const apply = section.querySelector("#tagSuggestApply");
  apply.textContent = t("manager.tagSuggestApply", { count: merging.length });
  apply.disabled = !merging.length;
  const mapping = new Map(merging.flatMap(({ tags, choice }) => tags
      .filter(({ name }) => name !== choice.keep && !choice.excluded.has(name))
      .map(({ name }) => [name, choice.keep])));
  const total = countTags().size;
  section.querySelector("#tagSuggestResult").textContent = t("manager.tagSuggestResult", { before: total, after: total - mapping.size });
  apply.onclick = async () => {
    apply.disabled = true;
    merging.forEach(({ choice }) => choice.excluded.forEach((name) => declinedPairs.add(tagPair(name, choice.keep))));
    try { await applyTagMapping(mapping, (count) => t("manager.tagAiDone", { count })); }
    catch (error) { reportTagError(error); renderTagSuggestions(); }
  };
  // 重繪會換掉按鈕，把鍵盤焦點放回同一個位置。
  const update = (change, focusKey) => {
    change();
    renderTagSuggestions();
    [...section.querySelectorAll("[data-focus]")].find((node) => node.dataset.focus === focusKey)?.focus();
  };
  section.querySelector("ul").replaceChildren(...groups.map(({ key, tags, choice, broader }) => {
    const row = document.createElement("li");
    const check = document.createElement("input");
    check.type = "checkbox";
    check.checked = choice.checked;
    check.dataset.focus = key;
    check.setAttribute("aria-label", t("manager.tagSuggestInclude", { tag: choice.keep }));
    check.addEventListener("change", () => update(() => { choice.checked = check.checked; }, key));
    const chips = document.createElement("div");
    chips.className = "hk-tag-group";
    chips.setAttribute("role", "group");
    chips.setAttribute("aria-label", t("manager.tagSuggestPick"));
    const active = tags.filter(({ name }) => !choice.excluded.has(name));
    active.forEach(({ name, count }) => {
      const kept = name === choice.keep;
      const chip = document.createElement("button");
      chip.type = "button";
      chip.className = "hk-tag-choice";
      chip.dataset.focus = `${key}:${name}`;
      chip.setAttribute("aria-pressed", String(kept));
      chip.textContent = `${kept ? `${t("manager.tagSuggestKeep")} ` : ""}${name} · ${t("manager.tagMgrPages", { count })}`;
      chip.addEventListener("click", () => update(() => { choice.keep = name; choice.checked = true; }, chip.dataset.focus));
      chips.append(chip);
      if (kept || active.length < 3) return;
      const drop = document.createElement("button");
      drop.type = "button";
      drop.className = "hk-tag-drop";
      drop.textContent = "×";
      drop.title = t("manager.tagSuggestExclude", { tag: name });
      drop.setAttribute("aria-label", drop.title);
      drop.addEventListener("click", () => update(() => choice.excluded.add(name), `${key}:${choice.keep}`));
      chips.append(drop);
    });
    row.classList.toggle("is-off", !choice.checked);
    if (broader) {
      const badge = document.createElement("span");
      badge.className = "hk-tag-badge";
      badge.textContent = t("manager.tagSuggestBroader");
      badge.title = t("manager.tagSuggestBroaderHint");
      chips.append(badge);
    }
    row.append(check, chips);
    return row;
  }));
};

let tagManagerOverlayEl = null;
const selectedManagerTags = new Set();
const ensureTagManagerOverlay = () => {
  if (tagManagerOverlayEl) return tagManagerOverlayEl;
  const overlay = document.createElement("div");
  overlay.className = "hk-manager-detail is-hidden";

  const backdrop = document.createElement("div");
  backdrop.className = "hk-manager-detail-backdrop";
  backdrop.addEventListener("click", () => hideDialog(overlay));

  const dialog = document.createElement("div");
  dialog.className = "hk-manager-detail-dialog hk-manager-tagmgr-dialog";
  dialog.tabIndex = -1;
  dialog.setAttribute("role", "dialog");
  dialog.setAttribute("aria-modal", "true");
  dialog.setAttribute("aria-label", t("manager.tagManager"));

  const header = document.createElement("header");
  header.className = "hk-manager-detail-header";
  const headingWrap = document.createElement("div");
  const titleEl = document.createElement("h3");
  titleEl.textContent = t("manager.tagManager");
  const hintEl = document.createElement("div");
  hintEl.className = "hk-manager-detail-meta";
  hintEl.textContent = t("manager.tagManagerHint");
  headingWrap.appendChild(titleEl);
  headingWrap.appendChild(hintEl);
  const closeBtn = document.createElement("button");
  closeBtn.type = "button";
  closeBtn.className = "hk-manager-detail-close";
  closeBtn.textContent = "×";
  closeBtn.addEventListener("click", () => hideDialog(overlay));
  header.appendChild(headingWrap);
  header.appendChild(closeBtn);

  const body = document.createElement("div");
  body.className = "hk-manager-detail-body";
  const assistant = document.createElement("section");
  assistant.className = "hk-tag-assistant";
  assistant.innerHTML = `<p data-role="hint"></p><button type="button" class="hk-manager-btn" data-role="copy"></button><textarea class="hk-manager-input" rows="3" data-role="reply"></textarea><div data-role="result" role="status"></div>`;
  const copy = assistant.querySelector('[data-role="copy"]');
  const reply = assistant.querySelector('[data-role="reply"]');
  const result = assistant.querySelector('[data-role="result"]');
  assistant.querySelector('[data-role="hint"]').textContent = t("manager.tagAiHint");
  copy.textContent = t("manager.tagAiCopy");
  reply.placeholder = t("manager.tagAiPlaceholder");
  reply.setAttribute("aria-label", t("manager.tagAiPlaceholder"));
  copy.addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(window.HkTagOrganizer.prompt(listTagCounts()));
      result.textContent = t("manager.tagAiCopied");
      reply.focus();
    } catch (_error) { result.textContent = t("manager.tagAiCopyError"); }
  });
  // 貼上就直接列出建議，不用再按一次預覽。
  reply.addEventListener("input", () => {
    suggestedMerges = [];
    result.textContent = "";
    if (reply.value.trim()) {
      try {
        const { merges, skipped } = window.HkTagOrganizer.parse(reply.value, listTagCounts());
        suggestedMerges = merges;
        result.textContent = [
          merges.length ? t("manager.tagAiFound", { count: merges.length }) : t("manager.tagAiEmpty"),
          skipped ? t("manager.tagAiSkipped", { count: skipped }) : "",
        ].filter(Boolean).join(" ");
      } catch (_error) { result.textContent = t("manager.tagAiInvalid"); }
    }
    renderTagSuggestions();
  });
  const assistantDetails = document.createElement("details");
  const assistantSummary = document.createElement("summary");
  assistantSummary.textContent = t("manager.tagAiHeading");
  assistantDetails.append(assistantSummary, assistant);
  assistantDetails.className = "hk-tag-ai";
  const suggestions = document.createElement("section");
  suggestions.id = "tagSuggestions";
  suggestions.innerHTML = `<h4></h4><p></p><ul></ul><p id="tagSuggestResult"></p><button type="button" id="tagSuggestApply" class="hk-manager-btn hk-manager-btn-muted"></button>`;
  suggestions.querySelector("p").textContent = t("manager.tagSuggestHint");
  body.append(assistantDetails, suggestions);
  const tools = document.createElement("div");
  tools.className = "hk-tag-tools";
  tools.innerHTML = `<input type="search" id="tagManagerSearch" class="hk-manager-input"><select id="tagManagerSort" class="hk-manager-sort"><option value="rare"></option><option value="popular"></option><option value="name"></option></select><div id="tagBulkBar" hidden><p id="tagManagerSelected" role="status"></p><input id="tagMergeTarget" class="hk-manager-input" list="hk-manager-tagmgr-datalist"><button type="button" id="tagBulkMerge" class="hk-manager-btn"></button></div>`;
  tools.querySelector("#tagManagerSearch").placeholder = t("manager.findTag");
  tools.querySelector("#tagManagerSearch").setAttribute("aria-label", t("manager.findTag"));
  tools.querySelector("#tagManagerSort").setAttribute("aria-label", t("manager.sortLabel"));
  ["rare", "popular", "name"].forEach((key) => tools.querySelector(`[value="${key}"]`).textContent = t(`manager.tagSort${key}`));
  tools.querySelector("#tagMergeTarget").placeholder = t("manager.mergeTarget");
  tools.querySelector("#tagMergeTarget").setAttribute("aria-label", t("manager.mergeTarget"));
  tools.querySelector("#tagBulkMerge").textContent = t("manager.mergeSelectedTags");
  tools.querySelector("#tagManagerSearch").addEventListener("input", renderTagManagerRows);
  tools.querySelector("#tagManagerSort").addEventListener("change", renderTagManagerRows);
  tools.querySelector("#tagBulkMerge").addEventListener("click", async () => {
    const target = tools.querySelector("#tagMergeTarget").value.trim();
    if (!target || !selectedManagerTags.size) return;
    if (!await openConfirmDialog({ title: t("manager.mergeSelectedTags"), message: t("manager.mergeTagsConfirm", { count: selectedManagerTags.size, target }), confirmLabel: t("manager.tagMgrApply"), cancelLabel: t("manager.btnCancel") })) return;
    try {
      await applyTagMapping(new Map([...selectedManagerTags].filter((tag) => tag !== target).map((tag) => [tag, target])),
        (count) => t("manager.tagAiDone", { count }));
      selectedManagerTags.clear();
      tools.querySelector("#tagMergeTarget").value = "";
      renderTagManagerRows();
    } catch (error) { reportTagError(error); }
  });
  body.appendChild(tools);
  const list = document.createElement("div");
  list.id = "hk-manager-tagmgr-list";
  const datalist = document.createElement("datalist");
  datalist.id = "hk-manager-tagmgr-datalist";
  body.appendChild(list);
  body.appendChild(datalist);

  const notice = document.createElement("div");
  notice.id = "tagNotice";
  notice.tabIndex = -1;
  notice.className = "is-empty";
  notice.setAttribute("role", "status");
  dialog.append(header, notice, body);
  overlay.appendChild(backdrop);
  overlay.appendChild(dialog);
  document.body.appendChild(overlay);
  tagManagerOverlayEl = overlay;
  return overlay;
};

// 重新整理狀態並重繪清單／篩選列／標籤整理視窗。
const refreshAfterTagChange = async () => {
  await fetchAllPages();
  renderTagFilter();
  renderPageList();
  renderTagManagerRows();
};

const renderTagManagerRows = () => {
  const overlay = ensureTagManagerOverlay();
  const list = overlay.querySelector("#hk-manager-tagmgr-list");
  const datalist = overlay.querySelector("#hk-manager-tagmgr-datalist");
  if (!list || !datalist) return;

  renderTagSuggestions();
  const counts = countTags();

  datalist.innerHTML = "";
  [...counts.keys()]
    .sort((a, b) => counts.get(b) - counts.get(a))
    .forEach((name) => {
      const option = document.createElement("option");
      option.value = name;
      datalist.appendChild(option);
    });

  list.innerHTML = "";
  if (!counts.size) {
    const empty = document.createElement("p");
    empty.className = "hk-manager-detail-empty";
    empty.textContent = t("manager.tagMgrEmpty");
    list.appendChild(empty);
    return;
  }

  // 用得少的排前面：一次性標籤正是要清的對象。
  const sorted = [...counts.entries()].sort(
    (a, b) => a[1] - b[1] || a[0].localeCompare(b[0])
  );
  const query = overlay.querySelector("#tagManagerSearch").value;
  const order = overlay.querySelector("#tagManagerSort").value;
  [...selectedManagerTags].forEach((tag) => { if (!counts.has(tag)) selectedManagerTags.delete(tag); });
  const updateBulkBar = () => {
    overlay.querySelector("#tagBulkBar").hidden = !selectedManagerTags.size;
    overlay.querySelector("#tagManagerSelected").textContent = t("manager.selectedTagCount", { count: selectedManagerTags.size });
  };
  updateBulkBar();
  sorted.sort((a, b) => order === "name" ? a[0].localeCompare(b[0]) : order === "popular" ? b[1] - a[1] : a[1] - b[1]);
  const matchingTags = sorted.filter(([name]) => window.HkTagOrganizer.matches(name, query));
  if (!matchingTags.length) { const empty = document.createElement("p"); empty.className = "hk-manager-detail-empty"; empty.textContent = t("manager.tagNoMatch"); list.appendChild(empty); }
  matchingTags.forEach(([name, count]) => {
    const row = document.createElement("div");
    row.className = "hk-manager-tagmgr-row";

    const label = document.createElement("span");
    label.className = "hk-manager-tagmgr-name";
    label.textContent = `${name}（${t("manager.tagMgrPages", { count })}）`;

    const input = document.createElement("input");
    input.className = "hk-manager-input hk-manager-tagmgr-input";
    input.placeholder = t("manager.tagMgrPlaceholder");
    input.setAttribute("aria-label", `${name}：${t("manager.tagMgrPlaceholder")}`);
    input.setAttribute("list", "hk-manager-tagmgr-datalist");

    const applyRename = async () => {
      const target = input.value.trim();
      if (!target || target === name) return;
      try {
        await applyTagMapping(new Map([[name, target]]), (count) => t("manager.statusTagRenamed", { old: name, new: target, count }));
      } catch (error) { reportTagError(error); }
    };

    const applyBtn = document.createElement("button");
    applyBtn.type = "button";
    applyBtn.className = "hk-manager-btn hk-manager-btn-muted";
    applyBtn.textContent = t("manager.tagMgrApply");
    applyBtn.hidden = true;
    applyBtn.addEventListener("click", applyRename);
    input.addEventListener("input", () => { applyBtn.hidden = !input.value.trim() || input.value.trim() === name; });
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        applyRename();
      }
    });

    const deleteBtn = document.createElement("button");
    deleteBtn.type = "button";
    deleteBtn.className = "hk-manager-btn hk-manager-btn-ghost";
    deleteBtn.textContent = t("manager.tagMgrDelete");
    deleteBtn.addEventListener("click", async () => {
      const ok = await openConfirmDialog({
        title: t("manager.tagManager"), danger: true,
        message: t("manager.tagMgrConfirmDelete", { tag: name, count }),
        confirmLabel: t("manager.tagMgrDelete"),
        cancelLabel: t("manager.btnCancel"),
      });
      if (!ok) return;
      try {
        await applyTagMapping(new Map([[name, ""]]), (count) => t("manager.statusTagDeleted", { tag: name, count }));
      } catch (error) { reportTagError(error); }
    });

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = selectedManagerTags.has(name);
    checkbox.setAttribute("aria-label", name);
    checkbox.addEventListener("change", () => {
      if (checkbox.checked) selectedManagerTags.add(name); else selectedManagerTags.delete(name);
      updateBulkBar();
    });
    row.appendChild(checkbox);
    row.appendChild(label);
    row.appendChild(input);
    row.appendChild(applyBtn);
    row.appendChild(deleteBtn);
    list.appendChild(row);
  });
};

const openTagManager = async () => {
  await fetchAllPages();
  const overlay = ensureTagManagerOverlay();
  showTagNotice();
  renderTagManagerRows();
  showDialog(overlay, () => hideDialog(overlay));
};

const savePageTagsInStorage = async (url, tags) => {
  const stored = await chrome.storage.local.get(PAGE_META_KEY);
  const current = stored[PAGE_META_KEY] || {};
  const existing = current[url] || {};
  const normalized = Array.isArray(tags) ? tags : [];
  const next = {
    ...existing,
    tags: normalized,
    updatedAt: Date.now(),
  };
  await chrome.storage.local.set({
    [PAGE_META_KEY]: {
      ...current,
      [url]: next,
    },
  });
};

const savePageTagsFromDetail = async () => {
  if (!detailCurrentPageUrl) return;
  const overlay = ensureDetailOverlay();
  const input = overlay.querySelector("#hk-manager-detail-tags-input");
  const chips = overlay.querySelector("#hk-manager-detail-tags-chips");
  if (!input || !chips) return;
  const tags = normalizeTagsInput(input.value);
  try {
    await savePageTagsInStorage(detailCurrentPageUrl, tags);
    state.meta[detailCurrentPageUrl] = {
      ...(state.meta[detailCurrentPageUrl] || {}),
      tags,
    };
    state.pages = state.pages.map((page) =>
      page.url === detailCurrentPageUrl ? { ...page, tags } : page
    );
    renderPageDetail(
      state.pages.find((page) => page.url === detailCurrentPageUrl) || {
        url: detailCurrentPageUrl,
        title: state.meta[detailCurrentPageUrl]?.title || detailCurrentPageUrl,
        total: 0,
        updatedAt: null,
        entries: [],
        tags,
      }
    );
    renderPageList();
    setStatus(t("manager.statusTagsUpdated"));
  } catch (error) {
    console.debug("更新頁面標籤失敗", error);
    setStatus(t("manager.errTagsUpdate"), true);
  }
};

const decodeBase64ToText = (encoded) => {
  if (!encoded) return "";
  const sanitized = encoded.replace(/\s/g, "");
  const binary = atob(sanitized);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  const decoder = new TextDecoder();
  return decoder.decode(bytes);
};

const { buildRepoApiBase, githubHeaders } = window.HkShareLink;

const buildContentPath = (path) => {
  if (typeof path !== "string") return "";
  return path
    .split("/")
    .map((segment) => segment.trim())
    .filter(Boolean)
    .map((segment) => encodeURIComponent(segment))
    .join("/");
};

const getGithubSettingsSnapshot = () => {
  const token =
    githubTokenInput?.value?.trim() || githubSettings.token?.trim() || "";
  const repo =
    githubRepoInput?.value?.trim() || githubSettings.repo?.trim() || "";
  const branch =
    githubBranchInput?.value?.trim() ||
    githubSettings.branch?.trim() ||
    GITHUB_DEFAULT_SETTINGS.branch;
  const pathInput =
    githubPathInput?.value?.trim() ||
    githubSettings.path?.trim() ||
    GITHUB_DEFAULT_SETTINGS.path;
  const normalizedPath = pathInput.replace(/^\/+/, "");
  return {
    token,
    repo,
    branch: branch || GITHUB_DEFAULT_SETTINGS.branch,
    path: normalizedPath,
  };
};

const validateGithubSettings = (settings) => {
  if (!settings.token) return t("manager.errNoToken");
  if (!settings.repo || !settings.repo.includes("/")) {
    return t("manager.errNoRepo");
  }
  if (!settings.path) return t("manager.errNoPath");
  return null;
};

// 把 GitHub 錯誤回應整理成精簡可行動的訊息。
// 只有「真的回 HTML 整頁」（邊緣在驗證前就擋下）才換成檢查清單；
// JSON 錯誤一律原樣顯示 message 與 errors 細節，方便看出是哪個欄位／權限出問題。
const describeGithubError = (status, errorText) => {
  const raw = (errorText || "").trim();
  if (/^<!?(?:doctype|html)\b/i.test(raw) || /^</.test(raw)) {
    return t("manager.errGithubBadRequest", { status: status || 400 });
  }
  try {
    const json = JSON.parse(raw);
    const parts = [];
    if (json?.message) parts.push(json.message);
    if (Array.isArray(json?.errors) && json.errors.length) {
      const detail = json.errors
        .map((e) =>
          e?.message || [e?.resource, e?.field, e?.code].filter(Boolean).join(" ")
        )
        .filter(Boolean)
        .join("; ");
      if (detail) parts.push(detail);
    }
    if (parts.length) {
      return `${parts.join(" — ")}${status ? `（${status}）` : ""}`;
    }
  } catch (_e) {
    /* 非 JSON，往下走 */
  }
  return raw.slice(0, 300) || `HTTP ${status}`;
};

// commit 共用 share-link.js；失敗時換成筆記總覽的多語系說明。
const commitFilesToGithub = async (settings, files, commitMessage, options) => {
  if (!buildRepoApiBase(settings.repo)) throw new Error(t("manager.errRepoInvalid"));
  try {
    await window.HkShareLink.commitFilesToGithub(settings, files, commitMessage, options);
  } catch (error) {
    if (window.HkShareLink.isEmptyRepoError(error)) {
      error.message = t("manager.syncRepoEmpty");
    } else if (typeof error?.responseText === "string") {
      error.message = describeGithubError(error.status, error.responseText);
    }
    throw error;
  }
};

// 取設定路徑的資料夾（dirname）與檔名，分類檔／索引就放這個資料夾底下。
const githubDir = (path) => {
  const parts = String(path || "").split("/").filter(Boolean);
  parts.pop();
  return parts.join("/");
};
const joinPath = (dir, rel) => (dir ? `${dir}/${rel}` : rel);

// 分類檔的組法與自動同步共用，檔名和內容才會一致。
const buildCategorizedFiles = (settings, payload) =>
  window.HkAutoSync.buildCategorizedFiles(settings, payload);

const fetchGithubBackupContent = async (settings, overridePath, ref) => {
  const repoBase = buildRepoApiBase(settings.repo);
  if (!repoBase) throw new Error(t("manager.errRepoInvalid"));
  const encodedPath = buildContentPath(overridePath || settings.path);
  const url = `${repoBase}/contents/${encodedPath}?ref=${encodeURIComponent(
    ref ?? settings.branch
  )}`;
  const response = await fetch(url, { headers: githubHeaders(settings.token) });
  if (response.status === 404) {
    const error = new Error(t("manager.errGithubNotFound"));
    error.code = "backup-not-found";
    throw error;
  }
  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(describeGithubError(response.status, errorText));
  }
  const json = await response.json();
  if (Array.isArray(json)) {
    throw new Error(t("manager.errGithubPathIsDir"));
  }
  if (json?.content) {
    return decodeBase64ToText(json.content);
  }
  if (!ref && json?.download_url) {
    const rawResponse = await fetch(json.download_url, {
      headers: githubHeaders(settings.token),
    });
    if (!rawResponse.ok) {
      const errorText = await rawResponse.text();
      throw new Error(describeGithubError(rawResponse.status, errorText));
    }
    return await rawResponse.text();
  }
  if (json?.sha) {
    const blobResponse = await fetch(`${repoBase}/git/blobs/${encodeURIComponent(json.sha)}`, {
      headers: githubHeaders(settings.token),
    });
    if (!blobResponse.ok) {
      const errorText = await blobResponse.text();
      throw new Error(t("manager.githubReadFail", { error: errorText }));
    }
    const blob = await blobResponse.json();
    if (!blob?.content) {
      throw new Error(t("manager.errGithubEmpty"));
    }
    return decodeBase64ToText(blob.content);
  }
  throw new Error(t("manager.errGithubEmpty"));
};

const readGithubUploadBase = async (settings) => {
  const repoBase = buildRepoApiBase(settings.repo);
  if (!repoBase) throw new Error(t("manager.errRepoInvalid"));
  let branch;
  try {
    branch = await window.HkShareLink.githubApiRequest(repoBase, `/git/ref/heads/${encodeURIComponent(settings.branch)}`, settings.token);
  } catch (error) {
    if (error?.status === 404) return { parentSha: null, remotePages: [] };
    throw error;
  }
  const parentSha = branch?.object?.sha;
  if (typeof parentSha !== "string" || !parentSha) throw new Error(t("manager.errGithubBackupInvalid"));
  let remoteText;
  try {
    remoteText = await fetchGithubBackupContent(settings, undefined, parentSha);
  } catch (error) {
    if (error?.code === "backup-not-found") return { parentSha, remotePages: [] };
    throw error;
  }
  try {
    return { parentSha, remotePages: window.HkAutoSync.parseRemotePages(remoteText) };
  } catch (_error) {
    throw new Error(t("manager.errGithubBackupInvalid"));
  }
};

const uploadHighlightsToGithub = async () => {
  const settings = getGithubSettingsSnapshot();
  const validationError = validateGithubSettings(settings);
  if (validationError) {
    setGithubStatus(validationError, true);
    return;
  }
  setGithubActionsDisabled(true);
  setGithubStatus(t("manager.statusUploading"));
  try {
    await fetchAllPages();
    if (!state.pages.length) {
      throw new Error(t("manager.errNoNotesUpload"));
    }
    let payload = buildFullExportPayload();

    // 先看遠端現況：若遠端有本機沒有的頁面（多半是另一台裝置存的），
    // 盲目上傳會把它們洗掉 → 讓使用者選「合併／覆蓋／取消」。
    const { parentSha, remotePages } = await readGithubUploadBase(settings);
    if (remotePages.length) {
      const localUrls = new Set(payload.pages.map((p) => p.url));
      const remoteOnly = remotePages.filter((p) => !localUrls.has(p.url));
      if (remoteOnly.length) {
        const samples = remoteOnly
          .slice(0, 3)
          .map((p) => `- ${getPageDisplayName(p.url)}`);
        const choice = await openConfirmDialog({
          title: t("manager.uploadConflictTitle"),
          message: [
            t("manager.uploadConflictIntro", { count: remoteOnly.length }),
            ...samples,
            remoteOnly.length > samples.length ? "…" : null,
            t("manager.uploadConflictAsk"),
          ]
            .filter(Boolean)
            .join("\n"),
          confirmLabel: t("manager.uploadConflictMerge"),
          thirdLabel: t("manager.uploadConflictOverwrite"),
          cancelLabel: t("manager.btnCancel"),
        });
        if (choice === "cancel") {
          setGithubStatus(t("manager.uploadCancelled"));
          return;
        }
        if (choice === "confirm") {
          // 合併：把遠端獨有頁面併進上傳內容，避免刪掉另一台裝置的資料
          payload = { ...payload, pages: [...payload.pages, ...remoteOnly] };
        }
        // choice === "third" → 直接覆蓋，payload 維持本機版本
      }
    }

    // 一次 commit：完整備份 + 各分類檔 + index.json（依標籤分類）。
    const { files, index } = buildCategorizedFiles(settings, payload);
    await commitFilesToGithub(
      settings,
      files,
      `backup: highlight-keeper（${index.categories.length} 類 / ${index.totalPages} 頁）`,
      { parentSha }
    );
    setGithubStatus(
      t("manager.statusUploadedCategorized", {
        categories: index.categories.length,
        pages: index.totalPages,
      })
    );
    githubSettings = { ...githubSettings, ...settings };
    persistGithubSettings(githubSettings);
  } catch (error) {
    setGithubStatus(error?.message || t("manager.errUpload"), true);
  } finally {
    setGithubActionsDisabled(false);
  }
};

// 匯入時把整頁換成備份版本：備份沒有的欄位（摘要、心智圖、筆記、工作桌）也要清掉，
// 否則「覆蓋本機版本」後本機仍殘留舊資料，下次匯入又被判定為不同。
const applyImportedPageExtras = async (pages) => {
  if (!pages.length) return;
  const stored = await chrome.storage.local.get([PAGE_META_KEY, GENERATED_NOTES_KEY, MINDMAP_KEY, PERSONAL_NOTES_KEY, "hkReadingDesks"]);
  const meta = { ...(stored[PAGE_META_KEY] || {}) };
  const notes = { ...(stored[GENERATED_NOTES_KEY] || {}) };
  const maps = { ...(stored[MINDMAP_KEY] || {}) };
  const personal = { ...(stored[PERSONAL_NOTES_KEY] || {}) };
  const deskOperations = [];
  const now = Date.now();
  pages.forEach((page) => {
    const tags = Array.isArray(page.tags) ? page.tags : [];
    if (page.title || tags.length || meta[page.url]) {
      meta[page.url] = { ...(meta[page.url] || {}), title: page.title || meta[page.url]?.title || "", tags, updatedAt: now };
    }
    if (page.note) notes[page.url] = page.note; else delete notes[page.url];
    if (page.mindmap) maps[page.url] = page.mindmap; else delete maps[page.url];
    if (typeof page.personalNote === "string") personal[page.url] = { text: page.personalNote, updatedAt: now };
    else delete personal[page.url];
    if (page.readingDesk) deskOperations.push({ pageKey: page.url, value: page.readingDesk });
    else if (stored.hkReadingDesks?.[page.url]) deskOperations.push({ pageKey: page.url, value: null });
  });
  await chrome.storage.local.set({
    [PAGE_META_KEY]: meta,
    [GENERATED_NOTES_KEY]: notes,
    [MINDMAP_KEY]: maps,
    [PERSONAL_NOTES_KEY]: personal,
  });
  await writeDeskBatch(deskOperations);
};

// 本機與備份是否為同一份內容；工作桌先正規化，與寫入時的格式一致。
const deskCardsJson = (desk) => JSON.stringify(desk ? (window.HkReadingDesk?.normalize(desk).cards ?? desk.cards ?? []) : []);
const isSameAsLocal = (existing, page) => {
  const same = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
  const localMeta = existing[PAGE_META_KEY]?.[page.url] || {};
  return same(existing[page.url] || [], page.entries || []) &&
    same(localMeta.tags || [], page.tags || []) &&
    (!page.title || localMeta.title === page.title) &&
    same(window.HkAutoSync.exportNote(existing[GENERATED_NOTES_KEY]?.[page.url]), window.HkAutoSync.exportNote(page.note)) &&
    same(existing[MINDMAP_KEY]?.[page.url] || null, page.mindmap || null) &&
    (existing[PERSONAL_NOTES_KEY]?.[page.url]?.text || "") === (page.personalNote || "") &&
    deskCardsJson(existing.hkReadingDesks?.[page.url]) === deskCardsJson(page.readingDesk);
};

const applyGithubBackupPages = async (pages) => {
  if (!Array.isArray(pages) || !pages.length) {
    setGithubStatus(t("manager.errGithubNoPages"), true);
    return;
  }
  await fetchAllPages();
  const seen = new Set();
  const uniquePages = pages.filter((page) => {
    if (seen.has(page.url)) return false;
    seen.add(page.url);
    return true;
  });
  const urls = uniquePages.map((page) => page.url);
  const existing = await chrome.storage.local.get([
    ...urls,
    PAGE_META_KEY,
    GENERATED_NOTES_KEY,
    MINDMAP_KEY,
    PERSONAL_NOTES_KEY,
    "hkReadingDesks",
  ]);
  const overlapping = uniquePages.filter((page) => hasLocalPageData(existing, page.url));
  const identical = overlapping.filter((page) => isSameAsLocal(existing, page));
  const changed = overlapping.filter(
    (page) => !identical.includes(page)
  );
  const changedUrls = changed.map((page) => page.url);
  const identicalUrls = identical.map((page) => page.url);
  let pagesToImport = uniquePages.filter((page) => !identicalUrls.includes(page.url));
  let overwrittenCount = changed.length;
  if (changed.length) {
    const samples = changedUrls.slice(0, 3).map((url) => `- ${getPageDisplayName(url)}`);
    const confirmMessage = [
      t("manager.importConflictIntro", { count: changed.length }),
      ...samples,
      changed.length > samples.length ? "..." : null,
      t("manager.importConflictAsk"),
      t("manager.importConflictHint"),
    ]
      .filter(Boolean)
      .join("\n");
    const shouldOverride = await openConfirmDialog({
      title: t("manager.confirmImportTitle"),
      message: confirmMessage,
      confirmLabel: t("manager.confirmImportOverwrite"),
      cancelLabel: t("manager.confirmImportNewOnly"),
    });
    if (!shouldOverride) {
      pagesToImport = pagesToImport.filter((page) => !changedUrls.includes(page.url));
      overwrittenCount = 0;
    }
  }
  if (!pagesToImport.length) {
    if (identical.length) {
      setGithubStatus(t("manager.statusAlreadyLatest"));
    } else {
      setGithubStatus(t("manager.statusImportCancelled"));
    }
    return;
  }
  const updates = Object.fromEntries(
    pagesToImport.map((page) => [page.url, page.entries])
  );
  await chrome.storage.local.set(updates);
  await applyImportedPageExtras(pagesToImport);
  const importedCount = pagesToImport.length;
  const skippedOverlap = overlapping.length - overwrittenCount;
  const statusParts = [
    t("manager.statusGithubImported", { count: importedCount }),
    overwrittenCount ? t("manager.statusOverwritten", { count: overwrittenCount }) : null,
    skippedOverlap > 0 ? t("manager.statusKeptLocal", { count: skippedOverlap }) : null,
  ].filter(Boolean);
  setGithubStatus(statusParts.join("，"));
  await refreshManager();
};

/* ── 自動同步 ─────────────────────────────────────── */
const autoSyncEnabledInput = document.getElementById("autoSyncEnabled");
const autoSyncMinutesInput = document.getElementById("autoSyncMinutes");
const autoSyncNowBtn = document.getElementById("autoSyncNowBtn");
const autoSyncStatusEl = document.getElementById("autoSyncStatus");
const autoSyncConflictsEl = document.getElementById("autoSyncConflicts");

const AUTO_SYNC_CONFLICT_LABELS = {
  "both-changed": "manager.syncKindBoth",
  "local-deleted": "manager.syncKindLocalDeleted",
  "remote-deleted": "manager.syncKindRemoteDeleted",
  "mass-delete": "manager.syncKindMassDelete",
};

const autoSyncStatusText = (syncState) => {
  if (syncState.status === "error") {
    if (["network-error","network-timeout"].includes(syncState.errorCode)) return syncState.errorOperation?t("manager.syncStepFailed",{step:syncState.errorOperation}):t("manager.syncNetworkError");
    if (syncState.errorCode === "remote-moved") return t("manager.syncRetryNext");
    if (syncState.errorCode === "remote-invalid") return t("manager.syncRemoteInvalid");
    if (syncState.errorCode === "repo-empty") return t("manager.syncRepoEmpty");
    if (!syncState.errorMessage) return t("manager.syncNeedSettings");
    return t("manager.syncFailed", { error: syncState.errorMessage });
  }
  if (!syncState.lastRunAt) return "";
  const time = new Date(syncState.lastRunAt).toLocaleTimeString();
  const conflicts = syncState.conflicts?.length || 0;
  const moved = (syncState.pulled || 0) + (syncState.pushed || 0) + (syncState.deleted || 0);
  const summary = moved
    ? t("manager.syncChanged", { pulled: syncState.pulled || 0, pushed: syncState.pushed || 0, deleted: syncState.deleted || 0 })
    : t("manager.syncNoChange");
  return [t("manager.syncLastRun", { time }), summary, conflicts ? t("manager.syncConflictCount", { count: conflicts }) : ""]
    .filter(Boolean)
    .join(" · ");
};

const resolveAutoSyncConflicts = async (choices, target) => {
  autoSyncConflictsEl.querySelectorAll("button").forEach((btn) => { btn.disabled = true; });
  try {
    await chrome.runtime.sendMessage({ type: "HK_SYNC_RESOLVE", choices, target });
    await refreshManager();
  } catch (error) {
    if (autoSyncStatusEl) autoSyncStatusEl.textContent = t("manager.syncFailed", { error: error?.message || "" });
  }
  renderAutoSyncState();
};

const makeConflictButton = (label, onClick) => {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "hk-manager-btn hk-manager-btn-ghost";
  button.textContent = label;
  button.addEventListener("click", onClick);
  return button;
};

const renderAutoSyncConflicts = (conflicts, target) => {
  autoSyncConflictsEl.replaceChildren();
  autoSyncConflictsEl.hidden = !conflicts.length;
  if (!conflicts.length) return;
  const choose = (choice) => Object.fromEntries(conflicts.map((item) => [item.url, choice]));
  const head = document.createElement("div");
  head.className = "hk-manager-autosync-conflict-head";
  const intro = document.createElement("p");
  intro.textContent = t("manager.syncConflictIntro", { count: conflicts.length });
  head.append(
    intro,
    makeConflictButton(t("manager.syncAllLocal"), async () => {
      const ok = await openConfirmDialog({
        title: t("manager.syncAllLocal"),
        message: t("manager.syncAllLocalConfirm", { count: conflicts.length }),
        confirmLabel: t("manager.syncAllLocal"),
        cancelLabel: t("manager.btnCancel"),
      });
      if (ok) resolveAutoSyncConflicts(choose("local"), target);
    }),
    makeConflictButton(t("manager.syncAllRemote"), async () => {
      const ok = await openConfirmDialog({
        title: t("manager.syncAllRemote"),
        message: t("manager.syncAllRemoteConfirm", { count: conflicts.length }),
        confirmLabel: t("manager.syncAllRemote"),
        cancelLabel: t("manager.btnCancel"),
      });
      if (ok) resolveAutoSyncConflicts(choose("remote"), target);
    })
  );
  autoSyncConflictsEl.appendChild(head);
  conflicts.forEach((item) => {
    const row = document.createElement("div");
    row.className = "hk-manager-autosync-conflict";
    const info = document.createElement("div");
    info.className = "hk-manager-autosync-conflict-info";
    const name = document.createElement("a");
    name.href = item.url;
    name.target = "_blank";
    name.rel = "noopener";
    name.textContent = state.meta[item.url]?.title || getPageDisplayName(item.url);
    const kind = document.createElement("span");
    kind.textContent = t(AUTO_SYNC_CONFLICT_LABELS[item.kind] || "manager.syncKindBoth");
    info.append(name, kind);
    row.append(
      info,
      makeConflictButton(t("manager.syncUseLocal"), () => resolveAutoSyncConflicts({ [item.url]: "local" }, target)),
      makeConflictButton(t("manager.syncUseRemote"), () => resolveAutoSyncConflicts({ [item.url]: "remote" }, target))
    );
    autoSyncConflictsEl.appendChild(row);
  });
};

const renderAutoSyncState = async () => {
  if (!autoSyncStatusEl || !autoSyncConflictsEl) return;
  const syncState = await window.HkAutoSync.readState();
  if(syncState.status==="error"&&!githubStatusEl?.classList.contains("is-error"))setGithubStatus("");
  autoSyncStatusEl.textContent = autoSyncStatusText(syncState);
  autoSyncStatusEl.classList.toggle(
    "is-error",
    syncState.status === "error" && syncState.errorCode !== "remote-moved"
  );
  renderAutoSyncConflicts(syncState.conflicts || [], syncState.target);
};

const runAutoSyncNow = async () => {
  autoSyncNowBtn.disabled = true;
  setGithubStatus("");
  autoSyncStatusEl.textContent = t("manager.syncRunning");
  autoSyncStatusEl.classList.remove("is-error");
  try {
    const result = await chrome.runtime.sendMessage({ type: "HK_SYNC_NOW" });
    if (result?.status === "busy") {
      autoSyncStatusEl.textContent = t("manager.syncBusy");
      return;
    }
    if (result?.status === "error" && result.errorMessage && !result.lastRunAt) {
      throw new Error(result.errorMessage);
    }
    await refreshManager();
    await renderAutoSyncState();
  } catch (error) {
    console.debug("立即同步失敗", error);
    autoSyncStatusEl.textContent = t("manager.syncFailed", { error: error?.message || "" });
    autoSyncStatusEl.classList.add("is-error");
  } finally {
    autoSyncNowBtn.disabled = false;
  }
};

const initAutoSyncUi = () => {
  if (!autoSyncEnabledInput || !autoSyncMinutesInput || !autoSyncNowBtn) return;
  const { DEFAULT_MINUTES, clampMinutes, STATE_KEY } = window.HkAutoSync;
  const applyFields = () => {
    autoSyncEnabledInput.checked = Boolean(githubSettings.autoSync);
    autoSyncMinutesInput.value = clampMinutes(githubSettings.autoSyncMinutes ?? DEFAULT_MINUTES);
  };
  loadGithubSettings().then(applyFields);
  autoSyncEnabledInput.addEventListener("change", async (event) => {
    const enabled = event.target.checked;
    await persistGithubSettings({
      ...getGithubSettingsSnapshot(),
      autoSync: enabled,
      autoSyncMinutes: clampMinutes(autoSyncMinutesInput.value),
    });
    if (enabled) runAutoSyncNow();
  });
  autoSyncMinutesInput.addEventListener("change", (event) => {
    const minutes = clampMinutes(event.target.value);
    event.target.value = minutes;
    persistGithubSettings({ autoSyncMinutes: minutes });
  });
  autoSyncNowBtn.addEventListener("click", async () => {
    await persistGithubSettings(getGithubSettingsSnapshot());
    runAutoSyncNow();
  });
  chrome.storage.onChanged.addListener((changes, area) => {
    if (area === "local" && (changes[STATE_KEY] || changes[GITHUB_SETTINGS_KEY])) renderAutoSyncState();
  });
  window.HkI18n?.onLangChange?.(renderAutoSyncState);
  renderAutoSyncState();
};

const downloadHighlightsFromGithub = async () => {
  const settings = getGithubSettingsSnapshot();
  const validationError = validateGithubSettings(settings);
  if (validationError) {
    setGithubStatus(validationError, true);
    return;
  }
  setGithubActionsDisabled(true);
  setGithubStatus(t("manager.statusDownloading"));
  try {
    const content = await fetchGithubBackupContent(settings);
    const pages = parseGithubBackupPayload(content);
    await applyGithubBackupPages(pages);
    githubSettings = { ...githubSettings, ...settings };
    persistGithubSettings(githubSettings);
  } catch (error) {
    setGithubStatus(error?.message || t("manager.errDownload"), true);
  } finally {
    setGithubActionsDisabled(false);
  }
};

// 讀 GitHub 上的 index.json（分類索引）。沒有就回 null（代表還沒上傳過分類版）。
const fetchGithubIndex = async (settings) => {
  try {
    const text = await fetchGithubBackupContent(settings, window.HkAutoSync.categoryIndexPath(settings.path));
    const parsed = JSON.parse(text);
    if (Array.isArray(parsed?.categories)) return parsed;
  } catch (_e) {
    /* 沒有 index 或讀取失敗 → 當作沒有分類版 */
  }
  return null;
};

// 下載並匯入單一分類檔。
const importGithubCategory = async (settings, category) => {
  const dir = githubDir(settings.path);
  setGithubStatus(t("manager.statusDownloading"));
  try {
    const content = await fetchGithubBackupContent(
      settings,
      joinPath(dir, category.file)
    );
    const pages = parseGithubBackupPayload(content);
    await applyGithubBackupPages(pages);
  } catch (error) {
    setGithubStatus(error?.message || t("manager.errDownload"), true);
  }
};

// 把分類索引畫成清單，點一類就下載＋匯入該類（快速導引開啟）。
const renderGithubCategoryList = (settings, index) => {
  if (!githubCategoryListEl) return;
  githubCategoryListEl.innerHTML = "";
  if (!index || !index.categories.length) {
    githubCategoryListEl.style.display = "none";
    return;
  }
  githubCategoryListEl.style.display = "flex";
  const heading = document.createElement("div");
  heading.className = "hk-manager-meta";
  heading.textContent = t("manager.githubPickCategory");
  githubCategoryListEl.appendChild(heading);
  index.categories.forEach((cat) => {
    const label = cat.untagged || !cat.tag ? t("manager.filterUntagged") : cat.tag;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "hk-manager-filter-chip";
    btn.textContent = `${label}（${cat.pageCount || 0}）`;
    btn.addEventListener("click", async () => {
      setGithubActionsDisabled(true);
      try {
        await importGithubCategory(settings, cat);
      } finally {
        setGithubActionsDisabled(false);
      }
    });
    githubCategoryListEl.appendChild(btn);
  });
};

// 「分類下載」：讀 index → 列出分類清單讓你挑一類載入。
const browseGithubCategories = async () => {
  const settings = getGithubSettingsSnapshot();
  const validationError = validateGithubSettings(settings);
  if (validationError) {
    setGithubStatus(validationError, true);
    return;
  }
  setGithubActionsDisabled(true);
  setGithubStatus(t("manager.statusDownloading"));
  try {
    const index = await fetchGithubIndex(settings);
    if (!index) {
      setGithubStatus(t("manager.errGithubNoIndex"), true);
      renderGithubCategoryList(settings, null);
      return;
    }
    renderGithubCategoryList(settings, index);
    setGithubStatus(
      t("manager.statusGithubCategories", { count: index.categories.length })
    );
    githubSettings = { ...githubSettings, ...settings };
    persistGithubSettings(githubSettings);
  } catch (error) {
    setGithubStatus(error?.message || t("manager.errDownload"), true);
  } finally {
    setGithubActionsDisabled(false);
  }
};

const importMultipleFiles = async (files) => {
  if (!files?.length) return;
  setStatus(t("manager.statusParsing"), false, { keep: true });
  const texts = await Promise.all(Array.from(files).map((file) => file.text()));

  // 兩種格式並存：bulk（{pages:[...]}，含摘要/心智圖/標籤）與舊的單筆標註陣列。
  const bulkByUrl = new Map();
  const looseEntries = [];
  texts.forEach((text) => {
    let parsed = null;
    try {
      parsed = JSON.parse(text);
    } catch (_error) {
      return;
    }
    if (Array.isArray(parsed?.pages)) {
      normalizeBulkPages(parsed.pages).forEach((page) => {
        if (!bulkByUrl.has(page.url)) bulkByUrl.set(page.url, page);
      });
    } else {
      const arr = Array.isArray(parsed)
        ? parsed
        : Array.isArray(parsed?.entries)
        ? parsed.entries
        : parsed && typeof parsed === "object"
        ? [parsed]
        : [];
      looseEntries.push(...arr);
    }
  });

  // 單筆標註：正規化後分組成頁面（無摘要/心智圖）；bulk 已涵蓋的頁面就略過。
  const looseByUrl = new Map();
  looseEntries
    .map((entry, index) => normalizeImportedHighlightEntry(entry, index))
    .filter(Boolean)
    .forEach((entry) => {
      if (bulkByUrl.has(entry.url)) return;
      if (!looseByUrl.has(entry.url)) {
        looseByUrl.set(entry.url, {
          url: entry.url,
          title: entry.title || "",
          tags: [],
          entries: [],
          note: null,
          mindmap: null,
        });
      }
      looseByUrl.get(entry.url).entries.push(entry);
    });

  const candidatePages = [...bulkByUrl.values(), ...looseByUrl.values()];
  if (!candidatePages.length) {
    setStatus(t("manager.errNoImport"), true);
    return;
  }

  const existing = await chrome.storage.local.get([
    ...candidatePages.map((p) => p.url),
    PAGE_META_KEY,
    GENERATED_NOTES_KEY,
    MINDMAP_KEY,
    PERSONAL_NOTES_KEY,
    "hkReadingDesks",
  ]);
  const toImport = [];
  const skipped = [];
  candidatePages.forEach((page) => {
    if (hasLocalPageData(existing, page.url)) {
      skipped.push(page.url);
      return;
    }
    toImport.push(page);
  });
  if (!toImport.length) {
    setStatus(t("manager.errAllExist"), true);
    return;
  }

  const updates = Object.fromEntries(
    toImport.map((page) => [
      page.url,
      page.entries.map(({ title, ...rest }) => rest),
    ])
  );
  await chrome.storage.local.set(updates);
  await applyImportedPageExtras(toImport);
  setStatus(
    t("manager.statusImportPartial", { imported: toImport.length, skipped: skipped.length })
  );
  await refreshManager();
};

const initI18n = async () => {
  if (!HkI18n) return;
  await HkI18n.initI18n();
  HkI18n.applyDOMTranslations();
  if (langSelect) {
    langSelect.value = HkI18n.getLang();
    langSelect.addEventListener("change", (event) => {
      HkI18n.setLang(event.target.value);
    });
  }
  HkI18n.onLangChange(() => {
    HkI18n.applyDOMTranslations();
    if (langSelect) langSelect.value = HkI18n.getLang();
    renderPageList();
    if (detailCurrentPageUrl) {
      const page = state.pages.find((p) => p.url === detailCurrentPageUrl);
      if (page) renderPageDetail(page);
    }
  });
};

const init = async () => {
  await initI18n();
  refreshManager().catch((error) => {
    console.debug("載入筆記失敗", error);
    setStatus(t("manager.errLoadNotes"), true);
  });
  downloadBtn?.addEventListener("click", () => {
    downloadAllPages().catch((error) => {
      console.debug("下載全部筆記失敗", error);
      setStatus(error?.message || t("manager.errDownload"), true);
    });
  });
  importInput?.addEventListener("change", (event) => {
    importMultipleFiles(event.target.files).catch((error) => {
      console.debug(t("manager.errImport"), error);
      setStatus(error?.message || t("manager.errImport"), true);
    });
    event.target.value = "";
  });
  mergeBtn?.addEventListener("click", () => {
    runMergeDuplicates().catch((error) => {
      console.debug("整理重複頁面失敗", error);
      setStatus(error?.message || t("manager.statusDeleteFail"), true);
    });
  });
  tagManagerBtn?.addEventListener("click", () => {
    openTagManager().catch((error) => {
      console.debug("開啟標籤整理失敗", error);
      setStatus(error?.message || t("manager.errTagsUpdate"), true);
    });
  });
  closeBtn?.addEventListener("click", () => {
    window.close();
  });
  let searchDebounce = null;
  searchInput?.addEventListener("input", (event) => {
    state.searchTerm = event.target.value ?? "";
    if (searchDebounce) clearTimeout(searchDebounce);
    searchDebounce = setTimeout(() => renderPageList(), 150);
  });
  sortSelect?.addEventListener("change", (event) => {
    state.sortBy = event.target.value || "updated";
    renderPageList();
  });
  domainFilterEl?.addEventListener("change", (event) => {
    state.activeDomain = event.target.value || "";
    renderPageList();
  });
  categoryExportBtn?.addEventListener("click", () => exportFilteredPages());
  bindGithubInput(githubTokenInput, "token");
  bindGithubInput(githubRepoInput, "repo");
  bindGithubInput(githubBranchInput, "branch");
  bindGithubInput(githubPathInput, "path");
  initAutoSyncUi();
  githubDownloadBtn?.addEventListener("click", () => {
    downloadHighlightsFromGithub();
  });
  githubBrowseBtn?.addEventListener("click", () => {
    browseGithubCategories();
  });
  githubUploadBtn?.addEventListener("click", () => {
    uploadHighlightsToGithub();
  });
  loadGithubSettings().catch((error) => {
    console.debug("初始化 GitHub 設定失敗", error);
  });
};

init();

document.getElementById("clearFiltersBtn")?.addEventListener("click", () => {
  state.searchTerm = ""; state.activeTags.clear(); state.activeDomain = "";
  searchInput.value = "";
  renderPageList();
});

async function writeDeskBatch(operations) {
  if (!operations.length) return;
  const result=await chrome.runtime.sendMessage({type:"HK_DESK_BATCH",operations});
  if (!result?.success) throw new Error(result?.error || "Could not save reading desk");
}

document.getElementById("openBackupTools")?.addEventListener("click", () => {
  const tools = document.querySelector(".hk-manager-backup");
  if (!tools) return;
  tools.open = true;
  tools.scrollIntoView({block:"start",behavior:"smooth"});
  tools.querySelector("summary")?.focus({preventScroll:true});
});
