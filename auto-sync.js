/* 自動同步：定時把本機筆記與 GitHub 備份做逐頁三方比對。
   service worker 與 manager 共用，掛在 HkAutoSync（依賴 parsers.js、share-link.js）。

   每頁比較三個雜湊：本機、遠端、上次同步後的基準（base）。
   - 只有一邊變動 → 自動帶到另一邊。
   - 兩邊都變動 → 衝突：這一頁兩邊都不動，等使用者在筆記總覽選擇。
   沒有任何變動時只打一個 API，不下載也不上傳。 */
(function (root) {
  const SETTINGS_KEY = "hkGithubSyncSettings";
  const STATE_KEY = "hkAutoSyncState";
  const PAGE_META_KEY = "__hk_page_meta__";
  const GENERATED_NOTES_KEY = "hkGeneratedNotes";
  const MINDMAP_KEY = "hkMindmaps";
  const PERSONAL_NOTES_KEY = "hkPersonalNotes";
  const ALARM_NAME = "hk-auto-sync";
  const DEFAULT_MINUTES = 15;
  const UNTAGGED_KEY = Symbol("untagged");
  // 一次刪除超過這個量就當異常（例如遠端檔案被清空），不自動套用。
  const MASS_DELETE_MIN = 3;
  const MASS_DELETE_RATIO = 0.2;

  const clampMinutes = (value) => {
    const minutes = Math.round(Number(value));
    if (!Number.isFinite(minutes) || minutes < 1) return DEFAULT_MINUTES;
    return Math.min(minutes, 1440);
  };

  const exportNote = (note) => root.HkParsers.exportNote(note);

  /* ── 資料轉換 ─────────────────────────────────────── */
  const collectLocalPages = (all) => root.HkParsers.collectBackupPages(all);

  // 格式完整但沒有任何內容的頁面；缺少 entries 的紀錄可能是損壞，不算空頁。
  const isBlankPage = (page) => Array.isArray(page.entries) && !root.HkParsers.bulkPageHasContent(page);

  const parseRemotePages = (rawText) => {
    const parsed = JSON.parse(rawText);
    const pages = Array.isArray(parsed?.pages) ? parsed.pages : Array.isArray(parsed) ? parsed : null;
    if (!pages) throw new Error("not a backup");
    const record=value=>value&&typeof value==="object"&&!Array.isArray(value);
    const seen=new Set();
    for(const page of pages){
      if(!record(page))throw new Error("invalid page");
      const url=page.url??page.pageUrl;
      let parsedUrl;try{parsedUrl=new URL(url);}catch(_error){throw new Error("invalid page URL");}
      if(typeof url!=="string"||!["http:","https:"].includes(parsedUrl.protocol)||seen.has(url))throw new Error("invalid or duplicate page URL");
      seen.add(url);
      if(page.entries!==undefined&&(!Array.isArray(page.entries)||page.entries.some(entry=>!record(entry))))throw new Error("invalid entries");
      for(const entry of page.entries||[]){
        if(typeof entry.text!=="string"&&typeof entry.range?.text!=="string")throw new Error("invalid highlight text");
        for(const field of ["text","id","note","color"])if(entry[field]!=null&&typeof entry[field]!=="string")throw new Error("invalid highlight "+field);
        if(entry.range!=null&&!record(entry.range))throw new Error("invalid highlight range");
      }
      for(const field of ["note","mindmap"])if(page[field]!=null&&!record(page[field]))throw new Error("invalid "+field);
      if(page.tags!=null&&(!Array.isArray(page.tags)||page.tags.some(tag=>typeof tag!=="string")))throw new Error("invalid tags");
      if(page.personalNote!==undefined&&typeof page.personalNote!=="string")throw new Error("invalid personal note");
      if(page.readingDesk!=null){
        if(!record(page.readingDesk)||!Array.isArray(page.readingDesk.cards))throw new Error("invalid desk");
        const ids=new Set();
        for(const card of page.readingDesk.cards){
          if(!record(card)||typeof card.id!=="string"||!card.id||ids.has(card.id)||!["note","quote","context"].includes(card.type))throw new Error("invalid desk card");
          if(card.type==="quote"&&(typeof card.highlightId!=="string"||!card.highlightId))throw new Error("invalid desk source");
          if(card.text!==undefined&&typeof card.text!=="string")throw new Error("invalid desk text");
          ids.add(card.id);
        }
      }
    }
    // 舊版手動上傳會寫入沒有內容的空頁。格式正確就略過，不要因此擋下整份備份。
    const filled=pages.filter(page=>!isBlankPage(page));
    const normalized=root.HkParsers.normalizeBulkPages(filled);
    if(normalized.length!==filled.length)throw new Error("incomplete backup");
    return normalized;
  };

  const canonicalJson = (value) => {
    if (Array.isArray(value)) return `[${value.map(canonicalJson).join(",")}]`;
    if (value && typeof value === "object") {
      const keys = Object.keys(value).filter((key) => value[key] !== undefined).sort();
      return `{${keys.map((key) => `${JSON.stringify(key)}:${canonicalJson(value[key])}`).join(",")}}`;
    }
    return JSON.stringify(value ?? null);
  };

  const hexDigest = async (algorithm, bytes) => {
    const digest = await crypto.subtle.digest(algorithm, bytes);
    return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, "0")).join("");
  };

  const hashPage = (page) =>
    hexDigest(
      "SHA-256",
      new TextEncoder().encode(
        canonicalJson({
          entries: page.entries || [],
          title: page.title || "",
          tags: page.tags || [],
          note: exportNote(page.note),
          mindmap: page.mindmap || null,
          personalNote: page.personalNote || "",
          ...(page.readingDesk ? { readingDesk: page.readingDesk } : {}),
        })
      )
    );

  const hashPages = async (pages) => {
    const hashes = {};
    await Promise.all(pages.map(async (page) => { hashes[page.url] = await hashPage(page); }));
    return hashes;
  };

  const digestHashes = (hashes) =>
    hexDigest(
      "SHA-256",
      new TextEncoder().encode(Object.keys(hashes).sort().map((url) => `${url} ${hashes[url]}`).join("\n"))
    );

  // 與 git hash-object 相同的算法：內容沒變就不用重傳這個檔案。
  const gitBlobSha = (text) => {
    const body = new TextEncoder().encode(text);
    const head = new TextEncoder().encode(`blob ${body.length}\0`);
    const bytes = new Uint8Array(head.length + body.length);
    bytes.set(head);
    bytes.set(body, head.length);
    return hexDigest("SHA-1", bytes);
  };

  /* ── 分類檔（手動上傳與自動同步共用） ──────────────── */
  const githubDir = (path) => {
    const parts = String(path || "").split("/").filter(Boolean);
    parts.pop();
    return parts.join("/");
  };
  const joinPath = (dir, rel) => (dir ? `${dir}/${rel}` : rel);
  const categoryIndexPath = (backupPath) => {
    const fileName = String(backupPath).split("/").filter(Boolean).pop();
    return joinPath(githubDir(backupPath), fileName === "index.json" ? "category-index.json" : "index.json");
  };
  const safeFileSlug = (name) =>
    String(name)
      .replace(/[\/\\:*?"<>|\u0000-\u001f]+/g, "-")
      .replace(/^-+|-+$/g, "")
      .slice(0, 60) || "category";

  // 完整備份＋各標籤分類檔＋index.json。分類檔不放時間戳，沒變的頁面就不會產生新內容。
  // 空頁不寫入備份，手動上傳與自動同步的內容才會一致。
  const buildCategorizedFiles = (settings, fullPayload) => {
    const payload = { ...fullPayload, pages: (fullPayload.pages || []).filter((page) => !isBlankPage(page)) };
    const dir = githubDir(settings.path);
    const fullName = String(settings.path).split("/").pop() || "highlight-keeper.json";
    const groups = new Map();
    const add = (key, page) => {
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(page);
    };
    (payload.pages || []).forEach((page) => {
      const tags = (Array.isArray(page.tags) ? page.tags : []).map((tag) => String(tag).trim()).filter(Boolean);
      if (!tags.length) add(UNTAGGED_KEY, page);
      else new Set(tags).forEach((tag) => add(tag, page));
    });
    const usedSlugs = new Set(groups.has(UNTAGGED_KEY) ? ["_untagged"] : []);
    const categories = [];
    const files = [{ path: settings.path, content: JSON.stringify(payload, null, 2) }];
    for (const [tag, pages] of groups) {
      const isUntagged = tag === UNTAGGED_KEY;
      let slug = isUntagged ? "_untagged" : safeFileSlug(tag);
      while (!isUntagged && usedSlugs.has(slug)) slug += "-1";
      usedSlugs.add(slug);
      const rel = `categories/${slug}.json`;
      files.push({
        path: joinPath(dir, rel),
        content: JSON.stringify(
          { type: "highlight-keeper-bulk", version: 2, category: isUntagged ? null : tag, pages },
          null,
          2
        ),
      });
      categories.push({
        tag: isUntagged ? null : tag,
        untagged: isUntagged || undefined,
        file: rel,
        pageCount: pages.length,
      });
    }
    categories.sort((a, b) => (b.pageCount || 0) - (a.pageCount || 0) || a.file.localeCompare(b.file));
    const index = {
      type: "highlight-keeper-index",
      version: 1,
      totalPages: (payload.pages || []).length,
      fullBackup: fullName,
      categories,
    };
    files.push({ path: categoryIndexPath(settings.path), content: JSON.stringify(index, null, 2) });
    return { files, index };
  };

  /* ── 比對 ─────────────────────────────────────────── */
  const classify = (local, remote, base) => {
    if (local === remote) return "same";
    if (base === undefined) return local && remote ? "conflict" : local ? "push" : "pull";
    if (local === base) return remote ? "pull" : "delete-local";
    if (remote === base) return local ? "push" : "delete-remote";
    return "conflict";
  };

  const conflictKind = (local, remote) =>
    !local ? "local-deleted" : !remote ? "remote-deleted" : "both-changed";

  const buildPlan = ({ local, remote, base = {}, resolutions = {}, remoteMissing = false, previousConflicts = [] }) => {
    const urls = [...new Set([...Object.keys(local), ...Object.keys(remote), ...Object.keys(base)])].sort();
    const actions = {};
    const conflicts = [];
    urls.forEach((url) => {
      const l = local[url] ?? null;
      const r = remote[url] ?? null;
      const choice = resolutions[url];
      if (l !== r && choice === "local") actions[url] = l ? "push" : "delete-remote";
      else if (l !== r && choice === "remote") actions[url] = r ? "pull" : "delete-local";
      else actions[url] = classify(l, r, base[url]);
      if (actions[url] === "conflict") conflicts.push({ url, kind: conflictKind(l, r) });
    });
    // 大量刪除多半是異常（遠端被清空、本機資料遺失），刪除不可逆，一律交給使用者決定。
    const baseCount = Object.keys(base).length;
    // 部分重建備份後，尚未決定的缺頁仍須得到明確確認。
    const guardedRemoteDeletes = new Set(previousConflicts.filter((entry) => entry.kind === "remote-deleted").map((entry) => entry.url));
    const guardedMassDeletes = new Set(previousConflicts.filter((entry) => entry.kind === "mass-delete").map((entry) => entry.url));
    ["delete-local", "delete-remote"].forEach((action) => {
      const targets = urls.filter((url) => actions[url] === action && !resolutions[url]);
      const massDelete = targets.length > MASS_DELETE_MIN && targets.length > baseCount * MASS_DELETE_RATIO;
      targets.forEach((url) => {
        const missingBackup = action === "delete-local" && (remoteMissing || guardedRemoteDeletes.has(url));
        if (!missingBackup && !massDelete && !guardedMassDeletes.has(url)) return;
        actions[url] = "conflict";
        conflicts.push({ url, kind: missingBackup ? "remote-deleted" : "mass-delete" });
      });
    });
    return { actions, conflicts };
  };

  /* ── 本機寫入 ─────────────────────────────────────── */
  const writeLocalChanges = async (pulled, deleted, all) => {
    if (!pulled.length && !deleted.length) return;
    const meta = { ...(all[PAGE_META_KEY] || {}) };
    const notes = { ...(all[GENERATED_NOTES_KEY] || {}) };
    const mindmaps = { ...(all[MINDMAP_KEY] || {}) };
    const personal = { ...(all[PERSONAL_NOTES_KEY] || {}) };
    const desks = { ...(all.hkReadingDesks || {}) };
    const updates = {};
    const removals = [...deleted];
    deleted.forEach((url) => {
      delete meta[url];
      delete notes[url];
      delete mindmaps[url];
      delete personal[url];
      delete desks[url];
    });
    pulled.forEach((page) => {
      if (page.entries.length) updates[page.url] = page.entries;
      else removals.push(page.url);
      meta[page.url] = { ...(meta[page.url] || {}), title: page.title, tags: page.tags };
      const note = exportNote(page.note);
      if (note) notes[page.url] = note;
      else delete notes[page.url];
      if (page.readingDesk) desks[page.url] = page.readingDesk; else delete desks[page.url];
      if (page.mindmap) mindmaps[page.url] = page.mindmap;
      else delete mindmaps[page.url];
      if (typeof page.personalNote === "string") {
        personal[page.url] = { text: page.personalNote, updatedAt: Date.now() };
      } else {
        delete personal[page.url];
      }
    });
    await chrome.storage.local.set({
      ...updates,
      [PAGE_META_KEY]: meta,
      [GENERATED_NOTES_KEY]: notes,
      [MINDMAP_KEY]: mindmaps,
      [PERSONAL_NOTES_KEY]: personal,
      hkReadingDesks: desks,
    });
    if (removals.length) await chrome.storage.local.remove(removals);
  };

  /* ── GitHub 讀取 ──────────────────────────────────── */
  const githubGet = async (settings, path) => {
    const github = root.HkShareLink;
    const base = github.buildRepoApiBase(settings.repo);
    if (!base) throw new Error(`Invalid repo: ${settings.repo}`);
    return github.githubApiRequest(base, path, settings.token);
  };

  const notFoundToNull = (error) => {
    if (error?.status === 404) return null;
    throw error;
  };

  const encodePath = (path) => String(path).split("/").filter(Boolean).map(encodeURIComponent).join("/");

  const decodeBase64 = (text) => {
    const binary = atob(String(text).replace(/\s/g, ""));
    return new TextDecoder().decode(Uint8Array.from(binary, (c) => c.charCodeAt(0)));
  };

  const fetchRemoteText = async (settings, commitSha) => {
    const file = await githubGet(
      settings,
      `/contents/${encodePath(settings.path)}?ref=${encodeURIComponent(commitSha)}`
    ).catch(notFoundToNull);
    if (!file) return null;
    if (Array.isArray(file)) throw new Error(`${settings.path} is a folder`);
    if (file.content) return decodeBase64(file.content);
    // 超過 1MB 時 contents API 不帶內容，改讀 blob。
    const blob = await githubGet(settings, `/git/blobs/${file.sha}`);
    return decodeBase64(blob.content);
  };

  // 只留下內容真的變動的檔案，並刪掉已經沒有對應標籤的分類檔。
  const filesToCommit = async (settings, files, commitSha, managedCategoryFiles=[]) => {
    if (!commitSha) return { files, deletions: [] };
    const tree = await githubGet(settings, `/git/trees/${commitSha}?recursive=1`);
    if (tree.truncated) return { files, deletions: [] };
    const existing = new Map(tree.tree.filter((item) => item.type === "blob").map((item) => [item.path, item.sha]));
    const changed = [];
    for (const file of files) {
      if (existing.get(file.path) !== (await gitBlobSha(file.content))) changed.push(file);
    }
    const prefix = joinPath(githubDir(settings.path), "categories/");
    const keep = new Set(files.map((file) => file.path));
    const deletions = (Array.isArray(managedCategoryFiles)?managedCategoryFiles:[]).filter(path=>typeof path==="string"&&path.startsWith(prefix)&&/^[^/]+\.json$/.test(path.slice(prefix.length))&&existing.has(path)&&!keep.has(path));
    return { files: changed, deletions };
  };

  /* ── 同步一輪 ─────────────────────────────────────── */
  const targetKey = (repo, branch, path) => JSON.stringify([
    String(repo || "").split("/").map((part) => part.trim().toLowerCase()).join("/"),
    branch,
    path,
  ]);
  const settingsTarget = (settings) => targetKey(settings.repo, settings.branch, settings.path);
  const storedTarget = (target) => {
    if (typeof target !== "string" || target.startsWith("[")) return target;
    const parts = target.split("|");
    return parts.length === 3 ? targetKey(...parts) : target;
  };
  const stateForTarget = (previous, target) => {
    const formerTarget = storedTarget(previous.target);
    if (formerTarget === target) return { ...previous, target };
    const profiles = { ...(previous.profiles || {}) };
    if (formerTarget) {
      profiles[formerTarget] = { base: previous.base, conflicts: previous.conflicts };
    }
    const matching = profiles[target];
    delete profiles[target];
    return { ...matching, target, profiles };
  };
  const readState = async () => {
    const stored = await chrome.storage.local.get([SETTINGS_KEY, STATE_KEY]);
    const settings = stored[SETTINGS_KEY] || {};
    const state = stored[STATE_KEY] || {};
    return storedTarget(state.target) === settingsTarget(settings) ? state : {};
  };

  const updateBadge = (state) => {
    if (!root.chrome?.action?.setBadgeText) return;
    const alert = state.conflicts?.length || (state.status === "error" && state.errorCode !== "remote-moved");
    chrome.action.setBadgeText({ text: alert ? "!" : "" }).catch(() => {});
    if (alert) chrome.action.setBadgeBackgroundColor?.({ color: "#c53030" }).catch(() => {});
  };

  const saveState = async (state) => {
    await chrome.storage.local.set({ [STATE_KEY]: state });
    updateBadge(state);
    return state;
  };

  let running = false;

  const withDeskWriteLock = (task) => root.HkReadingDeskWriteLock ? root.HkReadingDeskWriteLock(task) : task();

  const runCycle = (options = {}) => withDeskWriteLock(() => runCycleUnlocked(options));

  const runCycleUnlocked = async (options = {}) => {
    const { manual = false, expectedTarget } = options;
    if (running) return { status: "busy" };
    running = true;
    try {
      const stored = await chrome.storage.local.get([SETTINGS_KEY, STATE_KEY]);
      const settings = stored[SETTINGS_KEY] || {};
      const previous = stored[STATE_KEY] || {};
      if (!manual && !settings.autoSync) return { status: "disabled" };
      const target = settingsTarget(settings);
      if (expectedTarget && expectedTarget !== target) return { status: "settings-changed" };
      const state = stateForTarget(previous, target);
      const invalid = root.HkShareLink.validateGithubSettings(settings);
      if (invalid) {
        return await saveState({ ...state, status: "error", errorCode: invalid, errorMessage: "", lastRunAt: Date.now() });
      }
      const base = state.base || {};
      const resolutions = state.resolutions || {};
      const checkSettings = async () => {
        const current = (await chrome.storage.local.get(SETTINGS_KEY))[SETTINGS_KEY] || {};
        const cancelled = !manual && !current.autoSync ? "disabled"
          : settingsTarget(current) !== target || current.token !== settings.token ? "settings-changed"
          : null;
        if (cancelled) throw Object.assign(new Error(cancelled), { cancelled });
      };
      try {
        return await syncOnce(settings, state, base, resolutions, checkSettings);
      } catch (error) {
        if (error?.cancelled) return { status: error.cancelled };
        try { await checkSettings(); } catch (changed) {
          if (changed?.cancelled) return { status: changed.cancelled };
          throw changed;
        }
        console.debug("自動同步失敗", error);
        return await saveState({
          ...state,
          target,
          status: "error",
          // 其他裝置剛好同時推送：不算失敗，下一輪重新比對即可。
          errorCode:
            error?.status === 422 ? "remote-moved"
            : root.HkShareLink.isEmptyRepoError(error) ? "repo-empty"
            : error?.code || "",
          errorMessage: error?.message || String(error),
          errorOperation: error?.operation || "",
          lastRunAt: Date.now(),
        });
      }
    } finally {
      running = false;
    }
  };

  const syncOnce = async (settings, state, base, resolutions, checkSettings) => {
    const now = Date.now();
    const firstAll = await chrome.storage.local.get(null);
    const localPages = collectLocalPages(firstAll);
    const localHashes = await hashPages(localPages);
    const localDigest = await digestHashes(localHashes);

    const ref = await githubGet(settings, `/git/ref/heads/${encodeURIComponent(settings.branch)}`).catch(notFoundToNull);
    const commitSha = ref?.object?.sha || null;

    // 兩邊都跟上一輪一樣：什麼都不用做，也不下載。
    if (
      state.commitSha === commitSha &&
      state.localDigest === localDigest &&
      state.status !== "error" &&
      !Object.keys(resolutions).length
    ) {
      await checkSettings();
      return saveState({ ...state, lastRunAt: now, pulled: 0, pushed: 0, deleted: 0 });
    }

    const remoteText = commitSha ? await fetchRemoteText(settings, commitSha) : null;
    let remotePages = [];
    if (remoteText !== null) {
      try {
        remotePages = parseRemotePages(remoteText);
      } catch (reason) {
        // 看不懂遠端檔案時絕不動任何資料。
        const error = new Error(`${settings.path}: invalid backup file (${reason.message})`);
        error.code = "remote-invalid";
        throw error;
      }
    }
    const remoteHashes = await hashPages(remotePages);
    const { actions, conflicts } = buildPlan({
      local: localHashes, remote: remoteHashes, base, resolutions,
      remoteMissing: remoteText === null,
      previousConflicts: Array.isArray(state.conflicts) ? state.conflicts : [],
    });
    const remoteByUrl = new Map(remotePages.map((page) => [page.url, page]));
    const localByUrl = new Map(localPages.map((page) => [page.url, page]));

    const urlsWith = (action) => Object.keys(actions).filter((url) => actions[url] === action);
    const pushUrls = urlsWith("push");
    const deleteRemoteUrls = urlsWith("delete-remote");

    let nextCommitSha = commitSha;
    let nextCategoryFiles = state.categoryFiles || [];
    if (pushUrls.length || deleteRemoteUrls.length) {
      const merged = new Map(remoteByUrl);
      pushUrls.forEach((url) => merged.set(url, localByUrl.get(url)));
      deleteRemoteUrls.forEach((url) => merged.delete(url));
      const pages = [...merged.values()]
        .map((page) => ({ ...page, note: exportNote(page.note) }))
        .sort((a, b) => a.url.localeCompare(b.url));
      const payload = { type: "highlight-keeper-bulk", version: 2, exportedAt: now, pages };
      const { files, index } = buildCategorizedFiles(settings, payload);
      const commit = await filesToCommit(settings, files, commitSha, state.categoryFiles);
      nextCategoryFiles=files.filter(file=>file.path.startsWith(joinPath(githubDir(settings.path),"categories/"))).map(file=>file.path);
      await checkSettings();
      nextCommitSha = await root.HkShareLink.commitFilesToGithub(
        settings,
        commit.files,
        `sync: highlight-keeper（更新 ${pushUrls.length} 頁，移除 ${deleteRemoteUrls.length} 頁，共 ${index.totalPages} 頁）`,
        { parentSha: commitSha, deletions: commit.deletions, beforeUpdateRef: checkSettings }
      );
    }

    // 等遠端寫入成功後才套用本機變更。網路請求期間剛編輯過的頁面留到下一輪。
    const pendingPull = urlsWith("pull");
    const pendingDelete = urlsWith("delete-local");
    const writesLocally = pendingPull.length || pendingDelete.length;
    const freshAll = writesLocally ? await chrome.storage.local.get(null) : null;
    const freshHashes = writesLocally ? await hashPages(collectLocalPages(freshAll)) : null;
    const unchangedLocally = (url) => (freshHashes[url] ?? null) === (localHashes[url] ?? null);
    const pullUrls = pendingPull.filter(unchangedLocally);
    const deleteLocalUrls = pendingDelete.filter(unchangedLocally);
    const deferred = new Set([...pendingPull, ...pendingDelete].filter((url) => !unchangedLocally(url)));
    await checkSettings();
    await writeLocalChanges(pullUrls.map((url) => remoteByUrl.get(url)), deleteLocalUrls, freshAll);

    const nextBase = { ...base };
    Object.entries(actions).forEach(([url, action]) => {
      if (deferred.has(url) || action === "conflict") return;
      if (action === "delete-local" || action === "delete-remote") delete nextBase[url];
      else if (action === "pull") nextBase[url] = remoteHashes[url];
      else if (localHashes[url]) nextBase[url] = localHashes[url];
      else delete nextBase[url];
    });

    // 只記下這一輪處理過的內容：同步途中才改的頁面雜湊會不同，下一輪就不會被跳過。
    const handledHashes = { ...localHashes };
    pullUrls.forEach((url) => { handledHashes[url] = remoteHashes[url]; });
    deleteLocalUrls.forEach((url) => { delete handledHashes[url]; });
    const localDigestAfterCycle = await digestHashes(handledHashes);
    await checkSettings();
    return saveState({
      ...state,
      base: nextBase,
      commitSha: nextCommitSha,
      localDigest: localDigestAfterCycle,
      conflicts,
      resolutions: {},
      status: conflicts.length ? "conflict" : "ok",
      categoryFiles: nextCategoryFiles,
      errorCode: "",
      errorMessage: "",
      pulled: pullUrls.length,
      pushed: pushUrls.length,
      deleted: deleteLocalUrls.length + deleteRemoteUrls.length,
      lastRunAt: now,
      lastSuccessAt: now,
    });
  };

  // 使用者在筆記總覽決定衝突怎麼處理：choices = { url: "local" | "remote" }。
  const resolveConflicts = (choices, expectedTarget) => withDeskWriteLock(async () => {
    const state = await readState();
    const target = storedTarget(state.target);
    if (!target || (expectedTarget && storedTarget(expectedTarget) !== target)) return { status: "settings-changed" };
    await chrome.storage.local.set({
      [STATE_KEY]: { ...state, resolutions: { ...(state.resolutions || {}), ...choices } },
    });
    return runCycleUnlocked({ manual: true, expectedTarget: target });
  });

  /* ── 排程 ─────────────────────────────────────────── */
  const applySchedule = async () => {
    const stored = await chrome.storage.local.get(SETTINGS_KEY);
    const settings = stored[SETTINGS_KEY] || {};
    if (!settings.autoSync) {
      await chrome.alarms.clear(ALARM_NAME);
      return;
    }
    const period = clampMinutes(settings.autoSyncMinutes);
    const existing = await chrome.alarms.get(ALARM_NAME);
    if (existing?.periodInMinutes === period) return;
    await chrome.alarms.create(ALARM_NAME, { delayInMinutes: period, periodInMinutes: period });
  };

  root.HkAutoSync = {
    SETTINGS_KEY,
    STATE_KEY,
    ALARM_NAME,
    DEFAULT_MINUTES,
    clampMinutes,
    exportNote,
    collectLocalPages,
    parseRemotePages,
    buildCategorizedFiles,
    categoryIndexPath,
    classify,
    buildPlan,
    runCycle,
    resolveConflicts,
    applySchedule,
    updateBadge,
    readState,
  };
})(typeof window !== "undefined" ? window : globalThis);
