(function (root) {
  const prompt = (tags) => `請協助整理以下文章標籤。目前標籤太零碎，很多只用過一兩次，難以用來找文章。目標是減少標籤數量，讓保留的標籤都能找到多篇相關文章。

請逐一檢查每個標籤，提出兩種合併：
- same：意思相同，只是語言、縮寫或寫法不同。
- broader：只用過 1～2 次的細項，歸到清單中明確包含它的較大主題。例如細部技術歸到所屬領域，產品或型號歸到所屬公司或類別。

規則：
- from 和 to 都必須逐字來自清單，不要創造新名稱。
- 每個 from 只能出現一次；已經當作 to 的標籤不能再當 from。
- to 優先選使用頁數多、名稱清楚的標籤。幾個零星標籤屬於同一主題時，可以選其中最概括的一個當 to。
- 使用 3 次以上的標籤只做 same 合併，不要歸入更大的主題。
- 只是偶爾一起出現、沒有從屬關係的不要合併。找不到合適的就保留。
- 使用者會逐組確認，合理的建議請完整列出，不要只挑最明顯的幾個。

只回傳 JSON，不加說明：
{"merges":[{"from":"原標籤","to":"保留的標籤","type":"same"},{"from":"細項標籤","to":"較大的標籤","type":"broader"}]}

標籤與使用頁數：
${JSON.stringify(tags, null, 2)}`;
  // 逐筆檢查 AI 的建議：不在清單內或重複的只略過那一筆，不讓整份回覆作廢。
  const parse = (text, tags) => {
    const raw = String(text);
    const data = JSON.parse(raw.slice(raw.indexOf("{"), raw.lastIndexOf("}") + 1));
    if (!Array.isArray(data?.merges)) throw new Error("invalid");
    const allowed = new Set(tags.map((tag) => tag.name));
    const sources = new Set();
    const merges = data.merges.filter((item) => {
      if (!allowed.has(item?.from) || !allowed.has(item?.to) || item.from === item.to || sources.has(item.from)) return false;
      sources.add(item.from);
      return true;
    }).map(({ from, to, type }) => ({ from, to, broader: type === "broader" }));
    return { merges, skipped: data.merges.length - merges.length };
  };
  const normalize = (text) => String(text || "").normalize("NFKC").toLowerCase();
  const matches = (text, query) => normalize(query).trim().split(/\s+/).every((word) => normalize(text).includes(word));
  const snippet = (text, query) => {
    const source = String(text || "").replace(/\s+/g, " ");
    const word = normalize(query).trim().split(/\s+/).find(Boolean);
    const index = word ? normalize(source).indexOf(word) : 0;
    const start = Math.max(0, index - 55);
    return (start ? "…" : "") + source.slice(start, start + 180) + (source.length > start + 180 ? "…" : "");
  };
  // 只差空格、連字號、大小寫或全半形的標籤視為同一個。
  const looseKey = (name) => normalize(name).replace(/[\s_-]+/g, "") || normalize(name);
  // 把寫法相同的標籤與 AI 建議合成一組一組，每組選一個保留。
  const suggestGroups = (tags, merges = []) => {
    const parent = new Map(tags.map((tag) => [tag.name, tag.name]));
    const find = (name) => { while (parent.get(name) !== name) name = parent.get(name); return name; };
    const join = (a, b) => parent.set(find(a), find(b));
    const seen = new Map();
    tags.forEach(({ name }) => {
      const key = looseKey(name);
      if (seen.has(key)) join(name, seen.get(key)); else seen.set(key, name);
    });
    const known = merges.filter(({ from, to }) => parent.has(from) && parent.has(to));
    known.forEach(({ from, to }) => join(from, to));
    const sources = new Set(known.map((item) => item.from));
    const targets = new Set(known.map((item) => item.to).filter((name) => !sources.has(name)));
    const groups = new Map();
    tags.forEach((tag) => groups.set(find(tag.name), [...(groups.get(find(tag.name)) || []), tag]));
    return [...groups.values()].filter((group) => group.length > 1).map((group) => {
      const sorted = [...group].sort((a, b) => b.count - a.count || b.name.length - a.name.length || (a.name < b.name ? -1 : 1));
      return {
        key: JSON.stringify(sorted.map((tag) => tag.name).sort()),
        tags: sorted,
        // 歸類會失去原本的細分，介面需要標示出來。
        broader: known.some((item) => item.broader && group.some((tag) => tag.name === item.from)),
        keep: (sorted.find((tag) => targets.has(tag.name)) || sorted[0]).name,
      };
    });
  };
  // mapping：舊標籤 → 新標籤，空字串代表移除。changes 供復原使用。
  const remapTags = (meta, mapping) => {
    const next = { ...meta };
    const changes = [];
    Object.entries(meta).forEach(([url, entry]) => {
      const before = Array.isArray(entry?.tags) ? entry.tags : [];
      const name = (tag) => String(tag).trim();
      if (!before.some((tag) => mapping.has(name(tag)))) return;
      const after = [...new Set(before.map((tag) => mapping.has(name(tag)) ? mapping.get(name(tag)) : tag).filter(Boolean))];
      next[url] = { ...entry, tags: after, updatedAt: Date.now() };
      changes.push({ url, before, after });
    });
    return { meta: next, changes };
  };
  // 之後又被改過的頁面保持原樣，不用舊資料蓋掉。
  const restoreTags = (meta, changes) => {
    const next = { ...meta };
    let restored = 0;
    changes.forEach(({ url, before, after }) => {
      if (JSON.stringify(meta[url]?.tags) !== JSON.stringify(after)) return;
      next[url] = { ...meta[url], tags: before, updatedAt: Date.now() };
      restored += 1;
    });
    return { meta: next, restored };
  };
  const addTags = (meta, urls, tags) => {
    const next = { ...meta };
    urls.forEach((url) => {
      next[url] = { ...meta[url], tags: [...new Set([...(meta[url]?.tags || []), ...tags])], updatedAt: Date.now() };
    });
    return next;
  };
  const matchesTags = (tags, selected) => {
    const values = Array.isArray(tags) ? tags : [];
    return !selected.length || selected.some((tag) => tag === "__hk_untagged__" ? !values.length : values.includes(tag));
  };
  const paginate = (items, requestedPage, size) => {
    const pages = Math.max(1, Math.ceil(items.length / size));
    const page = Math.max(1, Math.min(requestedPage, pages));
    const offset = (page - 1) * size;
    return { items: items.slice(offset, offset + size), page, pages, total: items.length, start: items.length ? offset + 1 : 0, end: Math.min(offset + size, items.length) };
  };
  root.HkTagOrganizer = { prompt, parse, matches, snippet, suggestGroups, remapTags, restoreTags, addTags, matchesTags, paginate };
})(globalThis);
