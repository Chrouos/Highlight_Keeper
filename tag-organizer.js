(function (root) {
  const prompt = (tags) => `請協助整理以下文章標籤，找出意思相同或高度重複的標籤。只合併確實同義的標籤，不要合併上下位概念、不同產品或不同技術。優先保留常用且清楚的既有名稱。每個來源和目標都必須來自清單，不要刪除標籤，不要讓目標同時是來源。沒有建議時回傳空陣列。

只回傳 JSON，不加說明：
{"merges":[{"from":"原標籤","to":"保留的標籤"}]}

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
    }).map(({ from, to }) => ({ from, to }));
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
