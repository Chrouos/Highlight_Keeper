/* 共用工具：網址正規化（側欄、manager 與 contentScript 共用，避免各複製一份）。
   以一般 script 在各情境最先載入，掛在 window.HkUrlKey。 */
(function (root) {
  // 「決定內容」的真參數白名單：只有這些會留下，其餘一律剝掉，
  // 讓 path?ref=、path?source=、不同順序的追蹤參數都收斂到同一頁，
  // 但 youtube ?v=、文章 ?id=、分頁 ?page= 仍視為不同頁，不會誤併。
  const CONTENT_PARAMS = new Set([
    "v",            // YouTube 影片
    "id", "pid", "tid", "p", "t",   // 通用 / 論壇 id、文章、分頁
    "page", "page_id", "paged",     // 分頁
    "post", "postid", "story_fbid", "fbid", "thread", "threadid", "article", "articleid",
    "q", "query", "s", "search", "keyword",  // 搜尋關鍵字
    "hl", "lang", "locale",          // 語言
    "sku", "product_id", "productid", "asin",  // 商品頁
    "tab", "view", "mode",           // 內容分頁／檢視
  ]);

  const normalizePageKey = (href) => {
    try {
      const url = new URL(href);
      url.hash = "";
      // 只保留白名單參數，並依鍵名排序，讓參數順序不同也算同一頁。
      const kept = [];
      url.searchParams.forEach((value, key) => {
        if (CONTENT_PARAMS.has(key.toLowerCase())) kept.push([key, value]);
      });
      kept.sort((a, b) =>
        a[0] === b[0] ? a[1].localeCompare(b[1]) : a[0].localeCompare(b[0])
      );
      const next = new URLSearchParams();
      kept.forEach(([key, value]) => next.append(key, value));
      const query = next.toString();
      url.search = query ? `?${query}` : "";
      return url.href;
    } catch (_e) {
      return href;
    }
  };

  root.HkUrlKey = { normalizePageKey, CONTENT_PARAMS };
  const normalizeDomain = value => {
    let text=String(value||'').trim().toLowerCase();
    if(!text)return '';
    text=text.replace(/^\*\./,'');
    try {
      const url=new URL(text.includes('://')?text:`https://${text}`);
      if(!['http:','https:'].includes(url.protocol)||url.username||url.password||url.port||url.pathname!=='/'||url.search||url.hash)return null;
      const host=url.hostname.replace(/\.$/,'');
      return host&&/^[a-z0-9.-]+$/.test(host)&&!host.includes('..')?host:null;
    } catch(_error){return null;}
  };
  const parseDomains = value => {
    const entries=String(value||'').split(/[\n,，]+/).map(s=>s.trim()).filter(Boolean),domains=[];
    for(const entry of entries){const domain=normalizeDomain(entry);if(!domain)return null;if(!domains.includes(domain))domains.push(domain);}
    return domains;
  };
  const domainAllowed = (hostname,policy={}) => {
    const host=String(hostname||'').toLowerCase().replace(/\.$/,'');
    const matches=list=>(Array.isArray(list)?list:[]).some(domain=>{const normalized=normalizeDomain(domain);return normalized&&(host===normalized||host.endsWith('.'+normalized));});
    const allow=Array.isArray(policy.allow)?policy.allow:[];
    return !matches(policy.block)&&(!allow.length||matches(allow));
  };
  // 一鍵開關記錄的網域：去掉 www.，讓同一個網站的 www、行動版與子網域一起生效。
  const siteDomain = hostname => {
    const domain=normalizeDomain(hostname);
    return domain&&/^www\..+\./.test(domain)?domain.slice(4):domain;
  };
  // 停用只加進黑名單；啟用則移除擋到它的黑名單項目，若白名單仍沒涵蓋才補進去。
  const withSite = (policy,hostname,enabled) => {
    const domain=siteDomain(hostname),allow=[...(policy?.allow||[])],block=[...(policy?.block||[])];
    if(!domain||domainAllowed(hostname,{allow,block})===enabled)return {allow,block};
    if(!enabled)return {allow,block:[...block,domain]};
    const kept=block.filter(entry=>domainAllowed(hostname,{block:[entry]}));
    return {allow:domainAllowed(hostname,{allow})?allow:[...allow,domain],block:kept};
  };
  const saveSite = async (hostname,enabled) => {
    const {hkDomainPolicy}=await chrome.storage.local.get('hkDomainPolicy');
    await chrome.storage.local.set({hkDomainPolicy:withSite(hkDomainPolicy,hostname,enabled)});
  };
  // 使用者沒改過、但供應商已停用（或即將停用）的舊預設型號，自動換成新的。
  const AI_MODELS={openaiModel:'gpt-6-luna',geminiModel:'gemini-3.6-flash'};
  const RETIRED_MODELS={'gpt-4o-mini':'gpt-6-luna','gemini-2.0-flash':'gemini-3.6-flash'};
  root.HkAiModels={defaults:AI_MODELS,resolve:(field,value)=>RETIRED_MODELS[value]||value||AI_MODELS[field]};
  root.HkDomainPolicy={normalizeDomain,parseDomains,domainAllowed,siteDomain,withSite,saveSite};
})(typeof window !== "undefined" ? window : globalThis);
