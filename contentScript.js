const HIGHLIGHT_CLASS = "hk-highlight";
const HIGHLIGHT_ATTR = "data-highlight-id";
const MAX_SELECTOR_DEPTH = 6;
const TEXT_CONTEXT_CHARS = 60;
const TEXT_PARENT_SKIP_TAGS = new Set(["SCRIPT", "STYLE", "NOSCRIPT"]);

// 網址正規化共用自 shared.js（manifest 內已於本檔前載入）：去掉 #錨點與已知
// 追蹤參數，否則同一篇文章帶不同參數會被當成不同頁，標註就會「不見」。
const normalizePageKey = (href) =>
  window.HkUrlKey ? window.HkUrlKey.normalizePageKey(href) : href;

// SPA 的 canonical 可能仍指向前一頁；資料鍵以目前網址為準，避免把不同頁面混在一起。
const resolvePageKey = () => normalizePageKey(window.location.href);

let pageKey = resolvePageKey();

// ── i18n（與 popup／manager 共用 i18n.js 的字典；manifest 已先注入 i18n.js） ──
const HkI18n = typeof window !== "undefined" ? window.HkI18n : null;
const t = (key, params) => (HkI18n ? HkI18n.t(key, params) : key);
// 純解析函式（manifest 內已於本檔前載入 parsers.js）
const HkParsers = window.HkParsers;
const HkHighlightDom = window.HkHighlightDom;
HkI18n?.initI18n?.();
const storage = chrome.storage?.local;
let domainPolicy={},domainPolicyReady=false,domainPolicyChanged=false;
const domainPolicyLoaded=storage?.get('hkDomainPolicy').then(saved=>{if(!domainPolicyChanged)domainPolicy=saved.hkDomainPolicy||{};domainPolicyReady=true;}).catch(()=>{domainPolicyReady=true;})||Promise.resolve().then(()=>{domainPolicyReady=true;});
const domainAllowsHighlights=()=>domainPolicyReady&&(!window.HkDomainPolicy||window.HkDomainPolicy.domainAllowed(window.location.hostname,domainPolicy));
const DEFAULT_COLOR = "#fff5b8";
// 淺色系預設：底色夠淡，黑字疊上去仍清楚，整頁不會被螢光色蓋掉。
const DEFAULT_PALETTE = [
  "#fff5b8",
  "#ffe6cc",
  "#dff2e0",
  "#dfeefc",
  "#fce4ee",
  "#ece3fa",
];
// 舊版飽和色 → 新版淺色。升級後使用者的色票與既有標註都還存著舊色，
// 只換程式裡的預設值是看不到差別的，所以另外做搬移。
const LEGACY_COLOR_MAP = {
  "#ffeb3b": "#fff5b8",
  "#ffa726": "#ffe6cc",
  "#81c784": "#dff2e0",
  "#64b5f6": "#dfeefc",
  "#f48fb1": "#fce4ee",
  "#c792ea": "#ece3fa",
  // 1.3.0 的中間深度
  "#ffeb85": "#fff5b8",
  "#ffd9b0": "#ffe6cc",
  "#cdeccf": "#dff2e0",
  "#cfe4fa": "#dfeefc",
  "#fbd3e3": "#fce4ee",
  "#e3d7f7": "#ece3fa",
};
const PAGE_META_KEY = "__hk_page_meta__";
const PREVIOUS_DEFAULT_AI_PROMPT = `你是一位筆記整理助手，根據提供的網頁全文與標註內容，整理出淺顯易懂的筆記。優先考慮使用者標注段落，將重點控制在五百字以內，輸出內容需要像說故事一樣有脈絡的說明。`;
const PREVIOUS_CONCISE_AI_PROMPT = `整理文章主線，說明前因、結果、轉折與結論，像講清楚一段故事。只寫 3～5 句，最多 350 個中文字；保留必要細節，不重複文章內容，不補沒有根據的推論。`;
const PREVIOUS_DEFAULT_AUTO_HIGHLIGHT_PROMPT = `你是一位文章結構分析助手。請全面標註文章中各個關鍵面向的重要片段，確保覆蓋文章的完整論述架構，不要只挑少數幾句。`;
const PREVIOUS_CONCISE_AUTO_HIGHLIGHT_PROMPT = `只標出文章最值得回看的專有名詞與關鍵段落，附一行簡短解釋。少而準，不要把每個論點都標出。`;
const PREVIOUS_BRIEF_AUTO_HIGHLIGHT_PROMPT = `只挑最重要的專有名詞與關鍵段落，合計最多 5 個。每項附 20 字內的簡短說明；不重複標註，也不補原文沒有的背景。`;
const PREVIOUS_COMBINED_AUTO_HIGHLIGHT_PROMPT = `只挑最重要的專有名詞與關鍵段落，合計最多 5 個。名詞要說明「它是什麼、在本文扮演什麼角色」，不要只改寫原句；每項最多 35 字。`;
const DEFAULT_AI_PROMPT = `用 3～5 句講清楚文章主線，串起前因、結果、轉折與結論。不要逐段改寫；說明各段之間為何有關、這件事為何重要。最多 300 個中文字，只寫原文支持的內容。`;
const DEFAULT_AUTO_HIGHLIGHT_PROMPT = `依文章篇幅挑選重要段落，涵蓋主要章節、方法、證據與限制，不重複同一論點。專有名詞另外計算，不占段落名額；名詞要說明「它是什麼、在本文扮演什麼角色」，不要只改寫原句。`;
const DEFAULT_READING_GUIDE_PROMPT = `# 任務：製作閱讀導覽

你是一位會講清楚觀念的閱讀老師。請依下方文章，帶領初學者順著脈絡讀懂全文。標註要少，解釋要足以讓初學者理解。

## 回覆規則

- 這是「指令＋資料」，請直接產生結果：不要反問、不要確認任務、不要加開場白或結語。
- 整份回覆放在**單一**標記為 markdown 的程式碼區塊，區塊外不加文字，方便一鍵複製。
- 第一行、區塊標題與欄位名稱都照「回覆範本」原樣保留，不翻譯、不改寫。
- 不使用 === 分隔線，Markdown 符號前不加反斜線。
- 本文主張與背景補充必須分清楚，不要寫無關段落或泛泛而談。
- 寫給快速掃讀的人：一行只講一件事，句子要短。不要把多個意思擠在同一段，寧可多換行。

## 各區塊要求

### 脈絡
寫成讀者可以在 Highlight 直接讀懂的獨立摘要。
- 第一行用「核心觀點：」開頭（英文說明用「Core takeaway:」），一句話說清楚作者的主張與它為什麼重要。
- 接著用 2～4 個有具體標題的編號小節，依文章的論證順序呈現。每節先講結論，再用一兩句解釋原因、證據或影響。簡短文章可以少分節。
- 有多種模式或方案時，每種各用一行，寫清楚怎麼做、解決什麼。有對比時，先說差異，再說差異的實際影響。
- 案例、數字與預測須交代依據，例如作者觀察、研究結果或作者推測。若有能幫助理解的額外推論，放在末段並標為「延伸解讀」（英文說明用「Interpretation」）。
- 用短行、空行和編號排版。小節標題直接寫在獨立一行，脈絡內不使用 Markdown 標題、表格或程式碼區塊。整段含小節標題控制在 1,000 字元內。

### 名詞解釋
只挑理解本文必要、且文章裡逐字出現的專有名詞，與重點段落分開計算。「名詞」欄照文章的寫法，不加翻譯或括號，中文意思寫進解釋。每個名詞分行寫：「解釋」一句白話說它是什麼；「例子」一句具體例子，沒有好例子就省略這行；「在本文」一句說它在這篇的作用，以及本文有沒有證實。每行不超過 40 個中文字。不可只改寫相鄰原句；一般背景知識須標明「補充」，不要捏造本文沒有的結果。

### 重點整理
挑選關鍵段落，涵蓋全文主要章節，不要只挑開頭或結論。同一個論點不重複標；方法、重要結果、數據的意義、取捨與限制都應納入考量。原文保留文章的語言，逐字引用連續文字，不翻譯、不加省略號。分行寫：「重點」一句說這段在講什麼；下一行以「=>」開頭，說它和主線的關係。每行不超過 40 個中文字，不能只是重述數字或原句。

### 閱讀地圖
用大綱畫出建議的閱讀路線，讓人由上而下就能掌握全文。主幹依原文的論述順序；子節點是父節點的展開、原因、做法或例子。重要分支展開到第 3～4 層，節點 15 字以內，內容只來自原文。

### 標籤
3～6 個代表全文主題的標籤，半形逗號分隔，不加 # 號。`;
// 分類預設名依 UI 語言產生（使用者自訂後會覆蓋這些預設）。
const getDefaultCategories = () => [
  { name: t("cat.motivation"), color: "#ece3fa" },
  { name: t("cat.method"), color: "#dfeefc" },
  { name: t("cat.pros"), color: "#dff2e0" },
  { name: t("cat.cons"), color: "#ffe6cc" },
  { name: t("cat.conclusion"), color: "#fff5b8" },
];
const DEFAULT_OPENAI_MODEL = window.HkAiModels.defaults.openaiModel;
const DEFAULT_GEMINI_MODEL = window.HkAiModels.defaults.geminiModel;
let colorPalette = [...DEFAULT_PALETTE];
let currentColor = DEFAULT_COLOR;
let floatingButton = null;
const FLOATING_BUTTON_ID = "hk-floating-btn";
const FLOATING_BUTTON_MARGIN = 8;
let floatingTranslateCard = null;
let translateTargetLang = "zh-TW";
const TRANSLATE_LANGS = [
  { code: "zh-TW", label: "繁體中文" },
  { code: "zh-CN", label: "簡體中文" },
  { code: "en", label: "English" },
  { code: "ja", label: "日本語" },
  { code: "ko", label: "한국어" },
  { code: "fr", label: "Français" },
  { code: "de", label: "Deutsch" },
  { code: "es", label: "Español" },
  { code: "pt", label: "Português" },
  { code: "ru", label: "Русский" },
  { code: "ar", label: "العربية" },
];
let selectionDebounceTimer = null;
const HIGHLIGHT_MENU_ID = "hk-highlight-menu";
let highlightMenu = null;
let highlightMenuEls = null;
let activeHighlight = null;
let activeHighlightId = null;
let highlightMenuStatusTimer = null;
const HIGHLIGHT_NOTE_TOOLTIP_ID = "hk-note-tooltip";
let highlightNoteTooltip = null;
let tooltipHideTimer = null;
let tooltipShowTimer = null;
let tooltipHighlight = null;
let aiSettings = {
  provider: "chatgpt",
  openaiKey: "",
  openaiModel: DEFAULT_OPENAI_MODEL,
  geminiKey: "",
  geminiModel: DEFAULT_GEMINI_MODEL,
  prompt: DEFAULT_AI_PROMPT,
  autoHighlightPrompt: DEFAULT_AUTO_HIGHLIGHT_PROMPT,
  categories: getDefaultCategories(),
  usePreview: true,
  selectionOnly: false,
  // 延伸補充：讓模型先想過一輪，再補文章「沒寫到」的背景／反面說法／延伸讀物。
  deepResearch: false,
};
let previewData = [];
const HIGHLIGHT_RETRY_DELAYS = [450, 1500, 3500];
const MINDMAP_STORAGE_KEY = "hkMindmaps";

// ── Translation API ────────────────────────────────────
const callGoogleTranslate = async (text, targetLang) => {
  const url =
    `https://translate.googleapis.com/translate_a/single` +
    `?client=gtx&sl=auto&tl=${encodeURIComponent(targetLang)}&dt=t&dt=ld` +
    `&q=${encodeURIComponent(text)}`;
  const res = await fetch(url);
  if (!res.ok) throw new Error(t("translate.errRequest", { status: res.status }));
  const data = await res.json();
  const translated = (data[0] ?? []).map((c) => c[0] ?? "").join("");
  const detected = data[8]?.[0]?.[0] || data[2] || "auto";
  return { translated, detected };
};

const langLabel = (code) => {
  try {
    const locale = HkI18n?.getLang() === "en" ? "en" : "zh-Hant";
    return new Intl.DisplayNames([locale], { type: "language" }).of(code) || code;
  } catch {
    return code;
  }
};

// ── Translate card ─────────────────────────────────────
const hideTranslateCard = () => {
  if (floatingTranslateCard) floatingTranslateCard.style.display = "none";
};

const ensureTranslateCard = () => {
  if (floatingTranslateCard) return floatingTranslateCard;
  const card = document.createElement("div");
  card.className = "hk-translate-card";
  card.style.display = "none";
  card.addEventListener("mousedown", (e) => e.stopPropagation());
  document.body.appendChild(card);
  floatingTranslateCard = card;
  return card;
};

const showTranslateCard = async (text, anchorRect, highlightEl = null) => {
  const card = ensureTranslateCard();
  card.innerHTML = "";

  // header row
  const header = document.createElement("div");
  header.className = "hk-tc-header";

  const detectedSpan = document.createElement("span");
  detectedSpan.className = "hk-tc-detected";
  detectedSpan.textContent = t("translate.detecting");

  const controls = document.createElement("div");
  controls.className = "hk-tc-controls";

  const arrowSpan = document.createElement("span");
  arrowSpan.textContent = "→";
  arrowSpan.className = "hk-tc-arrow";

  const select = document.createElement("select");
  select.className = "hk-tc-select";
  TRANSLATE_LANGS.forEach(({ code, label }) => {
    const opt = document.createElement("option");
    opt.value = code;
    opt.textContent = label;
    if (code === translateTargetLang) opt.selected = true;
    select.appendChild(opt);
  });

  const closeBtn = document.createElement("button");
  closeBtn.type = "button";
  closeBtn.className = "hk-tc-close";
  closeBtn.setAttribute("aria-label", t("translate.closeAria"));
  closeBtn.textContent = "×";
  closeBtn.addEventListener("click", hideTranslateCard);

  controls.appendChild(arrowSpan);
  controls.appendChild(select);
  header.appendChild(detectedSpan);
  header.appendChild(controls);
  header.appendChild(closeBtn);
  card.appendChild(header);

  const resultEl = document.createElement("div");
  resultEl.className = "hk-tc-result";
  resultEl.textContent = t("translate.translating");
  card.appendChild(resultEl);

  // position (viewport coords — card uses position:fixed)
  card.style.display = "block";
  card.style.visibility = "hidden";
  const margin = 8;
  const cardW = card.offsetWidth || 320;
  const cardH = card.offsetHeight || 80;
  let top = anchorRect.bottom + margin;
  let left = anchorRect.left;
  if (left + cardW > window.innerWidth - margin) {
    left = window.innerWidth - cardW - margin;
  }
  if (anchorRect.bottom + margin + cardH > window.innerHeight) {
    top = anchorRect.top - margin - cardH;
  }
  card.style.left = `${Math.max(margin, left)}px`;
  card.style.top = `${Math.max(margin, top)}px`;
  card.style.visibility = "visible";

  const appendTranslationToNote = async (translated) => {
    if (!highlightEl) return;
    const highlightId = highlightEl.getAttribute(HIGHLIGHT_ATTR);
    if (!highlightId) return;
    // 編輯視窗開著時以欄位內容為準，才不會蓋掉還沒儲存的心得。
    const draft = activeHighlightId === highlightId ? highlightMenuEls?.noteField?.value : undefined;
    const existing = (draft ?? highlightEl.dataset.hkNote ?? "").trim();
    const withoutOldTranslation = existing.replace(/\n?\n?\[(?:翻譯|Translation)\][^\n]*/g, "").trim();
    // 譯文固定存成一行，換語言重翻時才能整段換掉。
    const line = `${t("translate.noteMark")} ${translated.replace(/\s*\n\s*/g, " ")}`;
    const newNote = withoutOldTranslation ? `${withoutOldTranslation}\n\n${line}` : line;
    const color = highlightEl.dataset.hkColor || highlightEl.style.backgroundColor || DEFAULT_COLOR;
    setHighlightMetadata(highlightEl, { color, note: newNote });
    if (highlightMenuEls?.noteField && activeHighlightId === highlightId) {
      highlightMenuEls.noteField.value = newNote;
    }
    try {
      await updateHighlightEntry(highlightId, { note: newNote });
    } catch (err) {
      console.debug("附加翻譯到備註失敗", err);
    }
  };

  let lastTranslated = null;
  let translateSeq = 0;
  const doTranslate = async (targetLang) => {
    const seq = ++translateSeq;
    resultEl.textContent = t("translate.translating");
    resultEl.className = "hk-tc-result";
    try {
      const { translated, detected } = await callGoogleTranslate(text, targetLang);
      if (seq !== translateSeq) return;
      detectedSpan.textContent = langLabel(detected);
      resultEl.textContent = translated;
      if (translated !== lastTranslated) {
        lastTranslated = translated;
        appendTranslationToNote(translated);
      }
    } catch (err) {
      if (seq !== translateSeq) return;
      resultEl.textContent = err?.message || t("translate.errFallback");
      resultEl.className = "hk-tc-result hk-tc-error";
    }
  };

  select.addEventListener("change", () => {
    translateTargetLang = select.value;
    doTranslate(translateTargetLang);
  });

  doTranslate(translateTargetLang);
};

// ── Floating toolbar ───────────────────────────────────
let _floatingSelectionRange = null;

const createDeskExtractIcon = () => {
  const deskIcon = document.createElementNS("http://www.w3.org/2000/svg", "svg");
  for (const [name, value] of Object.entries({viewBox:"0 0 24 24",width:"18",height:"18",fill:"none",stroke:"currentColor","stroke-width":"1.7","stroke-linecap":"round","stroke-linejoin":"round","aria-hidden":"true",focusable:"false"})) deskIcon.setAttribute(name, value);
  // Two overlapping notes and an outgoing arrow: lift this passage onto the desk.
  const deskPath = document.createElementNS("http://www.w3.org/2000/svg", "path");
  deskPath.setAttribute("d", "M14 3H5a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h9a2 2 0 0 0 2-2v-4 M8 16v3a2 2 0 0 0 2 2h9a2 2 0 0 0 2-2v-9a2 2 0 0 0-2-2h-3 M13 3h6v6 M19 3l-9 9");
  deskIcon.appendChild(deskPath);
  return deskIcon;
};

const ensureFloatingButton = () => {
  if (floatingButton) return floatingButton;

  // toolbar wrapper
  const toolbar = document.createElement("div");
  toolbar.id = FLOATING_BUTTON_ID;
  toolbar.className = "hk-floating-toolbar";
  toolbar.style.display = "none";

  // highlight button
  const hlBtn = document.createElement("button");
  hlBtn.type = "button";
  hlBtn.className = "hk-floating-btn";
  hlBtn.setAttribute("aria-label", t("toolbar.highlightAria"));
  hlBtn.title = t("toolbar.highlightTitle");
  hlBtn.textContent = "HL";

  const runtime = globalThis.chrome?.runtime;
  if (runtime?.id && typeof runtime.getURL === "function") {
    try {
      const iconSrc = runtime.getURL("Icon/32.png");
      if (iconSrc) {
        const img = new Image();
        img.decoding = "async";
        img.addEventListener("load", () => {
          hlBtn.textContent = "";
          hlBtn.style.setProperty("background-image", `url("${iconSrc}")`, "important");
          hlBtn.style.setProperty("background-repeat", "no-repeat", "important");
          hlBtn.style.setProperty("background-position", "center", "important");
          hlBtn.style.setProperty("background-size", "22px 22px", "important");
        });
        img.addEventListener("error", () => {
          hlBtn.textContent = "HL";
          hlBtn.style.removeProperty("background-image");
        });
        img.src = iconSrc;
      }
    } catch (error) {
      console.debug("無法載入浮動按鈕圖示", error);
    }
  }

  hlBtn.addEventListener("mousedown", (e) => e.preventDefault());
  hlBtn.addEventListener("click", async (e) => {
    e.preventDefault();
    try {
      await applyHighlight(currentColor);
    } catch (error) {
      console.debug("無法套用 highlight 按鈕動作", error);
    } finally {
      hideFloatingButton();
    }
  });

  // translate button
  const trBtn = document.createElement("button");
  trBtn.type = "button";
  trBtn.className = "hk-floating-tr-btn";
  trBtn.setAttribute("aria-label", t("toolbar.translateAria"));
  trBtn.title = t("toolbar.translateTitle");
  trBtn.textContent = t("toolbar.translateText");

  trBtn.addEventListener("mousedown", (e) => e.preventDefault());
  trBtn.addEventListener("click", (e) => {
    e.preventDefault();
    const sel = window.getSelection();
    const text = sel?.toString().trim();
    if (!text) return;
    const rect = _floatingSelectionRange
      ? _floatingSelectionRange.getBoundingClientRect()
      : toolbar.getBoundingClientRect();
    const anchorEl = sel?.anchorNode?.nodeType === Node.TEXT_NODE
      ? sel.anchorNode.parentElement
      : sel?.anchorNode;
    const highlightEl = anchorEl?.closest?.(`.${HIGHLIGHT_CLASS}`) ?? null;
    showTranslateCard(text, rect, highlightEl);
  });

  toolbar.appendChild(hlBtn);
  toolbar.appendChild(trBtn);
  const deskBtn = document.createElement("button");
  deskBtn.type = "button";
  deskBtn.className = "hk-floating-tr-btn hk-floating-desk-btn";
  deskBtn.setAttribute("aria-label", t("desk.extract"));
  deskBtn.title = t("desk.extract");
  deskBtn.appendChild(createDeskExtractIcon());
  deskBtn.addEventListener("mousedown", e => e.preventDefault());
  deskBtn.addEventListener("click", async () => {
    try { await globalThis.HkReadingDeskUI?.extract(); hideFloatingButton(); }
    catch (error) { showHkToast(error.message, { isError: true }); }
  });
  toolbar.appendChild(deskBtn);
  document.body.appendChild(toolbar);
  floatingButton = toolbar;
  return toolbar;
};

const hideFloatingButton = () => {
  if (floatingButton) floatingButton.style.display = "none";
  hideTranslateCard();
};

const positionFloatingButton = (rect) => {
  const toolbar = ensureFloatingButton();
  toolbar.style.visibility = "hidden";
  toolbar.style.display = "flex";

  const { innerWidth, innerHeight } = window;
  const tbRect = toolbar.getBoundingClientRect();
  const width = tbRect.width || 80;
  const height = tbRect.height || 38;

  let top = rect.top - height - FLOATING_BUTTON_MARGIN;
  let left = rect.right - width;

  if (top < FLOATING_BUTTON_MARGIN) top = rect.bottom + FLOATING_BUTTON_MARGIN;
  if (left < FLOATING_BUTTON_MARGIN) left = rect.left;
  if (left + width > innerWidth - FLOATING_BUTTON_MARGIN) {
    left = innerWidth - width - FLOATING_BUTTON_MARGIN;
  }
  if (top + height > innerHeight - FLOATING_BUTTON_MARGIN) {
    top = innerHeight - height - FLOATING_BUTTON_MARGIN;
  }

  toolbar.style.top = `${Math.max(FLOATING_BUTTON_MARGIN, top)}px`;
  toolbar.style.left = `${Math.max(FLOATING_BUTTON_MARGIN, left)}px`;
  toolbar.style.visibility = "visible";
};

const showFloatingButton = (range) => {
  const rect = range.getBoundingClientRect();
  if (!rect || (rect.width === 0 && rect.height === 0)) {
    hideFloatingButton();
    return;
  }
  _floatingSelectionRange = range;
  positionFloatingButton(rect);
};

const closeHighlightMenu = () => {
  if (highlightMenuStatusTimer) {
    window.clearTimeout(highlightMenuStatusTimer);
    highlightMenuStatusTimer = null;
  }
  if (highlightMenuEls?.status) {
    highlightMenuEls.status.textContent = "";
  }
  if (highlightMenu) {
    highlightMenu.style.display = "none";
  }
  activeHighlight = null;
  activeHighlightId = null;
};

const setHighlightMenuStatus = (message, isError = false) => {
  if (!highlightMenuEls?.status) return;
  if (highlightMenuStatusTimer) {
    window.clearTimeout(highlightMenuStatusTimer);
    highlightMenuStatusTimer = null;
  }
  highlightMenuEls.status.textContent = message;
  highlightMenuEls.status.style.color = isError ? "#d93025" : "#1a73e8";
  if (message) {
    highlightMenuStatusTimer = window.setTimeout(() => {
      if (highlightMenuEls?.status) {
        highlightMenuEls.status.textContent = "";
      }
    }, 2000);
  }
};

const toHexColor = (value) => {
  if (!value) return DEFAULT_COLOR;
  if (value.startsWith("#")) {
    return value.toLowerCase();
  }
  const match = value.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
  if (!match) return DEFAULT_COLOR;
  const [_, r, g, b] = match;
  const toHex = (component) =>
    Number(component).toString(16).padStart(2, "0").toLowerCase();
  return `#${toHex(r)}${toHex(g)}${toHex(b)}`;
};

const sanitizePalette = (input) => {
  if (!Array.isArray(input)) {
    return [...DEFAULT_PALETTE];
  }
  const seen = new Set();
  const sanitized = [];
  input.forEach((value) => {
    if (typeof value !== "string") return;
    const color = toHexColor(value.trim());
    if (!seen.has(color)) {
      seen.add(color);
      sanitized.push(color);
    }
  });
  return sanitized.length ? sanitized : [...DEFAULT_PALETTE];
};

const setColorPaletteState = (palette) => {
  colorPalette = sanitizePalette(palette);
  renderHighlightMenuSwatches();
};

const persistColorPalette = async (nextPalette) => {
  const sanitized = sanitizePalette(nextPalette);
  colorPalette = sanitized;
  renderHighlightMenuSwatches();
  if (!storage) return;
  try {
    await storage.set({ hkColorPalette: sanitized });
  } catch (error) {
    console.debug("儲存顏色色票失敗", error);
  }
};

// 色票搬移：只有在「整組色票都還是舊預設」時才自動換掉，
// 使用者自己調過顏色就不動他的設定。
const migrateLegacyPalette = (palette) => {
  if (!Array.isArray(palette) || !palette.length) return palette;
  const allLegacy = palette.every((color) => LEGACY_COLOR_MAP[color]);
  if (!allLegacy) return palette;
  return palette.map((color) => LEGACY_COLOR_MAP[color] || color);
};

const loadPalette = async () => {
  if (!storage) return colorPalette;
  try {
    const stored = await storage.get("hkColorPalette");
    const raw = sanitizePalette(stored?.hkColorPalette);
    const palette = migrateLegacyPalette(raw);
    setColorPaletteState(palette);
    if (palette.join() !== raw.join()) {
      storage
        .set({ hkColorPalette: palette })
        .catch((e) => console.debug("搬移舊色票失敗", e));
    }
    return colorPalette;
  } catch (error) {
    console.debug("讀取顏色清單失敗", error);
    setColorPaletteState(DEFAULT_PALETTE);
    return colorPalette;
  }
};

const refreshPaletteFromStorage = async () => {
  const latest = await loadPalette();
  return latest;
};

const renderHighlightMenuSwatches = () => {
  if (!highlightMenuEls?.swatchGroup) return;
  highlightMenuEls.swatchGroup.innerHTML = "";
  colorPalette.forEach((color) => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "hk-menu-swatch";
    button.style.backgroundColor = color;
    button.dataset.color = color;
    button.title = color;
    button.addEventListener("click", () => applyColorChange(color));
    highlightMenuEls.swatchGroup.appendChild(button);
  });
};

// 樣板雜訊：導覽、頁首頁尾、側欄、隱藏元素，以及本擴充自己注入的 UI。
// 這些混進「原文內容」會浪費 token，也會誘使 AI 把選單文字當成重點。
const BOILERPLATE_SELECTOR = [
  "nav",
  "header",
  "footer",
  "aside",
  "script",
  "style",
  "noscript",
  '[role="navigation"]',
  '[role="banner"]',
  '[role="contentinfo"]',
  '[aria-hidden="true"]',
  ".hk-mindmap-overlay",
  "#hk-guided-bar",
].join(", ");

const getPagePlainText = () => {
  let sourceText = "";
  // 1) 優先抓明確的主內容容器（一頁通常只有一個 <main>），最能去掉導覽雜訊。
  const main =
    document.querySelector("main") ||
    document.querySelector('[role="main"]') ||
    document.querySelector("article");
  if (main && (main.innerText || "").trim().length >= 200) {
    sourceText = main.innerText;
  } else {
    // 2) 後備：複製 body，移除導覽/頁首/頁尾等樣板後再取文字（不動到實際頁面）。
    const clone = document.body?.cloneNode(true);
    if (clone) {
      clone
        .querySelectorAll(BOILERPLATE_SELECTOR)
        .forEach((el) => el.remove());
      sourceText = clone.innerText || clone.textContent || "";
    } else {
      sourceText = document.body?.innerText || "";
    }
  }
  const normalized = sourceText.replace(/\n{3,}/g, "\n\n").trim();
  return normalized.slice(0, 60000);
};

const collectPageHighlights = async () => {
  const highlights = await getStoredHighlights();
  return highlights.map((item) => ({
    id: item.id,
    text: item.text ?? "",
    note: item.note ?? "",
    color: item.color,
    ...(item.kind ? { kind: item.kind } : {}),
    createdAt: item.createdAt,
    url: item.url ?? pageKey,
    range: item.range,
  }));
};

const persistAISettings = async () => {
  try {
    await chrome.storage?.local.set({ hkAISettings: aiSettings });
  } catch (error) {
    console.debug("儲存 AI 設定失敗", error);
  }
};

const isLikelyProviderApiKey = (provider, value) => {
  const key = typeof value === "string" ? value.trim() : "";
  if (provider === "openai") return /^sk-/i.test(key);
  // 2026 年 5 月起 Google AI Studio 發的金鑰是 AQ. 開頭。
  if (provider === "gemini") return /^(AIza|AQ\.)/i.test(key);
  return false;
};

// 「自動畫重點」用的是分類色，跟色票一樣會留在 storage 裡。
// 同樣採保守規則：整組都還是舊預設色才自動換淺，使用者調過就不動。
const migrateLegacyCategories = (categories) => {
  if (!Array.isArray(categories) || !categories.length) return categories;
  const allLegacy = categories.every((c) => LEGACY_COLOR_MAP[toHexColor(c?.color || "")]);
  if (!allLegacy) return categories;
  return categories.map((c) => ({
    ...c,
    color: LEGACY_COLOR_MAP[toHexColor(c.color)] || c.color,
  }));
};

const loadAISettings = async () => {
  try {
    const stored = await chrome.storage?.local.get("hkAISettings");
    const savedSettings = stored?.hkAISettings;
    if (stored?.hkAISettings) {
      aiSettings = {
        ...aiSettings,
        ...stored.hkAISettings,
      };
    }
    let promptMigrated = false;
    ["openaiModel", "geminiModel"].forEach((field) => {
      const model = window.HkAiModels.resolve(field, aiSettings[field]);
      if (model === aiSettings[field]) return;
      aiSettings[field] = model;
      promptMigrated = true;
    });
    if (
      (aiSettings.provider === "openai" && !isLikelyProviderApiKey("openai", aiSettings.openaiKey)) ||
      (aiSettings.provider === "gemini" && !isLikelyProviderApiKey("gemini", aiSettings.geminiKey))
    ) {
      aiSettings.provider = "chatgpt";
      promptMigrated = true;
    }
    if ([PREVIOUS_DEFAULT_AI_PROMPT, PREVIOUS_CONCISE_AI_PROMPT].includes(savedSettings?.prompt)) {
      aiSettings.prompt = DEFAULT_AI_PROMPT;
      promptMigrated = true;
    }
    if (
      [PREVIOUS_DEFAULT_AUTO_HIGHLIGHT_PROMPT, PREVIOUS_CONCISE_AUTO_HIGHLIGHT_PROMPT, PREVIOUS_BRIEF_AUTO_HIGHLIGHT_PROMPT, PREVIOUS_COMBINED_AUTO_HIGHLIGHT_PROMPT]
        .includes(savedSettings?.autoHighlightPrompt)
    ) {
      aiSettings.autoHighlightPrompt = DEFAULT_AUTO_HIGHLIGHT_PROMPT;
      promptMigrated = true;
    }
    if (
      [PREVIOUS_DEFAULT_AI_PROMPT, PREVIOUS_CONCISE_AI_PROMPT].includes(savedSettings?.prompt) &&
      [PREVIOUS_DEFAULT_AUTO_HIGHLIGHT_PROMPT, PREVIOUS_CONCISE_AUTO_HIGHLIGHT_PROMPT, PREVIOUS_BRIEF_AUTO_HIGHLIGHT_PROMPT, PREVIOUS_COMBINED_AUTO_HIGHLIGHT_PROMPT]
        .includes(savedSettings?.autoHighlightPrompt)
    ) {
      aiSettings.deepResearch = false;
      promptMigrated = true;
    }
    const migrated = migrateLegacyCategories(aiSettings.categories);
    if (migrated !== aiSettings.categories || promptMigrated) {
      aiSettings.categories = migrated;
      persistAISettings();
    }
  } catch (error) {
    console.debug("讀取 AI 設定失敗", error);
  }
};

const normalizeWhitespace = (input) =>
  typeof input === "string" ? input.replace(/\s+/g, " ").trim() : "";

// 色彩使用次數只用於排序色票提示，變動不頻繁；快取避免每次複製 Prompt 都全量讀。
// 任何標註寫入（setStoredHighlights）會把它設為 null 以失效。
let colorUsageCache = null;
const collectColorUsageCounts = async () => {
  if (!storage) return {};
  if (colorUsageCache) return colorUsageCache;
  try {
    const all = await storage.get(null);
    const counts = {};
    Object.entries(all).forEach(([key, entries]) => {
      if (!isValidPageKey(key) || !Array.isArray(entries)) return;
      entries.forEach((entry) => {
        if (!entry || typeof entry !== "object") return;
        const color = toHexColor(entry.color || DEFAULT_COLOR);
        counts[color] = (counts[color] || 0) + 1;
      });
    });
    colorUsageCache = counts;
    return counts;
  } catch (error) {
    console.debug("讀取顏色使用次數失敗", error);
    return {};
  }
};

const sortPaletteByUsage = (palette, counts = {}) => {
  const order = new Map();
  palette.forEach((color, index) => {
    order.set(color, index);
  });
  return [...palette].sort((a, b) => {
    const diff = (counts[b] || 0) - (counts[a] || 0);
    if (diff !== 0) return diff;
    return (order.get(a) ?? 0) - (order.get(b) ?? 0);
  });
};

// 所有入口共用：閱讀導覽要讀的頁面資料（設定「只標選取的文字」時改用選取範圍）。
const collectGuidePageData = async () => {
  const selection = aiSettings.selectionOnly ? window.getSelection()?.toString()?.trim() : "";
  return {
    title: document.title,
    url: pageKey,
    pageText: selection || getPagePlainText(),
    highlights: await collectPageHighlights(),
  };
};

// 整個擴充功能唯一的 Prompt：一次取得脈絡、名詞解釋、重點整理、閱讀地圖與標籤。
const buildReadingGuidePrompt = (pageData, palette, existingTags = []) => {
  const limits = HkParsers.getReadingGuideLimits(pageData.pageText);
  const customInstructions = [
    aiSettings.prompt?.trim() && aiSettings.prompt.trim() !== DEFAULT_AI_PROMPT
      ? `- 脈絡補充要求：${aiSettings.prompt.trim()}`
      : "",
    aiSettings.autoHighlightPrompt?.trim() && aiSettings.autoHighlightPrompt.trim() !== DEFAULT_AUTO_HIGHLIGHT_PROMPT
      ? `- 標註補充要求：${aiSettings.autoHighlightPrompt.trim()}`
      : "",
  ].filter(Boolean).join("\n");
  const categoryLines = Array.isArray(aiSettings.categories) && aiSettings.categories.length
    ? aiSettings.categories.map((category) => `- #${category.name} (${category.color})`).join("\n")
    : sanitizePalette(palette).map((color) => `- ${color}`).join("\n");
  const existing = (pageData.highlights || [])
    .map((item) => `- ${normalizeWhitespace(item.text)}`)
    .filter((line) => line.length > 2)
    .join("\n");
  // 延伸掛在各重點底下，讀的時候補充就在那句話旁邊。
  const deepFields = aiSettings.deepResearch === true
    ? "\n  - **延伸：** 原文沒說、但值得知道的一句話（沒有就省略）\n  - **來源：** 可查證的名字或搜尋關鍵詞（不確定就省略，不要寫網址）"
    : "";
  return `${DEFAULT_READING_GUIDE_PROMPT}

## 回覆範本

~~~markdown
來源文章：${pageData.url}

## 脈絡
核心觀點：一句話說明主張與重要性。

1. 以第一個論點命名
先講結論，再解釋原因或舉例。

2. 以第二個論點命名
說明證據支持什麼，或差異帶來什麼影響。

## 名詞解釋
- **名詞：** A/B test
  - **解釋：** 把使用者分到不同版本，比較哪個表現好。
  - **例子：** 部分請求用新模型，其餘維持舊版。
  - **在本文：** 被列為流量變化的可能原因，但沒有證據證實。

## 重點整理
- **原文：** 文章中的連續原句
  - **分類：** #分類或色碼
  - **重點：** 這段在講什麼
  - => 它和主線的關係${deepFields}

## 閱讀地圖
# 文章主題
- 背景與問題
  - 面向
    - 具體例子
- 核心做法
- 結論與限制

## 標籤
標籤一, 標籤二, 標籤三
~~~

## 這篇文章的設定

- 重點整理：${limits.highlightsMin}～${limits.highlightsMax} 段；名詞解釋：最多 ${limits.termsMax} 個。短文沒有足夠的獨立重點可少選，不要湊數；長文需覆蓋分散在全文的重要章節。
- ${t("prompt.outputLang")}
${customInstructions ? `${customInstructions}\n` : ""}
### 可用分類與顏色
${categoryLines || "- #fff5b8"}
${existingTags.length ? `\n### 既有標籤（語意相符時優先沿用）\n${existingTags.join("、")}\n` : ""}
### 已有標註（請避免重複）
${existing || "（無）"}

## 文章資料

- 標題：${pageData.title}
- 網址：${pageData.url}

### 文章全文
${pageData.pageText}`;
};

const saveReadingGuideContext = async (context, provider, model, targetPageKey, unmatchedTerms = [], unmatchedHighlights = [], guideItems = []) => {
  if (!targetPageKey) return;
  const stored = await chrome.storage.local.get("hkGeneratedNotes");
  const previous = stored?.hkGeneratedNotes?.[targetPageKey] || {};
  const payload = {
    ...previous,
    ...(context?.trim() ? { context: context.trim() } : {}),
    unlocatedTerms: unmatchedTerms.map((item) => ({ text: item.text, explanation: item.reason, unavailable: true })),
    unlocatedHighlights: unmatchedHighlights.map((item) => ({ text: item.text, reason: item.reason, unavailable: true })),
    guideTerms: guideItems.filter((item) => item.kind === "term").map((item) => ({ ...item, explanation: item.reason })),
    guideHighlights: guideItems.filter((item) => item.kind !== "term"),
    formatVersion: 2,
    provider,
    model,
    generatedAt: Date.now(),
    url: targetPageKey,
  };
  return saveGeneratedNote(targetPageKey, payload);
};

// 預覽中按取消要回到套用前的樣子，不只撤掉標記。
let previewUndo = null;
const confirmingPreviews = new Set();
const applyingGuides = new Set();
const capturePreviewUndo = async (targetPageKey) => {
  const stored = await chrome.storage.local.get(["hkGeneratedNotes", MINDMAP_STORAGE_KEY]);
  return {
    pageKey: targetPageKey,
    note: stored.hkGeneratedNotes?.[targetPageKey],
    mindmap: stored[MINDMAP_STORAGE_KEY]?.[targetPageKey],
    highlightEdits: new Map(),
    addedTags: new Set(),
  };
};

const applyReadingGuideResponse = async (rawText, provider = "chatgpt", model = "chatgpt-web", targetPageKey = pageKey) => {
  if (applyingGuides.has(targetPageKey) || confirmingPreviews.has(targetPageKey)) throw new Error(t("desk.applyingReply"));
  applyingGuides.add(targetPageKey);
  const showCurrentPreview = () => {
    if (targetPageKey !== pageKey) return;
    const count = previewData.filter(item => item.data.url === targetPageKey).length;
    if (count) showPreviewConfirmBar(count);
  };
  try {
    showCurrentPreview();
    return await applyReadingGuide(rawText, provider, model, targetPageKey);
  } finally {
    applyingGuides.delete(targetPageKey);
    showCurrentPreview();
  }
};

const applyReadingGuide = async (rawText, provider, model, targetPageKey) => {
  await domainPolicyLoaded;if(!domainAllowsHighlights())throw new Error(t('sidebar.domainDisabled'));
  if (targetPageKey !== pageKey) throw new Error(t("sidebar.parseError"));
  const title = document.title;
  const parsed = HkParsers.parseReadingGuideResponse(rawText, {
    categories: aiSettings.categories,
    toHexColor,
    defaultColor: DEFAULT_COLOR,
  });
  if (!parsed.context && !parsed.terms.length && !parsed.highlights.length && !parsed.mindmap) {
    throw new Error(t("sidebar.parseError"));
  }
  if (!HkParsers.matchesReadingGuideSource(parsed, targetPageKey, getPagePlainText())) {
    throw new Error(t("sidebar.sourceMismatch"));
  }
  const undoSnapshot = previewUndo?.pageKey === targetPageKey ? previewUndo : await capturePreviewUndo(targetPageKey);
  const latestPalette = await refreshPaletteFromStorage();
  if (targetPageKey !== pageKey) throw new Error(t("sidebar.parseError"));
  const usageCounts = await collectColorUsageCounts();
  const palette = sortPaletteByUsage(latestPalette, usageCounts);
  const existing = [
    ...await collectPageHighlights(),
    ...previewData.map((item) => item.data).filter((item) => item.url === targetPageKey),
  ];
  if (targetPageKey !== pageKey) throw new Error(t("sidebar.parseError"));
  const seen = new Set(existing.map((item) => HkParsers.looseKey(item.text)));
  const pageText = getPagePlainText();
  const limits = HkParsers.getReadingGuideLimits(pageText);
  const guideItems = [
    ...parsed.terms.slice(0, limits.termsMax).map((term) => {
      const text = normalizeWhitespace(HkParsers.pickTermText(term.text, pageText));
      const label = normalizeWhitespace(term.text);
      return { text, ...(label !== text ? { label } : {}), kind: "term", reason: term.explanation, color: palette[1] || palette[0] || DEFAULT_COLOR };
    }),
    ...parsed.highlights.slice(0, limits.highlightsMax).map((item) => ({ ...item, text: normalizeWhitespace(item.text), kind: "passage" })),
  ].filter((item) => item.text);
  const tasks = guideItems.filter((item) => {
    const key = HkParsers.looseKey(item.text);
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
  // Reapplying a reply should refresh explanations on existing marks too.
  const entries = await getStoredHighlights(targetPageKey);
  if (targetPageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
  const revisions = new Map();
  for (const entry of entries) {
    const item = guideItems.find((candidate) => HkParsers.looseKey(candidate.text) === HkParsers.looseKey(entry.text));
    if (!item) continue;
    const note = formatAiNote(item.reason, item.extra, item.source);
    if (entry.note !== note || entry.kind !== item.kind) revisions.set(entry.id, { note, kind: item.kind });
  }
  if (revisions.size) {
    const previewEdits = aiSettings.usePreview && (tasks.length || previewData.some(item => item.data.url === targetPageKey));
    if (previewEdits) {
      const result = await writeHighlightMutation({type:"HK_GUIDE_HIGHLIGHT_NOTES",pageKey:targetPageKey,
        edits:[...revisions].map(([id,after])=>({id,after}))});
      for (const edit of result.edits) {
        const previous = undoSnapshot.highlightEdits.get(edit.id);
        const before = Object.fromEntries(["note", "kind"].map(field =>
          [field, previous?.after[field] === edit.before[field] ? previous.before[field] : edit.before[field]]));
        undoSnapshot.highlightEdits.set(edit.id, { ...edit, before });
      }
    } else {
      await updateHighlightEntries(revisions, targetPageKey);
    }
  }
  if (targetPageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
  revisions.forEach((changes, id) => setAllMarksMetadata(id, changes));
  previewData.forEach((preview) => {
    if (preview.data.url !== targetPageKey) return;
    const item = guideItems.find((candidate) => HkParsers.looseKey(candidate.text) === HkParsers.looseKey(preview.data.text));
    if (!item) return;
    preview.data.note = formatAiNote(item.reason, item.extra, item.source);
    preview.data.kind = item.kind;
    setAllMarksMetadata(preview.data.id, { note: preview.data.note, kind: item.kind });
  });

  let appliedCount = 0;
  let previewing = previewData.some((item) => item.data.url === targetPageKey);
  let unmatchedTasks = [];
  if (tasks.length) {
    const result = await applyAutoHighlightTasksBatch(tasks, aiSettings.usePreview, targetPageKey);
    if (targetPageKey !== pageKey) throw new Error(t("sidebar.parseError"));
    unmatchedTasks = result.unmatched;
    appliedCount = result.appliedCount;
    previewing = aiSettings.usePreview && previewData.length > 0;
  }
  await ensurePageMetaTitle(targetPageKey, title);
  const unmatchedByKey = new Map(unmatchedTasks.map((item) => [HkParsers.looseKey(item.text), item]));
  const unmatchedKeys = new Set(unmatchedByKey.keys());
  const isCovered = (item) => Boolean(unmatchedByKey.get(HkParsers.looseKey(item.text))?.covered);
  const savedGuideItems = guideItems.map((item) => ({
    ...item,
    unavailable: unmatchedKeys.has(HkParsers.looseKey(item.text)),
    ...(isCovered(item) ? { covered: true } : {}),
  }));
  const pendingUndo = previewData.some((item) => item.data.url === targetPageKey) ? undoSnapshot : null;
  if (pendingUndo) previewUndo = pendingUndo;
  const savedNote = await saveReadingGuideContext(parsed.context, provider, model, targetPageKey,
    unmatchedTasks.filter((item) => item.kind === "term"),
    unmatchedTasks.filter((item) => item.kind !== "term"), savedGuideItems);
  if (pendingUndo && savedNote) pendingUndo.noteApplied = savedNote;
  const mindmap = parsed.mindmap && parseMindmapOutline(parsed.mindmap);
  if (mindmap) {
    const savedMindmap = await saveMindmap(parsed.mindmap, mindmap.title, targetPageKey);
    if (pendingUndo && savedMindmap) pendingUndo.mindmapApplied = savedMindmap;
  }
  if (parsed.tags) await applyAiPageTags(parsed.tags, targetPageKey, pendingUndo?.addedTags);
  return {
    success: true,
    context: parsed.context,
    terms: savedGuideItems.filter((item) => item.kind === "term").map((item) => ({
      text: item.text,
      explanation: item.reason,
      ...(unmatchedKeys.has(HkParsers.looseKey(item.text)) ? { unavailable: true } : {}),
      ...(item.covered ? { covered: true } : {}),
      ...(item.label ? { label: item.label } : {}),
    })),
    highlights: savedGuideItems.filter((item) => item.kind !== "term").map((item) => ({
      ...item,
      ...(unmatchedKeys.has(HkParsers.looseKey(item.text)) ? { unavailable: true } : {}),
    })),
    appliedCount,
    unmatchedCount: unmatchedTasks.filter((item) => !item.covered && item.kind !== "term").length,
    previewCount: previewData.filter((item) => item.data.url === targetPageKey).length,
    previewing,
  };
};

// 統計所有頁面的既有標籤（依使用頁數排序），給 AI 標籤任務優先重用，
// 避免每次都發明只用一次的新標籤、標籤越長越多。
const collectExistingTagsByUsage = async (limit = 30) => {
  try {
    const stored = await chrome.storage?.local.get(PAGE_META_KEY);
    const meta = stored?.[PAGE_META_KEY] || {};
    const counts = new Map();
    Object.values(meta).forEach((entry) => {
      (Array.isArray(entry?.tags) ? entry.tags : []).forEach((tag) => {
        const name = String(tag).trim();
        if (name) counts.set(name, (counts.get(name) || 0) + 1);
      });
    });
    return [...counts.entries()]
      .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
      .slice(0, limit)
      .map(([name]) => name);
  } catch (_e) {
    return [];
  }
};

// Parse a `# root` + indented `- ` outline into a tree.
const parseMindmapOutline = (rawText) =>
  HkParsers.parseMindmapOutline(rawText, document.title || t("mindmap.title"));

const getStoredMindmaps = async () => {
  if (!storage) return {};
  try {
    const stored = await storage.get(MINDMAP_STORAGE_KEY);
    return stored?.[MINDMAP_STORAGE_KEY] ?? {};
  } catch (_e) {
    return {};
  }
};

const saveMindmap = async (outlineText, title, targetPageKey = pageKey) => {
  if (!storage) return;
  const maps = await getStoredMindmaps();
  maps[targetPageKey] = {
    outline: outlineText,
    title: title || document.title || "",
    generatedAt: Date.now(),
  };
  await storage.set({ [MINDMAP_STORAGE_KEY]: maps });
  return maps[targetPageKey];
};

const normalizeAutoHighlightItems = (payload, palette) => {
  const source = Array.isArray(payload)
    ? payload
    : Array.isArray(payload?.highlights)
    ? payload.highlights
    : Array.isArray(payload?.items)
    ? payload.items
    : [];
  const normalizedPalette = sanitizePalette(palette);
  const allowedColors = new Set(normalizedPalette);
  // also allow any category colors defined in current aiSettings
  if (Array.isArray(aiSettings.categories)) {
    aiSettings.categories.forEach((c) => {
      if (c?.color) allowedColors.add(toHexColor(c.color));
    });
  }
  const fallbackColor = normalizedPalette[0] || DEFAULT_COLOR;
  const seenText = new Set();

  return source
    .map((item) => {
      if (!item || typeof item !== "object") return null;
      const text = normalizeWhitespace(item.text);
      if (!text) return null;
      const dedupeKey = text.toLowerCase();
      if (seenText.has(dedupeKey)) return null;
      seenText.add(dedupeKey);

      const candidateColor =
        typeof item.color === "string" ? toHexColor(item.color.trim()) : fallbackColor;
      const color = allowedColors.has(candidateColor) ? candidateColor : fallbackColor;
      const reason =
        typeof item.reason === "string"
          ? normalizeWhitespace(item.reason).slice(0, 180)
          : "";
      // 延伸寫在同一個重點區塊裡，跟著重點一起變成這則標註的註解。
      const extra =
        typeof item.extra === "string"
          ? normalizeWhitespace(item.extra).slice(0, 240)
          : "";
      // 來源刻意不收網址：模型編造連結的機率遠高於編造書名／論文名，
      // 我們只存「查得到的名字」，要驗證時再由前端組搜尋連結。
      const source =
        typeof item.source === "string"
          ? normalizeWhitespace(item.source).replace(/https?:\/\/\S+/g, "").slice(0, 120).trim()
          : "";
      const kind = item.kind === "term" ? "term" : item.kind === "passage" ? "passage" : undefined;
      return { text, color, reason, extra, source, ...(kind ? { kind } : {}) };
    })
    .filter(Boolean);
};

// 標註註解最多三行：「AI：重點」／「延伸：…」／「來源：…」。
const formatAiNote = (reason, extra, source) => {
  const lines = [];
  if (reason) lines.push(`AI：${reason}`);
  if (extra) lines.push(`${t("ai.extraNotePrefix")}${extra}`);
  if (extra && source) lines.push(`${t("ai.sourceNotePrefix")}${source}`);
  return lines.join("\n");
};

const rangeTouchesExistingHighlight = (range) => {
  const boundaries = [range.startContainer, range.endContainer];
  for (const boundary of boundaries) {
    const element =
      boundary?.nodeType === Node.ELEMENT_NODE
        ? boundary
        : boundary?.parentElement || boundary?.parentNode;
    if (element?.closest?.(`.${HIGHLIGHT_CLASS}`)) {
      return true;
    }
  }
  try {
    const fragment = range.cloneContents();
    return Boolean(fragment.querySelector?.(`.${HIGHLIGHT_CLASS}`));
  } catch (_error) {
    return true;
  }
};

const buildNormalizedSearchIndex = () => {
  const index = buildDocumentTextIndex();
  if (!index || !Array.isArray(index.nodes) || !index.nodes.length) return null;
  const rawText = index.text || "";
  const normalizedToRaw = [];
  let normalizedText = "";
  let lastWasWhitespace = false;
  for (let i = 0; i < rawText.length; i += 1) {
    const char = rawText[i];
    const isWhitespace = /\s/.test(char);
    if (isWhitespace) {
      if (!lastWasWhitespace) {
        normalizedText += " ";
        normalizedToRaw.push(i);
      }
      lastWasWhitespace = true;
      continue;
    }
    normalizedText += char;
    normalizedToRaw.push(i);
    lastWasWhitespace = false;
  }
  return {
    ...index,
    rawTextLength: rawText.length,
    normalizedText,
    normalizedToRaw,
  };
};

const findIndexesInText = (haystack, needle) => {
  const indexes = [];
  let fromIndex = 0;
  while (fromIndex <= haystack.length) {
    const index = haystack.indexOf(needle, fromIndex);
    if (index === -1) break;
    indexes.push(index);
    fromIndex = index + 1;
  }
  return indexes;
};

const normalizedSpanToRawSpan = (mapping, start, length, rawTextLength) => {
  if (!Array.isArray(mapping) || !length) return null;
  const startRaw = mapping[start];
  const endRawChar = mapping[start + length - 1];
  if (!Number.isFinite(startRaw) || !Number.isFinite(endRawChar)) return null;
  const endRaw = Math.min(rawTextLength, endRawChar + 1);
  if (endRaw <= startRaw) return null;
  return { startRaw, endRaw };
};

const createRangeFromRawOffsets = (nodes, startRaw, endRaw) => {
  const startPosition = locateTextPosition(nodes, startRaw);
  const endPosition = locateTextPosition(nodes, endRaw);
  if (!startPosition || !endPosition) return null;
  const range = document.createRange();
  range.setStart(startPosition.node, startPosition.offset);
  range.setEnd(endPosition.node, endPosition.offset);
  if (range.collapsed) return null;
  return range;
};

// ── Batch auto-highlight ─────────────────────────────────
// Build the text index once, locate every span, apply from the end of the document backwards
// (so earlier raw offsets stay valid while the DOM mutates), then persist all
// entries with a single storage write.
// AI 引用時常改動空白與標點（直引號／彎引號、破折號、中英文之間的空格、跨段落）。
// 比對時把這些差異摺疊掉，字元一對一對應回原文位置。
const foldForMatching = (char) => {
  if (/[\s\u200b-\u200d\ufeff]/.test(char)) return "";
  if (/['‘’＇]/.test(char)) return "'";
  if (/["“”＂]/.test(char)) return '"';
  if (/[-‐-―−]/.test(char)) return "-";
  const lower = char.toLowerCase();
  return lower.length === 1 ? lower : char;
};

const buildFoldedIndex = (searchIndex) => {
  if (searchIndex.folded) return searchIndex.folded;
  const raw = searchIndex.text || "";
  const toRaw = [];
  let text = "";
  for (let i = 0; i < raw.length; i += 1) {
    const folded = foldForMatching(raw[i]);
    if (!folded) continue;
    text += folded;
    toRaw.push(i);
  }
  searchIndex.folded = { text, toRaw };
  return searchIndex.folded;
};

// 英文名詞不標在單字中間（test 不標 latest 的字尾）；中文沒有這個問題。
const isWholeWordSpan = (searchIndex, span) => {
  const raw = searchIndex.text || "";
  const isWordChar = (char) => Boolean(char) && /[A-Za-z0-9]/.test(char);
  const cutsStart = isWordChar(raw[span.startRaw]) && isWordChar(raw[span.startRaw - 1]);
  const cutsEnd = isWordChar(raw[span.endRaw - 1]) && isWordChar(raw[span.endRaw]);
  return !cutsStart && !cutsEnd;
};

const findFoldedSpan = (searchIndex, targetText, takenIntervals, accept) => {
  const needle = [...String(targetText || "")].map(foldForMatching).join("");
  if (!needle) return null;
  const { text, toRaw } = buildFoldedIndex(searchIndex);
  for (const start of findIndexesInText(text, needle)) {
    const span = { startRaw: toRaw[start], endRaw: toRaw[start + needle.length - 1] + 1 };
    if (takenIntervals.some((iv) => span.startRaw < iv.endRaw && span.endRaw > iv.startRaw)) continue;
    if (accept(searchIndex, span)) return span;
  }
  return null;
};

const findSpanForTextInIndex = (searchIndex, targetText, takenIntervals, accept = () => true) => {
  const normalizedNeedle = normalizeWhitespace(targetText);
  if (!normalizedNeedle || !searchIndex?.normalizedText) return null;
  const attempts = [
    { haystack: searchIndex.normalizedText, needle: normalizedNeedle },
    {
      haystack: searchIndex.normalizedTextLower,
      needle: normalizedNeedle.toLowerCase(),
    },
  ];
  for (const attempt of attempts) {
    const indexes = findIndexesInText(attempt.haystack, attempt.needle);
    for (const start of indexes) {
      const rawSpan = normalizedSpanToRawSpan(
        searchIndex.normalizedToRaw,
        start,
        attempt.needle.length,
        searchIndex.rawTextLength
      );
      if (!rawSpan) continue;
      const overlaps = takenIntervals.some(
        (iv) => rawSpan.startRaw < iv.endRaw && rawSpan.endRaw > iv.startRaw
      );
      if (overlaps || !accept(searchIndex, rawSpan)) continue;
      return rawSpan;
    }
  }
  return findFoldedSpan(searchIndex, targetText, takenIntervals, accept);
};

const applyAutoHighlightTasksBatch = async (tasks, usePreview, targetPageKey = pageKey) => {
  await domainPolicyLoaded;if(!domainAllowsHighlights())throw new Error(t('sidebar.domainDisabled'));
  if (targetPageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
  const searchIndex = buildNormalizedSearchIndex();
  if (searchIndex) {
    searchIndex.normalizedTextLower = searchIndex.normalizedText.toLowerCase();
  }
  let skippedCount = 0;
  const located = [];
  const unmatched = [];
  const takenIntervals = [];
  if (searchIndex) {
    // 段落優先、長的優先：名詞常出現在重點句裡，不能讓名詞把整句擠掉。
    const ordered = [...tasks].sort((a, b) =>
      (a.kind === "term") - (b.kind === "term") || String(b.text).length - String(a.text).length
    );
    for (const task of ordered) {
      const accept = task.kind === "term" ? isWholeWordSpan : undefined;
      const span = findSpanForTextInIndex(searchIndex, task.text, takenIntervals, accept);
      if (!span) {
        skippedCount += 1;
        // 文字其實在頁面上，只是落在別的標記裡：不是「找不到」。
        task.covered = Boolean(findSpanForTextInIndex(searchIndex, task.text, [], accept));
        unmatched.push(task);
        continue;
      }
      takenIntervals.push(span);
      located.push({ task, span });
    }
  } else {
    skippedCount = tasks.length;
    unmatched.push(...tasks);
  }

  // Apply back-to-front: wrapping a later range only splits text nodes inside
  // it, so cached node references / offsets before it remain valid.
  located.sort((a, b) => b.span.startRaw - a.span.startRaw);

  const newEntries = [];
  let appliedCount = 0;
  for (const { task, span } of located) {
    try {
      const range = createRangeFromRawOffsets(
        searchIndex.nodes,
        span.startRaw,
        span.endRaw
      );
      if (!range) {
        skippedCount += 1;
        unmatched.push(task);
        continue;
      }
      const ancestor =
        range.commonAncestorContainer instanceof HTMLElement
          ? range.commonAncestorContainer
          : range.commonAncestorContainer?.parentElement;
      if (
        (ancestor && isEditableElement(ancestor)) ||
        rangeTouchesExistingHighlight(range)
      ) {
        skippedCount += 1;
        task.covered = rangeTouchesExistingHighlight(range);
        unmatched.push(task);
        continue;
      }
      if (usePreview) {
        const result = applyPreviewHighlight(range, task.color, task.reason, task.extra, task.source, task.kind);
        if (result) {
          previewData.push(result);
          appliedCount += 1;
        } else {
          skippedCount += 1;
          unmatched.push(task);
        }
        continue;
      }
      const snapshot = serializeRange(range.cloneRange());
      const text = normalizeWhitespace(snapshot.text);
      if (!text) {
        skippedCount += 1;
        unmatched.push(task);
        continue;
      }
      const highlightId = `hk-ai-${Date.now()}-${Math.floor(Math.random() * 100000)}`;
      const normalizedColor = toHexColor(task.color || DEFAULT_COLOR);
      const note = formatAiNote(task.reason, task.extra, task.source);
      wrapRangeWithHighlight(range, normalizedColor, highlightId);
      setAllMarksMetadata(highlightId, { color: normalizedColor, note, kind: task.kind });
      newEntries.push({
        id: highlightId,
        color: normalizedColor,
        text: snapshot.text,
        range: snapshot,
        url: targetPageKey,
        createdAt: Date.now(),
        note,
        ...(task.kind ? { kind: task.kind } : {}),
      });
      appliedCount += 1;
    } catch (error) {
      console.debug("套用 AI 重點失敗", error);
      skippedCount += 1;
    }
  }

  if (newEntries.length) {
    try {
      await appendStoredHighlights(newEntries, targetPageKey);
    } catch (error) {
      if (targetPageKey === pageKey) {
        for (const entry of newEntries) {
          document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${CSS.escape(entry.id)}"]`).forEach(unwrapHighlightElement);
        }
      }
      throw error;
    }
  }
  return { appliedCount, skippedCount, unmatched };
};

const callOpenAI = async (key, prompt, options = {}) => {
  const systemPrompt =
    options.systemPrompt ||
    "You are a note-taking assistant who produces concise, easy-to-read study notes. Write in the language the user asks for.";
  const payload = {
    model: aiSettings.openaiModel || DEFAULT_OPENAI_MODEL,
    messages: [
      {
        role: "system",
        content: systemPrompt,
      },
      { role: "user", content: prompt },
    ],
  };
  if (options.jsonMode) {
    payload.response_format = { type: "json_object" };
  }

  const response = await fetch("https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      Authorization: `Bearer ${key}`,
    },
    body: JSON.stringify(payload),
  });

  if (!response.ok) {
    const errorText = await response.text();
    if (options.jsonMode && response.status === 400) {
      return callOpenAI(key, prompt, { ...options, jsonMode: false });
    }
    throw new Error(t("ai.errOpenaiApi", { error: errorText }));
  }

  const json = await response.json();
  const text = json?.choices?.[0]?.message?.content;
  if (!text) {
    throw new Error(t("ai.errOpenaiEmpty"));
  }
  return text.trim();
};

const callGemini = async (key, prompt, options = {}) => {
  const model = aiSettings.geminiModel || DEFAULT_GEMINI_MODEL;
  const payload = {
    contents: [
      {
        role: "user",
        parts: [{ text: prompt }],
      },
    ],
  };
  if (options.jsonMode) {
    payload.generationConfig = {
      responseMimeType: "application/json",
    };
  }
  const response = await fetch(
    `https://generativelanguage.googleapis.com/v1/models/${model}:generateContent`,
    {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-goog-api-key": key,
      },
      body: JSON.stringify(payload),
    }
  );

  if (!response.ok) {
    const errorText = await response.text();
    if (response.status === 404 && model !== DEFAULT_GEMINI_MODEL) {
      aiSettings.geminiModel = DEFAULT_GEMINI_MODEL;
      await persistAISettings();
      return callGemini(key, prompt, options);
    }
    if (options.jsonMode && response.status === 400) {
      return callGemini(key, prompt, { ...options, jsonMode: false });
    }
    throw new Error(t("ai.errGeminiApi", { error: errorText }));
  }

  const json = await response.json();
  const parts = json?.candidates?.[0]?.content?.parts;
  const text = parts?.map((part) => part.text).join("\n");
  if (!text) {
    throw new Error(t("ai.errGeminiEmpty"));
  }
  return text.trim();
};

const saveGeneratedNote = async (pageUrl, notePayload) => {
  try {
    const stored = await chrome.storage?.local.get("hkGeneratedNotes");
    const previous = stored?.hkGeneratedNotes?.[pageUrl] || {};
    // 舊版把文章全文存在 prompt，覆寫時順便丟掉。
    const { prompt: _oldPrompt, ...merged } = { ...previous, ...notePayload, formatVersion: 2 };
    const nextNotes = {
      ...(stored?.hkGeneratedNotes ?? {}),
      [pageUrl]: merged,
    };
    await chrome.storage?.local.set({ hkGeneratedNotes: nextNotes });
    return merged;
  } catch (error) {
    console.debug("儲存筆記失敗", error);
    reportHighlightWriteError(error);
  }
};

const clearPageHighlights = async (source = pageKey) => {
  const marks = source === pageKey ? [...document.querySelectorAll(`.${HIGHLIGHT_CLASS}`)] : [];
  const previews = new Set(previewData.filter(item => item.data.url === source));
  await writeHighlightMutation({type:"HK_DELETE_PAGE_HIGHLIGHTS",pageKey:source,ids:null});
  previewData = previewData.filter(item => !previews.has(item));
  if (previewUndo?.pageKey === source && !previewData.some(item => item.data.url === source)) previewUndo = null;
  if (source !== pageKey) return;
  marks.forEach(unwrapHighlightElement);
  if (!previewData.length) hidePreviewConfirmBar();
};

// 刪除側欄的單一項目：頁面標記、預覽與 AI 導覽清單都要一起移除，否則會以「不在頁面上」再出現。
const deleteGuideItem = async ({ text, kind }) => {
  const deletingKey=pageKey;
  const sameItem = (item) => {
    if (HkParsers.looseKey(item?.text || "") !== HkParsers.looseKey(text || "")) return false;
    return kind === "term" ? item.kind === "term" : item.kind !== "term";
  };
  const removeMarks = (id) => {
    if(deletingKey!==pageKey)return;
    document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${id}"]`).forEach(unwrapHighlightElement);
  };
  const entries = await getStoredHighlights(deletingKey);
  entries.filter(sameItem).forEach((item) => removeMarks(item.id));
  if (entries.some(sameItem)) await setStoredHighlights(entries.filter((item) => !sameItem(item)),deletingKey);
  if(deletingKey===pageKey){
  previewData = previewData.filter((item) => {
    if (!sameItem(item.data)) return true;
    removeMarks(item.data.id);
    return false;
  });
  if (previewData.length) showPreviewConfirmBar(previewData.length);
  else {
    previewUndo = null;
    hidePreviewConfirmBar();
  }
  }
  const stored = await chrome.storage.local.get("hkGeneratedNotes");
  const note = stored?.hkGeneratedNotes?.[deletingKey];
  if (note) {
    const keepTerm = (item) => !sameItem({ ...item, kind: "term" });
    const keepPassage = (item) => !sameItem({ ...item, kind: "passage" });
    const next = {
      ...note,
      guideTerms: (note.guideTerms || []).filter(keepTerm),
      unlocatedTerms: (note.unlocatedTerms || []).filter(keepTerm),
      guideHighlights: (note.guideHighlights || []).filter(keepPassage),
      unlocatedHighlights: (note.unlocatedHighlights || []).filter(keepPassage),
    };
    await chrome.storage.local.set({ hkGeneratedNotes: { ...stored.hkGeneratedNotes, [deletingKey]: next } });
  }
};

// 刪除這篇文章的全部筆記：標記、脈絡、名詞、地圖、標籤與個人筆記。
const deletePageNotes = async () => {
  const deletingKey=pageKey;
  document.querySelectorAll(`.${HIGHLIGHT_CLASS}`).forEach(unwrapHighlightElement);
  previewData = [];
  previewUndo = null;
  hidePreviewConfirmBar();
  destroyGuidedBar();
  const keys = [PAGE_META_KEY, "hkGeneratedNotes", MINDMAP_STORAGE_KEY, "hkPersonalNotes"];
  const stored = await chrome.storage.local.get(keys);
  const updates = {};
  keys.forEach((key) => {
    if (!stored[key]?.[deletingKey]) return;
    const { [deletingKey]: _removed, ...rest } = stored[key];
    updates[key] = rest;
  });
  if (Object.keys(updates).length) await chrome.storage.local.set(updates);
  const deskDeleted = await chrome.runtime.sendMessage({type:"HK_DESK_BATCH",operations:[{pageKey:deletingKey,value:null}]});
  if (!deskDeleted?.success) throw new Error(deskDeleted?.error || t("storage.saveFailed"));
  await chrome.storage.local.remove(deletingKey);
};

const applyPreviewHighlight = (range, color, reason, extra = "", source = "", kind) => {
  const snapshot = serializeRange(range.cloneRange());
  const text = normalizeWhitespace(snapshot.text);
  if (!text) return null;
  const highlightId = `hk-ai-preview-${Date.now()}-${Math.floor(Math.random() * 100000)}`;
  const normalizedColor = toHexColor(color || DEFAULT_COLOR);
  const note = formatAiNote(reason, extra, source);
  const highlightEl = wrapRangeWithHighlight(range, normalizedColor, highlightId);
  if (highlightEl) highlightEl.classList.add("hk-highlight-preview");
  setAllMarksMetadata(highlightId, { color: normalizedColor, note, kind });
  document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${highlightId}"]`).forEach(el => el.classList.add("hk-highlight-preview"));
  return {
    el: highlightEl,
    data: {
      id: highlightId,
      color: normalizedColor,
      text: snapshot.text,
      range: snapshot,
      url: pageKey,
      createdAt: Date.now(),
      note,
      ...(kind ? { kind } : {}),
    },
  };
};

const showPreviewConfirmBar = (count) => {
  let bar = document.getElementById("hk-preview-bar");
  if (!bar) {
    bar = document.createElement("div");
    bar.id = "hk-preview-bar";
    bar.className = "hk-preview-bar";
    const msg = document.createElement("span");
    msg.id = "hk-preview-bar-msg";
    msg.className = "hk-preview-bar-msg";
    const confirmBtn = document.createElement("button");
    confirmBtn.type = "button";
    confirmBtn.className = "hk-preview-bar-confirm";
    confirmBtn.textContent = t("panel.previewConfirm");
    confirmBtn.addEventListener("click", () => {
      const source = pageKey;
      confirmPreviewHighlights().catch(error => {
        if (source === pageKey) showHkToast(error?.message || t("storage.saveFailed"), { isError: true });
      });
    });
    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "hk-preview-bar-cancel";
    cancelBtn.textContent = t("panel.previewCancel");
    cancelBtn.addEventListener("click", () => cancelPreviewHighlights());
    bar.appendChild(msg);
    bar.appendChild(confirmBtn);
    bar.appendChild(cancelBtn);
    document.body.appendChild(bar);
  }
  const msg = document.getElementById("hk-preview-bar-msg");
  if (msg) msg.textContent = t("panel.previewMessage", { count });
  bar.querySelectorAll("button").forEach(button => { button.disabled = confirmingPreviews.has(pageKey) || applyingGuides.has(pageKey); });
  bar.hidden = false;
};

const hidePreviewConfirmBar = () => {
  const bar = document.getElementById("hk-preview-bar");
  if (bar) bar.hidden = true;
};

const confirmPreviewHighlights = async () => {
  const source = pageKey;
  const title = document.title;
  const toSave = previewData.filter(item => item.data.url === source);
  if (!toSave.length || confirmingPreviews.has(source) || applyingGuides.has(source)) return;
  const committed = new Set(toSave.map(item => item.data.id));
  confirmingPreviews.add(source);
  showPreviewConfirmBar(toSave.length);
  try {
    await appendStoredHighlights(toSave.map(item => item.data), source);
    previewData = previewData.filter(item => item.data.url !== source || !committed.has(item.data.id));
    if (previewUndo?.pageKey === source && !previewData.some(item => item.data.url === source)) previewUndo = null;
    if (source === pageKey) {
      committed.forEach(id => document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${CSS.escape(id)}"]`)
        .forEach(el => el.classList.remove("hk-highlight-preview")));
    }
  } finally {
    confirmingPreviews.delete(source);
    if (source === pageKey) {
      const remaining = previewData.filter(item => item.data.url === source).length;
      if (remaining) showPreviewConfirmBar(remaining);
      else hidePreviewConfirmBar();
    }
  }
  await ensurePageMetaTitle(source, title);
  if (source !== pageKey) return;
  notifyPageChanged();
};

const restorePreviewUndo = async (undo) => {
  const key = undo.pageKey;
  const stored = await chrome.storage.local.get(["hkGeneratedNotes", MINDMAP_STORAGE_KEY]);
  const updates = {};
  const restore = (mapKey, value, applied) => {
    const map = stored[mapKey];
    if (!applied || JSON.stringify(map?.[key]) !== JSON.stringify(applied)) return;
    const next = { ...(map || {}) };
    if (value === undefined) delete next[key];
    else next[key] = value;
    updates[mapKey] = next;
  };
  restore("hkGeneratedNotes", undo.note, undo.noteApplied);
  restore(MINDMAP_STORAGE_KEY, undo.mindmap, undo.mindmapApplied);
  if (Object.keys(updates).length) await chrome.storage.local.set(updates);
  if (undo.addedTags?.size) await patchPageMetadata(key, { type: "remove-tags", tags: [...undo.addedTags] });
  // 只還原預覽實際修改、而且之後未再被編輯的欄位。
  if (undo.highlightEdits.size) {
    const result = await writeHighlightMutation({type:"HK_GUIDE_HIGHLIGHT_NOTES",pageKey:key,
      restore:true,edits:[...undo.highlightEdits.values()]});
    if (key === pageKey) result.edits.forEach(({id,after}) => setAllMarksMetadata(id,{note:after.note??"",kind:after.kind}));
  }
};

// 側欄不一定收得到 storage 事件（內容沒變時），明確通知它重讀。
const notifyPageChanged = () => {
  try {
    const runtime = globalThis.chrome?.runtime;
    if (!runtime?.id) return;
    runtime.sendMessage({ type: "HK_PAGE_CHANGED", pageKey }).catch(() => {});
  } catch (error) {
    if (error?.message !== "Extension context invalidated.") throw error;
  }
};

const cancelPreviewHighlights = async () => {
  if (confirmingPreviews.has(pageKey) || applyingGuides.has(pageKey)) return;
  const toRemove = [...previewData];
  const undo = previewUndo;
  previewData = [];
  previewUndo = null;
  hidePreviewConfirmBar();
  toRemove.forEach((item) => {
    document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${item.data.id}"]`).forEach(unwrapHighlightElement);
  });
  try {
    if (undo?.pageKey === pageKey) await restorePreviewUndo(undo);
  } catch (error) {
    console.debug("還原預覽前的筆記失敗", error);
  }
  notifyPageChanged();
};

// AI 回傳的「標籤」區塊：解析後併入目前頁面既有標籤（聯集，不覆蓋手動加的），
// 回傳實際新增的標籤數。
const applyAiPageTags = async (rawTagsSection, targetPageKey = pageKey, previewTags) => {
  const aiTags = HkParsers.parsePageTags(rawTagsSection);
  if (!aiTags.length) return 0;
  const { added } = await patchPageMetadata(targetPageKey, { type: "add-tags", tags: aiTags });
  if (previewTags) added.forEach(tag => previewTags.add(tag));
  return added.length;
};

const applyNotePayload = async (noteText, { context, source = pageKey } = {}) => {
  const notePayload = {
    ...(typeof noteText === "string" && noteText.trim() ? { note: noteText } : {}),
    ...(typeof context === "string" && context.trim() ? { context: context.trim() } : {}),
    provider: aiSettings.provider === "gemini-web" ? "gemini-web" : "chatgpt",
    model: aiSettings.provider === "gemini-web" ? "gemini-web" : "chatgpt-web",
    generatedAt: Date.now(),
    url: source,
  };
  await saveGeneratedNote(source, notePayload);
  return notePayload;
};

// 套用「分享的筆記」到當前頁面：標註走 AI 套用管線（文字重新定位、
// 保留顏色與註解），摘要／心智圖／標籤／標題各自寫入。
// payload: { title, tags, hl:[{text,note,color}], note, mindmap }
const applySharedPayload = async (payload, { overwrite = false, source = pageKey } = {}) => {
  if (source !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
  const title = payload.title || document.title;
  if (overwrite) {
    await clearPageHighlights(source);
  }
  let highlight = null;
  const items = Array.isArray(payload.hl) ? payload.hl : [];
  if (items.length) {
    const latestPalette = await refreshPaletteFromStorage();
    const usageCounts = await collectColorUsageCounts();
    const preferredPalette = sortPaletteByUsage(latestPalette, usageCounts);
    const tasks = normalizeAutoHighlightItems(
      items.map((item) => ({
        text: item.text,
        color: item.color,
        reason: item.note,
        kind: item.kind,
      })),
      preferredPalette
    );
    if (tasks.length) {
      if (source !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
      const { appliedCount, skippedCount } = await applyAutoHighlightTasksBatch(
        tasks,
        false, source // 分享匯入不走預覽，直接套用
      );
      highlight = { appliedCount, skippedCount, previewing: false };
    }
  }
  const noteText = (payload.note || "").trim();
  const context = typeof payload.context === "string" ? payload.context.trim() : "";
  if (noteText || context) {
    await applyNotePayload(noteText, { context, source });
  }
  if (typeof payload.personalNote === "string") {
    const stored = await chrome.storage.local.get("hkPersonalNotes");
    const personalNotes = { ...(stored?.hkPersonalNotes || {}) };
    personalNotes[source] = { text: payload.personalNote, updatedAt: Date.now() };
    await chrome.storage.local.set({ hkPersonalNotes: personalNotes });
  }
  const outline = (payload.mindmap || "").trim();
  if (outline) {
    try {
      const tree = parseMindmapOutline(outline);
      if (tree) {
        await saveMindmap(outline, tree.title, source);
      }
    } catch (mapError) {
      console.debug("寫入分享心智圖失敗", mapError);
    }
  }
  let tagsAdded = 0;
  const tags = Array.isArray(payload.tags) ? payload.tags.filter(Boolean) : [];
  if (tags.length) {
    try {
      tagsAdded = await applyAiPageTags(tags.join(", "), source);
    } catch (tagError) {
      console.debug("匯入分享標籤失敗", tagError);
    }
  }
  await ensurePageMetaTitle(source, title);
  if (!highlight && !noteText && !context && typeof payload.personalNote !== "string") {
    throw new Error(t("ai.errUnrecognized"));
  }
  return { highlight, noteImported: Boolean(noteText), tagsAdded };
};

// 貼上的是別人分享的筆記 Markdown：轉成分享 payload 走同一條匯入管線。
const importSharedMarkdown = async (shared) => {
  const applied = await applySharedPayload({
    title: shared.title,
    tags: shared.tags,
    hl: shared.items.map((item) => ({ text: item.text, note: item.note, kind: item.kind })),
    note: shared.summary,
    context: shared.context,
    ...(typeof shared.personalNote === "string" ? { personalNote: shared.personalNote } : {}),
    mindmap: shared.outline,
  });
  const otherPage = shared.url && normalizePageKey(shared.url) !== pageKey;
  const summary = t("ai.appliedCount", { applied: applied.highlight?.appliedCount || 0 });
  return {
    success: true,
    shared: true,
    summary: (otherPage ? t("share.mdOtherPage") : "") + summary,
  };
};

const parseTags = (input) => {
  if (typeof input !== "string") return [];
  return Array.from(
    new Set(
      input
        .split(/[,，、\n]+/)
        .map((tag) => tag.trim())
        .filter(Boolean)
    )
  );
};


const isValidPageKey = (key) => {
  if (typeof key !== "string") return false;
  try {
    const url = new URL(key);
    return ["http:", "https:"].includes(url.protocol);
  } catch (_error) {
    return false;
  }
};

const parseImportedHighlightsPayload = (rawText) => {
  let parsed;
  try {
    parsed = JSON.parse(rawText);
  } catch (_error) {
    throw new Error(t("ai.errJsonInvalid"));
  }
  if (Array.isArray(parsed)) return parsed;
  if (parsed && Array.isArray(parsed.entries)) return parsed.entries;
  if (parsed && typeof parsed === "object") return [parsed];
  return [];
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
  const url =
    typeof entry.url === "string"
      ? entry.url
      : typeof entry.pageUrl === "string"
      ? entry.pageUrl
      : null;
  if (!url) return null;
  const range = entry.range;
  if (
    !range ||
    typeof range.startXPath !== "string" ||
    typeof range.endXPath !== "string"
  ) {
    return null;
  }
  const color = toHexColor(entry.color || DEFAULT_COLOR);
  const normalized = {
    id: `hk-import-${Date.now()}-${Math.floor(
      Math.random() * 100000
    )}-${index}`,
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
  return normalized;
};

const importHighlightsFromEntries = async (rawEntries) => {
  if (!storage) throw new Error(t("ai.errStorageAccess"));
  const normalized = rawEntries
    .map((entry, index) => normalizeImportedHighlightEntry(entry, index))
    .filter(Boolean);
  if (!normalized.length) {
    throw new Error(t("ai.errNoHighlightImport"));
  }
  const grouped = new Map();
  normalized.forEach((entry) => {
    if (!grouped.has(entry.url)) {
      grouped.set(entry.url, []);
    }
    grouped.get(entry.url).push(entry);
  });
  const urls = Array.from(grouped.keys());
  const existing = await storage.get(urls);
  const updates = {};
  grouped.forEach((list, url) => {
    const current = Array.isArray(existing[url]) ? existing[url] : [];
    updates[url] = [
      ...current,
      ...list.map(({ title, ...rest }) => rest),
    ];
  });
  if (Object.keys(updates).length) {
    await storage.set(updates);
  }
  await Promise.all(
    normalized
      .filter((entry) => entry.title)
      .map((entry) => ensurePageMetaTitle(entry.url, entry.title))
  );
  const newColors = Array.from(
    new Set(
      normalized
        .map((entry) => entry.color)
        .filter((color) => !colorPalette.includes(color))
    )
  );
  if (newColors.length) {
    await persistColorPalette([...colorPalette, ...newColors]);
  }
  return normalized.length;
};

const focusHighlightElement = (id) => {
  if (!id) return;
  const element = document.querySelector(`[${HIGHLIGHT_ATTR}="${id}"]`);
  if (!element) return;
  closeHighlightMenu();
  const scrollTarget =
    translatedHighlightOverlays.get(id)?.range?.startContainer?.parentElement ||
    getHighlightVisualElement(element);
  scrollTarget?.scrollIntoView?.({ behavior: "smooth", block: "center" });
  const focusElement = getHighlightVisualElement(element);
  focusElement?.classList.add("hk-highlight-focus");
  window.setTimeout(() => {
    focusElement?.classList.remove("hk-highlight-focus");
  }, 1600);
};

// 管理頁「跳到原文」：寫入 hkFocusHighlight 後開分頁，本頁載入時撈出並聚焦該標註。
const FOCUS_HIGHLIGHT_KEY = "hkFocusHighlight";
const checkPendingFocusHighlight = async () => {
  if (!storage) return;
  try {
    const stored = await storage.get(FOCUS_HIGHLIGHT_KEY);
    const req = stored?.[FOCUS_HIGHLIGHT_KEY];
    if (!req || req.url !== pageKey || !req.id) return;
    if (req.at && Date.now() - req.at > 60000) {
      await storage.remove(FOCUS_HIGHLIGHT_KEY);
      return;
    }
    const element = document.querySelector(`[${HIGHLIGHT_ATTR}="${req.id}"]`);
    if (!element) return; // 還沒還原到，下次 restore 再試
    await storage.remove(FOCUS_HIGHLIGHT_KEY);
    focusHighlightElement(req.id);
  } catch (error) {
    console.debug("聚焦指定標註失敗", error);
  }
};

// 掃過所有頁面的標註，把舊的飽和色換成對應的新淺色。回傳換掉的筆數。
const recolorLegacyHighlights = async () => {
  if (!storage) throw new Error(t("ai.errStorageUnavailable"));
  const all = await storage.get(null);
  const patch = {};
  let changed = 0;

  Object.entries(all || {}).forEach(([key, value]) => {
    if (!/^https?:/i.test(key) || !Array.isArray(value)) return;
    let touched = false;
    const next = value.map((entry) => {
      const mapped = LEGACY_COLOR_MAP[toHexColor(entry?.color || "")];
      if (!mapped) return entry;
      touched = true;
      changed += 1;
      return { ...entry, color: mapped };
    });
    if (touched) patch[key] = next;
  });

  if (!changed) return 0;
  await storage.set(patch);

  // 本頁的標記直接改色，不用重新整理。
  document.querySelectorAll(`.${HIGHLIGHT_CLASS}`).forEach((el) => {
    const mapped = LEGACY_COLOR_MAP[toHexColor(el.dataset?.hkColor || "")];
    if (mapped) setHighlightMetadata(el, { color: mapped });
  });
  colorUsageCache = null;
  return changed;
};

const applyColorChange = async (color) => {
  if (!activeHighlight || !activeHighlightId) return;
  const id = activeHighlightId;
  const source = pageKey;
  const nextColor = toHexColor(color || DEFAULT_COLOR);
  const stillSelected = () => source === pageKey && id === activeHighlightId && currentColor === nextColor;
  currentColor = nextColor;
  if (highlightMenuEls?.colorInput) {
    highlightMenuEls.colorInput.value = nextColor;
  }
  try {
    if (!await updateHighlightEntry(id, { color: nextColor }, source)) throw new Error(t("sidebar.noMatch"));
    if (source === pageKey) setAllMarksMetadata(id, { color: nextColor });
    if (!colorPalette.includes(nextColor)) await persistColorPalette([...colorPalette, nextColor]);
    try {
      await chrome.storage?.local.set({ hkLastColor: currentColor });
    } catch (storageError) {
      console.debug("更新預設 highlight 顏色失敗", storageError);
    }
    if (stillSelected()) setHighlightMenuStatus(t("menu.colorUpdated"));
  } catch (error) {
    console.debug("更新 highlight 顏色失敗", error);
    if (stillSelected()) setHighlightMenuStatus(t("menu.colorUpdateFailed"), true);
  }
};

const handleSaveNote = async () => {
  if (!activeHighlight || !activeHighlightId || !highlightMenuEls?.noteField) {
    return;
  }
  const id = activeHighlightId;
  const source = pageKey;
  const field = highlightMenuEls.noteField;
  const note = field.value ?? "";
  const trimmedNote = note.trim();
  const sameDraft = () => source === pageKey && id === activeHighlightId && highlightMenuEls?.noteField === field && field.value === note;
  try {
    if (!await updateHighlightEntry(id, { note: trimmedNote }, source)) throw new Error(t("sidebar.noMatch"));
    if (source === pageKey) setAllMarksMetadata(id, { note: trimmedNote });
    if (sameDraft()) {
      field.value = trimmedNote;
      setHighlightMenuStatus(t("menu.noteSaved"));
    }
  } catch (error) {
    console.debug("儲存 highlight 註解失敗", error);
    if (sameDraft()) setHighlightMenuStatus(t("menu.noteSaveFailed"), true);
  }
};

const handleDeleteHighlight = async () => {
  if (!activeHighlight || !activeHighlightId) return;
  const idToRemove = activeHighlightId;
  const source = pageKey;
  closeHighlightMenu();
  try {
    await deleteHighlightEntry(idToRemove, source);
    // 跨段落的劃線有好幾個標記，要一起移除。
    if (source === pageKey) document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${CSS.escape(idToRemove)}"]`).forEach(unwrapHighlightElement);
  } catch (error) {
    console.debug("刪除 highlight 失敗", error);
  }
};

const ensureHighlightMenu = () => {
  if (highlightMenu) return highlightMenu;

  const container = document.createElement("div");
  container.id = HIGHLIGHT_MENU_ID;
  container.className = "hk-highlight-menu";
  container.style.display = "none";

  const header = document.createElement("div");
  header.className = "hk-menu-header";
  header.textContent = t("detail.heading");
  container.appendChild(header);

  const colorWrapper = document.createElement("div");
  colorWrapper.className = "hk-menu-section hk-menu-colors";

  const colorLabel = document.createElement("label");
  colorLabel.className = "hk-menu-label";
  colorLabel.textContent = t("detail.colorLabel");

  const colorInput = document.createElement("input");
  colorInput.type = "color";
  colorInput.className = "hk-menu-color-input";
  colorInput.value = DEFAULT_COLOR;
  colorLabel.appendChild(colorInput);

  const swatchGroup = document.createElement("div");
  swatchGroup.className = "hk-menu-swatches";
  colorWrapper.appendChild(colorLabel);
  colorWrapper.appendChild(swatchGroup);
  container.appendChild(colorWrapper);

  const noteWrapper = document.createElement("div");
  noteWrapper.className = "hk-menu-section";
  const noteLabel = document.createElement("label");
  noteLabel.className = "hk-menu-label";
  noteLabel.textContent = t("detail.noteLabel");
  const menuTranslateBtn = document.createElement("button");
  menuTranslateBtn.type = "button";
  menuTranslateBtn.className = "hk-menu-translate-btn";
  menuTranslateBtn.textContent = t("detail.translate");
  menuTranslateBtn.title = t("detail.translateTitle");
  menuTranslateBtn.addEventListener("click", () => {
    if (!activeHighlight) return;
    const text = getHighlightText(activeHighlight);
    if (!text) return;
    const rect = getHighlightVisualRect(activeHighlight);
    showTranslateCard(text, rect, activeHighlight);
  });
  noteLabel.appendChild(menuTranslateBtn);
  const noteField = document.createElement("textarea");
  noteField.className = "hk-menu-note";
  noteField.rows = 3;
  noteField.placeholder = t("detail.notePlaceholder");
  noteWrapper.appendChild(noteLabel);
  noteWrapper.appendChild(noteField);
  container.appendChild(noteWrapper);

  const actions = document.createElement("div");
  actions.className = "hk-menu-actions";
  const saveNoteBtn = document.createElement("button");
  saveNoteBtn.type = "button";
  saveNoteBtn.className = "hk-menu-btn hk-menu-btn-primary";
  saveNoteBtn.textContent = t("detail.saveNote");
  saveNoteBtn.addEventListener("click", handleSaveNote);

  const deleteBtn = document.createElement("button");
  deleteBtn.type = "button";
  deleteBtn.className = "hk-menu-btn hk-menu-btn-danger";
  deleteBtn.textContent = t("detail.deleteHighlight");
  deleteBtn.addEventListener("click", handleDeleteHighlight);

  const pinBtn = document.createElement("button");
  pinBtn.type = "button";
  pinBtn.className = "hk-menu-desk-btn";
  pinBtn.setAttribute("aria-label", t("desk.extract"));
  pinBtn.title = t("desk.extract");
  pinBtn.appendChild(createDeskExtractIcon());
  pinBtn.addEventListener("click", () => {
    if (activeHighlightId) globalThis.HkReadingDeskUI?.pin(activeHighlightId).catch(error => showHkToast(error.message, {isError:true}));
  });
  header.appendChild(pinBtn);
  actions.appendChild(saveNoteBtn);
  actions.appendChild(deleteBtn);
  container.appendChild(actions);

  const status = document.createElement("div");
  status.className = "hk-menu-status";
  container.appendChild(status);

  colorInput.addEventListener("input", (event) => {
    const nextColor = toHexColor(event.target.value || DEFAULT_COLOR);
    if (activeHighlight && activeHighlightId) {
      setAllMarksMetadata(activeHighlightId, {
        color: nextColor,
        note: activeHighlight.dataset.hkNote ?? "",
      });
    }
    currentColor = nextColor;
  });
  colorInput.addEventListener("change", (event) => {
    applyColorChange(event.target.value);
  });

  container.addEventListener("mousedown", (event) => {
    event.stopPropagation();
  });

  highlightMenu = container;
  highlightMenuEls = {
    container,
    colorInput,
    noteField,
    status,
    swatchGroup,
  };

  renderHighlightMenuSwatches();

  document.body.appendChild(container);
  return container;
};

// 這些元件只建立一次；語言改變時丟掉，下次使用再以新語言建立。
HkI18n?.onLangChange?.(() => {
  hideFloatingButton();
  closeHighlightMenu();
  [floatingButton, highlightMenu, floatingTranslateCard].forEach((element) => element?.remove());
  floatingButton = highlightMenu = highlightMenuEls = floatingTranslateCard = null;
});

const positionHighlightMenu = (highlightEl) => {
  const menu = ensureHighlightMenu();
  if (!highlightEl) return;
  const margin = 12;
  menu.style.visibility = "hidden";
  menu.style.opacity = "0";
  menu.style.display = "flex";

  window.requestAnimationFrame(() => {
    const rect = getHighlightVisualRect(highlightEl);
    if (!rect) return;
    const menuRect = menu.getBoundingClientRect();
    let top = rect.bottom + margin;
    let left = rect.left;

    if (left + menuRect.width > window.innerWidth - margin) {
      left = window.innerWidth - menuRect.width - margin;
    }
    if (left < margin) {
      left = margin;
    }

    if (top + menuRect.height > window.innerHeight - margin) {
      top = rect.top - menuRect.height - margin;
      if (top < margin) {
        top = window.innerHeight - menuRect.height - margin;
      }
    }

    menu.style.top = `${Math.max(margin, top)}px`;
    menu.style.left = `${Math.max(margin, left)}px`;
    menu.style.visibility = "visible";
    menu.style.opacity = "1";
  });
};

const openHighlightMenu = async (highlightEl) => {
  if (!highlightEl) return;
  const id = highlightEl.getAttribute(HIGHLIGHT_ATTR);
  if (!id) return;

  await refreshPaletteFromStorage();

  ensureHighlightMenu();
  renderHighlightMenuSwatches();

  activeHighlight = highlightEl;
  activeHighlightId = id;
  setHighlightMenuStatus("");

  try {
    const record = await findHighlightEntry(id);
    const color =
      record?.color ||
      highlightEl.dataset.hkColor ||
      highlightEl.getAttribute("data-highlight-color") ||
      DEFAULT_COLOR;
    const note =
      record?.note ??
      highlightEl.dataset.hkNote ??
      highlightEl.getAttribute("data-highlight-note") ??
      "";
    if (highlightMenuEls?.colorInput) {
      highlightMenuEls.colorInput.value = toHexColor(color);
    }
    if (highlightMenuEls?.noteField) {
      highlightMenuEls.noteField.value = note;
    }
  } catch (error) {
    console.debug("讀取 highlight 設定失敗", error);
  }

  if (highlightMenu) {
    highlightMenu.style.display = "flex";
    positionHighlightMenu(highlightEl);
  }
};

const updateCurrentColor = async () => {
  if (!storage) return;
  try {
    const stored = await storage.get("hkLastColor");
    const color = stored?.hkLastColor;
    if (typeof color === "string" && color.trim()) {
      currentColor = toHexColor(color);
    }
  } catch (error) {
    console.debug("讀取預設顏色失敗", error);
  }
};

loadPalette();
updateCurrentColor();
loadAISettings();

chrome.storage?.onChanged.addListener((changes, areaName) => {
  if (areaName !== "local") return;
  // 任一頁面標註陣列在別處變動 → 失效色彩統計快取
  if (Object.keys(changes).some((k) => /^https?:/i.test(k))) {
    colorUsageCache = null;
  }
  // 管理頁要求聚焦本頁某標註（分頁已開著的情況）
  if (changes[FOCUS_HIGHLIGHT_KEY]?.newValue) {
    checkPendingFocusHighlight();
  }
  if (changes.hkLastColor) {
    const nextColor = changes.hkLastColor.newValue;
    if (typeof nextColor === "string" && nextColor.trim()) {
      currentColor = toHexColor(nextColor);
    } else {
      currentColor = DEFAULT_COLOR;
    }
  }
  if (changes.hkColorPalette) {
    setColorPaletteState(changes.hkColorPalette.newValue);
  }
  if (changes.hkAISettings) {
    aiSettings = {
      ...aiSettings,
      ...(changes.hkAISettings.newValue ?? {}),
    };
  }
});

const isEditableElement = (node) => {
  if (!(node instanceof HTMLElement)) return false;
  const tag = node.tagName.toLowerCase();
  return (
    node.isContentEditable ||
    tag === "input" ||
    tag === "textarea" ||
    tag === "select"
  );
};

const getNodeXPath = (node) => {
  if (!node || node === document) {
    return "";
  }

  const parts = [];
  let currentNode = node;

  while (currentNode && currentNode !== document) {
    let index = 0;
    let sibling = currentNode;

    if (currentNode.nodeType === Node.TEXT_NODE) {
      while (sibling.previousSibling) {
        sibling = sibling.previousSibling;
        if (sibling.nodeType === Node.TEXT_NODE) {
          index += 1;
        }
      }
      parts.unshift(`text()[${index + 1}]`);
      currentNode = currentNode.parentNode;
    } else if (currentNode.nodeType === Node.ELEMENT_NODE) {
      while (sibling.previousSibling) {
        sibling = sibling.previousSibling;
        if (
          sibling.nodeType === Node.ELEMENT_NODE &&
          sibling.nodeName === currentNode.nodeName
        ) {
          index += 1;
        }
      }
      const tagName = currentNode.nodeName.toLowerCase();
      parts.unshift(`${tagName}[${index + 1}]`);
      currentNode = currentNode.parentNode;
    } else {
      currentNode = currentNode.parentNode;
    }
  }

  return `/${parts.join("/")}`;
};

const getNodeFromXPath = (xpath) => {
  if (!xpath) return null;
  const result = document.evaluate(
    xpath,
    document,
    null,
    XPathResult.FIRST_ORDERED_NODE_TYPE,
    null
  );
  return result.singleNodeValue;
};

const getNodeLength = (node) => {
  if (!node) return 0;
  if (node.nodeType === Node.TEXT_NODE) {
    return node.nodeValue?.length ?? 0;
  }
  return node.childNodes.length;
};

const clampOffset = (node, offset) => {
  const max = getNodeLength(node);
  return Math.min(Math.max(offset, 0), max);
};

const cssEscape = (value) => {
  if (typeof value !== "string") return "";
  if (typeof CSS !== "undefined" && typeof CSS.escape === "function") {
    return CSS.escape(value);
  }
  return value.replace(/([^\w-])/g, "\\$1");
};

const getSiblingIndexOfType = (element) => {
  if (!element || !element.parentElement) return 1;
  let index = 1;
  let sibling = element.previousElementSibling;
  while (sibling) {
    if (sibling.tagName === element.tagName) {
      index += 1;
    }
    sibling = sibling.previousElementSibling;
  }
  return index;
};

const getCssSelector = (element) => {
  if (!element || element.nodeType !== Node.ELEMENT_NODE) return null;
  const parts = [];
  let current = element;
  let depth = 0;
  while (current && current.nodeType === Node.ELEMENT_NODE && depth < MAX_SELECTOR_DEPTH) {
    let selector = current.tagName.toLowerCase();
    if (current.id) {
      selector += `#${cssEscape(current.id)}`;
      parts.unshift(selector);
      break;
    }
    if (current.classList && current.classList.length) {
      const classes = Array.from(current.classList)
        .slice(0, 2)
        .map((cls) => `.${cssEscape(cls)}`)
        .join("");
      selector += classes;
    }
    const index = getSiblingIndexOfType(current);
    if (index > 1) {
      selector += `:nth-of-type(${index})`;
    }
    parts.unshift(selector);
    current = current.parentElement;
    depth += 1;
  }
  if (!parts.length && element.id) {
    return `${element.tagName.toLowerCase()}#${cssEscape(element.id)}`;
  }
  return parts.join(" > ");
};

const getAnchorElement = (node) => {
  if (!node) return document.body;
  if (node.nodeType === Node.ELEMENT_NODE) return node;
  let current = node.parentElement || node.parentNode;
  let depth = 0;
  while (current && depth < MAX_SELECTOR_DEPTH) {
    if (
      current.id ||
      (current.classList && current.classList.length) ||
      !current.parentElement
    ) {
      return current;
    }
    current = current.parentElement;
    depth += 1;
  }
  return current || document.body;
};

const shouldSkipTextNode = (node) => {
  if (!node || node.nodeType !== Node.TEXT_NODE) return true;
  const parentTag = node.parentNode?.nodeName;
  return TEXT_PARENT_SKIP_TAGS.has(parentTag);
};

const getNextNodeInDocument = (node) => {
  if (!node) return null;
  if (node.firstChild) {
    return node.firstChild;
  }
  let current = node;
  while (current) {
    if (current.nextSibling) {
      return current.nextSibling;
    }
    current = current.parentNode;
  }
  return null;
};

const getPreviousNodeInDocument = (node) => {
  if (!node) return null;
  if (node.previousSibling) {
    let current = node.previousSibling;
    while (current && current.lastChild) {
      current = current.lastChild;
    }
    return current;
  }
  return node.parentNode;
};

const getNextTextNode = (node) => {
  let current = getNextNodeInDocument(node);
  while (current) {
    if (current.nodeType === Node.TEXT_NODE && !shouldSkipTextNode(current)) {
      return current;
    }
    current = getNextNodeInDocument(current);
  }
  return null;
};

const getPreviousTextNode = (node) => {
  let current = getPreviousNodeInDocument(node);
  while (current) {
    if (current.nodeType === Node.TEXT_NODE && !shouldSkipTextNode(current)) {
      return current;
    }
    current = getPreviousNodeInDocument(current);
  }
  return null;
};

const findTextNodeInSubtree = (root, forward = true) => {
  if (!root) return null;
  if (root.nodeType === Node.TEXT_NODE && !shouldSkipTextNode(root)) {
    return root;
  }
  const walker = document.createTreeWalker(
    root,
    NodeFilter.SHOW_TEXT,
    {
      acceptNode(node) {
        return shouldSkipTextNode(node)
          ? NodeFilter.FILTER_REJECT
          : NodeFilter.FILTER_ACCEPT;
      },
    },
    false
  );
  if (forward) {
    return walker.nextNode();
  }
  let result = null;
  let current = walker.nextNode();
  while (current) {
    result = current;
    current = walker.nextNode();
  }
  return result;
};

const resolveTextNodeFromBoundary = (container, offset, searchForward) => {
  if (!container) return null;
  if (container.nodeType === Node.TEXT_NODE) {
    return {
      node: container,
      offset: clampOffset(container, offset),
    };
  }
  const childNodes = container.childNodes;
  if (childNodes && childNodes.length) {
    if (searchForward) {
      for (let i = offset; i < childNodes.length; i += 1) {
        const candidate = findTextNodeInSubtree(childNodes[i], true);
        if (candidate) {
          return { node: candidate, offset: 0 };
        }
      }
    } else {
      for (let i = Math.min(offset - 1, childNodes.length - 1); i >= 0; i -= 1) {
        const candidate = findTextNodeInSubtree(childNodes[i], false);
        if (candidate) {
          return {
            node: candidate,
            offset: candidate.nodeValue?.length ?? 0,
          };
        }
      }
    }
  }
  const fallback = searchForward
    ? getNextTextNode(container)
    : getPreviousTextNode(container);
  if (fallback) {
    return {
      node: fallback,
      offset:
        searchForward && fallback.nodeType === Node.TEXT_NODE
          ? 0
          : fallback.nodeValue?.length ?? 0,
    };
  }
  return null;
};

const getRangeBoundaryInfo = (range, isStart) => {
  if (!range) return { node: null, offset: 0 };
  const container = isStart ? range.startContainer : range.endContainer;
  const offset = isStart ? range.startOffset : range.endOffset;
  const resolved = resolveTextNodeFromBoundary(container, offset, isStart);
  if (resolved) return resolved;
  if (container && container.nodeType === Node.TEXT_NODE) {
    return { node: container, offset: clampOffset(container, offset) };
  }
  return { node: null, offset: 0 };
};

const collectContextText = (node, offset, direction, maxLength = TEXT_CONTEXT_CHARS) => {
  if (!node || maxLength <= 0) return "";
  if (node.nodeType !== Node.TEXT_NODE) return "";
  let remaining = maxLength;
  let result = "";
  let currentNode = node;
  let currentOffset = clampOffset(node, offset);
  while (currentNode && remaining > 0) {
    if (!shouldSkipTextNode(currentNode)) {
      const value = currentNode.nodeValue || "";
      if (direction < 0) {
        const sliceEnd = currentNode === node ? currentOffset : value.length;
        const sliceStart = Math.max(0, sliceEnd - remaining);
        result = value.slice(sliceStart, sliceEnd) + result;
        remaining -= sliceEnd - sliceStart;
      } else {
        const sliceStart = currentNode === node ? currentOffset : 0;
        const sliceEnd = Math.min(value.length, sliceStart + remaining);
        result += value.slice(sliceStart, sliceEnd);
        remaining -= sliceEnd - sliceStart;
      }
    }
    if (remaining <= 0) break;
    currentNode =
      direction < 0
        ? getPreviousTextNode(currentNode)
        : getNextTextNode(currentNode);
    if (currentNode && currentNode.nodeType === Node.TEXT_NODE) {
      currentOffset = direction < 0 ? currentNode.nodeValue?.length ?? 0 : 0;
    } else {
      currentOffset = 0;
    }
  }
  return direction < 0 ? result.slice(-maxLength) : result.slice(0, maxLength);
};

const getElementTextOffset = (element, boundaryNode, boundaryOffset) => {
  if (!element || !boundaryNode) return null;
  const walker = document.createTreeWalker(
    element,
    NodeFilter.SHOW_TEXT,
    {
      acceptNode(node) {
        return shouldSkipTextNode(node)
          ? NodeFilter.FILTER_REJECT
          : NodeFilter.FILTER_ACCEPT;
      },
    },
    false
  );
  let accumulated = 0;
  let current = walker.nextNode();
  let lastNode = null;
  while (current) {
    const length = current.nodeValue?.length ?? 0;
    if (current === boundaryNode) {
      return accumulated + Math.min(boundaryOffset, length);
    }
    accumulated += length;
    lastNode = current;
    current = walker.nextNode();
  }
  if (lastNode === boundaryNode) {
    const length = lastNode.nodeValue?.length ?? 0;
    return accumulated + Math.min(boundaryOffset, length);
  }
  return null;
};

const buildBoundaryAnchor = (boundary) => {
  if (!boundary?.node || boundary.node.nodeType !== Node.TEXT_NODE) return null;
  const anchorElement = getAnchorElement(boundary.node);
  if (!anchorElement) return null;
  const selector = getCssSelector(anchorElement);
  if (!selector) return null;
  const textOffset = getElementTextOffset(anchorElement, boundary.node, boundary.offset);
  return {
    css: selector,
    textOffset,
  };
};

const buildRangeAnchors = (range) => {
  try {
    const startBoundary = getRangeBoundaryInfo(range, true);
    const endBoundary = getRangeBoundaryInfo(range, false);
    return {
      version: 1,
      createdAt: Date.now(),
      start: buildBoundaryAnchor(startBoundary),
      end: buildBoundaryAnchor(endBoundary),
      quote: {
        exact: range.toString(),
        prefix: startBoundary.node
          ? collectContextText(startBoundary.node, startBoundary.offset, -1)
          : "",
        suffix: endBoundary.node
          ? collectContextText(endBoundary.node, endBoundary.offset, 1)
          : "",
      },
    };
  } catch (error) {
    console.debug("建立標註 anchors 失敗", error);
    return null;
  }
};

const serializeRange = (range) => {
  const anchors = buildRangeAnchors(range);
  return {
    startXPath: getNodeXPath(range.startContainer),
    startOffset: range.startOffset,
    endXPath: getNodeXPath(range.endContainer),
    endOffset: range.endOffset,
    text: range.toString(),
    anchors: anchors ?? undefined,
  };
};

const deserializeRange = (data) => {
  if (!data) return null;
  const startNode = getNodeFromXPath(data.startXPath);
  const endNode = getNodeFromXPath(data.endXPath);

  if (!startNode || !endNode) return null;

  const range = document.createRange();
  range.setStart(startNode, clampOffset(startNode, data.startOffset));
  range.setEnd(endNode, clampOffset(endNode, data.endOffset));
  return range;
};

const moveTextBoundary = (node, offset, distance) => {
  if (!node || node.nodeType !== Node.TEXT_NODE) return null;
  let remaining = Math.abs(distance);
  let currentNode = node;
  let currentOffset = clampOffset(node, offset);
  if (distance >= 0) {
    while (currentNode) {
      const value = currentNode.nodeValue ?? "";
      const available = value.length - currentOffset;
      if (remaining <= available) {
        return {
          node: currentNode,
          offset: currentOffset + remaining,
        };
      }
      remaining -= available;
      currentNode = getNextTextNode(currentNode);
      currentOffset = 0;
    }
    return null;
  }
  while (currentNode) {
    if (remaining <= currentOffset) {
      return {
        node: currentNode,
        offset: currentOffset - remaining,
      };
    }
    remaining -= currentOffset;
    currentNode = getPreviousTextNode(currentNode);
    if (!currentNode) break;
    currentOffset = currentNode.nodeValue?.length ?? 0;
  }
  return null;
};

const locateTextPosition = (nodes, index) => {
  if (!Array.isArray(nodes)) return null;
  for (let i = 0; i < nodes.length; i += 1) {
    const entry = nodes[i];
    if (index < entry.start) break;
    if (index <= entry.end) {
      return {
        node: entry.node,
        offset: clampOffset(entry.node, index - entry.start),
      };
    }
  }
  const lastEntry = nodes[nodes.length - 1];
  if (lastEntry && index >= lastEntry.end) {
    return {
      node: lastEntry.node,
      offset: clampOffset(lastEntry.node, lastEntry.node.nodeValue?.length ?? 0),
    };
  }
  return null;
};

const buildDocumentTextIndex = () => {
  if (!document?.body) return null;
  const walker = document.createTreeWalker(
    document.body,
    NodeFilter.SHOW_TEXT,
    {
      acceptNode(node) {
        return shouldSkipTextNode(node)
          ? NodeFilter.FILTER_REJECT
          : NodeFilter.FILTER_ACCEPT;
      },
    },
    false
  );
  const nodes = [];
  let text = "";
  let current = walker.nextNode();
  while (current) {
    const value = current.nodeValue ?? "";
    if (value) {
      const start = text.length;
      text += value;
      nodes.push({ node: current, start, end: text.length });
    }
    current = walker.nextNode();
  }
  return { text, nodes };
};

const scanForQuoteMatch = (haystack, needle, prefix, suffix) => {
  if (!haystack || !needle) return null;
  let fromIndex = 0;
  while (fromIndex <= haystack.length) {
    const index = haystack.indexOf(needle, fromIndex);
    if (index === -1) break;
    const before = prefix
      ? haystack.slice(Math.max(0, index - prefix.length), index)
      : "";
    const after = suffix
      ? haystack.slice(index + needle.length, index + needle.length + suffix.length)
      : "";
    const prefixOk = !prefix || before.endsWith(prefix);
    const suffixOk = !suffix || after.startsWith(suffix);
    if (prefixOk && suffixOk) {
      return index;
    }
    fromIndex = index + 1;
  }
  return null;
};

const findQuoteMatchIndex = (haystack, needle, prefix, suffix) => {
  const attempts = [
    { prefix, suffix },
    { prefix, suffix: "" },
    { prefix: "", suffix },
    { prefix: "", suffix: "" },
  ];
  for (const attempt of attempts) {
    const index = scanForQuoteMatch(
      haystack,
      needle,
      attempt.prefix || "",
      attempt.suffix || ""
    );
    if (index !== null && index !== undefined) {
      return index;
    }
  }
  return null;
};

const resolveBoundaryFromCssAnchor = (anchor) => {
  if (!anchor?.css) return null;
  const targetOffset =
    typeof anchor.textOffset === "number" ? Math.max(anchor.textOffset, 0) : null;
  if (targetOffset === null) return null;
  let element = null;
  try {
    element = document.querySelector(anchor.css);
  } catch (_error) {
    element = null;
  }
  if (!element) return null;
  const walker = document.createTreeWalker(
    element,
    NodeFilter.SHOW_TEXT,
    {
      acceptNode(node) {
        return shouldSkipTextNode(node)
          ? NodeFilter.FILTER_REJECT
          : NodeFilter.FILTER_ACCEPT;
      },
    },
    false
  );
  let accumulated = 0;
  let current = walker.nextNode();
  let lastNode = null;
  while (current) {
    const value = current.nodeValue ?? "";
    const length = value.length;
    if (accumulated + length >= targetOffset) {
      const offset = Math.max(0, Math.min(length, targetOffset - accumulated));
      return {
        node: current,
        offset,
      };
    }
    accumulated += length;
    lastNode = current;
    current = walker.nextNode();
  }
  if (lastNode && targetOffset === accumulated) {
    return {
      node: lastNode,
      offset: lastNode.nodeValue?.length ?? 0,
    };
  }
  return null;
};

const resolveRangeFromCssAnchors = (anchors, textLength) => {
  if (!anchors) return null;
  const startBoundary = anchors.start ? resolveBoundaryFromCssAnchor(anchors.start) : null;
  const endBoundary = anchors.end ? resolveBoundaryFromCssAnchor(anchors.end) : null;
  const normalizedLength = Math.max(
    textLength || 0,
    typeof anchors.quote?.exact === "string" ? anchors.quote.exact.length : 0
  );
  if (startBoundary && endBoundary) {
    try {
      const range = document.createRange();
      range.setStart(startBoundary.node, startBoundary.offset);
      range.setEnd(endBoundary.node, endBoundary.offset);
      if (!range.collapsed || normalizedLength === 0) {
        return range;
      }
    } catch (_error) {
      return null;
    }
  }
  if (startBoundary && !endBoundary && normalizedLength > 0) {
    const derivedEnd = moveTextBoundary(
      startBoundary.node,
      startBoundary.offset,
      normalizedLength
    );
    if (derivedEnd) {
      const range = document.createRange();
      range.setStart(startBoundary.node, startBoundary.offset);
      range.setEnd(derivedEnd.node, derivedEnd.offset);
      if (!range.collapsed) return range;
    }
  }
  if (!startBoundary && endBoundary && normalizedLength > 0) {
    const derivedStart = moveTextBoundary(
      endBoundary.node,
      endBoundary.offset,
      -normalizedLength
    );
    if (derivedStart) {
      const range = document.createRange();
      range.setStart(derivedStart.node, derivedStart.offset);
      range.setEnd(endBoundary.node, endBoundary.offset);
      if (!range.collapsed) return range;
    }
  }
  return null;
};

const resolveRangeFromTextAnchors = (anchors) => {
  const quote = anchors?.quote;
  const exact = typeof quote?.exact === "string" ? quote.exact : "";
  if (!exact) return null;
  const index = buildDocumentTextIndex();
  if (!index || !index.text) return null;
  const matchIndex = findQuoteMatchIndex(
    index.text,
    exact,
    typeof quote?.prefix === "string" ? quote.prefix : "",
    typeof quote?.suffix === "string" ? quote.suffix : ""
  );
  if (matchIndex === null || matchIndex === undefined) return null;
  const startPosition = locateTextPosition(index.nodes, matchIndex);
  const endPosition = locateTextPosition(index.nodes, matchIndex + exact.length);
  if (!startPosition || !endPosition) return null;
  const range = document.createRange();
  range.setStart(startPosition.node, startPosition.offset);
  range.setEnd(endPosition.node, endPosition.offset);
  return range;
};

const resolveRangeSnapshot = (snapshot) => {
  if (!snapshot) {
    return { range: null, snapshot: null, updated: false };
  }
  const expected = normalizeWhitespace(snapshot.text ?? "");

  const rangeTextMatches = (range) => {
    if (!range || range.collapsed) return false;
    if (!expected) return true;
    return normalizeWhitespace(range.toString()) === expected;
  };

  const directRange = deserializeRange(snapshot);
  if (rangeTextMatches(directRange)) {
    return { range: directRange, snapshot, updated: false };
  }

  const cssRange = resolveRangeFromCssAnchors(snapshot.anchors, snapshot.text?.length);
  if (rangeTextMatches(cssRange)) {
    const normalized = serializeRange(cssRange.cloneRange());
    return { range: cssRange, snapshot: normalized, updated: true };
  }

  const textRange = resolveRangeFromTextAnchors(snapshot.anchors);
  if (textRange && !textRange.collapsed) {
    const normalized = serializeRange(textRange.cloneRange());
    return { range: textRange, snapshot: normalized, updated: true };
  }

  // Last resort: text search using snapshot.text directly (handles missing/stale anchors)
  if (expected) {
    const syntheticAnchors = {
      quote: {
        exact: snapshot.text,
        prefix: "",
        suffix: "",
      },
    };
    const fallbackRange = resolveRangeFromTextAnchors(syntheticAnchors);
    if (fallbackRange && !fallbackRange.collapsed) {
      const normalized = serializeRange(fallbackRange.cloneRange());
      return { range: fallbackRange, snapshot: normalized, updated: true };
    }
  }

  return { range: null, snapshot, updated: false };
};

const translatedHighlightOverlays = new Map();
const TRANSLATED_OVERLAY_GROUP_CLASS = "hk-highlight-overlay-group";
const TRANSLATED_OVERLAY_CLASS = "hk-highlight-overlay";
const translatedCssHighlightColors = new Map();
let translatedCssHighlightStyle = null;

const getTranslatedVisualRanges = (range) => {
  const getLayer = HkHighlightDom?.getTranslationLayer;
  const getScript = HkHighlightDom?.getDominantTextScript;
  if (typeof getLayer !== "function") return [range.cloneRange()];
  const textNodes = getTextNodesInRange(range);
  const layeredNodes = textNodes.filter((node) => getLayer(node));
  const translatedDocument = Boolean(
    HkHighlightDom?.isGoogleTranslatedDocument?.(document)
  );
  if (!layeredNodes.length && !translatedDocument) return [range.cloneRange()];

  const targetLayer = getLayer(range.startContainer);
  const startText =
    range.startContainer?.nodeType === Node.TEXT_NODE
      ? range.startContainer.nodeValue?.slice(range.startOffset)
      : textNodes[0]?.nodeValue || "";
  const targetScript =
    typeof getScript === "function" ? getScript(startText) : "other";
  const ranges = [];
  textNodes.forEach((node) => {
    if ((getLayer(node) || null) !== (targetLayer || null)) return;
    if (translatedDocument && targetScript !== "other" && typeof getScript === "function") {
      const nodeScript = getScript(node.nodeValue || "");
      if (nodeScript !== "other" && nodeScript !== targetScript) return;
    }
    let start = 0;
    let end = node.length;
    if (node === range.startContainer && range.startContainer.nodeType === Node.TEXT_NODE) {
      start = range.startOffset;
    }
    if (node === range.endContainer && range.endContainer.nodeType === Node.TEXT_NODE) {
      end = range.endOffset;
    }
    if (start >= end) return;
    const visualRange = document.createRange();
    visualRange.setStart(node, start);
    visualRange.setEnd(node, end);
    ranges.push(visualRange);
  });
  return ranges.length ? ranges : [range.cloneRange()];
};

const getTranslatedHighlightRects = (rangeOrRanges) => {
  const ranges = Array.isArray(rangeOrRanges)
    ? rangeOrRanges
    : [rangeOrRanges];
  return ranges.flatMap((range) =>
    Array.from(range?.getClientRects?.() ?? []).filter(
      (rect) => rect.width > 0 && rect.height > 0
    )
  );
};

const getTranslatedHighlightBounds = (entry) => {
  const rects = getTranslatedHighlightRects(
    entry?.visualRanges || entry?.range
  );
  if (!rects.length) return null;
  const left = Math.min(...rects.map((rect) => rect.left));
  const top = Math.min(...rects.map((rect) => rect.top));
  const right = Math.max(...rects.map((rect) => rect.right));
  const bottom = Math.max(...rects.map((rect) => rect.bottom));
  return {
    bottom,
    height: bottom - top,
    left,
    right,
    top,
    width: right - left,
  };
};

const supportsCssHighlights = () =>
  Boolean(
    globalThis.CSS?.highlights && typeof globalThis.Highlight === "function"
  );

const getTranslatedCssHighlightName = (id) =>
  `hkText_${String(id).replace(/[^a-zA-Z0-9_-]/g, "_")}`;

const rebuildTranslatedCssHighlightStyle = () => {
  if (!translatedCssHighlightColors.size) {
    translatedCssHighlightStyle?.remove();
    translatedCssHighlightStyle = null;
    return;
  }
  if (!translatedCssHighlightStyle) {
    translatedCssHighlightStyle = document.createElement("style");
    translatedCssHighlightStyle.setAttribute("translate", "no");
    translatedCssHighlightStyle.setAttribute("data-translate", "no");
    (document.head || document.documentElement).appendChild(
      translatedCssHighlightStyle
    );
  }
  translatedCssHighlightStyle.textContent = Array.from(
    translatedCssHighlightColors,
    ([name, color]) =>
      `::highlight(${name}) { background-color: ${toHexColor(
        color
      )}; color: inherit; }`
  ).join("\n");
};

const renderTranslatedHighlightOverlay = (entry) => {
  if (!entry?.group || !entry.range) return false;
  if (entry.mode === "css") {
    translatedCssHighlightColors.set(entry.cssName, entry.color);
    rebuildTranslatedCssHighlightStyle();
    return true;
  }
  const rects = getTranslatedHighlightRects(
    entry.visualRanges || entry.range
  );
  entry.shadowRoot?.replaceChildren();
  rects.forEach((rect) => {
    const overlay = document.createElement("span");
    overlay.className = `${HIGHLIGHT_CLASS} ${TRANSLATED_OVERLAY_CLASS}`;
    overlay.setAttribute(HIGHLIGHT_ATTR, entry.id);
    overlay.setAttribute("aria-hidden", "true");
    overlay.style.setProperty("position", "fixed", "important");
    overlay.style.setProperty("left", `${rect.left}px`, "important");
    overlay.style.setProperty("top", `${rect.top}px`, "important");
    overlay.style.setProperty("width", `${rect.width}px`, "important");
    overlay.style.setProperty("height", `${rect.height}px`, "important");
    overlay.style.setProperty("padding", "0", "important");
    overlay.style.setProperty("margin", "0", "important");
    overlay.style.setProperty("display", "block", "important");
    overlay.style.setProperty("pointer-events", "none", "important");
    overlay.style.setProperty("z-index", "2147483646", "important");
    overlay.style.setProperty("box-sizing", "border-box", "important");
    overlay.style.setProperty("border-radius", "2px", "important");
    overlay.style.setProperty("background-color", entry.color, "important");
    setHighlightMetadata(overlay, {
      color: entry.color,
      note: entry.note ?? "",
    });
    entry.shadowRoot?.appendChild(overlay);
  });
  return rects.length > 0;
};

const createTranslatedHighlightOverlay = (range, color, id) => {
  const group = document.createElement("span");
  group.className = `${HIGHLIGHT_CLASS} ${TRANSLATED_OVERLAY_GROUP_CLASS}`;
  group.setAttribute(HIGHLIGHT_ATTR, id);
  group.setAttribute("data-hk-overlay", "true");
  group.setAttribute("translate", "no");
  group.setAttribute("data-translate", "no");
  group.setAttribute("aria-hidden", "true");
  group.style.setProperty("position", "fixed", "important");
  group.style.setProperty("left", "0", "important");
  group.style.setProperty("top", "0", "important");
  group.style.setProperty("width", "0", "important");
  group.style.setProperty("height", "0", "important");
  group.style.setProperty("pointer-events", "none", "important");
  group.style.setProperty("z-index", "2147483646", "important");
  group.style.setProperty("contain", "strict", "important");

  const entry = {
    color,
    group,
    id,
    note: "",
    range: range.cloneRange(),
    visualRanges: getTranslatedVisualRanges(range),
    mode: supportsCssHighlights() ? "css" : "shadow",
    cssName: getTranslatedCssHighlightName(id),
    shadowRoot: null,
  };
  group.dataset.hkText = entry.visualRanges
    .map((visualRange) => visualRange.toString())
    .join("")
    .trim();
  if (entry.mode === "css") {
    try {
      entry.cssHighlight = new globalThis.Highlight(...entry.visualRanges);
      globalThis.CSS.highlights.set(entry.cssName, entry.cssHighlight);
    } catch (_error) {
      entry.mode = "shadow";
    }
  }
  if (entry.mode === "shadow") {
    entry.shadowRoot = group.attachShadow({ mode: "open" });
  }
  translatedHighlightOverlays.set(id, entry);
  document.documentElement.appendChild(group);
  if (!renderTranslatedHighlightOverlay(entry)) {
    if (entry.mode === "css") {
      globalThis.CSS.highlights.delete(entry.cssName);
      translatedCssHighlightColors.delete(entry.cssName);
      rebuildTranslatedCssHighlightStyle();
    }
    translatedHighlightOverlays.delete(id);
    group.remove();
    return null;
  }
  return group;
};

const updateTranslatedHighlightOverlays = () => {
  translatedHighlightOverlays.forEach((entry, id) => {
    if (!entry.group.isConnected) {
      translatedHighlightOverlays.delete(id);
      return;
    }
    if (entry.mode !== "css") renderTranslatedHighlightOverlay(entry);
  });
};

const getHighlightVisualElement = (highlightEl) => {
  if (highlightEl?.classList?.contains(TRANSLATED_OVERLAY_GROUP_CLASS)) {
    const entry = translatedHighlightOverlays.get(
      highlightEl.getAttribute(HIGHLIGHT_ATTR)
    );
    if (entry?.mode === "shadow") {
      return entry.shadowRoot?.querySelector(`.${TRANSLATED_OVERLAY_CLASS}`);
    }
    return highlightEl;
  }
  return highlightEl;
};

const getHighlightVisualRect = (highlightEl) => {
  const entry = translatedHighlightOverlays.get(
    highlightEl?.getAttribute?.(HIGHLIGHT_ATTR)
  );
  if (entry?.mode === "css") return getTranslatedHighlightBounds(entry);
  return getHighlightVisualElement(highlightEl)?.getBoundingClientRect?.();
};

const getHighlightText = (highlightEl) =>
  highlightEl?.dataset?.hkText || highlightEl?.textContent?.trim() || "";

const createHighlightElement = (color, id) => {
  const mark = document.createElement("mark");
  mark.className = HIGHLIGHT_CLASS;
  mark.setAttribute(HIGHLIGHT_ATTR, id);
  mark.style.backgroundColor = color;
  mark.style.setProperty("--hk-highlight-color", color);
  mark.style.padding = "0";
  mark.style.margin = "0";
  mark.style.color = "inherit";
  return mark;
};

const setHighlightMetadata = (element, { color, note, kind }) => {
  if (!element) return;
  const overlayId = element.getAttribute?.(HIGHLIGHT_ATTR);
  const overlayEntry = overlayId
    ? translatedHighlightOverlays.get(overlayId)
    : null;
  if (color) {
    element.style.backgroundColor = color;
    element.style.setProperty("--hk-highlight-color", color);
    if (overlayEntry) overlayEntry.color = color;
    if (element.dataset) {
      element.dataset.hkColor = color;
    }
    element.setAttribute("data-highlight-color", color);
  }
  if (typeof note === "string") {
    const trimmed = note.trim();
    if (trimmed) {
      element.dataset.hkNote = trimmed;
      element.setAttribute("data-highlight-note", trimmed);
    } else {
      delete element.dataset.hkNote;
      element.removeAttribute("data-highlight-note");
    }
    if (overlayEntry) overlayEntry.note = trimmed;
  }
  if (kind === "term" || kind === "passage") {
    element.dataset.hkKind = kind;
    element.setAttribute("data-hk-kind", kind);
  } else if (kind === null) {
    delete element.dataset.hkKind;
    element.removeAttribute("data-hk-kind");
  }
  if (overlayEntry && element === overlayEntry.group) {
    renderTranslatedHighlightOverlay(overlayEntry);
  }
};

const setAllMarksMetadata = (id, meta) => {
  document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${id}"]`).forEach((el) => {
    setHighlightMetadata(el, meta);
  });
};

const unwrapHighlightElement = (highlightEl) => {
  if (!highlightEl) return;
  const overlayGroup = highlightEl.classList?.contains(
    TRANSLATED_OVERLAY_GROUP_CLASS
  )
    ? highlightEl
    : highlightEl.closest?.(`.${TRANSLATED_OVERLAY_GROUP_CLASS}`);
  if (overlayGroup) {
    const id = overlayGroup.getAttribute(HIGHLIGHT_ATTR);
    const entry = id ? translatedHighlightOverlays.get(id) : null;
    if (entry?.mode === "css") {
      globalThis.CSS?.highlights?.delete(entry.cssName);
      translatedCssHighlightColors.delete(entry.cssName);
      rebuildTranslatedCssHighlightStyle();
    }
    if (id) translatedHighlightOverlays.delete(id);
    overlayGroup.remove();
    return;
  }
  const parent = highlightEl.parentNode;
  if (!parent) {
    highlightEl.remove();
    return;
  }
  while (highlightEl.firstChild) {
    parent.insertBefore(highlightEl.firstChild, highlightEl);
  }
  parent.removeChild(highlightEl);
  parent.normalize();
};

const getTextNodesInRange = (range) => {
  const ancestor = range.commonAncestorContainer;
  if (ancestor.nodeType === Node.TEXT_NODE) return [ancestor];
  const nodes = [];
  const walker = document.createTreeWalker(ancestor, NodeFilter.SHOW_TEXT);
  let node;
  while ((node = walker.nextNode())) {
    if (range.intersectsNode(node)) nodes.push(node);
  }
  return nodes;
};

const wrapRangeTextNodeWalking = (range, color, id) => {
  const textNodes = getTextNodesInRange(range);
  if (!textNodes.length) return null;
  let firstMark = null;
  for (let i = 0; i < textNodes.length; i++) {
    const node = textNodes[i];
    let start = 0;
    let end = node.length;
    if (node === range.startContainer && range.startContainer.nodeType === Node.TEXT_NODE) {
      start = range.startOffset;
    }
    if (node === range.endContainer && range.endContainer.nodeType === Node.TEXT_NODE) {
      end = range.endOffset;
    }
    if (start >= end) continue;
    if (end < node.length) node.splitText(end);
    const selectedNode = start > 0 ? node.splitText(start) : node;
    const mark = createHighlightElement(color, id);
    selectedNode.parentNode.insertBefore(mark, selectedNode);
    mark.appendChild(selectedNode);
    if (!firstMark) firstMark = mark;
  }
  return firstMark;
};

const BLOCK_TAGS = new Set([
  "P", "DIV", "LI", "ARTICLE", "SECTION", "BLOCKQUOTE",
  "H1", "H2", "H3", "H4", "H5", "H6",
  "TD", "TH", "HEADER", "FOOTER", "MAIN", "ASIDE", "FIGURE",
]);

const nearestBlockAncestor = (node) => {
  let el = node.nodeType === Node.TEXT_NODE ? node.parentElement : node;
  while (el && el !== document.body) {
    if (BLOCK_TAGS.has(el.tagName)) return el;
    el = el.parentElement;
  }
  return document.body;
};

// 把 range 兩端的空白（含換行、不斷行空白、全形空白）往內縮，避免標註背景與
// 註解點線下線「多跑出來一點點」：通常是選取或 AI 比對時把尾端空白也圈了進來。
const HL_WS = new Set([" ", "\t", "\n", "\r", " ", "　", "​"]);
const trimRangeWhitespace = (range) => {
  let guard = 0;
  while (guard++ < 10000) {
    const { startContainer, startOffset } = range;
    if (
      startContainer.nodeType === Node.TEXT_NODE &&
      startOffset < (startContainer.nodeValue?.length ?? 0) &&
      HL_WS.has(startContainer.nodeValue[startOffset])
    ) {
      range.setStart(startContainer, startOffset + 1);
    } else break;
  }
  guard = 0;
  while (guard++ < 10000) {
    const { endContainer, endOffset } = range;
    if (
      endContainer.nodeType === Node.TEXT_NODE &&
      endOffset > 0 &&
      HL_WS.has(endContainer.nodeValue?.[endOffset - 1])
    ) {
      range.setEnd(endContainer, endOffset - 1);
    } else break;
  }
  return range;
};

const wrapRangeWithHighlight = (range, color, id) => {
  // 先把兩端空白縮掉，否則尾端空白會讓背景／下線多出來一截。
  trimRangeWhitespace(range);
  if (range.collapsed) return null;
  const highlightMode =
    HkHighlightDom?.getHighlightMode?.(document, range) ??
    (HkHighlightDom?.shouldUseTextNodeWrapping?.(document, range)
      ? "css-highlight"
      : "inline");
  if (highlightMode === "css-highlight") {
    return createTranslatedHighlightOverlay(range, color, id);
  }
  // If range start and end are in the SAME block, use extractContents — one mark,
  // handles <em>/<strong>/injected spans correctly without breaking anything.
  const startBlock = nearestBlockAncestor(range.startContainer);
  const endBlock = nearestBlockAncestor(range.endContainer);

  const useTextNodeWrapping =
    HkHighlightDom?.shouldUseTextNodeWrapping?.(document, range) ?? false;

  if (startBlock === endBlock && !useTextNodeWrapping) {
    try {
      const mark = createHighlightElement(color, id);
      const extracted = range.extractContents();
      mark.appendChild(extracted);
      range.insertNode(mark);
      return mark;
    } catch (_e) {
      // fall through to text-node walking
    }
  }

  // Range crosses block boundaries (e.g. <li> → <li>) — text-node walking
  // preserves block structure, creates multiple marks sharing the same ID.
  return wrapRangeTextNodeWalking(range, color, id);
};

const getStoredHighlights = async (key = pageKey) => {
  if (!storage) return [];
  const existing = await storage.get(key);
  return existing[key] ?? [];
};

// 輕量 toast：固定在畫面底部、自動消失。用於把「存檔失敗」這類過去被
// console.debug 默默吞掉的錯誤，明確告訴使用者。
let hkToastTimer = null;
const showHkToast = (message, { isError = false, duration = 4000 } = {}) => {
  try {
    let toast = document.getElementById("hk-toast");
    if (!toast) {
      toast = document.createElement("div");
      toast.id = "hk-toast";
      toast.className = "hk-toast";
      toast.setAttribute("role", "status");
      toast.setAttribute("aria-live", "polite");
      (document.body || document.documentElement).appendChild(toast);
    }
    toast.textContent = message;
    toast.classList.toggle("is-error", isError);
    toast.classList.add("is-visible");
    if (hkToastTimer) window.clearTimeout(hkToastTimer);
    hkToastTimer = window.setTimeout(() => {
      toast.classList.remove("is-visible");
    }, duration);
  } catch (_e) {
    /* 連 toast 都失敗就算了，不要再丟錯打斷流程 */
  }
};

const isQuotaError = (error) => {
  const msg = (error?.message || globalThis.chrome?.runtime?.lastError?.message || "").toLowerCase();
  return msg.includes("quota") || msg.includes("exceeded");
};

const reportHighlightWriteError = (error) => showHkToast(
  isQuotaError(error) ? t("storage.quotaToast") : t("storage.saveFailed"),
  { isError: true }
);

const setStoredHighlights = async (highlights, key = pageKey) => {
  if (!storage) return;
  colorUsageCache = null; // 標註有變動 → 讓色彩統計快取失效
  try {
    await storage.set({ [key]: highlights });
  } catch (error) {
    reportHighlightWriteError(error);
    throw error;
  }
};

const ensurePageMetaTitle = async (url, title) => {
  if (!storage) return;
  if (typeof title !== "string" || !title.trim()) return;
  try {
    await patchPageMetadata(url, {type:"title",title});
  } catch (error) {
    console.debug("更新頁面標題失敗", error);
  }
};

const setPageTags = (key, tags) => patchPageMetadata(key, {type:"replace-tags",tags});

const patchPageMetadata = async (key, action) => {
  const result = await chrome.runtime.sendMessage({type:"HK_PATCH_PAGE_METADATA",pageKey:key,action});
  if (!result?.success) throw new Error(result?.error || t("storage.saveFailed"));
  return result;
};

const saveHighlight = async (entry) => {
  if (!storage) return;
  await appendStoredHighlights([entry], entry.url??pageKey);
  globalThis.HkReadingDeskUI?.onHighlight(entry);
};

const appendStoredHighlights = (entries, key) =>
  writeHighlightMutation({type:"HK_MUTATE_PAGE_HIGHLIGHTS",pageKey:key,action:{type:"append",entries}});

const updateHighlightEntry = (id, partial, key = pageKey) =>
  updateHighlightEntries(new Map([[id, partial]]), key);

// 一次更新多筆，只寫入一次。partials：Map(id → 要合併的欄位)。
const updateHighlightEntries = async (partials, key = pageKey) => {
  if (!storage) return false;
  const result=await writeHighlightMutation({type:"HK_MUTATE_PAGE_HIGHLIGHTS",pageKey:key,action:{type:"update",partials:[...partials]}});
  return result.changed;
};

const deleteHighlightEntry = async (id, key = pageKey) => {
  if (!storage) return false;
  const result=await writeHighlightMutation({type:"HK_DELETE_PAGE_HIGHLIGHTS",pageKey:key,ids:[id]});
  return result.count>0;
};

const writeHighlightMutation = async (message) => {
  colorUsageCache=null;
  try {
    const result=await chrome.runtime.sendMessage(message);
    if(!result?.success)throw new Error(result?.error||t("storage.saveFailed"));
    return result;
  } catch(error) {
    reportHighlightWriteError(error);
    throw error;
  }
};

const findHighlightEntry = async (id, key = pageKey) => {
  if (!storage) return null;
  const highlights = await getStoredHighlights(key);
  return highlights.find((item) => item.id === id) ?? null;
};

const restoreHighlights = async () => {
  if (!storage) return { total: 0, visible: 0 };
  const restoringKey = pageKey;
  await domainPolicyLoaded;
  if(restoringKey!==pageKey||!domainAllowsHighlights())return {total:0,visible:0};
  try {
    const saved = await storage.get(restoringKey);
    if(restoringKey!==pageKey||!domainAllowsHighlights())return {total:0,visible:0};
    const allHighlights = Array.isArray(saved[restoringKey]) ? saved[restoringKey] : [];
    const highlights = allHighlights.filter((item) => Boolean(item?.range));
    const reanchored = new Map();
    let visibleCount = 0;

    for (const highlight of highlights) {
      const alreadyExists = document.querySelector(
        `[${HIGHLIGHT_ATTR}="${highlight.id}"]`
      );
      if (alreadyExists) {
        visibleCount += 1;
        continue;
      }

      const resolved = resolveRangeSnapshot(highlight.range);
      const range = resolved.range;
      if (!range || range.collapsed) continue;

      try {
        const highlightEl = wrapRangeWithHighlight(range, highlight.color, highlight.id);
        setAllMarksMetadata(highlight.id, {
          color: highlight.color,
          note: highlight.note ?? "",
          kind: highlight.kind,
        });
        visibleCount += 1;
        if (resolved.updated && resolved.snapshot) {
          reanchored.set(highlight.id, {
            range: resolved.snapshot,
            text: resolved.snapshot.text ?? highlight.text ?? highlight.range?.text ?? "",
          });
        }
      } catch (error) {
        console.debug("無法還原 highlight:", highlight, error);
      }
    }
    if (reanchored.size) await updateHighlightEntries(reanchored, restoringKey);

    return { total: highlights.length, visible: visibleCount };
  } catch (error) {
    console.debug("載入 highlight 失敗:", error);
    return { total: 0, visible: 0 };
  }
};

// 同一篇文章的識別碼：當 pageKey 沒有查詢字串（canonical 乾淨網址）時，
// 用「origin + 路徑」比對，才能把帶不同信件／追蹤參數的舊鍵也認出來；
// 若 pageKey 仍帶查詢字串（查詢決定內容的站，如 youtube ?v=），則嚴格比對正規化網址。
// SPA 導航時 pageKey 會被重算，所以這裡用函式即時讀「當前」pageKey，
// 避免初始注入時固定下來的舊判斷套用到新頁。
const articleIdentity = (url, sourceKey=pageKey) => {
  try {
    const u = new URL(url);
    return new URL(sourceKey).search
      ? normalizePageKey(url)
      : `${u.origin}${u.pathname}`;
  } catch (_e) {
    return null;
  }
};

// 把舊版用「完整網址（含追蹤／信件參數）」存的資料，搬到正規化後的 pageKey。
// 掃描整個 storage，找出與本文同一識別碼的舊鍵並合併；搬完刪掉舊鍵。一次性、冪等。
const LEGACY_MIGRATED_FLAG = "hkLegacyMigrated";
let legacyMigrationPromise = null;
const migrateLegacyPageData = () => {
  if (legacyMigrationPromise) return legacyMigrationPromise;
  const targetPageKey=pageKey;
  legacyMigrationPromise = (async () => {
    if (!storage) return;
    try {
      const targetId = articleIdentity(targetPageKey,targetPageKey);
      if (!targetId) return;
      // 便宜判斷，避免每頁載入都 get(null) 全量掃描：
      // ① 全域已標記「無殘留舊式網址鍵」→ 直接 skip
      // ② 本頁已有標註 → 之前造訪時就已合併過任何舊鍵，無需再掃
      const pre = await storage.get([targetPageKey, LEGACY_MIGRATED_FLAG]);
      if (pre[LEGACY_MIGRATED_FLAG]) return;
      if (Array.isArray(pre[targetPageKey]) && pre[targetPageKey].length) return;

      const all = await storage.get(null);
      const writes = {};
      const removes = [];

      // 1) 標註：頂層以 http(s) 網址為鍵、值為陣列。把同一識別碼的舊鍵併入 targetPageKey。
      const merged = Array.isArray(all[targetPageKey]) ? [...all[targetPageKey]] : [];
      const seenIds = new Set(merged.map((it) => it?.id).filter(Boolean));
      let touchedHighlights = false;
      for (const key of Object.keys(all)) {
        if (key === targetPageKey || !/^https?:/i.test(key)) continue;
        if (!Array.isArray(all[key])) continue;
        if (articleIdentity(key,targetPageKey) !== targetId) continue;
        for (const item of all[key]) {
          const normalized =
            item && typeof item === "object" ? { ...item, url: targetPageKey } : item;
          if (normalized?.id && seenIds.has(normalized.id)) continue;
          if (normalized?.id) seenIds.add(normalized.id);
          merged.push(normalized);
        }
        removes.push(key);
        touchedHighlights = true;
      }
      if (touchedHighlights && merged.length) writes[targetPageKey] = merged;

      // 2) 心智圖、3) 生成筆記、4) 頁面 meta（皆為 { [url]: value } 物件）
      const moveSubKey = (storeKey) => {
        const map = all[storeKey];
        if (!map || typeof map !== "object") return;
        let changed = false;
        const next = { ...map };
        for (const key of Object.keys(map)) {
          if (key === targetPageKey || !/^https?:/i.test(key)) continue;
          if (articleIdentity(key,targetPageKey) !== targetId) continue;
          if (next[targetPageKey] === undefined) next[targetPageKey] = map[key];
          delete next[key];
          changed = true;
        }
        if (changed) writes[storeKey] = next;
      };
      moveSubKey(MINDMAP_STORAGE_KEY);
      moveSubKey("hkGeneratedNotes");
      moveSubKey(PAGE_META_KEY);

      if (Object.keys(writes).length) await storage.set(writes);
      if (removes.length) await storage.remove(removes);

      // 若已無「帶追蹤參數／錨點」的舊式網址鍵，標記完成；之後不再全量掃描。
      const remaining = { ...all };
      removes.forEach((k) => delete remaining[k]);
      const hasDirty = Object.keys(remaining).some(
        (k) => /^https?:/i.test(k) && k !== normalizePageKey(k)
      );
      if (!hasDirty) await storage.set({ [LEGACY_MIGRATED_FLAG]: true });
    } catch (error) {
      console.debug("舊版標註資料搬移失敗", error);
    }
  })().finally(()=>{legacyMigrationPromise=null;});
  return legacyMigrationPromise;
};

// 重整後找不到對應文字（頁面改版／內容被移除）時，只提示一次。
let orphanNotified = false;
const notifyOrphanHighlights = (orphanCount, total) => {
  if (orphanNotified || orphanCount <= 0) return;
  orphanNotified = true;
  showHkToast(
    t("panel.orphanToast", { orphan: orphanCount, total }),
    { isError: true, duration: 6500 }
  );
};

// 同一時間只跑一輪重試：DOMContentLoaded、load 與 SPA 換頁可能先後觸發，
// 新的請求接手舊的排程，還在跑就等它跑完再補一次。
let restoreTimer = 0;
let restoreRunning = false;
let restoreQueued = false;
const attemptRestoreHighlights = async (attempt = 0) => {
  if (!globalThis.chrome?.runtime?.id) return;
  if (restoreRunning) {
    restoreQueued = true;
    return;
  }
  window.clearTimeout(restoreTimer);
  restoreRunning = true;
  try {
    await runRestoreAttempt(attempt);
  } catch (error) {
    if (globalThis.chrome?.runtime?.id) throw error;
  } finally {
    restoreRunning = false;
    if (restoreQueued) {
      restoreQueued = false;
      attemptRestoreHighlights();
    }
  }
};

const runRestoreAttempt = async (attempt) => {
  const sourceKey=pageKey,sourceTitle=document.title;
  if (attempt === 0) await migrateLegacyPageData();
  if(sourceKey!==pageKey)return;
  const { total, visible } = await restoreHighlights();
  if(sourceKey!==pageKey)return;
  checkPendingFocusHighlight();
  if (!total) return;
  // 只有真的有標註的頁面才記標題：單純瀏覽不留下任何紀錄。
  await ensurePageMetaTitle(sourceKey,sourceTitle);
  if(sourceKey!==pageKey)return;
  if (visible >= total) return;
  if (attempt < HIGHLIGHT_RETRY_DELAYS.length) {
    // 還有重試額度：內容可能還在延遲載入，先別判定為失聯。
    const nextDelay = HIGHLIGHT_RETRY_DELAYS[attempt] ?? 1200;
    restoreTimer = window.setTimeout(() => attemptRestoreHighlights(attempt + 1), nextDelay);
    return;
  }
  // 重試用盡仍有缺 → 視為失聯，提示使用者。
  notifyOrphanHighlights(total - visible, total);
};

const applyHighlight = async (color) => {
  await domainPolicyLoaded;if(!domainAllowsHighlights())throw new Error(t('sidebar.domainDisabled'));
  const selection = window.getSelection();

  if (!selection || selection.rangeCount === 0) {
    throw new Error(t("highlight.errNoSelection"));
  }

  const range = selection.getRangeAt(0);

  if (selection.isCollapsed || range.collapsed) {
    throw new Error(t("highlight.errEmptySelection"));
  }

  if (isEditableElement(range.commonAncestorContainer)) {
    throw new Error(t("highlight.errEditable"));
  }

  const snapshot = serializeRange(range.cloneRange());
  const highlightId = `hk-${Date.now()}-${Math.floor(Math.random() * 100000)}`;

  const normalizedColor = toHexColor(color || DEFAULT_COLOR);
  const highlightEl = wrapRangeWithHighlight(range, normalizedColor, highlightId);
  setAllMarksMetadata(highlightId, { color: normalizedColor, note: "" });
  selection.removeAllRanges();

  await saveHighlight({
    id: highlightId,
    color: normalizedColor,
    text: snapshot.text,
    range: snapshot,
    url: pageKey,
    createdAt: Date.now(),
    note: "",
  });
  if (!colorPalette.includes(normalizedColor)) {
    await persistColorPalette([...colorPalette, normalizedColor]);
  }
  await ensurePageMetaTitle(pageKey, document.title);
  return highlightId;
};

const handleSelectionIntent = () => {
  if(!domainAllowsHighlights()){hideFloatingButton();return;}
  const activeEl = document.activeElement;
  const isInsideHighlightUi =
    activeEl instanceof Node &&
    highlightMenu?.contains(activeEl);
  if (
    highlightMenu &&
    highlightMenu.style.display !== "none" &&
    isInsideHighlightUi
  ) {
    return;
  }
  if (selectionDebounceTimer) {
    window.clearTimeout(selectionDebounceTimer);
  }
  selectionDebounceTimer = window.setTimeout(() => {
    if(!domainAllowsHighlights()){hideFloatingButton();return;}
    const selection = window.getSelection();
    const anchorNode = selection?.anchorNode;
    const anchorElement =
      anchorNode && anchorNode.nodeType === Node.TEXT_NODE
        ? anchorNode.parentNode
        : anchorNode;

    if (
      highlightMenu &&
      highlightMenu.style.display !== "none" &&
      anchorElement instanceof Node &&
      highlightMenu.contains(anchorElement)
    ) {
      return;
    }

    if (!selection || selection.rangeCount === 0) {
      hideFloatingButton();
      return;
    }

    const range = selection.getRangeAt(0);
    const ancestor =
      range.commonAncestorContainer instanceof HTMLElement
        ? range.commonAncestorContainer
        : range.commonAncestorContainer?.parentElement;

    if (
      selection.isCollapsed ||
      range.collapsed ||
      !ancestor ||
      isEditableElement(ancestor)
    ) {
      hideFloatingButton();
      return;
    }

    closeHighlightMenu();
    showFloatingButton(range);
  }, 60);
};

const findTranslatedHighlightAtPoint = (event) => {
  const x = event.clientX;
  const y = event.clientY;
  if (!Number.isFinite(x) || !Number.isFinite(y)) return null;
  const viewport = { left: 0, top: 0, right: innerWidth, bottom: innerHeight };
  const clips = new Map();
  const containsPoint = rect => x >= rect.left && x <= rect.right && y >= rect.top && y <= rect.bottom;
  for (const entry of translatedHighlightOverlays.values()) {
    if (!getTranslatedHighlightRects(entry.visualRanges || entry.range).some(containsPoint)) continue;
    if (getVisibleTranslatedRects(entry, clips, viewport).some(containsPoint)) return entry.group;
  }
  return null;
};

const handleHighlightClick = (event) => {
  const target = event.target;
  if (!(target instanceof Element)) return;
  const highlightEl =
    target.closest(`.${HIGHLIGHT_CLASS}`) ||
    findTranslatedHighlightAtPoint(event);
  if (!highlightEl) return;
  event.preventDefault();
  event.stopPropagation();
  hideFloatingButton();
  hideNoteTooltip();
  globalThis.HkPageAnnotations?.reveal(highlightEl.getAttribute(HIGHLIGHT_ATTR));
  openHighlightMenu(highlightEl).catch(error=>showHkToast(error.message,{isError:true}));
};

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  synchronizeCurrentLocation();
  if (message?.type === "BUILD_READING_GUIDE_PROMPT") {
    (async () => {
      try {
        const requestPageKey = pageKey;
        const pageData = await collectGuidePageData();
        const palette = await refreshPaletteFromStorage();
        const existingTags = await collectExistingTagsByUsage();
        if (requestPageKey !== pageKey) throw new Error(t("sidebar.extractError"));
        sendResponse({
          success: true,
          prompt: buildReadingGuidePrompt(pageData, palette, existingTags),
          pageKey: requestPageKey,
          provider: aiSettings.provider,
          configured: ["chatgpt", "gemini-web"].includes(aiSettings.provider) || Boolean(
            isLikelyProviderApiKey(
              aiSettings.provider,
              aiSettings.provider === "openai" ? aiSettings.openaiKey : aiSettings.geminiKey
            )
          ),
        });
      } catch (error) {
        sendResponse({ success: false, error: error?.message || t("sidebar.extractError") });
      }
    })();
    return true;
  }
  if (message?.type === "GENERATE_READING_GUIDE") {
    (async () => {
      try {
        if (message.pageKey && message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        const provider = aiSettings.provider;
        if (["chatgpt", "gemini-web"].includes(provider)) {
          sendResponse({ success: false, manual: true, provider, error: t("sidebar.manualPaste") });
          return;
        }
        const apiKey = provider === "openai" ? aiSettings.openaiKey?.trim() : aiSettings.geminiKey?.trim();
        if (!isLikelyProviderApiKey(provider, apiKey)) throw new Error(t("ai.errNoApiKey"));
        const requestPageKey = pageKey;
        const pageData = await collectGuidePageData();
        const palette = await refreshPaletteFromStorage();
        const existingTags = await collectExistingTagsByUsage();
        if (requestPageKey !== pageKey) throw new Error(t("sidebar.parseError"));
        const prompt = buildReadingGuidePrompt(pageData, palette, existingTags);
        const model = provider === "openai" ? aiSettings.openaiModel : aiSettings.geminiModel;
        const response = provider === "openai"
          ? await callOpenAI(apiKey, prompt)
          : await callGemini(apiKey, prompt);
        if (requestPageKey !== pageKey) throw new Error(t("sidebar.parseError"));
        sendResponse(await applyReadingGuideResponse(response, provider, model, requestPageKey));
      } catch (error) {
        console.debug("產生閱讀導覽失敗", error);
        sendResponse({ success: false, error: error?.message || t("sidebar.generateError") });
      }
    })();
    return true;
  }
  if (message?.type === "APPLY_READING_GUIDE_RESPONSE") {
    (async () => {
      try {
        if (message.pageKey && message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        const text = typeof message.text === "string" ? message.text.trim() : "";
        if (!text) throw new Error(t("sidebar.parseError"));
        const shared = HkParsers.parseSharedMarkdown(HkParsers.unescapeAiMarkdown(text));
        if (shared) {
          sendResponse(await importSharedMarkdown(shared));
          return;
        }
        const requestPageKey = pageKey;
        const provider = message.provider === "gemini-web" ? "gemini-web" : "chatgpt";
        const model = provider === "gemini-web" ? "gemini-web" : "chatgpt-web";
        const result = await applyReadingGuideResponse(text, provider, model, requestPageKey);
        sendResponse(result);
      } catch (error) {
        sendResponse({ success: false, error: error?.message || t("sidebar.parseError") });
      }
    })();
    return true;
  }
  if (message?.type === "FOCUS_SAVED_HIGHLIGHT") {
    (async () => {
      try {
        const entries = await getStoredHighlights();
        const targetText = HkParsers.looseKey(message.text || "");
        const entry = entries.find((item) => {
          if (message.id) return item.id === message.id;
          if (HkParsers.looseKey(item?.text || "") !== targetText) return false;
          if (message.kind === "term") return item.kind === "term";
          return !message.kind || item.kind === "passage" || !item.kind;
        });
        const preview = previewData.find((item) =>
          HkParsers.looseKey(item.data?.text || "") === targetText &&
          (!message.kind || item.data?.kind === message.kind)
        );
        const targetEntry = entry || preview?.data;
        if (!targetEntry) {
          // 名詞落在重點句裡時沒有自己的標記，改跳到包含它的那個標記。
          const container = [...document.querySelectorAll(`.${HIGHLIGHT_CLASS}`)].find((el) =>
            HkParsers.looseKey(el.textContent || "").includes(targetText)
          );
          if (!container || !targetText) throw new Error(t("sidebar.noMatch"));
          focusHighlightElement(container.getAttribute(HIGHLIGHT_ATTR));
          sendResponse({ success: true });
          return;
        }
        const target = document.querySelector(`[${HIGHLIGHT_ATTR}="${targetEntry.id}"]`);
        if (!target) throw new Error(t("sidebar.noMatch"));
        focusHighlightElement(targetEntry.id);
        sendResponse({ success: true });
      } catch (error) {
        sendResponse({ success: false, error: error?.message || t("sidebar.noMatch") });
      }
    })();
    return true;
  }
  if (message?.type === "CLEAR_PAGE_HIGHLIGHTS" || message?.type === "RECOLOR_LEGACY_HIGHLIGHTS") {
    (async () => {
      try {
        if (!message.pageKey || message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        const count = message.type === "RECOLOR_LEGACY_HIGHLIGHTS" ? await recolorLegacyHighlights() : (await clearPageHighlights(), 0);
        sendResponse({ success: true, count });
      } catch (error) { sendResponse({ success: false, error: error?.message || t("sidebar.settingsError") }); }
    })();
    return true;
  }
  if (message?.type === "IMPORT_PAGE_HIGHLIGHTS") {
    (async () => {
      try {
        if (!message.pageKey || message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        const text = String(message.text || "");
        let parsed;
        try { parsed = JSON.parse(text); } catch (_error) { throw new Error(t("ai.errJsonInvalid")); }
        if (Array.isArray(parsed?.pages)) {
          const pages = HkParsers.normalizeBulkPages(parsed.pages);
          if (pages.length !== 1 || normalizePageKey(pages[0].url) !== message.pageKey) throw new Error(t("sidebar.importWrongPage"));
          const target = { ...pages[0], url: message.pageKey };
          const result = HkParsers.pagesToStorageUpdates([target], await storage.get(null));
          if (message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
          const deskImports = result.updates.hkReadingDesks;
          delete result.updates.hkReadingDesks;
          if (Object.keys(result.updates).length) await storage.set(result.updates);
          if (deskImports && Object.keys(deskImports).length) {
            const imported = await chrome.runtime.sendMessage({type:"HK_DESK_BATCH",operations:result.imported.filter(pageKey=>deskImports[pageKey]).map(pageKey=>({pageKey,value:deskImports[pageKey]}))});
            if (!imported?.success) throw new Error(imported?.error || t("storage.saveFailed"));
          }
          if (result.imported.length && message.pageKey === pageKey) attemptRestoreHighlights();
          sendResponse({ success: true, kind: "page", count: result.imported.length, skipped: result.skipped.length });
          return;
        }
        const entries = parseImportedHighlightsPayload(text);
        if (!entries.length) throw new Error(t("ai.errNoHighlightInFile"));
        const count = await importHighlightsFromEntries(entries);
        if (message.pageKey === pageKey) attemptRestoreHighlights();
        sendResponse({ success: true, count });
      } catch (error) { sendResponse({ success: false, error: error?.message || t("ai.errImportFailed") }); }
    })();
    return true;
  }
  if (message?.type === "SET_PAGE_TAGS") {
    (async () => {
      try {
        if (!message.pageKey || message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        if (!Array.isArray(message.tags) || !message.tags.every((tag) => typeof tag === "string")) throw new Error(t("sidebar.settingsError"));
        await setPageTags(message.pageKey, message.tags);
        sendResponse({ success: true });
      } catch (error) { sendResponse({ success: false, error: error?.message }); }
    })();
    return true;
  }
  if (message?.type === "UPDATE_PAGE_HIGHLIGHT" || message?.type === "DELETE_PAGE_HIGHLIGHT") {
    (async () => {
      try {
        if (!message.pageKey || message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        if (typeof message.id !== "string" || !message.id) throw new Error(t("sidebar.noMatch"));
        const entry = await findHighlightEntry(message.id,message.pageKey);
        if (message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        if (!entry) throw new Error(t("sidebar.noMatch"));
        if (message.type === "DELETE_PAGE_HIGHLIGHT") {
          if(!await deleteHighlightEntry(message.id,message.pageKey))throw new Error(t("sidebar.noMatch"));
          if(message.pageKey===pageKey)document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${CSS.escape(message.id)}"]`).forEach(unwrapHighlightElement);
        } else {
          const changes={};
          if(typeof message.note==="string")changes.note=message.note.trim();
          if(typeof message.color==="string"&&/^#[0-9a-f]{6}$/i.test(message.color))changes.color=message.color;
          if(Object.keys(changes).length){
            if(!await updateHighlightEntry(message.id,changes,message.pageKey))throw new Error(t("sidebar.noMatch"));
            if(message.pageKey===pageKey)setAllMarksMetadata(message.id,changes);
          }
        }
        sendResponse({ success: true });
      } catch (error) {
        sendResponse({ success: false, error: error?.message || t("sidebar.settingsError") });
      }
    })();
    return true;
  }
  if (message?.type === "GET_PAGE_HIGHLIGHTS") {
    (async () => {
      try {
        const highlights = await collectPageHighlights();
        const payload = {
          title: document.title,
          url: pageKey,
          ...(message.checkText ? { hasText: Boolean(getPagePlainText().trim()) } : {}),
          // 存了但頁面上找不到標記的，讓側欄標示出來，不要看起來一切正常。
          highlights: highlights.map((item) => ({
            ...item,
            notOnPage: domainAllowsHighlights() && !document.querySelector(`[${HIGHLIGHT_ATTR}="${item.id}"]`),
          })),
          previewHighlights: previewData.map((item) => item.data),
        };
        sendResponse({ success: true, data: payload });
      } catch (error) {
        console.debug("取得標註資料失敗", error);
        sendResponse({ success: false, error: error?.message || t("sidebar.extractError") });
      }
    })();
    return true;
  }
  if (message?.type === "DELETE_GUIDE_ITEM" || message?.type === "DELETE_PAGE_NOTES") {
    (async () => {
      try {
        if (message.pageKey && message.pageKey !== pageKey) throw new Error(t("sidebar.sourceMismatch"));
        if (message.type === "DELETE_GUIDE_ITEM") await deleteGuideItem(message);
        else await deletePageNotes();
        sendResponse({ success: true });
      } catch (error) {
        console.debug("刪除筆記失敗", error);
        sendResponse({ success: false, error: error?.message });
      }
    })();
    return true;
  }
  if (message?.type === "START_GUIDED_READING") {
    const hasSteps = collectGuidedSteps().length > 0;
    if (hasSteps) startGuidedReading();
    sendResponse({ success: hasSteps });
    return false;
  }
  if (message?.type === "APPLY_HIGHLIGHT") {
    // 快捷鍵不帶顏色 → 用目前選的顏色
    const color = currentColor || DEFAULT_COLOR;
    applyHighlight(color)
      .then(() => {
        currentColor = color;
        hideFloatingButton();
        closeHighlightMenu();
        sendResponse({ success: true });
      })
      .catch((error) => {
        // 快捷鍵沒有其他畫面回應，停用的網站要說明原因。
        if (!domainAllowsHighlights()) showHkToast(error.message, { isError: true });
        sendResponse({ success: false, error: error?.message });
      });
    return true;
  }
  return undefined;
});

if (document.readyState === "loading") {
  document.addEventListener(
    "DOMContentLoaded",
    () => attemptRestoreHighlights(),
    {
      once: true,
    }
  );
} else {
  attemptRestoreHighlights();
}

window.addEventListener("load", () => attemptRestoreHighlights(), {
  once: true,
});

// ── SPA 導航偵測 ─────────────────────────────────────────────
// 內容腳本只在初次注入時跑一次，SPA（Substack、Medium、新聞站）用
// history API 換頁不會重新注入，於是 pageKey 卡在舊頁、新標註存錯鍵、
// 舊頁標註也殘留在新畫面上。這裡監看網址變化，換頁時清舊標、重算
// pageKey 並重新還原。
const LOCATION_CHANGE_EVENT = "hk:locationchange";
let urlChangeTimer = null;
let observedLocation = normalizePageKey(window.location.href);

const onUrlChanged = (next) => {
  // 清掉舊頁殘留的 in-page 標註，避免疊到新畫面（沿用 clearPageHighlights 的做法）。
  try {
    document
      .querySelectorAll(`.${HIGHLIGHT_CLASS}`)
      .forEach(unwrapHighlightElement);
  } catch (_e) {}

  pageKey = next;
  previewData = previewData.filter(item => item.data.url === next);
  if (previewUndo?.pageKey !== next) previewUndo = null;
  if (previewData.length) showPreviewConfirmBar(previewData.length);
  else hidePreviewConfirmBar();
  globalThis.HkReadingDeskUI?.navigate();
  globalThis.HkPageAnnotations?.reload();
  // 新頁要重新提示失聯標註，不沿用舊頁的已通知旗標。
  orphanNotified = false;

  // 重新還原；restoreHighlights 對已存在的標記是冪等的，重試階梯會處理
  // SPA 延遲渲染。有標註時 attemptRestoreHighlights 會更新標題。
  attemptRestoreHighlights(0);

  notifyPageChanged();
};

const synchronizeCurrentLocation = () => {
  if (!globalThis.chrome?.runtime?.id) return;
  const current = normalizePageKey(window.location.href);
  if (current === observedLocation) return;
  observedLocation = current;
  onUrlChanged(current);
};

const handleLocationChange = () => {
  if (!globalThis.chrome?.runtime?.id) return;
  let next;
  try {
    next = normalizePageKey(window.location.href);
  } catch (_e) {
    return;
  }
  if (next === observedLocation) return;
  // debounce：SPA 換頁常連續觸發多個事件／mutation，合併成一次。
  if (urlChangeTimer) window.clearTimeout(urlChangeTimer);
  urlChangeTimer = window.setTimeout(() => {
    urlChangeTimer = null;
    if (!globalThis.chrome?.runtime?.id) return;
    let settled;
    try {
      settled = normalizePageKey(window.location.href);
    } catch (_e) {
      return;
    }
    if (settled === observedLocation) return;
    observedLocation = settled;
    onUrlChanged(settled);
  }, 300);
};

// 攔截 pushState／replaceState：原生不會發事件，補一個合成事件好讓我們監聽。
// 用旗標防止重複注入（如 popup 的 executeScript 後備路徑）時二度包裝／重複註冊。
if (!window.__hkUrlWatcherInstalled) {
  window.__hkUrlWatcherInstalled = true;
  try {
    const wrapHistoryMethod = (name) => {
      const original = history[name];
      if (typeof original !== "function" || original.__hkWrapped) return;
      const wrapped = function (...args) {
        const result = original.apply(this, args);
        try {
          window.dispatchEvent(new Event(LOCATION_CHANGE_EVENT));
        } catch (_e) {}
        return result;
      };
      wrapped.__hkWrapped = true;
      history[name] = wrapped;
    };
    wrapHistoryMethod("pushState");
    wrapHistoryMethod("replaceState");
  } catch (_e) {}

  window.addEventListener("popstate", handleLocationChange);
  window.addEventListener("hashchange", handleLocationChange);
  window.addEventListener(LOCATION_CHANGE_EVENT, handleLocationChange);
  // Content scripts run in an isolated world and cannot observe every page-side history call.
  const poll = window.setInterval(() => {
    if (!globalThis.chrome?.runtime?.id) {
      window.clearInterval(poll);
      return;
    }
    handleLocationChange();
  }, 500);
}

// ── 分享連結收件端 ─────────────────────────────────────────────
// 兩種來源，偵測到就跳頂部橫幅、一鍵匯入到自己的擴充：
// 1. 原文網址帶 #hk=<壓縮筆記>（fragment 分享，零設定）
// 2. raw.githubusercontent.com 上的 highlight-keeper-bulk JSON（GitHub 分享）
const SHARE_FRAGMENT_PREFIX = "#hk=";

const decompressShareToken = async (token) => {
  const b64 = token.replace(/-/g, "+").replace(/_/g, "/");
  const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
  const stream = new Blob([bytes])
    .stream()
    .pipeThrough(new DecompressionStream("deflate-raw"));
  return JSON.parse(await new Response(stream).text());
};

// 橫幅 UI（inline style，避開頁面 CSS 干擾）。回傳 {bar,msg,setActions,mkBtn}。
const createShareBanner = () => {
  const bar = document.createElement("div");
  bar.setAttribute(
    "style",
    [
      "position:fixed",
      "top:0",
      "left:0",
      "right:0",
      "z-index:2147483647",
      "display:flex",
      "align-items:center",
      "gap:12px",
      "flex-wrap:wrap",
      "padding:10px 16px",
      "background:#1c1917",
      "color:#f5f5f4",
      "font:14px/1.4 -apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif",
      "box-shadow:0 2px 10px rgba(0,0,0,.25)",
    ].join(";")
  );
  const msg = document.createElement("span");
  msg.style.flex = "1";
  msg.style.minWidth = "180px";
  const actions = document.createElement("span");
  actions.style.display = "flex";
  actions.style.gap = "8px";
  actions.style.flexWrap = "wrap";

  const mkBtn = (label, primary) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = label;
    btn.setAttribute(
      "style",
      [
        "font:inherit",
        "font-weight:600",
        "cursor:pointer",
        "border-radius:8px",
        "padding:7px 14px",
        "border:1px solid " + (primary ? "#f59e0b" : "#57534e"),
        "background:" + (primary ? "#f59e0b" : "transparent"),
        "color:" + (primary ? "#1c1917" : "#f5f5f4"),
      ].join(";")
    );
    return btn;
  };

  const closeBtn = mkBtn("✕", false);
  closeBtn.title = t("share.close");
  closeBtn.style.padding = "7px 10px";
  closeBtn.addEventListener("click", () => bar.remove());

  bar.appendChild(msg);
  bar.appendChild(actions);
  bar.appendChild(closeBtn);

  const setActions = (buttons) => {
    actions.innerHTML = "";
    buttons.forEach((btn) => actions.appendChild(btn));
  };
  return { bar, msg, setActions, mkBtn };
};

// fragment 分享：匯入到「當前頁面」（走 AI 套用管線，標註即套即見）。
const startFragmentShareImport = (payload) => {
  const source = pageKey;
  const { bar, msg, setActions, mkBtn } = createShareBanner();

  const stripHashFromUrl = () => {
    try {
      history.replaceState(null, "", location.pathname + location.search);
    } catch (_e) {}
  };

  const finish = async (overwrite) => {
    synchronizeCurrentLocation();
    if (source !== pageKey) { bar.remove(); return; }
    msg.textContent = t("share.importing");
    setActions([]);
    try {
      const res = await applySharedPayload(payload, { overwrite, source });
      synchronizeCurrentLocation();
      if (source !== pageKey) { bar.remove(); return; }
      msg.textContent = t("share.done", {
        count: res.highlight?.appliedCount || 0,
      });
      stripHashFromUrl();
      window.setTimeout(() => bar.remove(), 6000);
    } catch (error) {
      console.debug("匯入分享筆記失敗", error);
      msg.textContent = error?.message || t("share.fail");
    }
  };

  const promptImport = async () => {
    synchronizeCurrentLocation();
    if (source !== pageKey) { bar.remove(); return; }
    let existing = [];
    try {
      const stored = await chrome.storage.local.get(source);
      existing = Array.isArray(stored?.[source]) ? stored[source] : [];
    } catch (_e) {}
    synchronizeCurrentLocation();
    if (source !== pageKey) { bar.remove(); return; }
    if (!existing.length) return finish(false);
    // 本頁已有標註 → 併入／覆蓋／取消
    msg.textContent = t("share.conflict", { count: existing.length });
    const mergeBtn = mkBtn(t("share.merge"), true);
    const overwriteBtn = mkBtn(t("share.overwrite"), false);
    const cancelBtn = mkBtn(t("share.cancel"), false);
    mergeBtn.addEventListener("click", () => finish(false));
    overwriteBtn.addEventListener("click", () => finish(true));
    cancelBtn.addEventListener("click", () => {
      msg.textContent = t("share.cancelled");
      setActions([]);
      window.setTimeout(() => bar.remove(), 2500);
    });
    setActions([mergeBtn, overwriteBtn, cancelBtn]);
  };

  const count = Array.isArray(payload.hl) ? payload.hl.length : 0;
  msg.textContent = `🔖 ${t("share.detected", {
    title: payload.title || "",
    count,
  })}`;
  const importBtn = mkBtn(t("share.importBtn"), true);
  importBtn.addEventListener("click", () => promptImport());
  setActions([importBtn]);
  document.body.appendChild(bar);
};

// GitHub raw 分享：整頁 JSON（含原始 entries）直接寫進 storage，
// 開啟原文時就會還原。與 manager 匯入相同的資料形狀。
const startRawShareImport = (page) => {
  const { bar, msg, setActions, mkBtn } = createShareBanner();

  const entryKey = (entry) =>
    entry?.id
      ? `id:${entry.id}`
      : `t:${entry?.text || ""}|${entry?.note || ""}`;

  const importPage = async (mode) => {
    const url = page.url;
    const cur = await chrome.storage.local.get([
      url,
      PAGE_META_KEY,
      "hkGeneratedNotes",
      MINDMAP_STORAGE_KEY,
      "hkPersonalNotes",
      "hkReadingDesks",
    ]);
    const existingEntries = Array.isArray(cur[url]) ? cur[url] : [];
    let entries;
    if (mode === "merge") {
      const seen = new Set(existingEntries.map(entryKey));
      entries = existingEntries.slice();
      page.entries.forEach((entry) => {
        const key = entryKey(entry);
        if (!seen.has(key)) {
          seen.add(key);
          entries.push(entry);
        }
      });
    } else {
      entries = page.entries.slice();
    }

    const metaAll = { ...(cur[PAGE_META_KEY] || {}) };
    const metaEntry = { ...(metaAll[url] || {}) };
    if (page.title && (mode !== "merge" || !metaEntry.title)) {
      metaEntry.title = page.title;
    }
    const tagSet = new Set([
      ...(mode === "merge" && Array.isArray(metaEntry.tags) ? metaEntry.tags : []),
      ...(Array.isArray(page.tags) ? page.tags : []),
    ]);
    if (tagSet.size) metaEntry.tags = [...tagSet];
    metaAll[url] = metaEntry;

    const notesAll = { ...(cur.hkGeneratedNotes || {}) };
    if (page.note) {
      if (mode === "merge" && notesAll[url]) {
        notesAll[url] = {
          ...page.note,
          ...notesAll[url],
          ...(notesAll[url].context || !page.note.context ? {} : { context: page.note.context }),
        };
      } else {
        notesAll[url] = page.note;
      }
    }
    const mapsAll = { ...(cur[MINDMAP_STORAGE_KEY] || {}) };
    if (page.mindmap && (mode !== "merge" || !mapsAll[url])) {
      mapsAll[url] = page.mindmap;
    }
    const personalNotesAll = { ...(cur.hkPersonalNotes || {}) };
    if (
      typeof page.personalNote === "string" &&
      (mode !== "merge" || !personalNotesAll[url]?.text)
    ) {
      personalNotesAll[url] = { text: page.personalNote, updatedAt: Date.now() };
    }

    await chrome.storage.local.set({
      [url]: entries,
      [PAGE_META_KEY]: metaAll,
      hkGeneratedNotes: notesAll,
      [MINDMAP_STORAGE_KEY]: mapsAll,
      hkPersonalNotes: personalNotesAll,
    });
    // 便條與釘選批註也在分享檔裡；併入時保留自己已有的工作桌。
    if (page.readingDesk && (mode !== "merge" || !cur.hkReadingDesks?.[url]?.cards?.length)) {
      const saved = await chrome.runtime.sendMessage({ type: "HK_DESK_BATCH", operations: [{ pageKey: url, value: page.readingDesk }] });
      if (!saved?.success) throw new Error(saved?.error || t("storage.saveFailed"));
    }
    return entries.length;
  };

  const finish = async (mode) => {
    msg.textContent = t("share.importing");
    setActions([]);
    try {
      const total = await importPage(mode);
      msg.textContent = "";
      msg.appendChild(
        document.createTextNode(t("share.rawDone", { count: total }) + " ")
      );
      const openLink = document.createElement("a");
      openLink.href = page.url;
      openLink.textContent = t("share.openSource");
      openLink.setAttribute("style", "color:#fbbf24;font-weight:600");
      msg.appendChild(openLink);
    } catch (error) {
      console.debug("匯入分享筆記失敗", error);
      msg.textContent = error?.message || t("share.fail");
    }
  };

  const promptImport = async () => {
    let existing = [];
    try {
      const stored = await chrome.storage.local.get(page.url);
      existing = Array.isArray(stored?.[page.url]) ? stored[page.url] : [];
    } catch (_e) {}
    if (!existing.length) return finish("overwrite");
    msg.textContent = t("share.conflict", { count: existing.length });
    const mergeBtn = mkBtn(t("share.merge"), true);
    const overwriteBtn = mkBtn(t("share.overwrite"), false);
    const cancelBtn = mkBtn(t("share.cancel"), false);
    mergeBtn.addEventListener("click", () => finish("merge"));
    overwriteBtn.addEventListener("click", () => finish("overwrite"));
    cancelBtn.addEventListener("click", () => {
      msg.textContent = t("share.cancelled");
      setActions([]);
    });
    setActions([mergeBtn, overwriteBtn, cancelBtn]);
  };

  const count = Array.isArray(page.entries) ? page.entries.length : 0;
  msg.textContent = `🔖 ${t("share.detected", {
    title: page.title || "",
    count,
  })}`;
  const importBtn = mkBtn(t("share.importBtn"), true);
  importBtn.addEventListener("click", () => promptImport());
  setActions([importBtn]);
  document.body.appendChild(bar);
};

// 進入點：判斷當前頁是不是分享連結（fragment 或 raw JSON）。
const detectSharedNotes = async () => {
  try {
    // 1) fragment：原文網址#hk=…
    const hash = location.hash || "";
    if (hash.startsWith(SHARE_FRAGMENT_PREFIX)) {
      const payload = await decompressShareToken(
        hash.slice(SHARE_FRAGMENT_PREFIX.length)
      );
      if (
        payload?.v === 1 &&
        (payload.hl?.length || payload.note || payload.context || payload.personalNote || payload.mindmap)
      ) {
        startFragmentShareImport(payload);
      }
      return;
    }
    // 2) raw.githubusercontent 上的備份／分享 JSON
    if (location.hostname === "raw.githubusercontent.com") {
      const text = document.body?.innerText || "";
      if (text.length > 5 * 1024 * 1024) return;
      let parsed;
      try {
        parsed = JSON.parse(text);
      } catch (_e) {
        return;
      }
      if (parsed?.type !== "highlight-keeper-bulk") return;
      const pages = HkParsers.normalizeBulkPages(parsed.pages);
      if (pages.length === 1) startRawShareImport(pages[0]);
    }
  } catch (error) {
    console.debug("分享筆記偵測失敗", error);
  }
};

detectSharedNotes();

const ensureNoteTooltip = () => {
  if (highlightNoteTooltip) return highlightNoteTooltip;
  const el = document.createElement("div");
  el.id = HIGHLIGHT_NOTE_TOOLTIP_ID;
  el.className = "hk-note-tooltip";
  el.setAttribute("role", "tooltip");
  el.addEventListener("mouseenter", () => clearTimeout(tooltipHideTimer));
  el.addEventListener("mouseleave", () => scheduleNoteTooltipHide(160));
  const annotations = globalThis.HkPageAnnotations;
  if (annotations) {
    el.classList.add("is-draggable");
    annotations.bindDrag(el, {
      preview: () => tooltipHighlight,
      move: ({ x, y }) => {
        el.style.left = `${x - window.scrollX}px`;
        el.style.top = `${y - window.scrollY}px`;
      },
      drop: (placement) => {
        if (tooltipHighlight && annotations.place(tooltipHighlight.source, tooltipHighlight.id, placement)) {
          hideNoteTooltip();
        }
      },
      cancel: hideNoteTooltip,
    });
    for (const type of ["mousedown", "mouseup"]) el.addEventListener(type, event => event.stopPropagation());
  }
  document.documentElement.appendChild(el);
  highlightNoteTooltip = el;
  return el;
};

const TEXT_BLOCKS = "p,li,blockquote,pre,h1,h2,h3,h4,td";
const readingColumns = new WeakMap();
// 註記最小寬度 220 加上間距；小標記 24 加上間距。
const NOTE_SPACE = 254;
const MARKER_SPACE = 34;
// 寬版頁面的 article 會佔滿視窗，兩側看似沒有空間。改用段落與附近內容的實際範圍，
// 旁邊的圖片與附近的文字也算進去，註記才不會蓋住它們；段落下方的寬圖不算，否則註記會被推離文字。
// 固定或黏著的導覽列、看不見的元素會隨捲動與段落重疊，不屬於正文。
const isFloatingOrHidden = (element, article) => {
  if (element.checkVisibility && !element.checkVisibility({ opacityProperty: true, visibilityProperty: true })) return true;
  for (let node = element; node && node !== article; node = node.parentElement) {
    if (/^(fixed|sticky)$/.test(getComputedStyle(node).position)) return true;
  }
  return false;
};
const measureReadingColumn = (article, block, blockRect) => {
  const articleRect = article.getBoundingClientRect();
  const size = [innerWidth, articleRect.width, articleRect.height, blockRect.width, blockRect.height].map(Math.round).join();
  let saved = readingColumns.get(block);
  if (saved?.size !== size) {
    const range = document.createRange();
    let { left, right } = blockRect;
    let textLeft = Infinity, textRight = -Infinity;
    for (const element of [block, ...article.querySelectorAll(`${TEXT_BLOCKS},figure,img,video,iframe,canvas,table`)]) {
      if (element !== block && element.contains(block)) continue;
      const outer = element.getBoundingClientRect();
      const isText = element.matches(TEXT_BLOCKS);
      // 圖表裡的標題與圖說跟著圖表走，不當成後續段落。
      const figure = isText && element.closest("figure,table");
      const bottom = blockRect.bottom + (isText && (!figure || figure.contains(block)) ? 240 : 0);
      if (!outer.width || !outer.height || outer.bottom <= blockRect.top || outer.top >= bottom) continue;
      const widens = outer.left < left || outer.right > right;
      if (element !== block && widens && isFloatingOrHidden(element, article)) continue;
      let rect = outer;
      if (isText) {
        range.selectNodeContents(element);
        rect = range.getBoundingClientRect();
        if (!rect.width) continue;
      }
      left = Math.min(left, outer.left);
      right = Math.max(right, outer.right);
      textLeft = Math.min(textLeft, rect.left);
      textRight = Math.max(textRight, rect.right);
    }
    // 區塊邊緣整齊，註記容易對齊；區塊旁放不下，或小標記會離文字太遠時，改用文字邊緣。
    const pick = (outer, inner) => (outer >= NOTE_SPACE || (inner < NOTE_SPACE && outer >= MARKER_SPACE && inner - outer <= 40) ? outer : Math.max(outer, inner));
    left = pick(left, textLeft);
    right = innerWidth - pick(innerWidth - right, innerWidth - textRight);
    // 存相對位置，捲動時不必重新量測。
    saved = { size, left: left - blockRect.left, right: right - blockRect.left };
    readingColumns.set(block, saved);
  }
  return { left: blockRect.left + saved.left, right: blockRect.left + saved.right };
};
const getHighlightColumn = (mark) => {
  const article = mark.closest("article,.markdown-body,.prose,[role=article]");
  const block = mark.closest(TEXT_BLOCKS);
  const rect = (article || block || mark.parentElement)?.getBoundingClientRect();
  if (!article || !block || block === article || !article.contains?.(block)) return rect;
  if (innerWidth - rect.right >= NOTE_SPACE || rect.left >= NOTE_SPACE) return rect;
  return measureReadingColumn(article, block, block.getBoundingClientRect());
};

const SITE_NAVIGATION = "nav,aside,[role=navigation],[role=complementary],[role=note],[role=doc-footnote],.ltx_note_content";
// 文章兩側的網站目錄與旁註，頁邊註記要避開。橫跨正文的導覽列不算，否則兩側都沒有位置。
const getSiteObstacles = (columns) => {
  const boxes = columns.filter(Boolean);
  if (!boxes.length) return [];
  const range = document.createRange();
  return [...document.querySelectorAll(SITE_NAVIGATION)].flatMap(element => {
    if (element.checkVisibility && !element.checkVisibility({ opacityProperty: true, visibilityProperty: true })) return [];
    range.selectNodeContents(element);
    const { left, right, top, bottom } = range.getBoundingClientRect();
    if (right <= left || bottom <= 0 || top >= innerHeight || right <= 0 || left >= innerWidth) return [];
    if (boxes.some(column => left < column.right - 1 && right > column.left + 1)) return [];
    return [{ left, right, top, bottom }];
  });
};

const clipAnnotationRect = (rect, clip) => {
  const left = Math.max(rect.left, clip.left), right = Math.min(rect.right, clip.right);
  const top = Math.max(rect.top, clip.top), bottom = Math.min(rect.bottom, clip.bottom);
  return left < right && top < bottom ? { left, right, top, bottom } : null;
};

const getAnnotationClip = (element, cache, viewport) => {
  if (!element || element === document.body || element === document.documentElement) return viewport;
  if (cache.has(element)) return cache.get(element);
  const clip = getAnnotationClip(element.parentElement, cache, viewport);
  const style = getComputedStyle(element);
  const crops = value => /^(auto|scroll|hidden|clip|overlay)$/.test(value);
  const canClip = style.display !== "inline" && style.display !== "contents";
  const clipX = canClip && crops(style.overflowX);
  const clipY = canClip && crops(style.overflowY);
  let result = clip;
  if (clipX || clipY) {
    const rect = element.getBoundingClientRect();
    const scaleX = element.offsetWidth ? rect.width / element.offsetWidth : 1;
    const scaleY = element.offsetHeight ? rect.height / element.offsetHeight : 1;
    const left = rect.left + element.clientLeft * scaleX;
    const top = rect.top + element.clientTop * scaleY;
    result = {
      left: clipX ? Math.max(clip.left, left) : clip.left,
      right: clipX ? Math.min(clip.right, left + element.clientWidth * scaleX) : clip.right,
      top: clipY ? Math.max(clip.top, top) : clip.top,
      bottom: clipY ? Math.min(clip.bottom, top + element.clientHeight * scaleY) : clip.bottom,
    };
  }
  cache.set(element, result);
  return result;
};

const getRangeElement = (range, fallback) => {
  const ancestor = range?.commonAncestorContainer;
  return (ancestor?.nodeType === 1 ? ancestor : ancestor?.parentElement) || fallback;
};

const getVisibleTranslatedRects = (entry, cache, viewport) => {
  const ranges = entry.visualRanges || [entry.range];
  return ranges.flatMap(range => {
    const clip = getAnnotationClip(getRangeElement(range, entry.group), cache, viewport);
    return getTranslatedHighlightRects(range).map(part => clipAnnotationRect(part, clip)).filter(Boolean);
  });
};

const showNoteTooltip = (text, targetEl, interactive = false) => {
  if (!text || !targetEl) return;
  const tooltip = ensureNoteTooltip();
  tooltipHighlight = { source: pageKey, id: targetEl.getAttribute(HIGHLIGHT_ATTR), text: getHighlightText(targetEl), note: text };
  const rect = targetEl.getBoundingClientRect();
  tooltipPassage = { el: targetEl, left: rect.left, top: rect.top };
  const { innerWidth, innerHeight } = window;
  const margin = 12;
  const column = getHighlightColumn(targetEl) || rect;
  tooltip.replaceChildren();
  tooltip.classList.toggle("is-interactive", interactive);
  tooltip.setAttribute("role", interactive ? "dialog" : "tooltip");
  tooltip.setAttribute("aria-label", t("detail.noteLabel"));
  // 外觀與頁邊卡片一致；虛線框表示這是移開就消失的預覽。
  tooltip.style.colorScheme = globalThis.HkDeskBridge?.pageTheme?.() || "light dark";
  tooltip.style.setProperty("--annotation-color", targetEl.dataset.hkColor || targetEl.style.backgroundColor || DEFAULT_COLOR);
  tooltip.style.fontSize = `${globalThis.HkReadingDeskUI?.preferences?.()?.fontSize || 14}px`;
  const noteText = document.createElement("div");
  noteText.className = "hk-note-preview-text";
  HkParsers.renderNote(noteText, globalThis.HkReadingMargin?.formatNote(text) ?? text, HkParsers.breakNoteLines);
  tooltip.appendChild(noteText);
  if(interactive){
    const edit=document.createElement("button");edit.type="button";edit.className="hk-note-preview-edit";edit.textContent=t("desk.editThought");
    edit.addEventListener("click",()=>{hideNoteTooltip();openHighlightMenu(targetEl).catch(error=>showHkToast(error.message,{isError:true}));});
    tooltip.appendChild(edit);
  }

  // measure while invisible to avoid position flash
  tooltip.style.visibility = "hidden";
  tooltip.style.display = "block";
  const cardWidth = globalThis.HkReadingMargin?.noteWidth(text) ?? 356;
  // 預覽一律貼著劃線，位置才可預期；用欄寬換取較矮的預覽，再縮到文字寬度，少蓋正文。
  const width = Math.min(Math.max(cardWidth, Math.min(480, column.right - column.left)), innerWidth - margin * 2);
  tooltip.style.width = "max-content";
  tooltip.style.maxWidth = `${width}px`;

  const tooltipHeight = tooltip.offsetHeight;
  const maxTop = innerHeight - tooltipHeight - margin;
  // 先放上方：蓋住讀過的內容，而不是接著要讀的那一段。
  const gap = 6;
  const below = rect.bottom + gap;
  const above = rect.top - tooltipHeight - gap;
  const moreRoomBelow = innerHeight - rect.bottom > rect.top;
  const preferredTop = above >= margin || (below > maxTop && !moreRoomBelow) ? above : below;
  const top = Math.max(margin, Math.min(preferredTop, maxTop));
  const left = Math.max(margin, Math.min(rect.left, innerWidth - (tooltip.offsetWidth || width) - margin));
  tooltip.style.left = `${left}px`;
  tooltip.style.top = `${top}px`;
  tooltip.style.visibility = "visible";
};

// 預覽所屬的劃線與當時的位置。頁面其他區塊捲動時劃線沒有移動，預覽不必關閉。
let tooltipPassage = null;
const tooltipPassageMoved = () => {
  if (!tooltipPassage?.el.isConnected) return true;
  const { left, top } = tooltipPassage.el.getBoundingClientRect();
  return Math.abs(left - tooltipPassage.left) > 1 || Math.abs(top - tooltipPassage.top) > 1;
};

const hideNoteTooltip = () => {
  clearTimeout(tooltipShowTimer);
  if (!highlightNoteTooltip) return;
  clearTimeout(tooltipHideTimer);
  tooltipHighlight = null;
  highlightNoteTooltip.style.display = "none";
  highlightNoteTooltip.style.visibility = "hidden";
};

const scheduleNoteTooltipHide = (delay) => {
  clearTimeout(tooltipHideTimer);
  tooltipHideTimer = setTimeout(() => {
    if (!highlightNoteTooltip?.classList.contains("dragging")) hideNoteTooltip();
  }, delay);
};

// ── Guided Reading ─────────────────────────────────────
let guidedReadingState = null;

const collectGuidedSteps = () => {
  const seen = new Set();
  const steps = [];
  document.querySelectorAll(`.${HIGHLIGHT_CLASS}`).forEach((el) => {
    const id = el.getAttribute(HIGHLIGHT_ATTR);
    if (!id || seen.has(id)) return;
    seen.add(id);
    steps.push({ id, el });
  });
  return steps;
};

const destroyGuidedBar = () => {
  const existing = document.getElementById("hk-guided-bar");
  if (existing) existing.remove();
  if (guidedReadingState?.focusedEl) {
    guidedReadingState.focusedEl.classList.remove("hk-guided-focus");
  }
  guidedReadingState = null;
};

const renderGuidedBar = () => {
  const state = guidedReadingState;
  if (!state) return;
  const { steps, index } = state;
  const step = steps[index];
  const el = step.el;

  if (state.focusedEl && state.focusedEl !== el) {
    state.focusedEl.classList.remove("hk-guided-focus");
  }
  el.classList.add("hk-guided-focus");
  state.focusedEl = el;

  el.scrollIntoView({ behavior: "smooth", block: "center" });

  const bar = document.getElementById("hk-guided-bar");
  if (!bar) return;

  const note = el.dataset.hkNote?.trim() ?? "";
  const color = el.style.backgroundColor || "#fff5b8";
  const text = el.textContent?.trim() ?? "";

  bar.querySelector(".hk-guided-dot").style.backgroundColor = color;
  bar.querySelector(".hk-guided-text").textContent = text.length > 80 ? text.slice(0, 80) + "…" : text;
  HkParsers.renderNote(bar.querySelector(".hk-guided-note"), note, HkParsers.breakNoteLines);
  bar.querySelector(".hk-guided-note").style.display = note ? "block" : "none";
  bar.querySelector(".hk-guided-counter").textContent = `${index + 1} / ${steps.length}`;
  bar.querySelector(".hk-guided-prev").disabled = index === 0;
  bar.querySelector(".hk-guided-next").disabled = index === steps.length - 1;
};

const startGuidedReading = () => {
  destroyGuidedBar();
  const steps = collectGuidedSteps();
  if (!steps.length) return;

  guidedReadingState = { steps, index: 0, focusedEl: null };

  const bar = document.createElement("div");
  bar.id = "hk-guided-bar";
  bar.className = "hk-guided-bar";

  const topRow = document.createElement("div");
  topRow.className = "hk-guided-top";

  const dot = document.createElement("span");
  dot.className = "hk-guided-dot";

  const text = document.createElement("span");
  text.className = "hk-guided-text";

  const counter = document.createElement("span");
  counter.className = "hk-guided-counter";

  const exitBtn = document.createElement("button");
  exitBtn.type = "button";
  exitBtn.className = "hk-guided-exit";
  exitBtn.textContent = t("guided.exit");
  exitBtn.addEventListener("click", destroyGuidedBar);

  topRow.appendChild(dot);
  topRow.appendChild(text);
  topRow.appendChild(counter);
  topRow.appendChild(exitBtn);

  const note = document.createElement("div");
  note.className = "hk-guided-note";

  const navRow = document.createElement("div");
  navRow.className = "hk-guided-nav";

  const prevBtn = document.createElement("button");
  prevBtn.type = "button";
  prevBtn.className = "hk-guided-prev";
  prevBtn.textContent = t("guided.prev");
  prevBtn.addEventListener("click", () => {
    if (guidedReadingState.index > 0) {
      guidedReadingState.index--;
      renderGuidedBar();
    }
  });

  const nextBtn = document.createElement("button");
  nextBtn.type = "button";
  nextBtn.className = "hk-guided-next";
  nextBtn.textContent = t("guided.next");
  nextBtn.addEventListener("click", () => {
    if (guidedReadingState.index < guidedReadingState.steps.length - 1) {
      guidedReadingState.index++;
      renderGuidedBar();
    }
  });

  navRow.appendChild(prevBtn);
  navRow.appendChild(nextBtn);

  bar.appendChild(topRow);
  bar.appendChild(note);
  bar.appendChild(navRow);
  document.body.appendChild(bar);

  renderGuidedBar();
};

document.addEventListener("mouseover", (event) => {
  if (highlightNoteTooltip?.classList.contains("dragging")) return;
  const target = event.target?.closest?.(`.${HIGHLIGHT_CLASS}`);
  if (!target) return;
  const note = target.dataset.hkNote?.trim();
  if (!note) return;
  clearTimeout(tooltipHideTimer);
  clearTimeout(tooltipShowTimer);
  const id = target.getAttribute(HIGHLIGHT_ATTR);
  // 卡片已在畫面上時只強調並展開它，不再重複顯示同一則心得。
  const inMargin = globalThis.HkPageAnnotations?.emphasize(id);
  const onDesk = globalThis.HkReadingDeskUI?.emphasize?.(id);
  if (inMargin || onDesk) {
    hideNoteTooltip();
    return;
  }
  if (tooltipHighlight?.id === id && tooltipHighlight.note === note) return;
  // 停留一下才顯示，滑鼠只是經過時不打斷閱讀。
  const { left, top } = target.getBoundingClientRect();
  tooltipPassage = { el: target, left, top };
  tooltipShowTimer = setTimeout(() => { if (target.isConnected) showNoteTooltip(note, target); }, 250);
});

document.addEventListener("mouseout", (event) => {
  const from = event.target?.closest?.(`.${HIGHLIGHT_CLASS}`);
  if (!from) return;
  const to = event.relatedTarget?.closest?.(`.${HIGHLIGHT_CLASS}`);
  if (to && to.getAttribute(HIGHLIGHT_ATTR) === from.getAttribute(HIGHLIGHT_ATTR)) return;
  clearTimeout(tooltipShowTimer);
  globalThis.HkPageAnnotations?.emphasize(null);
  globalThis.HkReadingDeskUI?.emphasize?.(null);
  scheduleNoteTooltipHide(600);
});

document.addEventListener("mouseup", handleSelectionIntent);
document.addEventListener("keyup", handleSelectionIntent);
document.addEventListener("selectionchange", handleSelectionIntent);
document.addEventListener("click", handleHighlightClick, true);
document.addEventListener(
  "mousedown",
  (event) => {
    const target = event.target;
    const inToolbar = floatingButton && floatingButton.contains(target);
    const inCard = floatingTranslateCard && floatingTranslateCard.contains(target);
    if (floatingButton && !inToolbar && !inCard) {
      hideFloatingButton();
    }
    if (
      highlightMenu &&
      highlightMenu.style.display !== "none" &&
      !highlightMenu.contains(target) &&
      !(activeHighlight && activeHighlight.contains(target))
    ) {
      closeHighlightMenu();
    }
  },
  true
);
window.addEventListener(
  "scroll",
  (event) => {
    const target = event.target;
    if (target instanceof Node && highlightNoteTooltip?.contains(target)) return;
    updateTranslatedHighlightOverlays();
    // Ignore internal scrolling inside the highlight menu (e.g. scrolling the
    // note textarea after pasting a long note), otherwise the menu would close
    // the moment the textarea overflows.
    if (
      highlightMenu &&
      target instanceof Node &&
      highlightMenu.contains(target)
    ) {
      return;
    }
    hideFloatingButton();
    closeHighlightMenu();
    if (!highlightNoteTooltip?.classList.contains("dragging") && tooltipPassageMoved()) hideNoteTooltip();
  },
  true
);
window.addEventListener(
  "resize",
  () => {
    updateTranslatedHighlightOverlays();
    closeHighlightMenu();
  },
  true
);
document.addEventListener("keydown", (event) => {
  if (event.key !== "Escape") return;
  // 翻譯卡開著時先只關它。
  if (floatingTranslateCard && floatingTranslateCard.style.display !== "none") {
    hideTranslateCard();
    return;
  }
  closeHighlightMenu();
  hideFloatingButton();
});


// Shared only within this extension's isolated content-script world.
globalThis.HkDeskBridge = {
  key: () => { synchronizeCurrentLocation(); return pageKey; },
  highlights: (key) => getStoredHighlights(key),
  placedPreviews: (positions) => previewData.map(item => item.data).filter(entry => entry.url === pageKey && positions.has(entry.id) && entry.note?.trim()),
  extract: () => applyHighlight(currentColor || DEFAULT_COLOR),
  deleteHighlights: async (source,ids) => {
    if(source!==pageKey)throw new Error(t("sidebar.sourceMismatch"));
    const result=await chrome.runtime.sendMessage({type:"HK_DELETE_PAGE_HIGHLIGHTS",pageKey:source,ids});
    if(!result?.success)throw new Error(result?.error || t("storage.saveFailed"));
    if(source===pageKey){
      const selected=ids===null?null:new Set(ids);
      if(previewUndo?.pageKey===source){
        if(selected===null)previewUndo=null;
        else selected.forEach(id=>previewUndo.highlightEdits.delete(id));
      }
      const previousPreviewCount=previewData.length;
      previewData=previewData.filter(item=>item.data?.url!==source || (selected!==null&&!selected.has(item.data?.id)));
      if(!previewData.length)hidePreviewConfirmBar();
      else if(previewData.length!==previousPreviewCount)showPreviewConfirmBar(previewData.length);
      document.querySelectorAll(`[${HIGHLIGHT_ATTR}]`).forEach(mark=>{if(selected===null||selected.has(mark.getAttribute(HIGHLIGHT_ATTR)))unwrapHighlightElement(mark);});
      hideNoteTooltip();closeHighlightMenu();notifyPageChanged();
    }
    return result;
  },
  restoreDeleted: async(source,undo)=>{
    const result=await chrome.runtime.sendMessage({type:"HK_RESTORE_DELETED",pageKey:source,undo});
    if(!result?.success)throw new Error(result?.error||t("storage.saveFailed"));
    if(source===pageKey){await restoreHighlights();notifyPageChanged();}
  },
  saveNote: async (key, id, note) => {
    if (!await findHighlightEntry(id, key)) throw new Error(t("desk.missingSource"));
    const updated = await updateHighlightEntry(id, {note}, key);
    if (!updated) throw new Error(t("desk.missingSource"));
    if (key === pageKey) setAllMarksMetadata(id, {note});
  },
  pageTheme: () => {
    for(const element of [document.body,document.documentElement]){
      if(!element)continue;
      const color=getComputedStyle(element).backgroundColor;
      const match=/rgba?\((\d+)[, ]+(\d+)[, ]+(\d+)(?:[, /]+([\d.]+))?\)/.exec(color);
      if(!match || Number(match[4] ?? 1)<.1)continue;
      return Number(match[1])*.2126+Number(match[2])*.7152+Number(match[3])*.0722<128?'dark':'light';
    }
    return 'light';
  },
  // 劃線所在文章欄位的右緣；頁面沒有劃線時無從判斷。
  articleRight: () => {
    const edges = [...document.querySelectorAll(`.${HIGHLIGHT_CLASS}`)].slice(0, 20)
      .map(mark => (getHighlightColumn(mark) || mark.getBoundingClientRect()).right).filter(right => right > 0);
    return edges.length ? Math.max(...edges) : null;
  },
  anchors: ids => {
    const viewport = { left: 0, top: 0, right: innerWidth, bottom: innerHeight };
    const clips = new Map();
    const visibleParts = (parts, element) => {
      const clip = getAnnotationClip(element, clips, viewport);
      return parts.map(part => clipAnnotationRect(part, clip)).filter(Boolean);
    };
    return ids.flatMap(id => {
      const marks = [...document.querySelectorAll(`[${HIGHLIGHT_ATTR}="${CSS.escape(id)}"]`)];
      const anchors = marks.flatMap(mark => {
        const translated = translatedHighlightOverlays.get(id);
        const visual = getHighlightVisualElement(mark);
        let fragments, source = mark;
        if (translated) {
          source = getRangeElement(translated.visualRanges?.[0] || translated.range, mark);
          fragments = getVisibleTranslatedRects(translated, clips, viewport);
        } else {
          const parts = [...(visual?.getClientRects?.() || [])];
          const fallback = parts.length ? null : getHighlightVisualRect(mark);
          fragments = visibleParts(fallback ? [fallback] : parts, mark.parentElement);
        }
        if (!fragments.length) return [];
        const rect = {
          left: Math.min(...fragments.map(part => part.left)), right: Math.max(...fragments.map(part => part.right)),
          top: Math.min(...fragments.map(part => part.top)), bottom: Math.max(...fragments.map(part => part.bottom)),
        };
        const column = getHighlightColumn(source) || rect;
        return [{ id, rect, column: { left: column.left, right: column.right }, fragments }];
      }).sort((a, b) => Math.abs(a.rect.top - innerHeight * .44) - Math.abs(b.rect.top - innerHeight * .44));
      return anchors.length ? [{ ...anchors[0], fragments: anchors.flatMap(anchor => anchor.fragments) }] : [];
    });
  },
  siteObstacles: columns => getSiteObstacles(columns),
  focus: (key, id) => {
    if (key !== pageKey) return false;
    if (!document.querySelector(`[${HIGHLIGHT_ATTR}="${CSS.escape(id)}"]`)) return false;
    focusHighlightElement(id);
    return true;
  },
  copyPrompt: async () => {
    const source=pageKey;
    const pageData=await collectGuidePageData();
    const palette=await refreshPaletteFromStorage();
    const tags=await collectExistingTagsByUsage();
    if(source!==pageKey)throw new Error(t("sidebar.sourceMismatch"));
    const prompt=buildReadingGuidePrompt(pageData,palette,tags);
    let copied=false;
    try {await navigator.clipboard.writeText(prompt);copied=true;} catch(_error) {}
    if(!copied){
      const field=document.createElement("textarea");field.value=prompt;
      field.style.cssText="position:fixed;left:-10000px;top:0;";
      document.documentElement.appendChild(field);
      try{field.select();copied=document.execCommand("copy");}finally{field.remove();}
    }
    if(!copied)throw new Error(t("sidebar.promptCopyError"));
    await chrome.runtime.sendMessage({type:"HK_DESK_PROMPT_SOURCE"}).catch(()=>{});
  },
  openAI: async (provider) => {
    const result=await chrome.runtime.sendMessage({type:"HK_DESK_OPEN_AI",provider});
    if(!result?.success)throw new Error(result?.error || t("sidebar.extractError"));
  },
  applyReply: async (source,text) => {
    if(source!==pageKey)throw new Error(t("sidebar.sourceMismatch"));
    const provider=aiSettings.provider==="gemini-web"?"gemini-web":"chatgpt";
    const result=await applyReadingGuideResponse(text,provider,provider==="gemini-web"?"gemini-web":"chatgpt-web",source);
    if(source!==pageKey)throw new Error(t("sidebar.sourceMismatch"));
    return result;
  },
  hidePreview: () => hideNoteTooltip(),
  siteHighlighting: () => ({domain:HkDomainPolicy.siteDomain(location.hostname),enabled:domainAllowsHighlights()}),
  setSiteHighlighting: enabled => HkDomainPolicy.saveSite(location.hostname,enabled),
  sidebar: (settings=false) => chrome.runtime.sendMessage({type:"OPEN_SIDE_PANEL",settings}),
};
chrome.storage.onChanged.addListener((changes,area)=>{
  if(area!=='local'||!changes.hkDomainPolicy)return;
  const wasAllowed=domainAllowsHighlights();
  domainPolicyChanged=true;domainPolicyReady=true;domainPolicy=changes.hkDomainPolicy.newValue||{};
  if(domainAllowsHighlights()===wasAllowed)return;
  if(wasAllowed){
    window.clearTimeout(restoreTimer);
    window.clearTimeout(selectionDebounceTimer);
    if(previewData.length)cancelPreviewHighlights();
    document.querySelectorAll(`.${HIGHLIGHT_CLASS}`).forEach(unwrapHighlightElement);
    hideFloatingButton();hideNoteTooltip();closeHighlightMenu();
    globalThis.HkPageAnnotations?.refresh();
    notifyPageChanged();
  }else attemptRestoreHighlights().then(notifyPageChanged);
});
