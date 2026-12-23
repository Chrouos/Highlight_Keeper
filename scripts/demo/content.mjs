// Demo article, notes and library in both interface languages. Shared by screenshots.mjs and video.mjs.
export const page = 'http://reading.example/margin-notes';
export const colors = { yellow: '#fff5b8', blue: '#dfeefc', purple: '#ece3fa', green: '#e2f3e4' };
const now = Date.now(), day = 864e5;

const text = {
  zh: {
    locale: 'zh-TW', article: 'article.html', title: '把想法寫在原文旁邊', tags: ['閱讀', '筆記方法'],
    notes: [
      ['context', '筆記離開了上下文', '這就是我的舊筆記看不懂的原因。\n=> 以後直接寫在原文旁邊。', 'yellow'],
      ['reaction', '摘要是作者說了什麼，反應是你怎麼看', 'AI: 區分「作者的話」和「自己的話」。\n例子：摘要寫論點，反應寫你同不同意。', 'blue'],
      ['future', '讓未來的自己知道，當時為什麼停在這一句', '可以加上日期和當時在做的事。', 'purple'],
    ],
    library: [
      ['https://design.example/quiet-tools', '安靜的工具：讓介面退到內容後面', ['設計', '閱讀'], 6],
      ['https://web.example/popover', '用原生 Popover 做選單與提示', ['前端', 'CSS'], 4],
      ['https://ai.example/agent-memory', '代理人的記憶該放在哪裡', ['AI 代理人', '系統設計'], 9],
      ['https://ai.example/eval', '先寫評測，再調整 Prompt', ['模型評測', '提示詞工程'], 7],
      ['https://team.example/reviews', '程式碼審查要看什麼', ['軟體工程', 'Code Review'], 5],
      ['https://ai.example/rag', '檢索結果為什麼不準', ['RAG', '資訊檢索'], 8],
      ['https://ai.example/agents', '多個代理人如何分工', ['AI代理人', 'Benchmark'], 3],
    ],
    point: (title, n) => `${title}（重點 ${n}）`,
    context: '1. 問題\n筆記和原文分開後，只剩結論，想不起當時的理由。\n2. 做法\n把反應寫在句子旁邊，讓原文和想法一起出現。\n3. 取捨\n先寫反應，再寫摘要。反應不必完整，但要說明為什麼停在這裡。',
    term: ['頁邊筆記', '寫在原文旁邊的短註記。'],
    keyPoint: ['先寫反應，也比較不會變成抄書', '全文的主要建議'],
    outline: '# 把想法寫在原文旁邊\n- 筆記為什麼失效\n  - 離開了上下文\n- 先寫反應\n  - 摘要是作者的話\n  - 反應是自己的話\n- 回頭整理\n  - 用標籤找回文章',
    freeNote: '讀書會可以用這篇開場：\n大家的筆記，三個月後還看得懂嗎？',
    merges: [['Benchmark', '模型評測', 'same'], ['CSS', '前端', 'broader'], ['Code Review', '軟體工程', 'broader'], ['RAG', '資訊檢索', 'broader']],
  },
  en: {
    locale: 'en-US', article: 'article-en.html', title: 'Write your thoughts beside the text', tags: ['reading', 'note-taking'],
    notes: [
      ['context', 'the note has left its context', 'This is why my old notes make no sense.\n=> Write next to the text from now on.', 'yellow'],
      ['reaction', 'A summary is what the author said. A reaction is what you think.', 'AI: Separates the author\'s words from yours.\nExample: a summary states the claim, a reaction says if you agree.', 'blue'],
      ['future', 'tell your future self why you stopped at this line', 'Add the date and what I was working on.', 'purple'],
    ],
    library: [
      ['https://design.example/quiet-tools', 'Quiet tools: let the interface step back', ['design', 'reading'], 6],
      ['https://web.example/popover', 'Menus and hints with the native Popover', ['frontend', 'CSS'], 4],
      ['https://ai.example/agent-memory', 'Where should an agent keep its memory?', ['AI agents', 'system design'], 9],
      ['https://ai.example/eval', 'Write the evals first, then tune the prompt', ['model evals', 'prompting'], 7],
      ['https://team.example/reviews', 'What to look for in a code review', ['engineering', 'code review'], 5],
      ['https://ai.example/rag', 'Why retrieval results miss the point', ['RAG', 'retrieval'], 8],
      ['https://ai.example/agents', 'How multiple agents split the work', ['ai-agents', 'benchmark'], 3],
    ],
    point: (title, n) => `${title} (highlight ${n})`,
    context: '1. Problem\nOnce notes leave the text, only conclusions remain. The reasons are gone.\n2. Method\nWrite the reaction next to the sentence, so both come back together.\n3. Trade-off\nReact first, summarize later. A reaction can be rough, but it should say why you stopped.',
    term: ['Margin notes', 'Short notes written next to the original text.'],
    keyPoint: ['Reacting first also keeps you from copying the book', 'The main advice of the article'],
    outline: '# Write your thoughts beside the text\n- Why notes stop working\n  - They leave their context\n- React first\n  - Summaries are the author\'s words\n  - Reactions are yours\n- Looking back\n  - Find articles by tag',
    freeNote: 'Opening question for the book club:\nWill your notes still make sense in three months?',
    merges: [['benchmark', 'model evals', 'same'], ['CSS', 'frontend', 'broader'], ['code review', 'engineering', 'broader'], ['RAG', 'retrieval', 'broader']],
  },
};

export function demo(lang) {
  const copy = text[lang];
  const highlights = copy.notes.map(([id, passage, note, color]) => ({ id, text: passage, note, color: colors[color], range: { text: passage }, url: page, title: copy.title, createdAt: now }));
  const seed = {
    hkLang: lang,
    hkReadingPreferences: { mode: 'auto', fontSize: 14, width: 320 },
    [page]: highlights,
    __hk_page_meta__: { [page]: { title: copy.title, tags: copy.tags, updatedAt: now } },
  };
  copy.library.forEach(([url, title, tags, count], index) => {
    seed.__hk_page_meta__[url] = { title, tags, updatedAt: now - (index + 1) * day };
    seed[url] = Array.from({ length: count }, (_, item) => ({ id: `${index}-${item}`, text: copy.point(title, item + 1), note: '', color: Object.values(colors)[item % 4], url, title, createdAt: now - index * day }));
  });
  const guide = {
    hkGeneratedNotes: { [page]: {
      generatedAt: now, context: copy.context,
      guideTerms: [{ id: 'term', text: copy.term[0], explanation: copy.term[1] }],
      guideHighlights: [{ id: 'point', text: copy.keyPoint[0], reason: copy.keyPoint[1], color: colors.yellow }],
    } },
    hkMindmaps: { [page]: { outline: copy.outline, updatedAt: now } },
  };
  const desk = { hkReadingDesks: { [page]: { version: 1, updatedAt: now, cards: [{ id: 'note:1', type: 'note', text: copy.freeNote, x: 24, y: 120 }] } } };
  const tagReply = JSON.stringify({ merges: copy.merges.map(([from, to, type]) => ({ from, to, type })) });
  return { ...copy, highlights, seed, guide, desk, tagReply };
}
