const assert = require("node:assert/strict");
require("../tag-organizer.js");
const tags = [{ name: "AI", count: 3 }, { name: "人工智慧", count: 4 }, { name: "機器學習", count: 2 }];
const api = globalThis.HkTagOrganizer;
assert.match(api.prompt(tags), /人工智慧/);
const ai = [{ from: "AI", to: "人工智慧", broader: false }];
assert.deepEqual(api.parse('```json\n{"merges":[{"from":"AI","to":"人工智慧"}]}\n```', tags), { merges: ai, skipped: 0 });
assert.deepEqual(api.parse('好的：{"merges":[{"from":"未知","to":"AI"},{"from":"AI","to":"人工智慧"},{"from":"AI","to":"機器學習"},null]}', tags), { merges: ai, skipped: 3 }, "bad entries do not discard good ones");
assert.throws(() => api.parse("not json", tags));

const spelled = [{ name: "AI代理人", count: 1 }, { name: "AI 代理人", count: 4 }, { name: "C", count: 1 }, { name: "C++", count: 1 }, { name: "ＲＡＧ", count: 1 }, { name: "rag", count: 2 }];
assert.deepEqual(api.suggestGroups(spelled).map((group) => group.keep), ["AI 代理人", "rag"], "spelling variants are found without AI, different tags are not");
assert.equal(api.suggestGroups([{ name: "rag", count: 1 }, { name: "RAG", count: 1 }])[0].keep, "RAG");
assert.equal(api.suggestGroups(tags, ai)[0].keep, "人工智慧");
assert.equal(api.suggestGroups(tags, ai)[0].broader, false);
const folded = api.parse('{"merges":[{"from":"機器學習","to":"人工智慧","type":"broader"}]}', tags).merges;
assert.equal(api.suggestGroups(tags, folded)[0].broader, true, "folding a detail into a broader topic is labelled");
assert.equal(api.suggestGroups([...tags, { name: "智慧", count: 9 }], [...ai, { from: "人工智慧", to: "智慧" }])[0].tags.length, 3, "linked suggestions form one group");

const meta = { a: { tags: ["AI", "人工智慧"], title: "A" }, b: { tags: ["AI"] }, c: { tags: ["其他"] } };
const merged = api.remapTags(meta, new Map([["AI", "人工智慧"]]));
assert.deepEqual([merged.meta.a.tags, merged.meta.b.tags, merged.changes.length], [["人工智慧"], ["人工智慧"], 2]);
merged.meta.b = { tags: ["人工智慧", "新加的"] };
const undone = api.restoreTags(merged.meta, merged.changes);
assert.deepEqual([undone.meta.a.tags, undone.meta.b.tags, undone.restored], [["AI", "人工智慧"], ["人工智慧", "新加的"], 1], "undo leaves later edits alone");
console.log("Tag organizer tests passed");
