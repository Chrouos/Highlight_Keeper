const assert=require('node:assert/strict');const fs=require('node:fs');const vm=require('node:vm');
const source=fs.readFileSync(require.resolve('../contentScript.js'),'utf8');const start=source.indexOf('const handleHighlightClick =');const end=source.indexOf('chrome.runtime.onMessage.addListener',start);
class Element{};const mark={isConnected:true,getBoundingClientRect:()=>({left:0,top:0}),dataset:{hkNote:'Saved thought'},getAttribute:()=> 'one'};const target=new Element();target.closest=()=>mark;let editors=0,previews=0,located=0;
const context={Element,HIGHLIGHT_CLASS:'hk-highlight',HIGHLIGHT_ATTR:'data-highlight-id',findTranslatedHighlightAtPoint:()=>null,hideFloatingButton(){},hideNoteTooltip(){},openHighlightMenu:async()=>{editors++},showNoteTooltip:()=>{previews++},HkReadingDeskUI:{locateExisting:()=>{located++;return true}},t:k=>k,console};
vm.createContext(context);const click=vm.runInContext(source.slice(start,end)+';handleHighlightClick',context);const event={target,preventDefault(){},stopPropagation(){}};
const revealed=[];
context.HkPageAnnotations={reveal:id=>revealed.push(id)};
click(event);assert.equal(editors,1,'click opens the editor even when a card exists');assert.equal(located,0);assert.equal(previews,0);
assert.deepEqual(revealed,['one'],'click restores the floating annotation for the selected highlight');
context.HkReadingDeskUI.locateExisting=()=>false;click(event);assert.equal(previews,0);assert.equal(editors,2,'click without a card also opens editor');
console.log('Highlight clicks locate existing thoughts or show a read-only preview');

const hoverStart=source.indexOf('document.addEventListener("mouseover"');
const hoverEnd=source.indexOf('document.addEventListener("mouseup",',hoverStart);
const handlers={};let pending=null;const emphasized=[];let shown=true;
const hoverContext={document:{addEventListener:(type,fn)=>{handlers[type]=fn}},HIGHLIGHT_CLASS:'hk-highlight',HIGHLIGHT_ATTR:'data-highlight-id',HkPageAnnotations:{emphasize:id=>{emphasized.push(id);return shown}},clearTimeout:id=>{if(id===7)pending=null},setTimeout:fn=>{pending=fn;return 7},tooltipHideTimer:0,tooltipShowTimer:0,tooltipHighlight:null,highlightNoteTooltip:null,scheduleNoteTooltipHide(){},hideNoteTooltip(){},showNoteTooltip:()=>{previews++}};
vm.runInNewContext(source.slice(hoverStart,hoverEnd),hoverContext);
const hoverEvent={target:{closest:()=>mark}};
handlers.mouseover(hoverEvent);
assert.deepEqual(emphasized,['one']);
assert.equal(previews,0,'hover emphasizes the visible margin card without a duplicate tooltip');
handlers.mouseout({...hoverEvent,relatedTarget:{closest:()=>({...mark})}});
assert.deepEqual(emphasized,['one'],'moving between fragments of one highlight keeps emphasis');
handlers.mouseout(hoverEvent);
assert.deepEqual(emphasized,['one',null]);
handlers.mouseover(hoverEvent);assert.equal(pending,null,'a visible card never gets a second preview by the text');
previews=0;pending=null;emphasized.length=0;shown=false;
const pinnedHovers=[];hoverContext.HkReadingDeskUI={emphasize:id=>{pinnedHovers.push(id);return true}};
handlers.mouseover(hoverEvent);assert.equal(pending,null,'an open pinned card never gets a second preview by the text');
handlers.mouseout(hoverEvent);assert.deepEqual(pinnedHovers,['one',null],'leaving the passage clears the pinned card emphasis');
hoverContext.HkReadingDeskUI.emphasize=()=>false;emphasized.length=0;
handlers.mouseover(hoverEvent);
assert.equal(previews,0,'the preview waits for the pointer to rest');
handlers.mouseout(hoverEvent);assert.equal(pending,null,'passing over a highlight shows nothing');
handlers.mouseover(hoverEvent);pending();
assert.equal(previews,1,'hover still offers the tooltip when the margin card is unavailable');

require('../reading-margin-layout.js');
const tooltip={style:{setProperty(){}},offsetHeight:80,replaceChildren(){},classList:{toggle(){}},setAttribute(){},appendChild(){}};
const narrowRect={left:40,right:310,top:145,bottom:175,width:270};
const tooltipContext={
  HkReadingDeskUI:{preferences:()=>undefined}, // settings are still loading
  HkReadingMargin, HkParsers:{breakNoteLines:text=>text,renderNote(){}}, t:key=>key,
  DEFAULT_COLOR:'#fff5b8',pageKey:'fixture',HIGHLIGHT_ATTR:'data-highlight-id',getHighlightText:()=> 'Quote',
  window:{innerWidth:869,innerHeight:700,scrollX:0,scrollY:0},
  document:{createElement:()=>({})}, ensureNoteTooltip:()=>tooltip,highlightNoteTooltip:tooltip,
};
const tooltipCode=source.slice(source.indexOf('const TEXT_BLOCKS ='),source.indexOf('// ── Guided Reading'));
const showTooltip=vm.runInNewContext(tooltipCode+';showNoteTooltip',tooltipContext);
showTooltip('Saved thought',{
  dataset:{hkColor:'#fff5b8'},
  getAttribute:()=> 'one',
  closest:()=>({getBoundingClientRect:()=>({left:40,right:760})}),
  getBoundingClientRect:()=>narrowRect,
});
assert.equal(tooltip.style.visibility,'visible','tooltip remains usable without room at either side');
assert.ok(parseFloat(tooltip.style.top)+tooltip.offsetHeight<narrowRect.top,'without side room the preview covers earlier text, not the next lines');
narrowRect.top=40;narrowRect.bottom=70;
showTooltip('Saved thought',{dataset:{},style:{},getAttribute:()=> 'one',closest:()=>({getBoundingClientRect:()=>({left:40,right:760})}),getBoundingClientRect:()=>narrowRect});
assert.ok(parseFloat(tooltip.style.top)>narrowRect.bottom,'near the top the preview moves below the passage');
