const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
const source=fs.readFileSync(require.resolve('../contentScript.js'),'utf8');
const start=source.indexOf('const showPreviewConfirmBar ='),end=source.indexOf('\n};\n',start)+4;
const elements=[],toasts=[];
const element=()=>{const node={listeners:{},style:{},classList:{add(){},remove(){}},setAttribute(){},appendChild(){},querySelector:()=>null,querySelectorAll:()=>[],addEventListener(type,fn){node.listeners[type]=fn;}};elements.push(node);return node;};
const context={pageKey:'https://a.test/',t:key=>key,document:{getElementById:()=>null,createElement:element,body:{appendChild(){}}},
 confirmPreviewHighlights:async()=>{throw Error('Storage is full');},cancelPreviewHighlights(){},confirmingPreviews:new Set(),applyingGuides:new Set(),showHkToast:(message,options)=>toasts.push([message,options.isError])};
vm.runInNewContext(source.slice(start,end)+';showPreviewConfirmBar(1)',context);
elements.find(node=>node.className==='hk-preview-bar-confirm').listeners.click();
setImmediate(()=>{assert.deepEqual(toasts,[['Storage is full',true]]);console.log('Preview confirm: a failed save is shown to the reader');});
