// Package-level checks: missing resources and translations fail before extension loading.
const assert=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const root=path.resolve(__dirname,'..'),read=file=>fs.readFileSync(path.join(root,file),'utf8');
const manifest=JSON.parse(read('manifest.json'));
const assets=[manifest.background.service_worker,manifest.side_panel.default_path,...Object.values(manifest.icons),...manifest.content_scripts.flatMap(c=>[...(c.js||[]),...(c.css||[])])];
for(const file of assets)assert(fs.existsSync(path.join(root,file)),'missing manifest asset '+file);
for(const file of ['manager.html','sidepanel.html']){
 const html=read(file),ids=[...html.matchAll(/\bid="([^"]+)"/g)].map(m=>m[1]);
 assert.equal(new Set(ids).size,ids.length,'duplicate IDs in '+file);
 for(const m of html.matchAll(/(?:src|href)="([^"]+\.(?:js|css))"/g))assert(fs.existsSync(path.join(root,m[1])),'missing asset '+m[1]);
}
const locales=Object.fromEntries(fs.readdirSync(path.join(root,'_locales')).map(name=>[name,JSON.parse(read('_locales/'+name+'/messages.json'))]));
assert(locales[manifest.default_locale],'missing default locale');
const used=[...read('manifest.json').matchAll(/__MSG_(\w+)__/g)].map(m=>m[1]).sort();
for(const [name,messages] of Object.entries(locales)){
 assert.deepEqual(Object.keys(messages).sort(),used,'manifest messages in '+name);
 assert(messages.description.message.length<=132,'store summary is too long in '+name);
}
const context={};vm.runInNewContext(read('i18n.js').replace('  root.HkI18n = {','  root.messagesForAudit=MESSAGES;root.HkI18n = {'),context);
const tables=context.messagesForAudit,keys=new Set([...Object.keys(tables.zh),...Object.keys(tables.en)]);
for(const lang of ['zh','en'])for(const key of keys)assert.equal(typeof tables[lang][key],'string','missing '+lang+' '+key);
for(const file of fs.readdirSync(root).filter(name=>/\.(js|html)$/.test(name))){
 const text=read(file);assert(!text.includes('\0'),'NUL byte in '+file);
 for(const m of text.matchAll(/data-i18n(?:-placeholder|-title|-aria-label)?="([^"]+)"/g))assert(keys.has(m[1]),'unknown translation '+m[1]);
 for(const m of text.matchAll(/\bt\(["']([a-z][\w-]*\.[\w.-]+)["']/g))assert(keys.has(m[1]),'unknown translation '+m[1]);
}
for(const file of manifest.content_scripts.flatMap(c=>c.js))assert(!/crypto\.randomUUID\s*\(/.test(read(file)),'crypto.randomUUID is missing on http pages: '+file);
const senders=['background.js','sidepanel.js','manager.js','reading-desk.js','reading-annotations.js','sidebar-settings.js'].map(read).join('\n');
for(const m of read('contentScript.js').matchAll(/message\?\.type === "([A-Z_]+)"/g))assert(senders.includes('"'+m[1]+'"')||senders.includes("'"+m[1]+"'"),'contentScript handles a message nobody sends: '+m[1]);
const styles=read('contentStyles.css'),definedVariables=new Set([...styles.matchAll(/(--[\w-]+)\s*:/g)].map(m=>m[1]));
for(const m of styles.matchAll(/var\((--[\w-]+)\)/g))assert(definedVariables.has(m[1]),'undefined CSS variable '+m[1]);
for(const permission of manifest.permissions)assert(read('PRIVACY.md').includes(permission),'undocumented permission '+permission);
assert(Number(manifest.minimum_chrome_version)>=123,'light-dark() requires Chrome 123+');
console.log('Project integrity: manifest assets, HTML IDs, translations, store locales, privacy permissions and browser requirements passed');
