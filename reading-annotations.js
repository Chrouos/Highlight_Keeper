/* Read-only floating thoughts follow visible highlights. Only Pin writes a desk card. */
(function(){
  if(globalThis.HkPageAnnotations || !globalThis.HkDeskBridge || !globalThis.HkReadingMargin)return;
  const bridge=globalThis.HkDeskBridge;
  const tr=key=>globalThis.HkI18n?.t('desk.'+key)||key;
  let key='',emphasizedId=null,items=[],version=0,frame=0,frameFallback=0,reloadTimer,layoutWidth;
  let savedPreferences={},preferencesReady=!chrome.storage.local?.get,preferenceChanged=false;
  chrome.storage.local?.get('hkReadingPreferences').then(stored=>{if(!preferenceChanged)savedPreferences=stored.hkReadingPreferences||{};preferencesReady=true;queue();}).catch(()=>{preferencesReady=true;queue();});
  const notes=new Map(),manualPositions=new Map(),collapsedIds=new Set();
  const dragPositions=new Map();
  const host=document.createElement('div');host.id='hk-reading-margin';
  const shadow=host.attachShadow({mode:'closed'});
  const style=document.createElement('style');style.textContent=`
    :host{all:initial;position:fixed!important;inset:0!important;pointer-events:none!important;z-index:2147483644!important;color-scheme:light dark}
    *{box-sizing:border-box}
    .margin{--paper:light-dark(#fafbfe,#252932);--ink:light-dark(#495267,#dce3f1);--sub:light-dark(#7b8495,#a1acc2);--line:light-dark(#b5bfd4,#65728d);--blue:light-dark(#425fba,#acbfff);font:13px/1.8 -apple-system,BlinkMacSystemFont,'Segoe UI','PingFang TC',sans-serif;color:var(--ink)}
    .thought{--annotation-ink:light-dark(var(--annotation-ink-light,var(--ink)),var(--annotation-ink-dark,var(--ink)));position:fixed;pointer-events:auto;opacity:var(--note-opacity,1);transition:opacity 160ms ease,transform 160ms ease,background-color 160ms ease;overflow:auto;overscroll-behavior:contain;background-color:light-dark(color-mix(in srgb,var(--annotation-color,#e8edf8) 24%,transparent),color-mix(in srgb,color-mix(in srgb,var(--annotation-color,#e8edf8) 20%,#252932) 42%,transparent));background-image:radial-gradient(ellipse at 18% 0%,light-dark(#ffffff35,#ffffff18),transparent 58%);backdrop-filter:blur(4px) saturate(1.15);-webkit-backdrop-filter:blur(4px) saturate(1.15);box-shadow:inset 0 1px 1px #ffffff90,inset 0 -1px 2px #ffffff30,0 5px 18px #28374d1a,0 1px 4px #28374d12;border:1px solid light-dark(#ffffffc7,#ffffff40);border-radius:16px;padding:9px 11px 10px;cursor:grab;touch-action:pan-y}
    .thought.dragging{cursor:grabbing;user-select:none}
    .thought:hover,.thought:focus-within,.thought.emphasized{opacity:1;background-color:light-dark(color-mix(in srgb,var(--annotation-color,#e8edf8) 88%,transparent),color-mix(in srgb,color-mix(in srgb,var(--annotation-color,#e8edf8) 20%,#252932) 94%,transparent));backdrop-filter:blur(14px) saturate(1.15);-webkit-backdrop-filter:blur(14px) saturate(1.15)}
    .thought.emphasized{transform:scale(1.025);transform-origin:var(--note-origin,right top);z-index:1}
    .thought.entering,.thought.leaving{opacity:0}
    .label{position:absolute;right:2px;top:1px;display:flex}.label>span{display:none}
    .pin,.collapse{display:inline-flex;align-items:center;justify-content:center;width:24px;height:24px;border:0;border-radius:4px;background:transparent;color:var(--annotation-ink);cursor:pointer;padding:4px}
    .collapse{font:18px/1 -apple-system,BlinkMacSystemFont,sans-serif}
    .pin:hover,.collapse:hover{background:light-dark(#edf1fb,#303b50)}.pin:focus-visible,.collapse:focus-visible{outline:2px solid var(--blue);outline-offset:2px}.pin:disabled{opacity:.5;cursor:default}.pin svg{width:16px;height:16px;pointer-events:none}
    .quote{display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin:0 44px 5px 0;padding:0;max-height:18px;font:10px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang TC",sans-serif;color:var(--sub)}
    .text{margin:0;padding:0;white-space:pre-wrap;overflow-wrap:anywhere;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang TC",sans-serif;font-size:var(--reader-font,14px);line-height:1.6;letter-spacing:normal;color:var(--annotation-ink)}
    .thought.long{padding:10px 12px}
    .thought.long .label{top:3px;right:3px}
    .connectors{position:fixed;inset:0;pointer-events:none;overflow:visible;color:var(--line)}
    .connector{fill:none;stroke:currentColor;stroke-width:1.3;stroke-linecap:round;stroke-dasharray:4 5;opacity:.8}
    .connector-backdrop{fill:none;stroke:light-dark(#fafbfe,#252932);stroke-width:7;opacity:.75;filter:blur(2px)}
    .arrow-tip{fill:none;stroke:currentColor;stroke-width:1.2;stroke-linecap:round;stroke-linejoin:round;stroke-dasharray:none}
    @media(prefers-reduced-motion:reduce){.thought{transition:none}.thought.emphasized{transform:none}}
  `;
  const root=document.createElement('div');root.className='margin';root.style.colorScheme=bridge.pageTheme?.()||'light dark';
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');svg.classList.add('connectors');svg.setAttribute('aria-hidden','true');root.append(svg);shadow.append(style,root);document.documentElement.append(host);
  const snapshot=()=>globalThis.HkReadingDeskUI?.annotationState?.()||{pinnedIds:[],obstacles:[]};
  const preferences=()=>({...savedPreferences,...(globalThis.HkReadingDeskUI?.preferences?.()||{})});
  const reservedSpace=state=>Math.max(100,(state.dockHeight||0)+28);
  const queue=()=>{
    if(frame||frameFallback)return;
    const paint=()=>{if(frame)cancelAnimationFrame(frame);clearTimeout(frameFallback);frame=0;frameFallback=0;render();};
    frame=requestAnimationFrame(paint);frameFallback=setTimeout(paint,60);
  };
  const leave=(id,record)=>{
    if(record.leaving)return;record.leaving=true;record.node.classList.add('leaving');
    record.timer=setTimeout(()=>{if(notes.get(id)===record&&record.leaving){record.node.remove();notes.delete(id);}},170);
  };
  const bindDrag=(node,{move,drop,cancel,preview,origin=()=>node.getBoundingClientRect()})=>{
    let drag=null;
    node.addEventListener('pointerdown',event=>{
      if(drag||event.button!==0||event.target.closest('button'))return;
      const {left,top}=origin();
      const thought=preview?.(),state=snapshot();
      const width=node.offsetWidth;
      let height=node.offsetHeight;
      if(thought&&!state.pinnedIds.includes(thought.id)){
        const note=HkReadingMargin.formatNote(thought.note);
        const box={width:Math.min(width,Math.max(1,innerWidth-32)),long:HkReadingMargin.isLongNote(note)};
        const rendered=measure({...thought,note},box,preferences().fontSize||14);
        height=Math.max(height,Math.min(rendered,Math.max(1,innerHeight-reservedSpace(state)-16)));
      }
      drag={pointerId:event.pointerId,startX:event.clientX,startY:event.clientY,left,top,width,height};
      node.setPointerCapture(event.pointerId);
      event.preventDefault();
    });
    node.addEventListener('pointermove',event=>{
      if(drag?.pointerId!==event.pointerId)return;
      const dx=event.clientX-drag.startX,dy=event.clientY-drag.startY;
      if(!drag.placement&&Math.hypot(dx,dy)<4)return;
      node.classList.add('dragging');
      const state=snapshot();
      const pinned=state.pinnedIds.includes(preview?.()?.id);
      const obstacles=pinned?[]:[...state.obstacles,state.contextRect,state.dockRect].filter(Boolean);
      const position=HkReadingMargin.openPosition({x:drag.left+dx,y:drag.top+dy,width:drag.width,height:drag.height},
        {width:innerWidth,height:innerHeight,obstacles});
      if(!position)return;
      drag.placement={
        x:window.scrollX+position.x,
        y:window.scrollY+position.y,
        width:drag.width,
        height:drag.height,
        viewportWidth:innerWidth,
        viewportHeight:innerHeight,
        scrollX:window.scrollX,
      };
      move(drag.placement);
    });
    const finish=event=>{
      if(drag?.pointerId!==event.pointerId)return;
      const {placement}=drag;
      drag=null;
      node.classList.remove('dragging');
      if(!placement)return;
      if(event.type==='pointerup')drop?.(placement);
      else cancel?.();
    };
    for(const type of ['pointerup','pointercancel','lostpointercapture'])node.addEventListener(type,finish);
  };
  const make=entry=>{
    const node=document.createElement('article');node.className='thought entering';node.setAttribute('aria-label',tr('marginThought'));
    const heading=document.createElement('div');heading.className='label';
    const label=document.createElement('span');label.textContent=tr('marginThought');
    const pin=document.createElement('button');pin.type='button';pin.className='pin';pin.title=tr('pinThought');pin.setAttribute('aria-label',tr('pinThought'));
    const collapse=document.createElement('button');collapse.type='button';collapse.className='collapse';
    collapse.textContent='−';collapse.title=tr('collapseThought');collapse.setAttribute('aria-label',collapse.title);
    const icon=document.createElementNS('http://www.w3.org/2000/svg','svg');for(const [name,value]of Object.entries({viewBox:'0 0 24 24',fill:'none',stroke:'currentColor','stroke-width':'1.7','stroke-linecap':'round','stroke-linejoin':'round','aria-hidden':'true'}))icon.setAttribute(name,value);
    const path=document.createElementNS('http://www.w3.org/2000/svg','path');path.setAttribute('d','m16 3 5 5-4 1-4 5v4l-3-3-6 6 6-6-3-3h4l5-4 1-4Z');icon.append(path);pin.append(icon);
    const quote=document.createElement('p');quote.className='quote';quote.textContent=entry.text||'';
    const text=document.createElement('p');text.className='text';text.textContent=entry.note;
    heading.append(label,collapse,pin);node.append(heading,quote,text);root.append(node);
    const record={node,text,quote,entry,leaving:false};
    collapse.addEventListener('click',event=>{event.stopPropagation();collapsedIds.add(record.entry.id);queue();});
    const pinNow=async()=>{
      if(pin.disabled)return;
      pin.disabled=true;
      try{
        if(record.entry.source!==bridge.key())return;
        const rect=node.getBoundingClientRect();
        await globalThis.HkReadingDeskUI.pin(record.entry.id,{x:rect.left,y:rect.top});
        queue();
      }catch(error){pin.title=error.message||tr('saveFailed');}
      finally{pin.disabled=false;}
    };
    pin.addEventListener('click',event=>{event.stopPropagation();pinNow();});
    bindDrag(node,{
      origin:()=>({left:record.entry.x,top:record.entry.y}),
      move:placement=>{dragPositions.set(record.entry.id,placement);queue();},
      drop:placement=>{dragPositions.delete(record.entry.id);manualPositions.set(record.entry.id,placement);queue();},
      cancel:()=>{dragPositions.delete(record.entry.id);queue();},
    });
    for(const type of ['pointerdown','mousedown','mouseup','keydown','keyup'])node.addEventListener(type,event=>event.stopPropagation());
    setTimeout(()=>node.classList.remove('entering'),20);
    return record;
  };
  const measure=(item,{long,width},fontSize)=>{
    const node=document.createElement('article');node.className='thought'+(long?' long':'');
    node.style.cssText=`left:-10000px;top:0;width:${width}px;visibility:hidden;--reader-font:${fontSize}px`;
    const quote=document.createElement('p');quote.className='quote';quote.textContent=item.text||'';
    const text=document.createElement('p');text.className='text';text.textContent=item.note;
    node.append(quote,text);root.append(node);
    const height=Math.ceil(node.getBoundingClientRect().height);node.remove();return height;
  };
  const render=()=>{
    if(document.hidden||!preferencesReady)return;
    root.style.colorScheme=bridge.pageTheme?.()||'light dark';
    const source=bridge.key();if(source!==key){reload();return;}
    const state=snapshot();
    const settings=preferences();
    const entries=new Map(items.map(item=>[item.id,item]));
    const placedPreviews=manualPositions.size?bridge.placedPreviews?.(manualPositions)||[]:[];
    for(const item of placedPreviews){
      if(!entries.has(item.id))entries.set(item.id,item);
    }
    const visibleItems=[...entries.values()].filter(item=>!collapsedIds.has(item.id));
    const anchors=bridge.anchors?.(visibleItems.map(item=>item.id))||[];
    const byId=new Map(anchors.map(item=>[item.id,item]));
    const reservedBottom=reservedSpace(state);
    let maxScrollX,maxScrollY;
    const candidates=visibleItems.flatMap(item=>{
      const anchor=byId.get(item.id),placed=dragPositions.get(item.id)||manualPositions.get(item.id);
      if(!placed&&!anchor)return [];
      if(innerWidth<placed?.viewportWidth)maxScrollX??=Math.max(0,(document.scrollingElement?.scrollWidth||innerWidth)-innerWidth);
      if(innerHeight<placed?.viewportHeight)maxScrollY??=Math.max(0,(document.scrollingElement?.scrollHeight||innerHeight)-innerHeight);
      const placement=placed&&HkReadingMargin.viewportPlacement(placed,{width:innerWidth,height:innerHeight,scrollX:window.scrollX,scrollY:window.scrollY,maxScrollX,maxScrollY,reservedBottom});
      return [{...item,...anchor,source,placement,note:HkReadingMargin.formatNote(item.note)}];
    });
    const previousLanes=layoutWidth===innerWidth?new Map([...notes].filter(([,record])=>!record.leaving).map(([id,record])=>[id,record.entry.lane])):undefined;
    layoutWidth=innerWidth;
    const layout=HkReadingMargin.overlayLayout(candidates,{width:innerWidth,height:innerHeight,pinnedIds:state.pinnedIds,obstacles:state.obstacles,contextRect:state.contextRect,previousLanes,reservedBottom,automatic:settings.mode!=='hover',measure:(item,box)=>measure(item,box,settings.fontSize||14)});
    const active=new Set(layout.map(item=>item.id));
    for(const [id,record]of notes)if(!active.has(id)){
      dragPositions.delete(id);
      if(layout.length||collapsedIds.has(id)||manualPositions.has(id)){clearTimeout(record.timer);record.node.remove();notes.delete(id);}else leave(id,record);
    }
    svg.replaceChildren();
    const defs=document.createElementNS('http://www.w3.org/2000/svg','defs');
    const marker=document.createElementNS('http://www.w3.org/2000/svg','marker');
    for(const [name,value]of Object.entries({id:'hk-margin-arrow',markerWidth:'8',markerHeight:'8',refX:'6',refY:'4',orient:'auto',markerUnits:'strokeWidth'}))marker.setAttribute(name,value);
    const tip=document.createElementNS('http://www.w3.org/2000/svg','path');tip.classList.add('arrow-tip');tip.setAttribute('d','M1 1 L6 4 L1 7');marker.append(tip);defs.append(marker);svg.append(defs);
    svg.setAttribute('width',String(innerWidth));svg.setAttribute('height',String(innerHeight));svg.setAttribute('viewBox',`0 0 ${innerWidth} ${innerHeight}`);
    for(const item of layout){
      let record=notes.get(item.id);if(!record){record=make(item);notes.set(item.id,record);}
      clearTimeout(record.timer);record.leaving=false;record.node.classList.remove('leaving');record.entry=item;
      if(record.text.textContent!==item.note)record.text.textContent=item.note;
      record.node.style.setProperty('--note-opacity',item.opacity);
      record.node.style.setProperty('--annotation-ink-light',HkReadingMargin.ink(item.color)||'var(--ink)');record.node.style.setProperty('--annotation-ink-dark',HkReadingMargin.ink(item.color,true)||'var(--ink)');record.node.style.setProperty('--annotation-color',/^#[0-9a-f]{3,8}$/i.test(item.color||'')?item.color:'#e8edf8');record.quote.title=item.text||'';record.node.style.setProperty('--reader-font',(settings.fontSize||14)+'px');record.node.classList.toggle('long',item.long);record.quote.textContent=item.text||'';record.node.dataset.side=item.side;record.node.style.left=item.x+'px';record.node.style.top=item.y+'px';record.node.style.width=item.width+'px';record.node.style.maxHeight=item.height+'px';
      record.node.style.setProperty('--note-origin',item.rect&&item.x<item.rect.left?'right center':'left center');
      const geometry=HkReadingMargin.connector(item);
      if(geometry){
        const background=document.createElementNS('http://www.w3.org/2000/svg','path');background.classList.add('connector-backdrop');background.setAttribute('d',geometry.path);svg.append(background);
        const line=document.createElementNS('http://www.w3.org/2000/svg','path');line.classList.add('connector');
        if(/^#[0-9a-f]{3,8}$/i.test(item.color||''))line.style.color=`light-dark(${HkReadingMargin.ink(item.color)||'var(--line)'},${HkReadingMargin.ink(item.color,true)||'var(--line)'})`;
        line.style.opacity=item.opacity*.8;background.style.opacity=item.opacity*.5;line.setAttribute('d',geometry.path);line.setAttribute('marker-end','url(#hk-margin-arrow)');svg.append(line);
      }
    }
  };
  const reload=async()=>{
    const seq=++version,source=bridge.key();
    if(source!==key){emphasizedId=null;manualPositions.clear();dragPositions.clear();collapsedIds.clear();for(const record of notes.values()){clearTimeout(record.timer);record.node.remove();}notes.clear();svg.replaceChildren();items=[];key=source;}
    try{const entries=await bridge.highlights(source);if(seq!==version||source!==bridge.key())return;items=(Array.isArray(entries)?entries:[]).filter(item=>typeof item.note==='string'&&item.note.trim());queue();}catch(_error){}
  };
  globalThis.HkPageAnnotations={
    refresh:()=>{queue();},reload,
    bindDrag,
    place:(source,id,placement)=>{
      if(!id||source!==bridge.key()||source!==key)return false;
      const viewport={x:placement.x-window.scrollX,y:placement.y-window.scrollY};
      if(globalThis.HkReadingDeskUI?.locateExisting?.(id,viewport))return true;
      collapsedIds.delete(id);manualPositions.set(id,placement);queue();
      return true;
    },
    emphasize:id=>{
      notes.get(emphasizedId)?.node.classList.remove('emphasized');
      emphasizedId=null;
      const record=notes.get(id);
      if(!record||record.leaving||collapsedIds.has(id)||key!==bridge.key())return false;
      emphasizedId=id;
      record.node.classList.add('emphasized');
      return true;
    },
    reveal:id=>{if(key===bridge.key()&&collapsedIds.delete(id))queue();},
  };
  document.addEventListener('visibilitychange',queue);
  window.addEventListener('scroll',event=>{if(!event.target?.closest?.('#hk-note-tooltip'))queue();},{passive:true,capture:true});
  window.addEventListener('resize',queue,{passive:true});window.addEventListener('hk-reading-desk-change',()=>{queue();});
  chrome.storage.onChanged.addListener((changes,area)=>{if(area==='local'&&changes.hkReadingPreferences){preferenceChanged=true;savedPreferences=changes.hkReadingPreferences.newValue||{};preferencesReady=true;queue();}if(area==='local'&&(changes[key]||changes.hkReadingDesks)){clearTimeout(reloadTimer);reloadTimer=setTimeout(reload,80);}});
  const observer=new MutationObserver(queue);observer.observe(document.documentElement,{childList:true,subtree:true});
  reload();
})();
