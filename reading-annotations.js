/* Read-only floating thoughts follow visible highlights. Only Pin writes a desk card. */
(function(){
  if(globalThis.HkPageAnnotations || !globalThis.HkDeskBridge || !globalThis.HkReadingMargin || !globalThis.HkParsers)return;
  const bridge=globalThis.HkDeskBridge;
  const tr=key=>globalThis.HkI18n?.t('desk.'+key)||key;
  let key='',emphasizedId=null,items=[],version=0,frame=0,frameFallback=0,reloadTimer,layoutWidth;
  let savedPreferences={},preferencesReady=!chrome.storage.local?.get,preferenceChanged=false;
  chrome.storage.local?.get('hkReadingPreferences').then(stored=>{if(!preferenceChanged)savedPreferences=stored.hkReadingPreferences||{};preferencesReady=true;queue();}).catch(()=>{preferencesReady=true;queue();});
  const notes=new Map(),manualPositions=new Map(),collapsedIds=new Set();
  const dragPositions=new Map(),markers=new Map();
  // The one note opened from a marker while the page has no room for cards.
  let openId=null,peek=null,peekTimer,hoveredId=null,crowded=false,shownMode;
  const linkedIds=new Set();
  const host=document.createElement('div');host.id='hk-reading-margin';
  const shadow=host.attachShadow({mode:'closed'});
  const style=document.createElement('style');style.textContent=`
    :host{all:initial;position:fixed!important;inset:0!important;pointer-events:none!important;z-index:2147483644!important;color-scheme:light dark}
    *{box-sizing:border-box}
    .margin{--paper:light-dark(#fafbfe,#252932);--ink:light-dark(#2b3242,#e4e9f3);--sub:light-dark(#656e80,#a9b3c7);--line:light-dark(#b5bfd4,#65728d);--blue:light-dark(#425fba,#acbfff);font:13px/1.8 -apple-system,BlinkMacSystemFont,'Segoe UI','PingFang TC',sans-serif;color:var(--ink)}
    .thought{--bar:light-dark(oklch(from var(--annotation-color,#e8edf8) calc(l - .12) calc(c * 1.8) h),var(--annotation-color,#e8edf8));--tint:light-dark(color-mix(in srgb,var(--annotation-color,#e8edf8) 16%,#fff),color-mix(in srgb,var(--annotation-color,#e8edf8) 6%,#24272f));position:fixed;pointer-events:auto;transition:opacity 160ms ease,transform 160ms ease;overflow:auto;overscroll-behavior:contain;background-color:var(--tint);box-shadow:0 4px 14px light-dark(#28374d1f,#0006),0 1px 3px light-dark(#28374d14,#0004);border:1px solid light-dark(#d9deea,#454d5e);border-left:3px solid var(--bar);border-radius:8px;padding:9px 11px 10px;cursor:grab;touch-action:pan-y}
    .thought.dragging{cursor:grabbing;user-select:none}
    .thought.emphasized{transform:scale(1.025);transform-origin:var(--note-origin,right top);z-index:1}
    .thought.entering,.thought.leaving{opacity:0}
    .thought.ghost{pointer-events:none;transition:none;overflow:hidden;z-index:1}
    .label{position:absolute;right:2px;top:1px;display:flex}.label>span{display:none}
    .pin,.collapse{display:inline-flex;align-items:center;justify-content:center;width:24px;height:24px;border:0;border-radius:4px;background:transparent;color:var(--sub);cursor:pointer;padding:4px}
    .collapse{font:18px/1 -apple-system,BlinkMacSystemFont,sans-serif}
    .pin:hover,.collapse:hover{background:light-dark(#edf1fb,#303b50)}.pin:focus-visible,.collapse:focus-visible{outline:2px solid var(--blue);outline-offset:2px}.pin:disabled{opacity:.5;cursor:default}.pin svg{width:16px;height:16px;pointer-events:none}
    .quote{display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;margin:0 44px 5px 0;padding:0;max-height:18px;font:11px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI","PingFang TC",sans-serif;color:var(--sub)}
    .text{margin:0;padding:0;white-space:pre-wrap;overflow-wrap:anywhere;font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang TC",sans-serif;font-size:var(--reader-font,14px);line-height:1.6;letter-spacing:normal;color:var(--ink)}
    .thought.long{padding:10px 12px}
    .thought.open{z-index:2}
    .summary{display:none;margin:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-size:var(--reader-font,14px);line-height:1.5;color:var(--ink)}
    .thought.compact{padding:5px 11px;box-shadow:0 1px 3px light-dark(#28374d1f,#0006);overflow:hidden;cursor:pointer}
    .thought.compact .text,.thought.compact .quote{display:none}.thought.compact .summary{display:block}
    .thought.compact .label{top:3px;right:2px}
    .thought.compact:not(:hover):not(:focus-within) .label{opacity:0}
    .thought.compact:hover .summary,.thought.compact:focus-within .summary{margin-right:44px}
    .thought:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
    .thought.linked{border-color:var(--blue);border-left-color:var(--bar)}
    .marker{position:fixed;display:flex;align-items:center;justify-content:center;width:24px;height:24px;margin:0;padding:0;pointer-events:auto;border:1px solid light-dark(#0000002e,#ffffff40);border-radius:7px;background:var(--annotation-color,#e8edf8);color:#2b3242;box-shadow:0 1px 4px #28374d26;cursor:pointer}
    .marker svg{width:14px;height:14px;pointer-events:none}
    .marker:hover,.marker.linked,.marker[aria-expanded=true]{border-color:var(--blue)}.marker:focus-visible{outline:2px solid var(--blue);outline-offset:2px}
    .thought.long .label{top:3px;right:3px}
    .connectors{position:fixed;inset:0;pointer-events:none;overflow:visible;color:var(--line)}
    .connector{fill:none;stroke:currentColor;stroke-width:1.3;stroke-linecap:round;stroke-dasharray:4 5;opacity:.8}
    .connectors.focused .connector:not(.linked){opacity:.2!important}
    .connector.linked{stroke-width:2;stroke-dasharray:none;opacity:1!important}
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
  // Pair each note with its passage by outline and line, since notes often share a color.
  const updateLinks=()=>{
    const ids=new Set([emphasizedId,hoveredId,openId].filter(Boolean));
    const marks=id=>document.querySelectorAll(`.hk-highlight[data-highlight-id="${CSS.escape(id)}"]`);
    for(const id of linkedIds)if(!ids.has(id)){marks(id).forEach(mark=>mark.classList.remove('hk-highlight-linked'));linkedIds.delete(id);}
    for(const id of ids){marks(id).forEach(mark=>mark.classList.add('hk-highlight-linked'));linkedIds.add(id);}
    for(const [id,record]of notes)record.node.classList.toggle('linked',ids.has(id));
    for(const [id,node]of markers)node.classList.toggle('linked',ids.has(id));
    let focused=false;
    for(const line of svg.querySelectorAll('.connector')){const linked=ids.has(line.dataset.id);line.classList.toggle('linked',linked);focused||=linked;}
    svg.classList.toggle('focused',focused);
  };
  const bindHover=(node,id)=>{
    node.addEventListener('mouseenter',()=>{hoveredId=id;updateLinks();});
    node.addEventListener('mouseleave',()=>{if(hoveredId===id){hoveredId=null;updateLinks();}});
  };
  // Resting on a marker opens its note until the pointer leaves both; a click keeps it open.
  const bindPeek=(node,id)=>{
    node.addEventListener('mouseenter',()=>{
      // A note opened by a click stays until it is dismissed.
      if(openId&&openId!==peek?.id||openId===id)return;
      clearTimeout(peekTimer);
      peekTimer=setTimeout(()=>{
        if(!node.isConnected)return;
        bridge.hidePreview?.();peek={id,from:node.getBoundingClientRect()};openId=id;queue();
      },200);
    });
    node.addEventListener('mouseleave',()=>{if(peek?.id!==id)clearTimeout(peekTimer);});
  };
  const trackPeek=event=>{
    if(!peek)return;
    if(openId!==peek.id){peek=null;return;}
    const within=rect=>rect&&event.clientX>=rect.left-4&&event.clientX<=rect.right+4&&event.clientY>=rect.top-4&&event.clientY<=rect.bottom+4;
    if(within(peek.from)||within(notes.get(peek.id)?.node.getBoundingClientRect())){clearTimeout(peek.timer);peek.timer=0;return;}
    const current=peek;
    current.timer||=setTimeout(()=>{if(peek===current){peek=null;closeOpen();}},500);
  };
  const leave=(id,record)=>{
    if(record.leaving)return;dropGhost(record);record.leaving=true;record.node.classList.add('leaving');
    record.timer=setTimeout(()=>{if(notes.get(id)===record&&record.leaving){dropGhost(record);record.node.remove();notes.delete(id);}},170);
  };
  const bindDrag=(node,{move,drop,cancel,preview,origin=()=>node.getBoundingClientRect()})=>{
    let drag=null;
    node.addEventListener('pointerdown',event=>{
      if(drag||event.button!==0||event.target.closest('button,.hk-note-code'))return;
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
    const text=document.createElement('p');text.className='text';
    const summary=document.createElement('p');summary.className='summary';
    heading.append(label,collapse,pin);node.append(heading,quote,summary,text);root.append(node);
    const record={node,text,quote,summary,entry,leaving:false};
    const expand=()=>{if(!record.entry.compact&&!record.entry.peek)return;openId=record.entry.id;queue();};
    node.addEventListener('click',event=>{if(!event.target.closest('button,.hk-note-code'))expand();});
    node.addEventListener('keydown',event=>{if(event.target===node&&(event.key==='Enter'||event.key===' ')){event.preventDefault();expand();}});
    bindHover(node,entry.id);
    collapse.addEventListener('click',event=>{event.stopPropagation();if(openId===record.entry.id)openId=null;else collapsedIds.add(record.entry.id);queue();});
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
  // The card takes its final size at once; only the visible part grows or shrinks, so text never reflows.
  const RESIZE={duration:260,easing:'cubic-bezier(0.32, 0.72, 0, 1)'};
  const reducedMotion=matchMedia('(prefers-reduced-motion: reduce)');
  const boxOf=(node,{x,y})=>({x,y,width:node.offsetWidth,height:node.offsetHeight});
  const clipTo=(box,part)=>`inset(${part.y-box.y}px ${box.x+box.width-part.x-part.width}px ${box.y+box.height-part.y-part.height}px ${part.x-box.x}px round 8px)`;
  const visibleBox=(node,box)=>{
    const values=/^inset\(([^r)]*)/.exec(getComputedStyle(node).clipPath)?.[1].trim().split(/\s+/).map(value=>Math.max(0,parseFloat(value)||0));
    if(!values)return box;
    const [top,right=top,bottom=top,left=right]=values;
    return {x:box.x+left,y:box.y+top,width:box.width-left-right,height:box.height-top-bottom};
  };
  const dropGhost=record=>{record.ghost?.node.remove();record.ghost=null;};
  const captureResize=(record,item)=>{
    const {node,entry}=record,engaged=value=>value.peek||value.id===openId;
    const wasEngaged=record.engaged;record.engaged=Boolean(engaged(item));
    if(record.ghost&&(!item.compact||item.x!==record.ghost.x||item.y!==record.ghost.y)&&Boolean(entry.compact)===Boolean(item.compact))dropGhost(record);
    // Cards that change size because the page scrolled or filled up are not animated.
    if(Boolean(entry.compact)===Boolean(item.compact)||!wasEngaged&&!record.engaged||node.classList.contains('dragging')){
      if(!item.compact)dropGhost(record);
      return null;
    }
    const box=boxOf(node,entry);
    let from=visibleBox(node,box),copy=null;
    if(item.compact){
      copy=node.cloneNode(true);copy.classList.add('ghost');copy.classList.remove('emphasized','entering','leaving');
      copy.setAttribute('aria-hidden','true');copy.inert=true;
    }else if(record.ghost)from=visibleBox(record.ghost.node,record.ghost.box);
    const transform=getComputedStyle(node).transform;
    dropGhost(record);
    return {box,from,copy,transform};
  };
  const playResize=(record,item,{box,from,copy,transform})=>{
    record.resize?.cancel();record.resize=null;
    if(reducedMotion.matches){if(!item.compact)record.text.animate({opacity:[0,1]},RESIZE);return;}
    const to=boxOf(record.node,item);
    if(!copy){
      // The last stretch only uncovers the shadow around the finished card.
      record.resize=record.node.animate([{clipPath:clipTo(to,from)},{clipPath:clipTo(to,to),offset:.94},{clipPath:'inset(-24px round 8px)'}],RESIZE);
      record.text.animate({opacity:[0,1]},RESIZE);
      return;
    }
    // A copy shrinks onto the summary underneath. Its text goes first, so the two never overlap.
    root.append(copy);
    const ghost={node:copy,box,x:item.x,y:item.y};record.ghost=ghost;
    for(const child of copy.children)child.animate({opacity:[getComputedStyle(child).opacity,0]},{duration:90,easing:'ease-out',fill:'forwards'});
    copy.animate({opacity:[1,0]},{delay:90,duration:RESIZE.duration-90,easing:'ease-out',fill:'forwards'});
    copy.animate({clipPath:[clipTo(box,from),clipTo(box,to)],transform:[transform,'none']},{...RESIZE,fill:'forwards'});
    setTimeout(()=>{copy.remove();if(record.ghost===ghost)record.ghost=null;},RESIZE.duration);
  };
  const annotationColor=color=>/^#[0-9a-f]{3,8}$/i.test(color||'')?color:'#e8edf8';
  const renderMarkers=list=>{
    const active=new Set(list.map(item=>item.id));
    for(const [id,node]of markers)if(!active.has(id)){node.remove();markers.delete(id);}
    for(const item of list){
      let node=markers.get(item.id);
      if(!node){
        node=document.createElement('button');node.type='button';node.className='marker';
        const icon=document.createElementNS('http://www.w3.org/2000/svg','svg');
        for(const [name,value]of Object.entries({viewBox:'0 0 24 24',fill:'none',stroke:'currentColor','stroke-width':'2','stroke-linecap':'round','stroke-linejoin':'round','aria-hidden':'true'}))icon.setAttribute(name,value);
        const path=document.createElementNS('http://www.w3.org/2000/svg','path');path.setAttribute('d','M4 5h16v11H11l-5 4v-4H4Z M8 9h8 M8 12h5');icon.append(path);node.append(icon);
        node.addEventListener('click',event=>{event.stopPropagation();bridge.hidePreview?.();clearTimeout(peekTimer);openId=openId===item.id&&peek?.id!==item.id?null:item.id;peek=null;queue();});
        for(const type of ['pointerdown','mousedown','mouseup','keyup'])node.addEventListener(type,event=>event.stopPropagation());
        bindHover(node,item.id);bindPeek(node,item.id);root.append(node);markers.set(item.id,node);
      }
      node.setAttribute('aria-label',`${tr('marginThought')}: ${item.text||''}`);
      node.setAttribute('aria-expanded',String(item.id===openId));
      node.style.setProperty('--annotation-color',annotationColor(item.color));
      node.style.left=item.x+'px';node.style.top=item.y+'px';
    }
  };
  const summarize=note=>{
    const blocks=HkParsers.splitNoteBlocks(note.replace(/^AI:\s*/,'')),plain=blocks.filter(block=>!block.code);
    return (plain.length?plain:blocks).map(block=>block.text).join(' ').replace(/=>/g,'→').replace(/\s+/g,' ').trim();
  };
  const measure=(item,{long,width,compact},fontSize)=>{
    const node=document.createElement('article');node.className='thought'+(long?' long':'')+(compact?' compact':'');
    node.style.cssText=`left:-10000px;top:0;width:${width}px;visibility:hidden;--reader-font:${fontSize}px`;
    const quote=document.createElement('p');quote.className='quote';quote.textContent=item.text||'';
    const text=document.createElement('p');text.className='text';HkParsers.renderNote(text,item.note);
    const summary=document.createElement('p');summary.className='summary';summary.textContent=summarize(item.note);
    node.append(quote,summary,text);root.append(node);
    const height=Math.ceil(node.getBoundingClientRect().height);node.remove();return height;
  };
  const render=()=>{
    if(document.hidden||!preferencesReady)return;
    root.style.colorScheme=bridge.pageTheme?.()||'light dark';
    const source=bridge.key();if(source!==key){reload();return;}
    const state=snapshot();
    const settings=preferences(),mode=settings.mode==='hover'?'hover':'auto';
    // Switching the whole page replaces earlier per-note choices, so nothing stays behind.
    if(shownMode&&shownMode!==mode){if(mode==='hover')manualPositions.clear();else collapsedIds.clear();}
    shownMode=mode;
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
    const placedItems=HkReadingMargin.overlayLayout(candidates,{openId,wasCrowded:crowded,width:innerWidth,height:innerHeight,pinnedIds:state.pinnedIds,obstacles:[...state.obstacles,...(bridge.siteObstacles?.(anchors.map(item=>item.column))||[])],contextRect:state.contextRect,previousLanes,reservedBottom,automatic:mode!=='hover',measure:(item,box)=>measure(item,box,settings.fontSize||14)});
    crowded=placedItems.some(item=>item.crowded);
    if(!placedItems.some(item=>item.id===openId&&(item.side==='open'||item.crowded)))openId=null;
    // Hovering a passage expands its summary in place, without moving the other cards.
    const layout=placedItems.filter(item=>item.side!=='marker').map(item=>{
      if(!item.compact||item.id!==emphasizedId)return item;
      const limit=innerHeight-reservedBottom,box={...item,...item.full,compact:false},full=Math.min(measure(item,box,settings.fontSize||14),limit-16);
      return {...box,peek:true,height:full,y:Math.max(16,Math.min(item.y,limit-full))};
    });
    renderMarkers(placedItems.filter(item=>item.side==='marker'));
    const active=new Set(layout.map(item=>item.id));
    for(const [id,record]of notes)if(!active.has(id)){
      dragPositions.delete(id);
      if(layout.length||collapsedIds.has(id)||manualPositions.has(id)){clearTimeout(record.timer);dropGhost(record);record.node.remove();notes.delete(id);}else leave(id,record);
    }
    if(hoveredId&&!active.has(hoveredId)&&!markers.has(hoveredId))hoveredId=null;
    svg.replaceChildren();
    const defs=document.createElementNS('http://www.w3.org/2000/svg','defs');
    const marker=document.createElementNS('http://www.w3.org/2000/svg','marker');
    for(const [name,value]of Object.entries({id:'hk-margin-arrow',markerWidth:'8',markerHeight:'8',refX:'6',refY:'4',orient:'auto',markerUnits:'strokeWidth'}))marker.setAttribute(name,value);
    const tip=document.createElementNS('http://www.w3.org/2000/svg','path');tip.classList.add('arrow-tip');tip.setAttribute('d','M1 1 L6 4 L1 7');marker.append(tip);defs.append(marker);svg.append(defs);
    svg.setAttribute('width',String(innerWidth));svg.setAttribute('height',String(innerHeight));svg.setAttribute('viewBox',`0 0 ${innerWidth} ${innerHeight}`);
    for(const item of layout){
      let record=notes.get(item.id);if(!record){record=make(item);notes.set(item.id,record);}
      const resize=captureResize(record,item);
      clearTimeout(record.timer);record.leaving=false;record.node.classList.remove('leaving');record.entry=item;
      if(record.note!==item.note){record.note=item.note;HkParsers.renderNote(record.text,item.note);}
      record.summary.textContent=summarize(item.note);record.node.classList.toggle('compact',Boolean(item.compact));record.node.tabIndex=item.crowded?0:-1;
      record.node.style.setProperty('--annotation-color',annotationColor(item.color));record.node.classList.toggle('open',item.side==='open');record.quote.title=item.text||'';record.node.style.setProperty('--reader-font',(settings.fontSize||14)+'px');record.node.classList.toggle('long',item.long);record.quote.textContent=item.text||'';record.node.dataset.side=item.side;record.node.style.left=item.x+'px';record.node.style.top=item.y+'px';record.node.style.width=item.width+'px';record.node.style.maxHeight=item.height+'px';
      record.node.style.setProperty('--note-origin',item.rect&&item.x<item.rect.left?'right center':'left center');
      if(resize)playResize(record,item,resize);
      const geometry=item.side==='open'?null:HkReadingMargin.connector(item);
      if(geometry){
        const background=document.createElementNS('http://www.w3.org/2000/svg','path');background.classList.add('connector-backdrop');background.setAttribute('d',geometry.path);svg.append(background);
        const line=document.createElementNS('http://www.w3.org/2000/svg','path');line.classList.add('connector');line.dataset.id=item.id;
        if(/^#[0-9a-f]{3,8}$/i.test(item.color||''))line.style.color=`light-dark(${HkReadingMargin.ink(item.color)||'var(--line)'},${HkReadingMargin.ink(item.color,true)||'var(--line)'})`;
        line.style.opacity=item.opacity*.8;background.style.opacity=item.opacity*.5;line.setAttribute('d',geometry.path);line.setAttribute('marker-end','url(#hk-margin-arrow)');svg.append(line);
      }
    }
    updateLinks();
  };
  const reload=async()=>{
    const seq=++version,source=bridge.key();
    if(source!==key){emphasizedId=null;openId=null;hoveredId=null;renderMarkers([]);updateLinks();manualPositions.clear();dragPositions.clear();collapsedIds.clear();for(const record of notes.values()){clearTimeout(record.timer);dropGhost(record);record.node.remove();}notes.clear();svg.replaceChildren();items=[];key=source;}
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
      if(emphasizedId)queue();
      emphasizedId=null;
      const record=notes.get(id);
      if(!record||record.leaving||collapsedIds.has(id)||key!==bridge.key()){updateLinks();return false;}
      emphasizedId=id;
      record.node.classList.add('emphasized');
      updateLinks();queue();
      return true;
    },
    reveal:id=>{if(key===bridge.key()&&collapsedIds.delete(id))queue();},
  };
  const closeOpen=()=>{if(openId){openId=null;queue();}};
  document.addEventListener('pointerdown',event=>{if(!event.composedPath().includes(host))closeOpen();else if(peek&&notes.get(peek.id)?.node.matches(':hover')){clearTimeout(peek.timer);peek=null;}},true);
  document.addEventListener('keydown',event=>{if(event.key==='Escape')closeOpen();},true);
  document.addEventListener('pointermove',trackPeek,{passive:true});
  document.addEventListener('visibilitychange',queue);
  window.addEventListener('scroll',event=>{if(!event.target?.closest?.('#hk-note-tooltip'))queue();},{passive:true,capture:true});
  window.addEventListener('resize',queue,{passive:true});window.addEventListener('hk-reading-desk-change',()=>{queue();});
  chrome.storage.onChanged.addListener((changes,area)=>{if(area==='local'&&changes.hkReadingPreferences){preferenceChanged=true;savedPreferences=changes.hkReadingPreferences.newValue||{};preferencesReady=true;queue();}if(area==='local'&&(changes[key]||changes.hkReadingDesks)){clearTimeout(reloadTimer);reloadTimer=setTimeout(reload,80);}});
  const observer=new MutationObserver(queue);observer.observe(document.documentElement,{childList:true,subtree:true});
  reload();
})();
