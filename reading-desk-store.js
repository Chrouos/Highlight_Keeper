(function(root){
  // One service-worker queue prevents concurrent tabs from overwriting the shared map.
  const createStore = (storage) => {
    const isHighlightPage = key => typeof key==='string' && /^(https?|file):\/\//i.test(key);
    let queue = Promise.resolve();
    const exclusive = (task) => {
      const run = queue.catch(()=>{}).then(task);
      queue = run;
      return run;
    };
    const patch = (pageKey, action) => exclusive(async()=>{
        if (!isHighlightPage(pageKey)) throw new Error('Invalid source page');
        const quote=action?.type==='upsert'&&action.card?.type==='quote'?action.card:null;
        const stored=await storage.get(quote?[pageKey,'hkReadingDesks']:'hkReadingDesks');
        if(quote&&(!Array.isArray(stored[pageKey])||!stored[pageKey].some(entry=>entry.id===quote.highlightId))){
          const error=new Error('Highlight no longer exists');error.code='missing-source';throw error;
        }
        const desks={...(stored.hkReadingDesks||{})};
        desks[pageKey]=root.HkReadingDesk.patch(desks[pageKey],action);
        await storage.set({hkReadingDesks:desks});
        return desks[pageKey];
      });
    const batch = (operations) => exclusive(async()=>{
      if (!Array.isArray(operations)) throw new Error('Invalid desk operations');
      const stored=await storage.get('hkReadingDesks');
      const desks={...(stored.hkReadingDesks||{})};
      for (const operation of operations) {
        if (!/^https?:\/\//i.test(operation?.pageKey || '')) throw new Error('Invalid source page');
        if (operation.value === null) delete desks[operation.pageKey];
        else desks[operation.pageKey]=root.HkReadingDesk.normalize(operation.value);
      }
      await storage.set({hkReadingDesks:desks});
    });
    const pinHighlight = (pageKey, highlightId, position) => exclusive(async()=>{
      if(!isHighlightPage(pageKey)||typeof highlightId!=='string'||!highlightId)throw new Error('Invalid highlight source');
      const stored=await storage.get([pageKey,'hkReadingDesks']);
      const entries=Array.isArray(stored[pageKey])?stored[pageKey]:[];
      const entry=entries.find(item=>item.id===highlightId);
      if(!entry)return null;
      const desks={...(stored.hkReadingDesks||{})},desk=root.HkReadingDesk.normalize(desks[pageKey]);
      const existing=desk.cards.find(card=>card.type==='quote'&&card.highlightId===highlightId);
      if(existing)return {entry,card:existing};
      const id='quote:'+highlightId;
      const card={id,type:'quote',highlightId,text:entry.text,x:position?.x,y:position?.y};
      desks[pageKey]=root.HkReadingDesk.patch(desk,{type:'upsert',card});
      await storage.set({hkReadingDesks:desks});
      return {entry,card:desks[pageKey].cards.find(item=>item.id===id)};
    });
    const mutateHighlights = (pageKey, action) => exclusive(async()=>{
      if(!isHighlightPage(pageKey))throw new Error('Invalid source page');
      const stored=await storage.get(pageKey);
      const entries=Array.isArray(stored[pageKey])?stored[pageKey]:[];
      let next;
      if(action?.type==='append'){
        const incoming=action.entries??[action.entry];
        if(!Array.isArray(incoming)||incoming.some(entry=>typeof entry?.id!=='string'||!entry.id))throw new Error('Invalid highlights');
        const ids=new Set(entries.map(entry=>entry.id));
        next=[...entries];
        for(const entry of incoming){
          if(ids.has(entry.id))continue;
          next.push(entry);ids.add(entry.id);
        }
        if(next.length===entries.length)return false;
      }else if(action?.type==='update'){
        if(!Array.isArray(action.partials)||action.partials.some(pair=>!Array.isArray(pair)||typeof pair[0]!=='string'||!pair[0]||!pair[1]||typeof pair[1]!=='object'||Array.isArray(pair[1])))throw new Error('Invalid highlight updates');
        const partials=new Map(action.partials);
        if(!entries.some(item=>partials.has(item.id)))return false;
        next=entries.map(item=>partials.has(item.id)?{...item,...partials.get(item.id),id:item.id}:item);
      }else throw new Error('Invalid highlight action');
      await storage.set({[pageKey]:next});
      return true;
    });
    const guideHighlightNotes = (pageKey, edits, restore) => exclusive(async()=>{
      if(!isHighlightPage(pageKey)||!Array.isArray(edits))throw new Error('Invalid guide highlights');
      const byId=new Map(edits.map(edit=>[edit.id,edit]));
      const stored=await storage.get(pageKey);
      const entries=Array.isArray(stored[pageKey])?stored[pageKey]:[];
      const fields=['note','kind'];
      const changed=[];
      const next=entries.map(entry=>{
        const edit=byId.get(entry.id);
        if(!edit)return entry;
        const updated={...entry},before={},after={};
        for(const field of fields){
          before[field]=entry[field]??null;
          const expected=edit.after?.[field]??null;
          const value=restore?(before[field]===expected?edit.before?.[field]??null:before[field]):expected;
          after[field]=value;
          if(value===null)delete updated[field];
          else updated[field]=value;
        }
        if(fields.every(field=>before[field]===after[field]))return entry;
        changed.push({id:entry.id,before,after});
        return updated;
      });
      if(changed.length)await storage.set({[pageKey]:next});
      return changed;
    });
    const patchPageMetadata = (pageKey, action) => exclusive(async()=>{
      if(!isHighlightPage(pageKey))throw new Error('Invalid source page');
      const key='__hk_page_meta__';
      const stored=await storage.get(key),index=stored[key]||{},previous=index[pageKey]||{};
      let changes,added=[];
      if(action?.type==='title'){
        const title=typeof action.title==='string'?action.title.trim():'';
        if(!title||title===previous.title)return {meta:previous,added};
        changes={title};
      }else{
        if(!['replace-tags','add-tags','remove-tags'].includes(action?.type)||!Array.isArray(action.tags)||action.tags.some(tag=>typeof tag!=='string'))throw new Error('Invalid page tags');
        const existing=Array.isArray(previous.tags)?previous.tags:[];
        const requested=new Set(action.tags.map(tag=>tag.trim()).filter(Boolean));
        let tags;
        if(action.type==='add-tags')tags=[...new Set([...existing,...requested])];
        else if(action.type==='remove-tags')tags=existing.filter(tag=>!requested.has(tag));
        else tags=[...requested];
        if(tags.length===existing.length&&tags.every((tag,index)=>tag===existing[index]))return {meta:previous,added};
        added=tags.filter(tag=>!existing.includes(tag));changes={tags};
      }
      const meta={...previous,...changes,updatedAt:Date.now()};
      await storage.set({[key]:{...index,[pageKey]:meta}});
      return {meta,added};
    });
    const deleteHighlights = (pageKey, ids) => exclusive(async()=>{
      if(!isHighlightPage(pageKey))throw new Error('Invalid source page');
      if(ids!==null && (!Array.isArray(ids)||ids.some(id=>typeof id!=='string'||!id)))throw new Error('Invalid highlight IDs');
      const stored=await storage.get([pageKey,'hkReadingDesks']);
      const entries=Array.isArray(stored[pageKey])?stored[pageKey]:[];
      const selected=ids===null?null:new Set(ids);
      const removed=entries.filter(entry=>selected===null||selected.has(entry.id));
      const kept=entries.filter(entry=>selected!==null&&!selected.has(entry.id));
      const desks={...(stored.hkReadingDesks||{})};
      const previous=desks[pageKey];
      const updates={[pageKey]:kept};
      if(previous){
        const desk=root.HkReadingDesk.normalize(previous);
        const cards=desk.cards.filter(card=>card.type!=='quote'||(selected!==null&&!selected.has(card.highlightId)));
        if(cards.length!==desk.cards.length){desks[pageKey]={...desk,cards,updatedAt:Date.now()};updates.hkReadingDesks=desks;}
      }
      await storage.set(updates);
      return {count:removed.length,ids:removed.map(entry=>entry.id).filter(id=>typeof id==='string'),undo:{entries:removed,cards:root.HkReadingDesk.normalize(previous).cards.filter(card=>card.type==='quote'&&removed.some(entry=>entry.id===card.highlightId))}};
    });
    const restoreDeleted=(pageKey,undo)=>exclusive(async()=>{
      if(!isHighlightPage(pageKey)||!Array.isArray(undo?.entries)||!Array.isArray(undo?.cards))throw new Error('Invalid undo');
      const stored=await storage.get([pageKey,'hkReadingDesks']);
      const entries=Array.isArray(stored[pageKey])?[...stored[pageKey]]:[];
      for(const entry of undo.entries)if(entry?.id&&!entries.some(h=>h.id===entry.id))entries.push(entry);
      const desks={...(stored.hkReadingDesks||{})},desk=root.HkReadingDesk.normalize(desks[pageKey]);
      for(const card of undo.cards)if(!desk.cards.some(c=>c.id===card.id)&&entries.some(h=>h.id===card.highlightId))desk.cards.push(card);
      desks[pageKey]=root.HkReadingDesk.normalize(desk);
      await storage.set({[pageKey]:entries,hkReadingDesks:desks});
    });
    return {patch,exclusive,batch,pinHighlight,mutateHighlights,guideHighlightNotes,patchPageMetadata,deleteHighlights,restoreDeleted};
  };
  root.HkReadingDeskStore={createStore};
})(globalThis);
