/* Floating annotations are ordered by source and linked to visible highlights. */
(function(root){
  const edge=16,articleGap=18,markerSize=24,summaryWidth=240;
  const gutterBoxes=(column,viewport,preferred,minimum,anchor)=>{
    const right=viewport-edge-column.right-articleGap;
    const left=column.left-articleGap-edge;
    const leftWidth=Math.min(preferred,left);
    const boxes=[];
    if(right>=minimum)boxes.push({lane:'right',x:column.right+articleGap,width:Math.min(preferred,right)});
    if(left>=minimum)boxes.push({lane:'left',x:column.left-articleGap-leftWidth,width:leftWidth});
    if(anchor.left+anchor.right<column.left+column.right)boxes.reverse();
    return boxes;
  };
  const gutter=(column,viewport,preferred,minimum,anchor=column)=>{
    const box=gutterBoxes(column,viewport,preferred,minimum,anchor)[0];
    return box?{x:box.x,width:box.width}:null;
  };
  const isLongNote=note=>note.length>80||note.split('\n').length>3;
  const fencedBlock=/(^[ \t]*```[^\n`]*\n[\s\S]*?^[ \t]*```[ \t]*$)/m;
  // Diagrams need room for their longest line; ordinary notes keep a short reading measure.
  const noteWidth=note=>fencedBlock.test(note)?480:isLongNote(note)?356:304;
  const noteBoxes=(item,viewport)=>{
    const long=isLongNote(item.note);
    const width=Math.min(noteWidth(item.note),Math.max(1,viewport-edge*2));
    if(item.placement)return [{x:item.placement.x,width:Math.min(item.placement.width,Math.max(1,viewport-edge*2)),long}];
    return gutterBoxes(item.column||item.rect,viewport,width,220,item.rect).map(box=>({...box,long}));
  };
  // Without a usable gutter a card would cover the article, so only a small marker is shown.
  const markerBox=({column,rect},viewport)=>{
    const {left,right}=column||rect,inset=4;
    const x=viewport-right<markerSize+inset&&left>=markerSize+inset
      ? Math.max(inset,left-markerSize-6)
      : Math.min(right+6,viewport-markerSize-inset);
    return {x,width:markerSize,height:markerSize};
  };
  const formatNote=note=>/^AI[ \t]*[:：]/.test(note)
    ? note.replace(/^AI[ \t]*[:：]\s*/, 'AI:\n').split(fencedBlock).map((part,i)=>i%2?part:part.replace(/^[ \t]*=>[ \t]*/gm,'=> ')).join('')
    : note;
  const viewportPlacement=(placement,{width,height,scrollX,scrollY,maxScrollX=Infinity,maxScrollY=Infinity,reservedBottom=100})=>{
    let x=placement.x,y=placement.y;
    if(width<placement.viewportWidth){
      const cardWidth=Math.min(placement.width,Math.max(1,width-edge*2));
      x=Math.min(x,Math.min(placement.scrollX,maxScrollX)+Math.max(0,width-cardWidth));
    }
    if(height<placement.viewportHeight){
      const cardHeight=Math.min(placement.height,Math.max(1,height-reservedBottom-edge));
      y=Math.min(y,Math.max(0,maxScrollY+height-cardHeight));
    }
    return {...placement,x:x-scrollX,y:y-scrollY};
  };
  const bounds=({x,y,width,height})=>({left:x,right:x+width,top:y,bottom:y+height});
  const overlaps=(a,b)=>a.left<b.right&&a.right>b.left&&a.top<b.bottom&&a.bottom>b.top;
  const openPosition=(card,{width,height,obstacles=[]})=>{
    const maxX=Math.max(0,width-card.width),maxY=Math.max(0,height-card.height);
    const clamp=(value,max)=>Math.max(0,Math.min(max,value));
    const x=clamp(card.x,maxX),y=clamp(card.y,maxY);
    if(!obstacles.some(panel=>overlaps(bounds({...card,x,y}),panel)))return {x,y};
    const xs=[x,0,maxX],ys=[y,0,maxY];
    for(const panel of obstacles){
      xs.push(clamp(panel.left-card.width,maxX),clamp(panel.right,maxX));
      ys.push(clamp(panel.top-card.height,maxY),clamp(panel.bottom,maxY));
    }
    let closest,distance=Infinity;
    for(const left of new Set(xs))for(const top of new Set(ys)){
      const delta=Math.hypot(left-x,top-y);
      if(delta>=distance||obstacles.some(panel=>overlaps(bounds({...card,x:left,y:top}),panel)))continue;
      closest={x:left,y:top};distance=delta;
    }
    return closest;
  };
  const connector=item=>{
    if(!item.rect)return null;
    const right=item.x+item.width/2>=(item.rect.left+item.rect.right)/2;
    const edge=right?'right':'left';
    const direction=right?1:-1;
    const source=item.fragments?.reduce((nearest,fragment)=>
      direction*(fragment[edge]-nearest[edge])>0?fragment:nearest, item.fragments[0]
    )||item.rect;
    const sourceY=(source.top+source.bottom)/2,noteY=Math.max(item.y+12,Math.min(item.y+item.height-12,sourceY));
    // Automatic cards sit in the gutter, so their line stays there instead of crossing the text.
    const limit=item.lane&&item.column?item.column[edge]+direction*2:source[edge];
    const sourceX=direction*(limit-source[edge])>0?limit:source[edge],noteX=right?item.x:item.x+item.width;
    const middle=(sourceX+noteX)/2;
    return{sourceX,noteX,path:`M${noteX} ${noteY} C${middle} ${noteY} ${middle} ${sourceY} ${sourceX} ${sourceY}`};
  };
  const overlayLayout=(items,{width,height,pinnedIds=[],obstacles=[],contextRect,previousLanes,reservedBottom=100,measure,automatic=true,openId,wasCrowded=false})=>{
    const bottom=Math.max(edge+1,height-reservedBottom),pinned=new Set(pinnedIds);
    const order=(a,b)=>a.rect.top-b.rect.top||a.rect.left-b.rect.left||String(a.id).localeCompare(String(b.id));
    const eligible=items.filter(item=>item&&typeof item.note==='string'&&item.note.trim()&&!pinned.has(item.id));
    const cardHeight=(item,box)=>Math.min(Math.max(1,Number(measure?measure(item,box):box.compact?34:item.height)||180),bottom-edge);
    // An opened marker reads beside its source, above or below, never on top of it when there is room.
    // It opens from the marker toward the free side, so it covers as little text as possible.
    const openCard=(item,marker)=>{
      const {rect}=item,long=isLongNote(item.note),cardWidth=Math.min(noteWidth(item.note),Math.max(1,width-edge*2));
      const natural=cardHeight(item,{width:cardWidth,long});
      const below=bottom-rect.bottom-8,above=rect.top-8-edge;
      const under=natural<=below||below>=above,room=under?below:above;
      const height=Math.min(natural,room<96?bottom-edge:room);
      const y=room<96?bottom-height:under?rect.bottom+8:rect.top-8-height;
      const near=!marker?rect.left:marker.x>rect.left?marker.x:marker.x+markerSize-cardWidth;
      const x=Math.max(edge,Math.min(near,width-cardWidth-edge));
      return {...item,x,y,width:cardWidth,height,long,side:'open',opacity:1};
    };
    const placed=eligible.filter(({placement:p})=>p&&p.y+bottom-edge>0&&p.y<height&&p.x<width&&p.x+p.width>0).map(item=>{
      const [box]=noteBoxes(item,width);
      return {...item,...box,y:item.placement.y,height:cardHeight(item,box),opacity:1,side:'overlay'};
    }).filter(item=>item.y+item.height>0&&item.x+item.width>0);
    if(!automatic)return placed;
    const panels=obstacles.filter(b=>b.right>0&&b.left<width&&b.bottom>0&&b.top<height-reservedBottom);
    const visible=eligible.filter(item=>!item.placement&&item.rect&&item.rect.bottom>edge&&item.rect.top<height-edge);
    const fixedRects=[...placed.map(bounds),...panels,...(contextRect?[contextRect]:[])];
    const packLane=(items,blockers,gap=20)=>{
      const down=[...blockers].sort((a,b)=>a.top-b.top);
      const up=[...blockers].sort((a,b)=>b.bottom-a.bottom);
      let next=edge;
      const packed=items.sort(order).map(item=>{
        let y=Math.max(next,item.rect.top);
        for(const blocker of down)if(overlaps(bounds({...item,y}),blocker))y=blocker.bottom;
        next=y+item.height+gap;
        return {...item,y};
      });
      // Pull the group back into the viewport while keeping its occupied space clear.
      let limit=bottom;
      for(let i=packed.length-1;i>=0;i--){
        const item=packed[i];
        item.y=Math.min(item.y,limit-item.height);
        for(const blocker of up)if(overlaps(bounds(item),blocker))item.y=blocker.top-item.height;
        if(item.y<edge)return null;
        limit=item.y-gap;
      }
      return packed;
    };
    const distance=item=>Math.abs((item.rect.top+item.rect.bottom)/2-height/2);
    const arrange=compact=>{
      const lanes={left:[],right:[]},unplaced=[];
      let deferred=0;
      // When the screen cannot fit every bubble, favor sources near the reading area.
      for(const item of [...visible].sort((a,b)=>(compact?Number(b.id===openId)-Number(a.id===openId):0)||distance(a)-distance(b)||order(a,b))){
        // Sides chosen for full cards do not suit summaries, so decide again when they first appear.
        const previousLane=compact&&!wasCrowded?undefined:previousLanes?.get(item.id);
        let best;
        const sizes=new Map();
        const small=compact&&item.id!==openId;
        const boxes=noteBoxes(item,width).map(box=>{
          const full={x:box.x,width:box.width};
          if(!small||box.width<=summaryWidth)return {...box,full,compact:small,crowded:compact};
          return {...box,full,x:box.lane==='left'?box.x+box.width-summaryWidth:box.x,width:summaryWidth,compact:small,crowded:compact};
        });
        if(!boxes.length){unplaced.push(item);continue;}
        if(previousLane&&boxes[1]?.lane===previousLane)boxes.reverse();
        for(const box of boxes){
          if(!sizes.has(box.width))sizes.set(box.width,cardHeight(item,box));
          const size=sizes.get(box.width),lane=lanes[box.lane];
          const candidate={...item,...box,height:size,side:'overlay',opacity:1-Math.min(1,distance(item)/(height/2))*.38};
          const opposite=box.lane==='left'?lanes.right:lanes.left;
          const blockers=[...fixedRects,...opposite.map(bounds)];
          const packed=packLane([...lane,candidate],blockers,compact?8:20);
          if(!packed)continue;
          const idealY=Math.max(edge,Math.min(item.rect.top,bottom-size));
          const idealBounds=bounds({...candidate,y:idealY});
          const blocked=blockers.some(blocker=>overlaps(idealBounds,blocker));
          const keepsLane=box.lane===previousLane;
          const priority=2*Number(blocked)+Number(!keepsLane);
          const collision=lane.reduce((total,other)=>total+Math.max(0,
            Math.min(item.rect.top+size,other.rect.top+other.height)+(compact?8:20)-Math.max(item.rect.top,other.rect.top)),0);
          // A summary can shift down a little; that reads better than moving to the far side.
          const overlap=compact&&collision<size/2?0:collision;
          if(!best||priority<best.priority||(priority===best.priority&&overlap<best.overlap))best={lane:box.lane,packed,priority,overlap};
          if(!blocked&&(keepsLane||(!previousLane&&!overlap)))break;
        }
        if(best)lanes[best.lane]=best.packed;
        else{
          deferred++;
          // A panel took the gutter: keep the note reachable from a marker.
          if(compact&&panels.length)unplaced.push(item);
        }
      }
      return {lanes,unplaced,deferred};
    };
    // Full cards that push each other far from their sources become one-line summaries instead.
    // Leaving that state needs more room than entering it, so scrolling does not flip back and forth.
    const drift=item=>Math.abs(item.y-Math.max(edge,Math.min(item.rect.top,bottom-item.height)));
    const isCrowded=({lanes,deferred})=>deferred>0||Object.values(lanes).some(lane=>lane.length>2&&lane.some(item=>drift(item)>(wasCrowded?40:80)));
    let arranged=arrange(false);
    if(isCrowded(arranged))arranged=arrange(true);
    const {lanes,unplaced}=arranged;
    const chosen=[...lanes.left,...lanes.right].sort(order);
    const blockers=[...fixedRects,...chosen.map(bounds)];
    let markers=[];
    for(const item of unplaced)markers=packLane([...markers,{...item,...markerBox(item,width),side:'marker',opacity:1}],blockers,4)||markers;
    const open=unplaced.find(item=>item.id===openId);
    return [...chosen,...markers,...(open?[openCard(open,markers.find(item=>item.id===openId))]:[]),...placed];
  };
  const ink=(color,dark=false)=>{
    if(!/^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(color||''))return null;
    let hex=color.slice(1);if(hex.length===3)hex=[...hex].map(c=>c+c).join('');
    const [r,g,b]=[0,2,4].map(i=>parseInt(hex.slice(i,i+2),16)/255),max=Math.max(r,g,b),min=Math.min(r,g,b),d=max-min;
    let h=0;if(d)h=(max===r?(g-b)/d+(g<b?6:0):max===g?(b-r)/d+2:(r-g)/d+4)*60;
    // Preserve hue, but replace pastel luminance with a legible writing color.
    return d<.025?(dark?'#d4d8e0':'#48505c'):`hsl(${Math.round(h)} 45% ${dark?76:32}%)`;
  };
  root.HkReadingMargin={overlayLayout,connector,ink,gutter,formatNote,isLongNote,noteWidth,openPosition,viewportPlacement};
})(globalThis);
