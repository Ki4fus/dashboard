import React from 'react';
import {DndContext, DragOverlay, KeyboardSensor, PointerSensor, closestCenter, useSensor, useSensors, type DragStartEvent, type DragOverEvent, type CollisionDetection, type KeyboardCoordinateGetter} from '@dnd-kit/core';
import {SortableContext, useSortable, arrayMove, rectSortingStrategy, sortableKeyboardCoordinates, defaultAnimateLayoutChanges} from '@dnd-kit/sortable';
import {CSS} from '@dnd-kit/utilities';
import {Tooltip,Button,Modal,TextInput} from '@gravity-ui/uikit';
import {AppIcon} from './Icons';
import {MAX_CARD_TITLE_LENGTH} from './useCardTitles';
import {dashboardGroups} from './dashboardGroups';
import {cardHelp} from './cardHelp';
export type DashboardCard = {id: string; title: string; kind: 'metric' | 'panel'; content: React.ReactNode};
const chartIds = ['total-chart','currencies'];
const STORAGE_KEY = 'netting.dashboard.card-order.v5.period-deals';
const collapsibleMetrics = new Set(['total-latest','total-fx-today','total-period','total-fx-period']);
function CardContent({card,onRename}: {card: DashboardCard;onRename?:()=>void}) {
  const children = React.Children.toArray((card.content as React.ReactElement<{children:React.ReactNode}>).props.children);
  const [expanded,setExpanded]=React.useState(false);
  const bodyId=React.useId();
  const collapsible=collapsibleMetrics.has(card.id);
  const title=collapsible ? <button type="button" className="metric-toggle" aria-expanded={expanded} aria-controls={bodyId} onClick={()=>setExpanded(open=>!open)}>
    <span>{card.title}</span>
    <svg aria-hidden="true" width="16" height="16" viewBox="0 0 16 16" fill="none"><path d="m4 6 4 4 4-4" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round"/></svg>
  </button> : <span>{card.title}</span>;
  const heading = <>{title}<Tooltip content={cardHelp[card.id]} openDelay={150} placement="bottom" className="card-help-tooltip"><button type="button" className="card-help" aria-label={`How it is calculated: ${card.title}`}>?</button></Tooltip>{onRename && <button type="button" className="card-rename" aria-label={`Rename: ${card.title}`} title="Edit card name" onClick={onRename}><AppIcon name="pencil" size={15}/></button>}</>;
  return <>{card.kind==='panel' ? <h2 className="card-heading" aria-label={card.title}>{heading}</h2> : <div className="card-heading">{heading}</div>}{collapsible ? <section id={bodyId} className="metric-body" hidden={!expanded}>{children.slice(1)}</section> : children.slice(1)}</>;
}
export function normalizeOrder(saved: unknown, ids: string[]) {
  const existing = Array.isArray(saved) ? saved.filter((id): id is string => typeof id === 'string' && ids.includes(id)) : [];
  return [...new Set([...existing, ...ids])];
}
function SortableCard({card, loading,rearrange,onRename}: {card: DashboardCard; loading: boolean;rearrange:boolean;onRename:()=>void}) {
  const {attributes,listeners,setNodeRef,transform,transition,isDragging} = useSortable({id:card.id, disabled:loading || !rearrange, animateLayoutChanges: args=>defaultAnimateLayoutChanges({...args, wasDragging:true})});
  const interactive=(target:EventTarget|null)=>target instanceof Element && Boolean(target.closest('button,input,textarea,select,a,[contenteditable="true"]'));
  return <article {...(rearrange?attributes:{})} {...(rearrange?listeners:{})} onPointerDown={event=>{if(rearrange && !interactive(event.target))listeners?.onPointerDown?.(event);}} onKeyDown={event=>{if(rearrange && !interactive(event.target))listeners?.onKeyDown?.(event);}} aria-label={rearrange?`Move: ${card.title}`:undefined} ref={setNodeRef} data-card-id={card.id} aria-busy={loading} className={`dashboard-card ${card.kind} ${rearrange?'is-rearrangeable':''} ${['total-combined-today','fixed-today','total-liq-today'].includes(card.id)?'primary-metric':''} ${isDragging ? 'is-dragging' : ''} ${loading ? 'is-loading' : ''}`} style={{transform:CSS.Transform.toString(transform),transition}}>

    <div className="card-content" aria-hidden={loading || undefined}><CardContent card={card} onRename={loading?undefined:onRename}/></div>
    {loading && <div className={`card-skeleton ${card.kind}`} aria-hidden="true"><span className="skeleton-bar skeleton-title"/>{card.kind === 'metric' ? <><span className="skeleton-bar skeleton-value"/><span className="skeleton-bar skeleton-caption"/></> : <><span className="skeleton-bar skeleton-caption"/><div className="skeleton-panel"/></>}</div>}
  </article>;
}
export function DashboardGrid({cards, rearrange=false, loading = false, layoutId = 'overview',titles,onRename}: {cards: DashboardCard[]; rearrange?:boolean; loading?: boolean; layoutId?: string;titles:Record<string,string>;onRename:(id:string,title:string|null)=>void}) {
  const suffix = layoutId === 'overview' ? '' : '.' + layoutId;
  const storageKey = STORAGE_KEY + suffix;
  const [editingId,setEditingId]=React.useState<string|null>(null);
  const [draft,setDraft]=React.useState('');
  const [validation,setValidation]=React.useState('');
  const titleInput=React.useRef<HTMLInputElement>(null);
  const editingCard=cards.find(card=>card.id===editingId);
  const groupForId=(id:string)=>dashboardGroups.flatMap(group=>group.subgroups ?? [group]).find(group=>group.cards.includes(id))?.id ?? (chartIds.includes(id) ? 'charts' : 'details');
  const groupedIds=dashboardGroups.flatMap(group=>group.cards).filter(id=>cards.some(card=>card.id===id));
  const visibleCharts=chartIds.filter(id=>cards.some(card=>card.id===id));
  const details=cards.filter(card=>!groupedIds.includes(card.id) && !chartIds.includes(card.id));
  const ids = [...visibleCharts,...groupedIds,...details.map(card=>card.id)];
  const [order,setOrder] = React.useState<string[]>(()=>{
    try{
      const saved=JSON.parse(localStorage.getItem(storageKey) ?? 'null');
      if(Array.isArray(saved))return normalizeOrder(saved,ids);
      // Apply the new order only to period deals when importing older layouts.
      const importLayout=(saved:unknown)=>{
        const deals=ids.filter(id=>groupForId(id)==='period-deals');
        let index=0;
        return normalizeOrder(saved,ids).map(id=>deals.includes(id)?deals[index++]:id);
      };
      const v4=JSON.parse(localStorage.getItem('netting.dashboard.card-order.v4.charts-first'+suffix) ?? 'null');
      if(Array.isArray(v4))return importLayout(v4);
      // Reset only the two charts when importing the previous panel layout.
      const previous=JSON.parse(localStorage.getItem('netting.dashboard.card-order.v3.daily-order'+suffix) ?? 'null');
      if(Array.isArray(previous))return importLayout([...visibleCharts,...previous]);
      const legacyKey='netting.dashboard.card-order.v2.grouped'+suffix;
      let legacy=normalizeOrder(JSON.parse(localStorage.getItem(legacyKey) ?? 'null'),ids);
      for(const group of dashboardGroups.filter(group=>['today-pnl','today-liq'].includes(group.id))){
        const desired=group.cards.filter(id=>ids.includes(id));let index=0;
        legacy=legacy.map(id=>desired.includes(id)?desired[index++]:id);
      }
      return importLayout([...visibleCharts,...legacy]);
    }catch{return ids;}
  });
  const [active,setActive] = React.useState<string | null>(null);
  const [width,setWidth] = React.useState(0);
  const initial = React.useRef(order);
  const orderRef = React.useRef(order);
  // Keyboard navigation must use the same group boundary as pointer collisions.
  const groupKeyboardCoordinates:KeyboardCoordinateGetter=(event,args)=>{
    const containers=args.context.droppableContainers;
    const currentGroup=groupForId(String(args.context.active?.id));
    const scoped=new Proxy(containers,{get(target,property){
      if(property==='getEnabled')return()=>target.getEnabled().filter(item=>groupForId(String(item.id))===currentGroup);
      const value=Reflect.get(target,property,target);return typeof value==='function'?value.bind(target):value;
    }});
    return sortableKeyboardCoordinates(event,{...args,context:{...args.context,droppableContainers:scoped}});
  };
  const sensors = useSensors(useSensor(PointerSensor,{activationConstraint:{distance:6}}),useSensor(KeyboardSensor,{coordinateGetter:groupKeyboardCoordinates}));
  const normalizedOrder = normalizeOrder(order,ids);
  const visibleGroups=dashboardGroups.map(group=>({
    ...group,
    sections:(group.subgroups ?? [group]).map(section=>({
      ...section,
      cards:normalizedOrder.filter(id=>section.cards.includes(id)),
    })).filter(section=>section.cards.length>0),
  })).filter(group=>group.sections.length>0);
  const charts=normalizedOrder.filter(id=>chartIds.includes(id));
  const panelIds=normalizedOrder.filter(id=>!groupedIds.includes(id) && !chartIds.includes(id));
  const visibleOrder=[...charts,...visibleGroups.flatMap(group=>group.sections.flatMap(section=>section.cards)),...panelIds];
  const collisions:CollisionDetection=args=>closestCenter({...args,droppableContainers:args.droppableContainers.filter(container=>groupForId(String(container.id))===groupForId(String(args.active.id)))});
  const lookup = new Map(cards.map(card=>[card.id,{...card,title:titles[card.id]??card.title}]));
  const activeCard = active ? lookup.get(active) : undefined;
  function start(event: DragStartEvent) {initial.current=visibleOrder;orderRef.current=visibleOrder;setActive(String(event.active.id));setWidth(event.active.rect.current.initial?.width ?? 300);}
  function over(event: DragOverEvent) {
    if (!event.over || event.active.id === event.over.id || groupForId(String(event.active.id))!==groupForId(String(event.over.id))) return;
    const next=normalizeOrder(orderRef.current,ids);
    const from=next.indexOf(String(event.active.id));const to=next.indexOf(String(event.over.id));
    if(from<0 || to<0)return;
    orderRef.current=arrayMove(next,from,to);setOrder(orderRef.current);
  }
  function end() {const next=normalizeOrder(orderRef.current,ids);setOrder(next);setActive(null);try{localStorage.setItem(storageKey,JSON.stringify(next));}catch{/* Layout remains usable when storage is unavailable. */}}
  function cancel() {orderRef.current=initial.current;setOrder(initial.current);setActive(null);}

  function renderPanels(items:string[],className:string,label:string) {
    if(!items.length)return null;
    return <SortableContext items={items} strategy={rectSortingStrategy}>
      <section className={`dashboard-grid ${className}`} aria-label={label}>
        {items.map(id=><SortableCard key={id} card={lookup.get(id)!} loading={loading} rearrange={rearrange} onRename={()=>edit(lookup.get(id)!)}/>)}
      </section>
    </SortableContext>;
  }

  function edit(card:DashboardCard){setDraft(titles[card.id]??card.title);setValidation('');setEditingId(card.id);}
  function close(){setEditingId(null);setValidation('');}
  function save(event:React.FormEvent){event.preventDefault();const title=draft.trim();if(!title){setValidation('Enter a card name.');return;}if(title.length>MAX_CARD_TITLE_LENGTH){setValidation(`Use no more than ${MAX_CARD_TITLE_LENGTH} characters.`);return;}if(editingCard){onRename(editingCard.id,title===editingCard.title?null:title);close();}}
  return <><Modal open={Boolean(editingCard)} onOpenChange={open=>{if(!open)close();}} aria-labelledby="rename-card-title" contentClassName="rename-dialog" initialFocus={titleInput}><form onSubmit={save}><h2 id="rename-card-title">Card name</h2><TextInput size="l" label="Name" value={draft} controlRef={titleInput} controlProps={{'aria-label':'Card name',maxLength:MAX_CARD_TITLE_LENGTH}} onUpdate={value=>{setDraft(value);setValidation('');}} validationState={validation?'invalid':undefined} errorMessage={validation}/><p className="rename-caption">This name is saved on this device and used in every view.</p><div className="rename-reset"><Button type="button" view="flat" onClick={()=>{if(editingCard){onRename(editingCard.id,null);close();}}}>Restore default name</Button></div><div className="dialog-actions"><Button type="button" size="l" onClick={close}>Cancel</Button><Button size="l" view="action" type="submit">Save</Button></div></form></Modal>{rearrange && <div className="layout-hint" role="status">Arrange cards: drag a card within its group, or focus it and press Space, arrow keys, Space. Your layout is saved automatically. Select Arrange cards again to finish.</div>}<DndContext sensors={sensors} collisionDetection={collisions} onDragStart={start} onDragOver={over} onDragEnd={end} onDragCancel={cancel}>
    {renderPanels(charts, "dashboard-charts", "Charts")}
    <div className="metric-groups">{visibleGroups.map((group,index)=><section className={`metric-group metric-group--${group.id}`} data-group-id={group.id} aria-labelledby={`group-${group.id}`} key={group.id}>
      <div className="metric-group-heading"><span className="group-index" aria-hidden="true">{String(index+1).padStart(2,'0')}</span><h2 id={`group-${group.id}`}>{group.title}</h2></div>
      {group.sections.map(section=><div key={section.id} className={group.sections.length>1?'metric-subgroup':undefined} data-subgroup-id={group.subgroups?section.id:undefined}>
        {group.sections.length>1 && <h3 className="metric-subgroup-title">{section.title}</h3>}
        <SortableContext items={section.cards} strategy={rectSortingStrategy}>
          <div className={`dashboard-grid group-grid group-grid--${section.cards.length}`} role="group" aria-label={`${section.title} cards`}>
            {section.cards.map(id=><SortableCard key={id} card={lookup.get(id)!} loading={loading} rearrange={rearrange} onRename={()=>edit(lookup.get(id)!)}/>)}
          </div>
        </SortableContext>
      </div>)}
    </section>)}</div>
    {renderPanels(panelIds, "dashboard-details", "Details")}
    <DragOverlay>{activeCard ? <article className={`dashboard-card ${activeCard.kind} drag-preview`} style={{width}}><CardContent card={activeCard}/></article> : null}</DragOverlay>
  </DndContext></>;
}
