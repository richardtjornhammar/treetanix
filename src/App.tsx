import {useEffect,useMemo,useRef,useState} from 'react';
import type {PointerEvent as ReactPointerEvent} from 'react';
import {ArrowLeft,ChevronDown,ChevronRight,Download,FileSpreadsheet,FolderOpen,Plus,Search,Save,UserRound, X, AlertTriangle, GitBranch, Pencil, Trash2, CalendarDays, LayoutDashboard} from 'lucide-react';
import {parseWorkbook,makeWorkbook} from './excel';
import type {WorkItem,Update,Person,WorkbookData} from './types';
import { normalizeSeq } from './utils';

const empty:WorkbookData={items:[],updates:[],people:[],headers:[],extraHeaders:[],projectName:'Spektrumfrågor'};
const val=(s:string)=>s||'—';
const splitRelated=(value:string)=>value.split(/[;,]/).map(x=>x.trim()).filter(Boolean);
const relatedSlots=(value:string)=>value?value.split(/[;,]/).map(x=>x.trim()):[''];
const joinRelated=(values:string[])=>[...new Set(values.map(x=>x.trim()).filter(Boolean))].join('; ');
const joinRelatedSlots=(values:string[])=>values.map(x=>x.trim()).join('; ');
const parseISODate=(value:string)=>{if(!/^\d{4}-\d{2}-\d{2}$/.test(value||''))return null;const [y,m,d]=value.split('-').map(Number);const date=new Date(Date.UTC(y,m-1,d));return date.getUTCFullYear()===y&&date.getUTCMonth()===m-1&&date.getUTCDate()===d?date:null;};
const dateOrdinal=(value:string)=>{const date=parseISODate(value);return date?Math.floor(date.getTime()/86400000):null;};
const monthKey=(date:Date)=>`${date.getUTCFullYear()}-${String(date.getUTCMonth()+1).padStart(2,'0')}`;
const validColor=(c:string)=>/^#[0-9a-f]{6}$/i.test(c||'')?c:'';
const colorText=(hex:string)=>{const m=hex.match(/^#([0-9a-f]{6})$/i);if(!m)return '#fff';const n=parseInt(m[1],16),r=n>>16,g=(n>>8)&255,b=n&255;return (0.2126*r+0.7152*g+0.0722*b)>155?'#18212f':'#fff';};
const priorityClass=(p:string)=>{const v=p.toLocaleLowerCase('sv');return v.includes('kritisk')?'critical':v.includes('hög')?'high':v.includes('medel')?'medium':v.includes('låg')?'low':v.includes('vilande')?'dormant':'';};
function App(){
 const [data,setData]=useState<WorkbookData>(empty),[fileName,setFileName]=useState('example.xlsx');
 const [projectName,setProjectName]=useState('Spektrumfrågor'),[closePrompt,setClosePrompt]=useState(false),[projectPrompt,setProjectPrompt]=useState(false),[newProjectName,setNewProjectName]=useState('');
 const [fieldPrompt,setFieldPrompt]=useState(false),[newFieldName,setNewFieldName]=useState('');
 const [loaded,setLoaded]=useState(false),[error,setError]=useState(''),[query,setQuery]=useState('');
 const [selected,setSelected]=useState<string|null>(null),[mode,setMode]=useState<'tree'|'search'>('tree');
 const [workspaceView,setWorkspaceView]=useState<'hierarchy'|'gantt'|'treemap'|'people'>('hierarchy');
 const [personDraft,setPersonDraft]=useState<Person|null>(null);
 const [personOriginalName,setPersonOriginalName]=useState('');
 const [peopleSearch,setPeopleSearch]=useState('');
 const [edit,setEdit]=useState(false),[draft,setDraft]=useState<WorkItem|null>(null);
 const [addingUpdate,setAddingUpdate]=useState(false),[updateText,setUpdateText]=useState(''),[updateType,setUpdateType]=useState('Uppdatering'),[updateDate,setUpdateDate]=useState(new Date().toISOString().slice(0,10)),[updateAuthor,setUpdateAuthor]=useState('');
 const [editingComment,setEditingComment]=useState<Update|null>(null),[commentDraft,setCommentDraft]=useState<Update|null>(null);
 const [collapsed,setCollapsed]=useState<Set<string>>(new Set()),[dirty,setDirty]=useState(false);
 const inputRef=useRef<HTMLInputElement>(null);
 const ganttDragRef=useRef<{seq:string;mode:'move'|'start'|'end';startX:number;trackWidth:number;totalDays:number;originalStart:string;originalEnd:string}|null>(null);
 const suppressGanttClickRef=useRef(false);
 const beginGanttDrag=(event:ReactPointerEvent<HTMLElement>,item:WorkItem,mode:'move'|'start'|'end')=>{
  if(event.button!==0)return;
  const track=event.currentTarget.closest('.gantt-track') as HTMLElement|null;if(!track)return;
  event.preventDefault();event.stopPropagation();
  const rect=track.getBoundingClientRect();
  const drag={seq:item.seq,mode,startX:event.clientX,trackWidth:rect.width,totalDays:ganttTotalDays,originalStart:item.startDate||'',originalEnd:item.endDate||''};
  ganttDragRef.current=drag;
  const move=(e:PointerEvent)=>{
   const delta=Math.round((e.clientX-drag.startX)/Math.max(1,drag.trackWidth)*drag.totalDays);if(!delta)return;
   const ordinal=(v:string)=>dateOrdinal(v);
   const iso=(n:number)=>new Date(n*86400000).toISOString().slice(0,10);
   const s=ordinal(drag.originalStart),en=ordinal(drag.originalEnd);let start=drag.originalStart,end=drag.originalEnd;
   if(mode==='move'){if(s!==null&&en!==null){start=iso(s+delta);end=iso(en+delta);}else if(s!==null)start=iso(s+delta);else if(en!==null)end=iso(en+delta);}
   else if(mode==='start'){if(s===null)return;const n=s+delta;if(en!==null&&n>en)return;start=iso(n);}
   else {if(en===null)return;const n=en+delta;if(s!==null&&n<s)return;end=iso(n);}
   if(start===drag.originalStart&&end===drag.originalEnd)return;
   suppressGanttClickRef.current=true;
   setData(d=>({...d,items:d.items.map(x=>x.seq===drag.seq?{...x,startDate:start,endDate:end,fields:{...x.fields,Startdatum:start,Slutdatum:end}}:x)}));setDirty(true);
  };
  const up=()=>{window.removeEventListener('pointermove',move);window.removeEventListener('pointerup',up);ganttDragRef.current=null;window.setTimeout(()=>{suppressGanttClickRef.current=false;},0);};
  window.addEventListener('pointermove',move);window.addEventListener('pointerup',up,{once:true});
 };

 useEffect(()=>{fetch('/example.xlsx').then(r=>r.arrayBuffer()).then(b=>{const d=parseWorkbook(b);setData(d);setProjectName(d.projectName||'Spektrumfrågor');setLoaded(true);}).catch(()=>setError('Kunde inte läsa exempelarbetsboken. Använd Öppna Excel för att välja en fil.'));},[]);
 const itemMap=useMemo(()=>new Map(data.items.map(i=>[i.seq,i])),[data.items]);
 const children=useMemo(()=>{const m=new Map<string,WorkItem[]>();data.items.forEach(i=>{const k=i.parent||'';m.set(k,[...(m.get(k)||[]),i]);});return m;},[data.items]);
 const roots=children.get('')||[];
 const updatesBy=useMemo(()=>{const m=new Map<string,Update[]>();data.updates.forEach(u=>m.set(u.seq,[...(m.get(u.seq)||[]),u]));return m;},[data.updates]);
 const descendants=(seq:string):WorkItem[]=>{const out:WorkItem[]=[];const seen=new Set<string>([seq]);const walk=(id:string)=>{(children.get(id)||[]).forEach(c=>{if(seen.has(c.seq))return;seen.add(c.seq);out.push(c);walk(c.seq);});};walk(seq);return out;};
 const matches=useMemo(()=>{const q=query.trim().toLocaleLowerCase('sv');if(!q)return[];return data.items.filter(i=>[i.seq,i.title,i.description,i.priority,i.status,i.area,i.owner,i.deputyOwners,i.tags,i.comment,...Object.entries(i.fields).filter(([k])=>!k.toLocaleLowerCase('sv').includes('relater')).map(([,v])=>v),...(updatesBy.get(i.seq)||[]).map(u=>u.information)].join(' ').toLocaleLowerCase('sv').includes(q));},[query,data.items,updatesBy]);
 const allUpdatesFor=(seq:string)=>[...(updatesBy.get(seq)||[]),...descendants(seq).flatMap(d=>updatesBy.get(d.seq)||[])];
 const openFile=async(f:File)=>{try{const d=parseWorkbook(await f.arrayBuffer());setData(d);setProjectName(d.projectName||'Spektrumfrågor');setFileName(f.name);setLoaded(true);setDirty(false);setError('');setSelected(null);setMode('tree');setWorkspaceView('hierarchy');setQuery('');}catch(e){setError(e instanceof Error?e.message:'Kunde inte läsa Excel-filen.');}};
 const save=()=>{const b=makeWorkbook({...data,people:peopleDirectory});const blob=new Blob([b],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});const url=URL.createObjectURL(blob);const a=document.createElement('a');const timestamp=new Date().toISOString().replace(/[-:]/g,'').replace(/\.\d{3}Z$/,'Z').replace('T','_').replace('Z','');a.href=url;a.download=`${fileName.replace(/\.xlsx?$/i,'')}_update_${timestamp}.xlsx`;a.click();window.setTimeout(()=>URL.revokeObjectURL(url),1000);setDirty(false);};
 const closeProject=()=>{setData(empty);setFileName('');setProjectName('');setLoaded(false);setDirty(false);setSelected(null);setQuery('');setMode('tree');setWorkspaceView('hierarchy');setError('');setClosePrompt(false);};
 const requestCloseProject=()=>{if(!loaded)return;if(dirty)setClosePrompt(true);else closeProject();};
 const createProject=()=>{const name=newProjectName.trim();if(!name)return;setData({...empty,projectName:name,headers:['Sekvensnummer','Förälders sekvensnummer','Sakfråga','Beskrivning','Kommentar','Prio','Status','Sakområde','Huvudansvarig','Delansvariga','Värdeintervall','Startdatum','Slutdatum','Ståndpunkt/inriktning','Ansvariga grupper','Taggar','Relaterat sekvensnummer']});setProjectName(name);setFileName(name.replace(/[^a-z0-9åäö_-]+/gi,'_')+'.xlsx');setLoaded(true);setDirty(true);setSelected(null);setQuery('');setMode('tree');setWorkspaceView('hierarchy');setCollapsed(new Set());setError('');setProjectPrompt(false);setNewProjectName('');};
 const updateItem = (item: WorkItem) => {
   const oldSeq = data.items.find(x => x.seq === item.seq)?.seq ?? item.seq;
   const newSeq = normalizeSeq(item.seq);
   if (!newSeq) {
     setError('Sekvensnummer måste innehålla ett heltal.');
     return;
   }
   // Kontrollera unikhet mot alla andra poster
   if (data.items.some(x => x.seq !== oldSeq && normalizeSeq(x.seq) === newSeq)) {
     setError(`Sekvensnummer ${newSeq} används redan.`);
     return;
   }
   if(item.startDate&&item.endDate&&item.startDate>item.endDate){setError('Slutdatum kan inte ligga före startdatum.');return;}
   const seqChanged = newSeq !== oldSeq;
   const fields = { ...item.fields };
   const sync = (needle: string, value: string) => {
     const h = data.headers.find(x => x.toLocaleLowerCase('sv').replace(/[^a-zåäö0-9]/g, '') === needle.replace(/[^a-zåäö0-9]/g, ''));
     if (h) fields[h] = value;
   };
     sync('sekvensnummer', newSeq);
     sync('förälders sekvensnummer', item.parent);
     sync('sakfråga', item.title);
     sync('beskrivning sakfråga', item.description);
     sync('prio', item.priority);
     sync('status', item.status);
     sync('sakområde', item.area);
     sync('huvudansvarig', item.owner);
     sync('delansvariga', item.deputyOwners);
     sync('taggar', item.tags);
     sync('relaterat sekvensnummer', joinRelated(splitRelated(item.relatedSeq)));
     sync('kommentar', item.comment);
     sync('startdatum', item.startDate||'');
     sync('slutdatum', item.endDate||'');
     sync('färg', item.color||'');
     fields['Startdatum']=item.startDate||'';
     fields['Slutdatum']=item.endDate||'';
     fields['Färg']=item.color||'';
     const saved = { ...item, seq: newSeq, relatedSeq: joinRelated(splitRelated(item.relatedSeq)), fields };

     setData(d => {
       let items = d.items.some(x => x.seq === oldSeq)
       ? d.items.map(x => x.seq === oldSeq ? saved : x)
       : [...d.items, saved];
       let updates = d.updates;
       if (seqChanged) {
         // Uppdatera barnens parent
         items = items.map(x => x.parent === oldSeq ? { ...x, parent: newSeq, fields: { ...x.fields, ...(Object.fromEntries(Object.entries(x.fields).filter(([k]) => k.toLocaleLowerCase('sv').includes('förälders sekvensnummer')).map(([k]) => [k, newSeq]))) } } : x);
         // Uppdatera relaterade sekvensnummer som pekar på det gamla numret
         items = items.map(x => { const links=splitRelated(x.relatedSeq).map(seq=>seq===oldSeq?newSeq:seq); const relatedSeq=joinRelated(links); return relatedSeq!==x.relatedSeq?{...x,relatedSeq,fields:{...x.fields,...Object.fromEntries(Object.entries(x.fields).filter(([k])=>k.toLocaleLowerCase('sv').replace(/[^a-zåäö0-9]/g,'').includes('relateratsekvensnummer')).map(([k])=>[k,relatedSeq]))}}:x; });
         // Uppdatera uppdateringarnas seq
         updates = updates.map(u => u.seq === oldSeq ? { ...u, seq: newSeq } : u);
       }
       return { ...d, items, updates };
     });
     setDirty(true);
     setSelected(newSeq);
     setEdit(false);
     setDraft(null);
     setError('');
 };
 const addUpdate=()=>{if(!selected||!updateText.trim())return;setData(d=>({...d,updates:[...d.updates,{seq:selected,date:updateDate,type:updateType,information:updateText.trim(),author:updateAuthor,id:`new-${Date.now()}`}]}));setDirty(true);setAddingUpdate(false);setUpdateText('');};
 const saveComment=()=>{if(!commentDraft||!commentDraft.information.trim())return;setData(d=>({...d,updates:d.updates.map(u=>u.id===commentDraft.id?{...commentDraft,information:commentDraft.information.trim()}:u)}));setDirty(true);setEditingComment(null);setCommentDraft(null);};
 const deleteComment=(u:Update)=>{if(!window.confirm('Ta bort kommentaren? Åtgärden kan inte ångras.'))return;setData(d=>({...d,updates:d.updates.filter(x=>x.id!==u.id)}));setDirty(true);};
 const deleteItem=(item:WorkItem)=>{
   const branch=[item,...descendants(item.seq)];
   const ids=new Set(branch.map(x=>x.seq));
   const message=branch.length>1
     ? `Ta bort ”${item.title||item.seq}” och dess ${branch.length-1} underliggande kort?\n\nAlla uppdateringar och kommentarer kopplade till dessa ${branch.length} kort tas också bort. Åtgärden kan inte ångras.`
     : `Ta bort ”${item.title||item.seq}”?\n\nTillhörande uppdateringar och kommentarer tas också bort. Åtgärden kan inte ångras.`;
   if(!window.confirm(message))return;
   setData(d=>({...d,items:d.items.filter(x=>!ids.has(x.seq)).map(x=>{const relatedSeq=joinRelated(splitRelated(x.relatedSeq).filter(seq=>!ids.has(seq)));return relatedSeq!==x.relatedSeq?{...x,relatedSeq,fields:{...x.fields,...Object.fromEntries(Object.entries(x.fields).filter(([k])=>k.toLocaleLowerCase('sv').replace(/[^a-zåäö0-9]/g,'').includes('relateratsekvensnummer')).map(([k])=>[k,relatedSeq]))}}:x;}),updates:d.updates.filter(u=>!ids.has(u.seq))}));
   setCollapsed(s=>{const n=new Set(s);ids.forEach(id=>n.delete(id));return n;});
   setSelected(null);setEdit(false);setDraft(null);setAddingUpdate(false);setDirty(true);
 };
 const addCustomField=()=>{const name=newFieldName.trim();if(!name)return;if(data.headers.some(h=>h.toLocaleLowerCase('sv')===name.toLocaleLowerCase('sv'))){setError(`Fältet ”${name}” finns redan.`);return;}setData(d=>({...d,headers:[...d.headers,name],extraHeaders:[...d.extraHeaders,name],items:d.items.map(i=>({...i,fields:{...i.fields,[name]:''}}))}));setDraft(d=>d?{...d,fields:{...d.fields,[name]:''}}:d);setDirty(true);setFieldPrompt(false);setNewFieldName('');setError('');};
 const newItem = () => {
   const used = new Set(data.items.map(i => normalizeSeq(i.seq)).filter(Boolean));
   let candidate = 1;
   while (used.has(String(candidate))) candidate++;
   const seq = String(candidate);
   const item: WorkItem = {
     seq, parent: '', title: 'Ny sakfråga', description: '', priority: 'Medel',
     status: 'Ej påbörjad', area: '', owner: '', deputyOwners: '', tags: '',
     comment: '', relatedSeq: '', startDate:'', endDate:'', color:'',
     fields: Object.fromEntries(data.headers.map(h => [h, '']))
   };
   const seqHeader = data.headers.find(h => h.toLocaleLowerCase('sv').includes('sekvensnummer'));
   if (seqHeader) item.fields[seqHeader] = seq;
   setData(d => ({ ...d, items: [...d.items, item] }));
   setDraft(item);
   setSelected(seq);
   setEdit(true);
   setDirty(true);
 };
 const toggle=(seq:string)=>setCollapsed(s=>{const n=new Set(s);n.has(seq)?n.delete(seq):n.add(seq);return n;});
 const back=()=>{if(edit){setEdit(false);setDraft(null);return;}setSelected(null);if(mode==='search')setQuery('');setMode('tree');};
 const beginEdit=(item:WorkItem)=>{setDraft({...item});setEdit(true);};
 const rootsForSearch=matches;
 const card=(item:WorkItem,small=false)=><button key={item.seq} className={`node-card ${selected===item.seq?'selected':''}`} onClick={()=>{setSelected(item.seq);setMode(query.trim()?'search':'tree');}} title={item.title}>
   <span className="card-title">{item.title||`Sakfråga ${item.seq}`}</span>
   <span className="card-meta"><span className={`priority-dot ${priorityClass(item.priority)}`}/><span>{item.seq}</span>{item.status&&<span className="status">{item.status}</span>}</span>
   {small&&<span className="search-snippet">{item.area} · {item.owner}</span>}
  </button>;
  const renderTree=(node:WorkItem,depth:number,visited:Set<string>):React.ReactNode=>{
    if(visited.has(node.seq))return <div className="tree-error">Cirkulär relation: {node.seq}</div>;
    const next=new Set(visited);next.add(node.seq);const kids=children.get(node.seq)||[];
    return <div className="tree-node" key={node.seq}><div className="tree-node-row"><div className="node-with-toggle">{kids.length>0?<button className="tiny-toggle" onClick={()=>toggle(node.seq)} aria-label="Visa/dölj barn">{collapsed.has(node.seq)?<ChevronRight size={14}/>:<ChevronDown size={14}/>}</button>:<span className="toggle-spacer"/>}{card(node)}</div>{kids.length>0&&!collapsed.has(node.seq)&&<div className="children">{kids.map(k=>renderTree(k,depth+1,next))}</div>}</div></div>;
  };
 const renderExpanded=(node:WorkItem,visited=new Set<string>()):React.ReactNode=>{if(visited.has(node.seq))return null;const next=new Set(visited);next.add(node.seq);return <div className="expanded-node" key={node.seq}><div className="expanded-node-card">{card(node,true)}<div className="expanded-node-info">{Object.entries(node.fields).filter(([k,v])=>k&&v&&!k.toLocaleLowerCase('sv').includes('relater')).map(([k,v]:[string,string])=><div key={k}><b>{k}</b><span>{v}</span></div>)}{node.tags&&<div><b>Taggar</b><span>{node.tags}</span></div>}</div></div>{(children.get(node.seq)||[]).length>0&&<div className="expanded-children">{(children.get(node.seq)||[]).map(c=>renderExpanded(c,next))}</div>}</div>;};
 const selectedItem=selected?itemMap.get(selected):undefined;
 const frequencyHeader=data.headers.find(h=>h.toLocaleLowerCase('sv').includes('värdeintervall'))||'Värdeintervall';
 const ancestors=(seq:string)=>{const out:string[]=[];let current=itemMap.get(seq);const seen=new Set<string>([seq]);while(current?.parent&&itemMap.has(current.parent)&&!seen.has(current.parent)){out.push(current.parent);seen.add(current.parent);current=itemMap.get(current.parent);}return out;};
 const allowedRelated=(item:WorkItem)=>{const blocked=new Set<string>([item.seq]);let parent=item.parent;while(parent&&itemMap.has(parent)&&!blocked.has(parent)){blocked.add(parent);parent=itemMap.get(parent)!.parent;}return data.items.filter(x=>!blocked.has(x.seq));};
 const treeRootOf=(item:WorkItem)=>{let current=item;const seen=new Set<string>([current.seq]);while(current.parent&&itemMap.has(current.parent)&&!seen.has(current.parent)){seen.add(current.parent);current=itemMap.get(current.parent)!;}return current;};
 const selectedRelatedItems=selectedItem?splitRelated(selectedItem.relatedSeq).map(seq=>itemMap.get(seq)).filter((x):x is WorkItem=>Boolean(x)):[];
 const incomingRelated=selectedItem?data.items.filter(x=>x.seq!==selectedItem.seq&&splitRelated(x.relatedSeq).includes(selectedItem.seq)):[];
 const relatedCandidates=[...selectedRelatedItems,...incomingRelated];
 const relatedTrees=[...new Map(relatedCandidates.map(x=>{const root=treeRootOf(x);return [root.seq,root] as const;})).values()];
 const orphaned=data.items.filter(i=>i.parent&&!itemMap.has(i.parent));
 const cycleCount=data.items.filter(i=>i.parent===i.seq).length;
 const field=(label:string,value:string)=><div className="detail-field"><label>{label}</label><div>{value||'—'}</div></div>;
 const ganttItems=useMemo(()=>data.items,[data.items]);
 const datedOrdinals=ganttItems.flatMap(i=>[dateOrdinal(i.startDate),dateOrdinal(i.endDate)]).filter((n):n is number=>n!==null);
 const ganttStart=datedOrdinals.length?new Date(datedOrdinals.reduce((a,b)=>Math.min(a,b),Infinity)*86400000):new Date(Date.UTC(new Date().getUTCFullYear(),new Date().getUTCMonth(),1));
 const ganttEnd=datedOrdinals.length?new Date(datedOrdinals.reduce((a,b)=>Math.max(a,b),-Infinity)*86400000):new Date(Date.UTC(ganttStart.getUTCFullYear(),ganttStart.getUTCMonth()+5,1));
 const ganttStartMonth=new Date(Date.UTC(ganttStart.getUTCFullYear(),ganttStart.getUTCMonth(),1));
 const ganttEndMonth=new Date(Date.UTC(ganttEnd.getUTCFullYear(),ganttEnd.getUTCMonth()+1,1));
 const ganttMonths:Date[]=[]; for(let d=new Date(ganttStartMonth);d<ganttEndMonth;d=new Date(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,1)))ganttMonths.push(d);
 const ganttTotalDays=Math.max(1,(ganttEndMonth.getTime()-ganttStartMonth.getTime())/86400000);
 const ganttRowsFor=(root:WorkItem)=>{const all=descendants(root.seq);const originalOrder=new Map<string,number>(all.map((item,index)=>[item.seq,index] as const));const depthOf=(item:WorkItem)=>ancestors(item.seq).length;return [{item:root,depth:0,isRoot:true},...all.sort((a,b)=>{const ad=dateOrdinal(a.startDate)??dateOrdinal(a.endDate),bd=dateOrdinal(b.startDate)??dateOrdinal(b.endDate);if(ad===null&&bd!==null)return 1;if(ad!==null&&bd===null)return -1;if(ad!==null&&bd!==null&&ad!==bd)return ad-bd;return (originalOrder.get(a.seq)??0)-(originalOrder.get(b.seq)??0);}).map(item=>({item,depth:depthOf(item),isRoot:false}))];};
 const ganttGeometry=(item:WorkItem)=>{const start=dateOrdinal(item.startDate),end=dateOrdinal(item.endDate);if(start===null&&end===null)return null;const point=start??end!;const left=((point-dateOrdinal(`${ganttStartMonth.getUTCFullYear()}-${String(ganttStartMonth.getUTCMonth()+1).padStart(2,'0')}-01`)!)/ganttTotalDays)*100; if(start!==null&&end!==null&&end>=start){const width=((end-start+1)/ganttTotalDays)*100;return {left,width:Math.max(width,0.25),milestone:false,invalid:false};}return {left,width:0,milestone:true,invalid:start!==null&&end!==null&&end<start};};
 const openGanttItem=(item:WorkItem)=>{setSelected(item.seq);setMode('tree');};

 const durationDays=(item:WorkItem)=>{
  const a=dateOrdinal(item.startDate),b=dateOrdinal(item.endDate);
  if(a===null&&b===null)return null;
  if(a!==null&&b!==null)return Math.max(1,Math.abs(b-a)+1);
  return 1;
 };
 const treemapModel=useMemo(()=>{
  const byParent=new Map<string,WorkItem[]>();
  data.items.forEach(item=>byParent.set(item.parent||'', [...(byParent.get(item.parent||'')||[]),item]));
  const duration=new Map<string,number>();
  byParent.forEach(siblings=>{
   const known=siblings.map(durationDays).filter((n):n is number=>n!==null);
   const fallback=known.length?Math.min(...known):1;
   siblings.forEach(item=>duration.set(item.seq,durationDays(item)??fallback));
  });
  const build=(item:WorkItem,depth:number,seen:Set<string>):any=>{
   if(seen.has(item.seq))return null;
   const next=new Set(seen);next.add(item.seq);
   const kids=(byParent.get(item.seq)||[]).map(child=>build(child,depth+1,next)).filter(Boolean);
   const own=duration.get(item.seq)||1;
   // Compress leaf durations for visual area allocation. Keep actual days
   // separately for labels/tooltips so the transformation does not hide data.
   const areaWeight=Math.max(0.30,Math.log10(1+own));
   // A parent with children is a container; its dates may express a deadline,
   // but are not added as extra work on top of the children's time.
   const totalDays=kids.length?kids.reduce((sum:number,child:any)=>sum+child.totalDays,0):own;
   const areaTotal=kids.length?kids.reduce((sum:number,child:any)=>sum+child.areaTotal,0):areaWeight;
   const maxDepth=kids.length?1+Math.max(...kids.map((child:any)=>child.maxDepth)):0;
   return {item,depth,own,totalDays,areaWeight,areaTotal,maxDepth,children:kids};
  };
  return (byParent.get('')||[]).map(root=>build(root,0,new Set())).filter(Boolean);
 },[data.items]);
 const renderTreemapNode=(node:any,depth=0):React.ReactNode=>{
  const custom=validColor(node.item.color);
  const ownStyle=custom?{backgroundColor:custom,color:colorText(custom)}:{};
  if(node.children.length){
   return <div className={`treemap-node treemap-branch ${depth%2===0?'treemap-horizontal':'treemap-vertical'}`} key={node.item.seq} style={{flexGrow:node.areaTotal,flexBasis:0}} title={`${node.item.title||node.item.seq} · ${node.totalDays} dagar summerat från löven`}>
    <div className="treemap-branch-label" style={ownStyle} onClick={()=>openGanttItem(node.item)} role="button" tabIndex={0} onKeyDown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();openGanttItem(node.item);}}}>
     <span>{node.item.title||`Sakfråga ${node.item.seq}`}</span><small>{node.item.seq} · {node.total} d i underarbete{node.item.endDate?` · deadline ${node.item.endDate}`:''}</small>
    </div>
    <div className={`treemap-children ${depth%2===0?'children-row':'children-column'}`}>{node.children.map((child:any)=>renderTreemapNode(child,depth+1))}</div>
   </div>;
  }
  return <div className="treemap-node treemap-leaf" key={node.item.seq} style={{flexGrow:node.areaWeight,flexBasis:0}} title={`${node.item.title||node.item.seq} · ${node.own} dagar`}>
   <div className={`treemap-self ${priorityClass(node.item.priority)}`} style={ownStyle} onClick={()=>openGanttItem(node.item)} role="button" tabIndex={0} onKeyDown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();openGanttItem(node.item);}}}>
    <span className="treemap-title">{node.item.title||`Sakfråga ${node.item.seq}`}</span><span className="treemap-meta">{node.item.seq} · {node.own} d{node.item.startDate||node.item.endDate?'':' · uppskattad'}</span>
   </div>
  </div>;
 };


 const splitPeople=(value:string)=>value.split(/[;|\n]+/).map(x=>x.trim()).filter(Boolean);
 const personKey=(value:string)=>value.trim().toLocaleLowerCase('sv');
 const peopleDirectory=useMemo(()=>{
  const map=new Map<string,Person>();
  data.people.forEach((p,i)=>{const k=personKey(p.name);if(k)map.set(k,{id:p.id||`person-${i+1}`,name:p.name,area:p.area||'',email:p.email||'',contact:p.contact||p.email||'',imageUrl:p.imageUrl||'',role:p.role||'',organization:p.organization||'',phone:p.phone||'',notes:p.notes||''});});
  data.items.forEach(item=>[...splitPeople(item.owner),...splitPeople(item.deputyOwners)].forEach(name=>{const k=personKey(name);if(!map.has(k))map.set(k,{id:`person-${name.toLocaleLowerCase('sv').replace(/[^a-zåäö0-9]+/g,'-')}`,name,area:'',email:'',contact:'',imageUrl:'',role:'',organization:'',phone:'',notes:''});}));
  return [...map.values()].sort((a,b)=>a.name.localeCompare(b.name,'sv'));
 },[data.people,data.items]);
 const plannedDays=(item:WorkItem)=>{
  const start=parseISODate(item.startDate),end=parseISODate(item.endDate);if(!start&&!end)return 0;
  const a=start?new Date(start):new Date(end!),b=end?new Date(end):new Date(start!);let count=0;
  for(let d=new Date(a);d<=b;d.setUTCDate(d.getUTCDate()+1)){const day=d.getUTCDay();if(day!==0&&day!==6)count++;}
  return count;
 };
 const personStats=(person:Person)=>{
  const key=personKey(person.name);const mainItems=data.items.filter(i=>splitPeople(i.owner).some(n=>personKey(n)===key));
  const deputyItems=data.items.filter(i=>!splitPeople(i.owner).some(n=>personKey(n)===key)&&splitPeople(i.deputyOwners).some(n=>personKey(n)===key));
  const involved=data.items.filter(i=>splitPeople(i.owner).concat(splitPeople(i.deputyOwners)).some(n=>personKey(n)===key));
  const partners=new Map<string,string>();involved.forEach(i=>splitPeople(i.owner).concat(splitPeople(i.deputyOwners)).forEach(n=>{if(personKey(n)!==key&&!partners.has(personKey(n)))partners.set(personKey(n),n);}));
  const top=[...mainItems].sort((a,b)=>plannedDays(b)-plannedDays(a)||a.title.localeCompare(b.title,'sv')).slice(0,3);
  return {mainItems,deputyItems,mainDays:mainItems.reduce((n,i)=>n+plannedDays(i),0),deputyDays:deputyItems.reduce((n,i)=>n+plannedDays(i),0),partners:[...partners.values()].sort((a,b)=>a.localeCompare(b,'sv')),top};
 };
 const savePerson=()=>{
  if(!personDraft?.name.trim())return;const oldName=personOriginalName||personDraft.name;const next={...personDraft,name:personDraft.name.trim(),contact:personDraft.contact.trim()};
  setData(d=>({...d,people:[...d.people.filter(p=>personKey(p.name)!==personKey(next.name)&&p.id!==next.id),next],items:d.items.map(item=>{
   const replace=(value:string)=>splitPeople(value).map(n=>personKey(n)===personKey(oldName)?next.name:n).join('; ');
   return {...item,owner:replace(item.owner),deputyOwners:replace(item.deputyOwners)};
  })}));setDirty(true);setPersonDraft(null);setPersonOriginalName('');
 };
 const peopleFiltered=peopleDirectory.filter(p=>[p.name,p.contact,p.email,p.role,p.organization,p.area].join(' ').toLocaleLowerCase('sv').includes(peopleSearch.toLocaleLowerCase('sv')));
 const maxPersonMetrics=[0,1,2,3,4].map(index=>Math.max(1,...peopleDirectory.map(p=>{const st=personStats(p);return [st.mainItems.length,st.deputyItems.length,st.mainDays,st.deputyDays,st.partners.length][index];})));


 return <div className="app-shell">
  <header className="topbar"><div className="brand"><div className="brand-icon"><GitBranch size={20}/></div><div><strong>Treetanix</strong><span>Projektutforskaren</span></div></div><div className="toolbar"><button className="secondary" onClick={()=>inputRef.current?.click()}><FolderOpen size={16}/> Öppna Excel</button><input ref={inputRef} type="file" accept=".xlsx,.xls" hidden onChange={e=>{const f=e.target.files?.[0];if(f)openFile(f);e.currentTarget.value='';}}/><button className="secondary" onClick={()=>{setNewProjectName("");setProjectPrompt(true);}}><Plus size={16}/> Nytt projekt</button><button className="secondary" onClick={requestCloseProject} disabled={!loaded}><X size={15}/> Stäng projekt</button><button className="primary" onClick={save} disabled={!loaded}><Save size={16}/> Spara Excel{dirty?' *':''}</button></div></header>
  <main>
   <section className="page-heading"><div><div className="eyebrow">PROJEKTÖVERSIKT</div><h1>{projectName||"Inget projekt öppet"}</h1><p>Projekt i Treetanix · Utforska sakfrågor, ansvar och uppdateringar.</p></div><div className="file-indicator"><FileSpreadsheet size={17}/><span>{fileName}</span><i className={dirty?'unsaved':''}/></div></section>
   {error&&<div className="alert"><AlertTriangle size={17}/>{error}</div>}
   <section className="project-actions"><div className="project-label"><span className="eyebrow">AKTIVT PROJEKT</span><strong>{projectName||"Inget projekt öppet"}</strong></div><div className="project-buttons"><button className="secondary" onClick={newItem} disabled={!loaded}><Plus size={16}/> Lägg till sakfråga</button></div></section><section className="controls"><div className="searchbox"><Search size={18}/><input value={query} onChange={e=>{setQuery(e.target.value);if(e.target.value.trim())setMode('search');else setMode('tree');setSelected(null);}} placeholder="Sök i titel, beskrivning, kommentarer, taggar och ansvariga…"/>{query&&<button onClick={()=>{setQuery('');setMode('tree');}}><X size={16}/></button>}</div><div className="counts"><b>{data.items.length}</b> sakfrågor <span>·</span> <b>{data.updates.length}</b> uppdateringar</div></section>
   {!loaded?<div className="empty-state">Läser in exempelarbetsboken…</div>:mode==='search'&&query.trim()?<section className="search-results"><div className="section-title"><div><h2>Sökresultat</h2><p>{matches.length} träffar för ”{query}”</p></div><button className="text-button" onClick={()=>{setQuery('');setMode('tree');}}>Tillbaka till hierarkin</button></div>{matches.length?<div className="result-grid">{matches.map(i=>card(i,true))}</div>:<div className="empty-state">Inga sakfrågor matchade sökningen.</div>}</section>:<section className="workspace">
    <div className="view-tabs" role="tablist" aria-label="Projektvy">
      <button role="tab" aria-selected={workspaceView==='hierarchy'} className={workspaceView==='hierarchy'?'view-tab active':'view-tab'} onClick={()=>setWorkspaceView('hierarchy')}><GitBranch size={16}/> Hierarki</button>
      <button role="tab" aria-selected={workspaceView==='gantt'} className={workspaceView==='gantt'?'view-tab active':'view-tab'} onClick={()=>setWorkspaceView('gantt')}><CalendarDays size={16}/> Gantt</button>
      <button role="tab" aria-selected={workspaceView==='treemap'} className={workspaceView==='treemap'?'view-tab active':'view-tab'} onClick={()=>setWorkspaceView('treemap')}><LayoutDashboard size={16}/> Treemap</button>
      <button role="tab" aria-selected={workspaceView==='people'} className={workspaceView==='people'?'view-tab active':'view-tab'} onClick={()=>setWorkspaceView('people')}><UserRound size={16}/> Personer</button>
    </div>
    {workspaceView==='hierarchy'?<>
      <div className="section-title"><div><h2>Hierarki</h2><p>Djupet går från vänster till höger. Välj ett kort för att visa detaljer och underliggande arbete.</p></div><div className="legend"><span><i className="priority-dot critical"/> Kritisk</span><span><i className="priority-dot high"/> Hög</span><span><i className="priority-dot medium"/> Medel</span><span><i className="priority-dot low"/> Låg</span><span><i className="priority-dot dormant"/> Vilande</span></div></div>
      <div className="tree-canvas">{roots.length?roots.map(r=>renderTree(r,0,new Set())):<div className="empty-state">Inga rotobjekt. Kontrollera förälders sekvensnummer eller skapa en ny sakfråga.</div>}</div>
    </>:workspaceView==='gantt'?<>
      <div className="section-title"><div><h2>Tidsplan</h2><p>Varje rotobjekt har en egen grupp. Underliggande sakfrågor sorteras kronologiskt inom gruppen. Dra ett block för att flytta det eller dra i kanterna för att ändra datum.</p></div><div className="legend"><span><i className="priority-dot critical"/> Kritisk</span><span><i className="priority-dot high"/> Hög</span><span><i className="priority-dot medium"/> Medel</span><span><i className="priority-dot low"/> Låg</span><span><i className="priority-dot dormant"/> Vilande</span></div></div>
      {!datedOrdinals.length&&<div className="gantt-notice"><CalendarDays size={16}/> Inga datum är angivna ännu. Redigera en sakfråga och ange startdatum och/eller slutdatum för att placera den i tidsplanen.</div>}
      <div className="gantt-scroll"><div className="gantt-board" style={{minWidth:`${320+ganttMonths.length*104}px`}}>
        <div className="gantt-header-row"><div className="gantt-label-head">Sakfråga</div><div className="gantt-months" style={{gridTemplateColumns:`repeat(${ganttMonths.length}, minmax(104px, 1fr))`}}>{ganttMonths.map(m=><div className="gantt-month" key={monthKey(m)}>{m.toLocaleDateString('sv-SE',{month:'short',year:'numeric',timeZone:'UTC'})}</div>)}</div></div>
        {roots.length?roots.map(root=><div className="gantt-group" key={root.seq}>{ganttRowsFor(root).map(({item,depth,isRoot})=>{const geometry=ganttGeometry(item);const startText=item.startDate?new Date(`${item.startDate}T00:00:00`).toLocaleDateString('sv-SE'):'—';const endText=item.endDate?new Date(`${item.endDate}T00:00:00`).toLocaleDateString('sv-SE'):'—';return <div className={isRoot?'gantt-row gantt-root-row':'gantt-row'} key={item.seq}>
          <button className="gantt-label" onClick={()=>openGanttItem(item)} style={{paddingLeft:`${12+depth*18}px`}} title={`${item.seq} · ${item.title}`}><span className="gantt-label-title">{item.title||`Sakfråga ${item.seq}`}</span><span className="gantt-label-meta"><i className={`priority-dot ${priorityClass(item.priority)}`}/>{item.seq}<span>{item.startDate||item.endDate?`${startText} – ${endText}`:'Ej schemalagd'}</span></span></button>
          <div className="gantt-track" style={{gridTemplateColumns:`repeat(${ganttMonths.length}, minmax(104px, 1fr))`}}>{ganttMonths.map(m=><span className="gantt-month-cell" key={monthKey(m)}></span>)}{geometry&&<button className={`gantt-bar ${priorityClass(item.priority)} ${geometry.milestone?'milestone':''} ${geometry.invalid?'invalid':''}`} style={{left:`${Math.max(0,geometry.left)}%`,width:geometry.milestone?'0px':`${Math.max(geometry.width,0.35)}%`,...(validColor(item.color)?{backgroundColor:validColor(item.color),borderColor:validColor(item.color),color:colorText(validColor(item.color))}:{})}} title={`${item.title}
Start: ${item.startDate||'ej angivet'}
Slut: ${item.endDate||'ej angivet'}`} onClick={()=>{if(!suppressGanttClickRef.current)openGanttItem(item);}} onPointerDown={e=>beginGanttDrag(e,item,'move')}>{!geometry.milestone&&<><span className="gantt-bar-label">{item.title}</span><span className="gantt-handle gantt-handle-start" title="Dra för att ändra startdatum" onPointerDown={e=>beginGanttDrag(e,item,'start')}/><span className="gantt-handle gantt-handle-end" title="Dra för att ändra slutdatum" onPointerDown={e=>beginGanttDrag(e,item,'end')}/></>}</button>}</div>
        </div>;})}</div>):<div className="empty-state">Inga rotobjekt att visa i tidsplanen.</div>}
      </div></div>
    </>:workspaceView==='treemap'?<>
      <div className="section-title"><div><h2>Tidsfördelning i hierarkin</h2><p>Blockens yta baseras på tidsåtgången i löven. Föräldrar fungerar som behållare för sina barn, så deras datum räknas inte en gång till.</p></div><div className="legend"><span><i className="priority-dot critical"/> Kritisk</span><span><i className="priority-dot high"/> Hög</span><span><i className="priority-dot medium"/> Medel</span><span><i className="priority-dot low"/> Låg</span><span><i className="priority-dot dormant"/> Vilande</span></div></div>
      <div className="treemap-explainer">Tidsåtgång beräknas som kalenderdagar mellan start- och slutdatum (inklusive båda dagarna). Ytan använder logaritmisk skalning, log10(1 + dagar), med en liten miniminivå för att korta aktiviteter inte ska försvinna. Långa aktiviteter får fortfarande större yta, men skillnaderna komprimeras. Etiketter och verktygstips visar alltid faktiska kalenderdagar. Endast löv bidrar till blockens yta: en förälders datum räknas inte ovanpå barnens tid. Saknas datum på ett löv används minsta angivna tidsåtgång bland syskonen, annars 1 dag. Klicka på ett block eller grenrubrik för att öppna sakfrågan.</div>
      {treemapModel.length?<div className="treemap-root-grid">{treemapModel.map((node:any)=><div className="treemap-root-row" key={node.item.seq} style={{minHeight:`${Math.max(230,190+node.maxDepth*125)}px`}}>{renderTreemapNode(node,0)}</div>)}</div>:<div className="empty-state">Inga sakfrågor att visa i treemapen.</div>}
    </>:<>
      <div className="section-title people-heading"><div><h2>Ansvar och arbetsfördelning</h2><p>Sammanställningen räknas från huvudansvariga, delansvariga och planerade arbetsdagar i projektet.</p></div><button className="primary" onClick={()=>{setPersonOriginalName('');setPersonDraft({id:`person-${Date.now()}`,name:'',area:'',email:'',contact:'',imageUrl:'',role:'',organization:'',phone:'',notes:''});}}><Plus size={15}/> Lägg till person</button></div>
      <div className="people-toolbar"><div className="searchbox"><Search size={16}/><input value={peopleSearch} onChange={e=>setPeopleSearch(e.target.value)} placeholder="Sök person, kontakt eller organisation…"/></div><span>{peopleDirectory.length} personer i projektet</span></div>
      {peopleFiltered.length?<div className="people-grid">{peopleFiltered.map(person=>{const st=personStats(person);const metrics=[['Huvudansvar',st.mainItems.length],['Delansvar',st.deputyItems.length],['Planerade dagar · huvud',st.mainDays],['Planerade dagar · del',st.deputyDays],['Unika samarbeten',st.partners.length]] as [string,number][];return <article className="person-card" key={person.id}>
       <div className="person-card-head"><div className="person-identity">{person.imageUrl?<img className="person-avatar" src={person.imageUrl} alt={person.name} onError={e=>{e.currentTarget.onerror=null;e.currentTarget.src='data:image/svg+xml,%3Csvg xmlns=%22http://www.w3.org/2000/svg%22 viewBox=%220 0 64 64%22%3E%3Crect width=%2264%22 height=%2264%22 rx=%2232%22 fill=%22%23f1f4f8%22/%3E%3Ccircle cx=%2232%22 cy=%2224%22 r=%2211%22 fill=%22%238392a6%22/%3E%3Cpath d=%22M10 58c2-13 10-19 22-19s20 6 22 19%22 fill=%22%238392a6%22/%3E%3C/svg%3E';}}/>:<div className="person-avatar person-avatar-placeholder"><UserRound size={25}/></div>}<div className="person-name-block"><h3>{person.name}</h3><span>{person.role||person.organization||person.area||'Ansvarig i projektet'}</span><small>{person.contact||person.email||person.phone||'Kontaktuppgift saknas'}</small></div></div><button className="icon-button" title="Redigera person" onClick={()=>{setPersonOriginalName(person.name);setPersonDraft({...person});}}><Pencil size={16}/></button></div>
       <div className="person-metrics">{metrics.map(([label,value],metricIndex)=><div className="person-metric" key={label}><div><span>{label}</span><b>{value}</b></div><div className="metric-track"><i style={{width:`${Math.max(value?3:0,value/maxPersonMetrics[metricIndex]*100)}%`}}/></div></div>)}</div>
       <div className="person-lower"><div><h4>Största huvudfrågor</h4>{st.top.length?<ol className="person-top-list">{st.top.map(item=><li key={item.seq}><button onClick={()=>{setSelected(item.seq);setMode('tree');}}><span>{item.title}</span><small>{plannedDays(item)} arbetsdagar · #{item.seq}</small></button></li>)}</ol>:<p className="muted">Inga huvudansvariga sakfrågor.</p>}</div>
       <div className="person-collaborators"><h4>Samarbetar med <span>{st.partners.length}</span></h4>{st.partners.length?<div className="collaborator-chips">{st.partners.map(name=><button key={name} onClick={()=>setPeopleSearch(name)}>{name}</button>)}</div>:<p className="muted">Inga registrerade samarbeten.</p>}</div></div>
      </article>;})}</div>:<div className="empty-state">Inga personer matchar sökningen. Lägg till en person eller ange ansvariga på sakfrågorna.</div>}
    </>}
    {(orphaned.length>0||cycleCount>0)&&<div className="alert subtle"><AlertTriangle size={16}/>{orphaned.length} objekt har ett förälders sekvensnummer som inte finns i listan. {cycleCount>0?`${cycleCount} självrefererande relationer hittades.`:''} Dessa visas inte i trädet förrän relationerna rättats.</div>}
   </section>}
  </main>
  {selectedItem&&<div className="overlay-backdrop" onMouseDown={e=>{if(e.target===e.currentTarget)back();}}><section className="detail-panel">
    <header className="panel-header"><button className="back-button" onClick={back}><ArrowLeft size={18}/> Tillbaka</button><div className="panel-actions">{selectedItem.parent&&itemMap.has(selectedItem.parent)&&<button className="secondary compact" onClick={()=>{setSelected(selectedItem.parent);setEdit(false);setDraft(null);setMode('tree');}}><ArrowLeft size={15}/> Gå till överliggande arbete</button>}<button className="secondary compact" onClick={()=>beginEdit(selectedItem)}><Pencil size={15}/> Redigera</button><button className="danger compact" onClick={()=>deleteItem(selectedItem)}><Trash2 size={15}/> Ta bort</button><button className="icon-button" onClick={back}><X size={19}/></button></div></header>
    <div className="panel-content"><div className="eyebrow">SAKFRÅGA · {selectedItem.seq}</div><h2>{selectedItem.title}</h2><div className="detail-chips"><span className={`priority-pill ${priorityClass(selectedItem.priority)}`}>{val(selectedItem.priority)} prioritet</span>{selectedItem.status&&<span className="chip">{selectedItem.status}</span>}{selectedItem.area&&<span className="chip">{selectedItem.area}</span>}</div>
     <div className="detail-grid">{Object.entries(selectedItem.fields).filter(([k,v])=>k&&v&&!k.toLocaleLowerCase('sv').includes('relater')&&!['delansvariga','taggar','förälders sekvensnummer','startdatum','slutdatum'].includes(k.toLocaleLowerCase('sv'))).map(([k,v]:[string,string])=>field(k,v))}{field('Delansvariga',selectedItem.deputyOwners)}{field('Taggar',selectedItem.tags)}{field('Förälders sekvensnummer',selectedItem.parent)}{field('Startdatum',selectedItem.startDate)}{field('Slutdatum',selectedItem.endDate)}{relatedTrees.length>0&&field('Relaterade sakfrågor',relatedTrees.map(x=>`${x.seq} · ${x.title}`).join(' | '))}</div>
     <div className="subtree-heading"><h3>Underliggande arbete</h3><span>{descendants(selectedItem.seq).length} underobjekt</span></div><div className="expanded-tree">{renderExpanded(selectedItem)}</div>{relatedTrees.map((linked,i)=><div className="related-tree-block" key={linked.seq}><div className="subtree-heading"><h3>{selectedRelatedItems.some(x=>treeRootOf(x).seq===linked.seq)?'Relaterat projektträd':'Länkad från · projektträd'} · {linked.seq}</h3><span>{linked.title}</span></div><div className="expanded-tree related-tree">{renderExpanded(treeRootOf(linked))}</div></div>)}
     <div className="updates-heading"><h3>Uppdateringar och kommentarer</h3><div className="updates-tools"><span>{allUpdatesFor(selectedItem.seq).length} poster inklusive underobjekt</span><button className="text-button" onClick={()=>setAddingUpdate(true)}><Plus size={14}/> Lägg till</button></div></div>
     <div className="timeline">{allUpdatesFor(selectedItem.seq).length?allUpdatesFor(selectedItem.seq).map(u=><article className="timeline-item" key={u.id}><div className="timeline-mark"/><div><div className="timeline-meta"><b>{u.type}</b><span>{u.date||'Datum saknas'}</span><span>Sek.nr {u.seq}</span>{<span className="comment-actions"><button className="text-button" onClick={()=>{setEditingComment(u);setCommentDraft({...u});}}><Pencil size={13}/> Redigera</button><button className="text-button danger-text" onClick={()=>deleteComment(u)}><Trash2 size={13}/> Ta bort</button></span>}</div><p>{u.information}</p>{u.author&&<small>{u.author}</small>}</div></article>):<p className="muted">Inga registrerade uppdateringar.</p>}</div>
    </div>
   </section></div>}
  {addingUpdate&&selectedItem&&<div className="overlay-backdrop editor-backdrop"><section className="edit-panel update-panel"><header className="panel-header"><div><div className="eyebrow">NY HISTORIKPOST · {selectedItem.seq}</div><h2>Lägg till uppdatering eller kommentar</h2></div><button className="icon-button" onClick={()=>setAddingUpdate(false)}><X size={19}/></button></header><div className="edit-form update-form"><label className="form-field">Typ<select value={updateType} onChange={e=>setUpdateType(e.target.value)}><option>Uppdatering</option><option>Kommentar</option></select></label><label className="form-field">Datum<input type="date" value={updateDate} onChange={e=>setUpdateDate(e.target.value)}/></label><label className="form-field">Författare<input value={updateAuthor} onChange={e=>setUpdateAuthor(e.target.value)} placeholder="Namn"/></label><label className="form-field update-wide">Information<textarea rows={6} value={updateText} onChange={e=>setUpdateText(e.target.value)} placeholder="Skriv uppdateringen eller kommentaren…"/></label><div className="form-actions"><button className="secondary" onClick={()=>setAddingUpdate(false)}>Avbryt</button><button className="primary" disabled={!updateText.trim()} onClick={addUpdate}>Lägg till post</button></div></div></section></div>}
  {editingComment&&commentDraft&&<div className="overlay-backdrop editor-backdrop"><section className="edit-panel update-panel"><header className="panel-header"><div><div className="eyebrow">REDIGERA KOMMENTAR · {commentDraft.seq}</div><h2>Redigera kommentar</h2></div><button className="icon-button" onClick={()=>{setEditingComment(null);setCommentDraft(null);}}><X size={19}/></button></header><div className="edit-form update-form"><label className="form-field">Datum<input type="date" value={commentDraft.date} onChange={e=>setCommentDraft(d=>d?{...d,date:e.target.value}:d)}/></label><label className="form-field">Författare<input value={commentDraft.author} onChange={e=>setCommentDraft(d=>d?{...d,author:e.target.value}:d)}/></label><label className="form-field update-wide">Kommentar<textarea rows={6} value={commentDraft.information} onChange={e=>setCommentDraft(d=>d?{...d,information:e.target.value}:d)}/></label><div className="form-actions"><button className="secondary" onClick={()=>{setEditingComment(null);setCommentDraft(null);}}>Avbryt</button><button className="primary" disabled={!commentDraft.information.trim()} onClick={saveComment}>Spara ändringar</button></div></div></section></div>}
  {edit&&draft&&<div className="overlay-backdrop editor-backdrop"><section className="edit-panel"><header className="panel-header"><div><div className="eyebrow">REDIGERA SAKFRÅGA</div><h2>{draft.seq==='0'?'Ny sakfråga':`Sekvensnummer ${draft.seq}`}</h2></div><button className="icon-button" onClick={()=>{setEdit(false);setDraft(null);}}><X size={19}/></button></header><div className="edit-form">
   <label className="form-field">Sakfråga<input value={draft.title} onChange={e=>setDraft(d=>d?{...d,title:e.target.value}:d)}/></label>
   <label className="form-field">Förälders sekvensnummer<input value={draft.parent} onChange={e=>setDraft(d=>d?{...d,parent:e.target.value}:d)} placeholder="Lämna tomt för rotobjekt"/></label>
   <label className="form-field">Sakområde<input value={draft.area} onChange={e=>setDraft(d=>d?{...d,area:e.target.value}:d)}/></label>
   <label className="form-field">Huvudansvarig<input value={draft.owner} onChange={e=>setDraft(d=>d?{...d,owner:e.target.value}:d)}/></label>
   <label className="form-field">Startdatum<input type="date" value={draft.startDate||''} onChange={e=>setDraft(d=>d?{...d,startDate:e.target.value,fields:{...d.fields,Startdatum:e.target.value}}:d)}/></label>
   <label className="form-field">Slutdatum<input type="date" value={draft.endDate||''} onChange={e=>setDraft(d=>d?{...d,endDate:e.target.value,fields:{...d.fields,Slutdatum:e.target.value}}:d)}/></label>
   <label className="form-field">Delansvariga<input value={draft.deputyOwners} onChange={e=>setDraft(d=>d?{...d,deputyOwners:e.target.value}:d)} placeholder="En eller flera personer/grupper"/></label>
   <label className="form-field">Värdeintervall<input value={draft.fields[frequencyHeader]||''} onChange={e=>setDraft(d=>d?{...d,fields:{...d.fields,[frequencyHeader]:e.target.value}}:d)}/></label>
   <label className="form-field color-picker-field">Egen färg
    <span className="color-picker-control">
     <input type="color" aria-label="Välj färg" value={validColor(draft.color)||'#94a3b8'} onChange={e=>setDraft(d=>d?{...d,color:e.target.value,fields:{...d.fields,Färg:e.target.value}}:d)}/>
     <span>{validColor(draft.color)||'Prioritetsfärg används'}</span>
     <button type="button" className="text-button" onClick={()=>setDraft(d=>d?{...d,color:'',fields:{...d.fields,Färg:''}}:d)}>Återställ</button>
    </span>
    <small>Den valda färgen används i Gantt och Treemap. Tom färg innebär att prioritetsfärgen används.</small>
   </label>
   <label className="form-field">Prioritet<select value={draft.priority||'Medel'} onChange={e=>setDraft(d=>d?{...d,priority:e.target.value}:d)}><option>Kritisk</option><option>Hög</option><option>Medel</option><option>Låg</option><option>Vilande</option></select></label>
   <label className="form-field">Status<input value={draft.status} onChange={e=>setDraft(d=>d?{...d,status:e.target.value}:d)}/></label>
   <label className="form-field">Taggar (separera med semikolon)<input value={draft.tags} onChange={e=>setDraft(d=>d?{...d,tags:e.target.value}:d)}/></label>
   <div className="form-field full-field related-links-field"><span>Relaterade sakfrågeträd</span>{relatedSlots(draft.relatedSeq).map((relatedSeq,index)=>{const currentLinks=splitRelated(draft.relatedSeq);const options=allowedRelated(draft).filter(x=>!currentLinks.includes(x.seq)||x.seq===relatedSeq);return <div className="related-link-row" key={`related-${index}`}><select aria-label={`Relaterat sakfrågeträd ${index+1}`} value={relatedSeq} onChange={e=>setDraft(d=>{if(!d)return d;const links=relatedSlots(d.relatedSeq);links[index]=e.target.value;return {...d,relatedSeq:joinRelatedSlots(links)};})}><option value="">Välj sakfråga…</option>{relatedSeq&&!options.some(x=>x.seq===relatedSeq)&&itemMap.has(relatedSeq)&&<option value={relatedSeq} disabled>{relatedSeq} · Ogiltig befintlig koppling (förfader)</option>}{options.map(x=><option key={x.seq} value={x.seq}>{x.seq} · {x.title}</option>)}</select>{index>0&&<button className="icon-button related-remove" type="button" title="Ta bort koppling" aria-label="Ta bort koppling" onClick={()=>setDraft(d=>d?{...d,relatedSeq:joinRelatedSlots(relatedSlots(d.relatedSeq).filter((_,i)=>i!==index))}:d)}><X size={16}/></button>}</div>;})}<div className="related-add-row"><button className="secondary compact" type="button" onClick={()=>setDraft(d=>d?{...d,relatedSeq:joinRelatedSlots([...relatedSlots(d.relatedSeq),''])}:d)}><Plus size={14}/> Lägg till relaterat träd</button></div><small>Du kan koppla flera träd. Förfäder i samma gren kan inte väljas. Kopplingarna visas i detaljvyn och påverkar inte huvudhierarkin eller sökningen.</small></div>
   <label className="form-field full-field">Beskrivning<textarea rows={4} value={draft.description} onChange={e=>setDraft(d=>d?{...d,description:e.target.value}:d)}/></label>
   <label className="form-field full-field">Kommentar<textarea rows={3} value={draft.comment} onChange={e=>setDraft(d=>d?{...d,comment:e.target.value}:d)}/></label>
   {data.headers.filter(h=>!['sekvensnummer','förälders sekvensnummer','sakfråga','beskrivning sakfråga','beskrivning','kommentar','prio','status','sakområde','huvudansvarig','delansvariga','taggar','relaterat sekvensnummer','värdeintervall','startdatum','slutdatum','färg'].includes(h.toLocaleLowerCase('sv'))&&!h.toLocaleLowerCase('sv').includes('relaterat sekvensnummer')).map(h=><label className="form-field full-field" key={h}>{h}<textarea rows={h.toLocaleLowerCase('sv').includes('ståndpunkt')?4:2} value={draft.fields[h]||''} onChange={e=>setDraft(d=>d?{...d,fields:{...d.fields,[h]:e.target.value}}:d)}/></label>)}
   <div className="custom-field-action"><button className="secondary" type="button" onClick={()=>setFieldPrompt(true)}><Plus size={15}/> Lägg till sakfrågefält</button><small>Nya fält läggs till för samtliga sakfrågor i projektet.</small></div>
   <div className="form-actions"><button className="secondary" onClick={()=>{setEdit(false);setDraft(null);}}>Avbryt</button><button className="primary" onClick={()=>updateItem(draft)}>Spara ändringar</button></div>
  </div></section></div>}
  {personDraft&&<div className="overlay-backdrop editor-backdrop" onMouseDown={e=>{if(e.target===e.currentTarget){setPersonDraft(null);setPersonOriginalName('');}}}><section className="edit-panel person-edit-panel"><header className="panel-header"><div><div className="eyebrow">PERSONUPPGIFTER</div><h2>{personOriginalName?'Redigera person':'Lägg till person'}</h2></div><button className="icon-button" onClick={()=>{setPersonDraft(null);setPersonOriginalName('');}}><X size={19}/></button></header><div className="edit-form"><label className="form-field">Namn<input autoFocus value={personDraft.name} onChange={e=>setPersonDraft({...personDraft,name:e.target.value})} placeholder="För- och efternamn"/></label><label className="form-field">Kontakt<input value={personDraft.contact} onChange={e=>setPersonDraft({...personDraft,contact:e.target.value})} placeholder="E-post eller annan kontakt"/></label><label className="form-field full-field">Bild-URL<input value={personDraft.imageUrl} onChange={e=>setPersonDraft({...personDraft,imageUrl:e.target.value})} placeholder="https://…"/></label><label className="form-field">Roll / titel<input value={personDraft.role} onChange={e=>setPersonDraft({...personDraft,role:e.target.value})}/></label><label className="form-field">Organisation<input value={personDraft.organization} onChange={e=>setPersonDraft({...personDraft,organization:e.target.value})}/></label><label className="form-field">Telefon<input value={personDraft.phone} onChange={e=>setPersonDraft({...personDraft,phone:e.target.value})}/></label><label className="form-field">Område<input value={personDraft.area} onChange={e=>setPersonDraft({...personDraft,area:e.target.value})}/></label><label className="form-field full-field">E-post<input value={personDraft.email} onChange={e=>setPersonDraft({...personDraft,email:e.target.value})}/></label><label className="form-field full-field">Anteckningar<textarea rows={3} value={personDraft.notes} onChange={e=>setPersonDraft({...personDraft,notes:e.target.value})}/></label><div className="form-actions"><button className="secondary" onClick={()=>{setPersonDraft(null);setPersonOriginalName('');}}>Avbryt</button><button className="primary" disabled={!personDraft.name.trim()} onClick={savePerson}>Spara person</button></div></div></section></div>}
  {fieldPrompt&&<div className="overlay-backdrop editor-backdrop"><section className="edit-panel prompt-panel"><header className="panel-header"><div><div className="eyebrow">PROJEKTFÄLT</div><h2>Lägg till sakfrågefält</h2></div><button className="icon-button" onClick={()=>setFieldPrompt(false)}><X size={19}/></button></header><div className="edit-form single-column"><label className="form-field full-field">Fältnamn<input autoFocus value={newFieldName} onChange={e=>setNewFieldName(e.target.value)} placeholder="Exempelvis Berörd arbetsgrupp" onKeyDown={e=>{if(e.key==='Enter')addCustomField();}}/></label><p className="muted">Fältet skapas i hela projektet och visas när du redigerar alla sakfrågor. Det följer med vid Excel-export.</p><div className="form-actions"><button className="secondary" onClick={()=>setFieldPrompt(false)}>Avbryt</button><button className="primary" disabled={!newFieldName.trim()} onClick={addCustomField}>Skapa fält</button></div></div></section></div>}
  {projectPrompt&&<div className="overlay-backdrop editor-backdrop"><section className="edit-panel prompt-panel"><header className="panel-header"><div><div className="eyebrow">NYTT PROJEKT</div><h2>Skapa projekt</h2></div><button className="icon-button" onClick={()=>setProjectPrompt(false)}><X size={19}/></button></header><div className="edit-form single-column"><label className="form-field full-field">Projektnamn<input autoFocus value={newProjectName} onChange={e=>setNewProjectName(e.target.value)} placeholder="Exempelvis Spektrumfrågor"/></label><div className="form-actions"><button className="secondary" onClick={()=>setProjectPrompt(false)}>Avbryt</button><button className="primary" disabled={!newProjectName.trim()} onClick={createProject}>Skapa projekt</button></div></div></section></div>}
  {closePrompt&&<div className="overlay-backdrop editor-backdrop"><section className="edit-panel prompt-panel"><header className="panel-header"><div><div className="eyebrow">STÄNG PROJEKT</div><h2>Vill du spara innan projektet stängs?</h2></div><button className="icon-button" onClick={()=>setClosePrompt(false)}><X size={19}/></button></header><div className="close-project-content"><p>Projektet <b>{projectName}</b> har osparade ändringar.</p><p>Om du sparar laddas en uppdaterad Excel-arbetsbok ned innan projektet stängs.</p><div className="form-actions"><button className="secondary" onClick={()=>setClosePrompt(false)}>Avbryt</button><button className="danger" onClick={closeProject}>Stäng utan att spara</button><button className="primary" onClick={()=>{save();closeProject();}}>Spara och stäng</button></div></div></section></div>}
  <footer><span>Treetanix · Lokal Excel-hantering</span><span>Ändringar laddas ned som en ny Excel-fil när du väljer Spara Excel.</span></footer>
 </div>;
}
export default App;
