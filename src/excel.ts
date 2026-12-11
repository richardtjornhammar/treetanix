import * as XLSX from 'xlsx';
import type { WorkItem, Update, Person, WorkbookData } from './types';
import { normalizeSeq } from './utils';

const MAIN = 'Träd projektet';
const UPDATES = 'Uppdateringar eller Kommentarer';
const PEOPLE = 'Ansvariga';
const clean = (v:unknown) => v == null ? '' : String(v).trim();
const key = (v:string) => v.toLocaleLowerCase('sv').replace(/[^a-zåäö0-9]/g,'');
const find = (h:string[], ...terms:string[]) => h.findIndex(x => terms.some(t => key(x).includes(key(t))));
const findExact = (h:string[], term:string) => h.findIndex(x => key(x) === key(term));
const cell = (row:unknown[], i:number) => i >= 0 ? clean(row[i]) : '';
const excelDateValue = (value:string) => /^\d{4}-\d{2}-\d{2}$/.test(value) ? new Date(`${value}T00:00:00.000Z`) : value;
const dateCell = (row:unknown[], i:number) => {
  if (i < 0 || row[i] == null || row[i] === '') return '';
  const value = row[i];
  if (value instanceof Date && !Number.isNaN(value.getTime())) return `${value.getUTCFullYear()}-${String(value.getUTCMonth()+1).padStart(2,'0')}-${String(value.getUTCDate()).padStart(2,'0')}`;
  if (typeof value === 'number') {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) return `${parsed.y}-${String(parsed.m).padStart(2,'0')}-${String(parsed.d).padStart(2,'0')}`;
  }
  const text = clean(value);
  const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (iso) return `${iso[1]}-${iso[2].padStart(2,'0')}-${iso[3].padStart(2,'0')}`;
  const swedish = text.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
  if (swedish) return `${swedish[3]}-${swedish[2].padStart(2,'0')}-${swedish[1].padStart(2,'0')}`;
  return text;
};
const splitRelated = (value:string) => value.split(/[;,]/).map(x=>x.trim()).filter(Boolean);
const joinRelated = (values:string[]) => [...new Set(values.filter(Boolean))].join('; ');

const renameHeader = (header:string) => {
  const h=key(header);
  if (h.includes('huvudansvarig') && h.includes('pts')) return 'Huvudansvarig';
  if (h.includes('svensk') && h.includes('ståndpunkt') && h.includes('inriktning')) return 'Ståndpunkt/inriktning';
  if (h.includes('sakfråga') && h.includes('wi')) return 'Sakfråga';
  if (h.includes('cept') && h.includes('wi') && h.includes('ansvarig')) return 'Ansvariga grupper';
  if (h.includes('frekvensband')) return 'Värdeintervall';
  return header;
};

export function parseWorkbook(buffer:ArrayBuffer): WorkbookData {
  const wb = XLSX.read(buffer, {type:'array', cellDates:true});
  const projectName = wb.SheetNames[0] || MAIN;
  const main = wb.Sheets[projectName];
  if (!main) throw new Error('Arbetsboken saknar ett första blad med projektdata.');
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(main,{header:1,defval:''});
  const headers = (matrix[0] || [])
  .map(v => renameHeader(clean(v).trim()))
  .filter(h => h.length > 0);
  // Standardiserade planeringsfält finns även i äldre arbetsböcker; tomma värden är bakåtkompatibla.
  if (!headers.some(h => key(h) === key('Startdatum'))) headers.push('Startdatum');
  if (!headers.some(h => key(h) === key('Slutdatum'))) headers.push('Slutdatum');
  if (!headers.some(h => key(h) === key('Färg'))) headers.push('Färg');
  // En separat generell beskrivningskolumn blir Kommentar när arbetsboken redan har en sakfrågebeskrivning.
  const specificDescription=headers.findIndex(h=>key(h)==='beskrivningsakfråga');
  const genericDescriptions=headers.map((h,i)=>key(h)==='beskrivning'?i:-1).filter(i=>i>=0);
  const secondDescriptionIndex=specificDescription>=0?genericDescriptions[0]:genericDescriptions[1];
  if(secondDescriptionIndex!==undefined && !headers.some((h,i)=>i!==secondDescriptionIndex&&key(h)==='kommentar')) headers[secondDescriptionIndex]='Kommentar';
  const seqI = find(headers,'sekvensnummer');
  const parentI = find(headers,'förälders sekvensnummer');
  const titleI = findExact(headers,'sakfråga');
  const descI = findExact(headers,'beskrivning sakfråga')>=0?findExact(headers,'beskrivning sakfråga'):findExact(headers,'beskrivning');
  const prioI = find(headers,'prio');
  const statusI = find(headers,'status');
  const areaI = find(headers,'sakområde');
  const ownerI = find(headers,'huvudansvarig');
  const deputyI = find(headers,'delansvariga');
  const tagsI = find(headers,'taggar');
  const commentI = find(headers,'kommentar');
  const relatedI = find(headers,'relaterat sekvensnummer','relaterad sakfråga');
  const startI = findExact(headers,'startdatum');
  const endI = findExact(headers,'slutdatum');
  const colorI = findExact(headers,'färg');
  const rawItems:WorkItem[] = matrix.slice(1).filter(r=>cell(r,seqI)).map(r=>{
    const fields:Record<string,string>={};
    headers.forEach((h,i)=>{if(h) fields[h]=clean(r[i]);});
    return {seq:cell(r,seqI),parent:cell(r,parentI),title:cell(r,titleI)||`Sakfråga ${cell(r,seqI)}`,description:cell(r,descI),priority:cell(r,prioI)||'Medel',status:cell(r,statusI),area:cell(r,areaI),owner:cell(r,ownerI),deputyOwners:cell(r,deputyI),tags:cell(r,tagsI),comment:cell(r,commentI),relatedSeq:cell(r,relatedI),startDate:dateCell(r,startI),endDate:dateCell(r,endI),color:cell(r,colorI),fields};
  });

  // Normalisera sekvensnummer till första heltalet, säkerställ unikhet och mappa om relationer.
  const seqHeader = headers.find(h => key(h) === 'sekvensnummer');
  const parentHeader = headers.find(h => key(h).includes('förälderssekvensnummer'));
  const relatedHeader = headers.find(h => key(h).includes('relateratsekvensnummer') || key(h).includes('relateradsakfråga'));
  const used = new Set<string>();
  const seqMap = new Map<string, string>();
  const items: WorkItem[] = rawItems.map(item => {
    let seq = normalizeSeq(item.seq);
    if (!seq) {
      let candidate = 1;
      while (used.has(String(candidate))) candidate++;
      seq = String(candidate);
    }
    if (used.has(seq)) {
      let candidate = parseInt(seq, 10) + 1;
      while (used.has(String(candidate))) candidate++;
      seq = String(candidate);
    }
    used.add(seq);
    if (item.seq && !seqMap.has(item.seq)) seqMap.set(item.seq, seq);
    return { ...item, seq };
  });
  // Mappa om parent och relatedSeq mot de nya sekvensnumren (fallback: normalisera).
  const remap = (value: string) => {
    if (!value) return '';
    return seqMap.get(value) ?? normalizeSeq(value);
  };
  items.forEach(item => {
    item.parent = remap(item.parent);
    item.relatedSeq = joinRelated(splitRelated(item.relatedSeq).map(remap));
    if (seqHeader && item.fields) item.fields[seqHeader] = item.seq;
    if (parentHeader && item.fields) item.fields[parentHeader] = item.parent;
    if (relatedHeader && item.fields) item.fields[relatedHeader] = item.relatedSeq;
  });

    const us = wb.Sheets[UPDATES];
    const um = us ? XLSX.utils.sheet_to_json<unknown[]>(us,{header:1,defval:''}) : [];
    const uh = (um[0]||[]).map(clean);
    const uSeq=find(uh,'sek.nr','sekvensnummer'), uDate=find(uh,'datum'), uInfo=find(uh,'information'), uType=find(uh,'typ'), uAuthor=find(uh,'författare');
    const updates:Update[] = um.slice(1).filter(r=>cell(r,uSeq)&&cell(r,uInfo)).map((r,i)=>{
      const rawSeq = cell(r,uSeq);
      return {seq: remap(rawSeq), date:cell(r,uDate), type:cell(r,uType)||'Uppdatering', information:cell(r,uInfo), author:cell(r,uAuthor), id:`u${i+1}`};
    });
    const ps=wb.Sheets[PEOPLE];
    const pm=ps?XLSX.utils.sheet_to_json<unknown[]>(ps,{header:1,defval:''}):[];
    const ph=(pm[0]||[]).map(clean);
    const pId=find(ph,'personid','id'),pName=find(ph,'namn','huvudansvarig'),pArea=find(ph,'område'),pEmail=find(ph,'e-post','email'),pContact=find(ph,'kontakt'),pImage=find(ph,'bildurl','bild url','bild'),pRole=find(ph,'roll','titel'),pOrg=find(ph,'organisation','enhet'),pPhone=find(ph,'telefon','mobil'),pNotes=find(ph,'kommentar','anteckning');
    const slug=(v:string)=>v.toLocaleLowerCase('sv').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-z0-9]+/g,'-').replace(/^-|-$/g,'')||'person';
    const people:Person[]=pm.slice(1).filter(r=>cell(r,pName)).map((r,i)=>({id:cell(r,pId)||`${slug(cell(r,pName))}-${i+1}`,name:cell(r,pName),area:cell(r,pArea),email:cell(r,pEmail),contact:cell(r,pContact)||cell(r,pEmail),imageUrl:cell(r,pImage),role:cell(r,pRole),organization:cell(r,pOrg),phone:cell(r,pPhone),notes:cell(r,pNotes)}));
    return {items,updates,people,headers,extraHeaders:headers,projectName};
}

export function makeWorkbook(data:WorkbookData):ArrayBuffer {
  const wb=XLSX.utils.book_new();
  const headers=[...data.headers];
  const ensure=(name:string)=>{if(!headers.some(h=>h.toLocaleLowerCase('sv')===name.toLocaleLowerCase('sv')))headers.push(name);};
  ensure('Förälders sekvensnummer'); ensure('Kommentar'); ensure('Taggar'); ensure('Delansvariga'); ensure('Relaterat sekvensnummer'); ensure('Startdatum'); ensure('Slutdatum'); ensure('Färg');
  const seqI=find(headers,'sekvensnummer'),parentI=find(headers,'förälders sekvensnummer'),titleI=find(headers,'sakfråga'),descI=find(headers,'beskrivning'),prioI=find(headers,'prio'),statusI=find(headers,'status'),areaI=find(headers,'sakområde'),ownerI=find(headers,'huvudansvarig'),deputyI=find(headers,'delansvariga'),tagsI=find(headers,'taggar'),relatedI=find(headers,'relaterat sekvensnummer','relaterad sakfråga'),startI=findExact(headers,'startdatum'),endI=findExact(headers,'slutdatum'),colorI=findExact(headers,'färg');
  const rows:unknown[][]=[headers];
  data.items.forEach(item=>{
    const r:unknown[]=headers.map(h=>item.fields[h]??'');
    if(seqI>=0)r[seqI]=item.seq;
    if(parentI>=0)r[parentI]=item.parent;
    if(titleI>=0)r[titleI]=item.title;
    if(descI>=0)r[descI]=item.description;
    if(prioI>=0)r[prioI]=item.priority;
    if(statusI>=0)r[statusI]=item.status;
    if(areaI>=0)r[areaI]=item.area;
    if(ownerI>=0)r[ownerI]=item.owner;
    if(deputyI>=0)r[deputyI]=item.deputyOwners;
    if(tagsI>=0)r[tagsI]=item.tags;
    if(relatedI>=0)r[relatedI]=item.relatedSeq;
    if(startI>=0)r[startI]=item.startDate?excelDateValue(item.startDate):'';
    if(endI>=0)r[endI]=item.endDate?excelDateValue(item.endDate):'';
    if(colorI>=0)r[colorI]=item.color||'';
    rows.push(r);
  });
  const firstSheetName=(data.projectName||MAIN).slice(0,31) || MAIN;
  const mainSheet=XLSX.utils.aoa_to_sheet(rows);
  // Skriv datum som riktiga Excel-datumceller med ett entydigt datumformat.
  for(let row=1;row<rows.length;row++){
    for(const col of [startI,endI]){
      if(col<0)continue;
      const ref=XLSX.utils.encode_cell({r:row,c:col});
      if(mainSheet[ref] && mainSheet[ref].t==='d') mainSheet[ref].z='yyyy-mm-dd';
    }
  }
  XLSX.utils.book_append_sheet(wb,mainSheet,firstSheetName);
  const urows=[['Sek.nr','Datum','Typ','Information','Författare'],...data.updates.map(u=>[u.seq,u.date,u.type,u.information,u.author])];
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(urows),UPDATES);
  const prows=[['PersonID','Namn','Kontakt','BildURL','Roll','Organisation','Telefon','Område','E-post','Kommentar'],...data.people.map(p=>[p.id,p.name,p.contact||p.email,p.imageUrl,p.role,p.organization,p.phone,p.area,p.email,p.notes])];
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(prows),PEOPLE);
  return XLSX.write(wb,{bookType:'xlsx',type:'array'}) as ArrayBuffer;
}
