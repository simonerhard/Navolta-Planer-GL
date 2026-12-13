import {resetFiles,loadFiles,hasFiles,saveFiles} from './attachments.js';
import { makeReport } from './report.js';
import { fetchPlanner, wait } from './connection.js?v=1';
import { colours, taskColours as palette, presets, nameKey, bucketColour, bucketFromGraph, plannerBucketName, selectableBuckets } from './buckets.js';
import { readRemark, remarkLimit, showRemark, wireRemark } from './remarks.js';
import {
  zone as tz, dayMS, iso, today, clock, dayNumber, dayISO, short, timeNumber, timeText, dateLabel,
  plannerSchedule, scheduleChanges, isPastDue as isLate, hourSlot
} from './schedule.js';

const $ = id => document.getElementById(id);
const config = window.NAVOLTA_CONFIG;
const demo = config.mode === 'demo';
const appKey = 'navolta-planer-gl';
const demoTasksKey = appKey+'-demo-tasks';
const demoBucketsKey = appKey+'-demo-buckets';
const accountKey = appKey+'-account';
const signInScopes = ['User.Read','Tasks.ReadWrite'];
const appHome = new URL('./',location.href).href;
// Keep the registered Microsoft redirect URI. MSAL returns to the requesting page on the same origin.
const redirectUri = location.origin === 'https://simonerhard.github.io'
  ? 'https://simonerhard.github.io/Navolta-APP/navolta-planer/' : appHome;
const launchQuery = new URLSearchParams(location.search);
const launchPlan = new URLSearchParams(location.hash.slice(1)).get('plan');
if(launchPlan) sessionStorage.setItem('navolta-launch-plan',launchPlan);
const release=Number(document.querySelector('meta[name="navolta-release"]').content);
const activePage=()=>!document.hidden&&navigator.onLine;
const android=/Android|EdgA/i.test(navigator.userAgent)||navigator.userAgentData?.platform==='Android';
const androidEdge=android&&/EdgA|Edg\//i.test(navigator.userAgent);
const appleMobile=/iPhone|iPad|iPod/i.test(navigator.userAgent)||
  (navigator.platform==='MacIntel'&&navigator.maxTouchPoints>1);
const installed=()=>['standalone','fullscreen','window-controls-overlay'].some(mode=>
  window.matchMedia('(display-mode: '+mode+')').matches)||navigator.standalone===true;
const desktopAppWindow=()=>!android&&!appleMobile&&installed();
if(desktopAppWindow()&&launchQuery.get('app')===appKey) {
  sessionStorage.setItem(appKey+'-window','1');
}
const copyDesktopInstallLink=()=>desktopAppWindow()&&sessionStorage.getItem(appKey+'-window')!=='1';
const windowsInstallHint='In Edge «App installieren» wählen und anschliessend «An Taskleiste anheften».';
const labels = {0:'Offen',50:'In Arbeit',100:'Erledigt'};
const people = {simon:'Simon',fitim:'Fitim'};
const statusOf = value => value === 100 ? 100 : value > 0 ? 50 : 0;
const color = task => palette.find(entry => entry[0] === task.colour)?.[2] || palette[0][2];
const ownerLabel = task => task.owners.map(key => people[key] || 'Weitere Person').join(', ') || 'Nicht zugeteilt';
const graphBase = 'https://graph.microsoft.com/v1.0';
let tasks = [];
let synced = null;
let tab = 'board';
let focusDay = today();
let renderedPeriod;
let account;
let msal;
let defaultBucket;
let buckets = [];
let editTask;
let remarkRequest = 0;
let remarkDetails;
let remarkInitial = '';
let remarkConflict = false;
let resetRemarkSelection;
let installPrompt;
let saving = false;
let writeSequence = 0;
let syncInFlight;
let syncRequested = false;
let bucketCheckedAt = 0;
let bucketIssue = '';
let connectionIssue = '';
let retryTimer;
let retryAt = 0;
let failureCount = 0;
let authReady = demo;
let signInRunning = false;
let busyOperations = 0;
let planWatch;
let seenRevision;
let workerRegistration;
let pendingRelease;
let lastUpdateCheck = 0;
let reloading = false;
let settingPush = false;
let pushInspection;
let pushContext;
let pushKeyRequest;
const notificationDate = new Intl.DateTimeFormat('de-CH',{dateStyle:'short',timeStyle:'short',timeZone:tz});

function el(tag, value, className) {
  const node = document.createElement(tag);
  if (value != null) node.textContent = value;
  if (className) node.className = className;
  return node;
}
function msg(text, ok = false) {
  $('notice').hidden = !text;
  $('notice').textContent = text;
  $('notice').toggleAttribute('data-ok', ok);
}
function action(text, click, className) {
  const btn = el('button',text,className);
  btn.type = 'button';
  btn.addEventListener('click',click);
  return btn;
}
function sample() {
  const d = offset => dayISO(dayNumber(today()) + offset);
  const bucketIds = ['sample-gl','sample-bestellungen','sample-akontos','sample-simon','sample-projekte','sample-gl'];
  return [
    ['Pendenzen für den GL-Termin vorbereiten',0,'simon',-2,3,'category5'],
    ['Liefertermine mit Projektleitung abgleichen',50,'fitim',-2,8,'category6'],
    ['Rapporte zur Freigabe prüfen',0,'fitim',0,5,'category3'],
    ['Wochenplanung Elektro aktualisieren',50,'simon',-6,-1,'category2'],
    ['Unterlagen im Projektordner ablegen',100,'simon',-5,-1,'category4'],
    ['Nächsten Koordinationstermin festlegen',0,'',null,null,'category1']
  ].map(([title,status,owner,start,due,colour],i)=>({id:'example-'+i,title,status,owners:owner?[owner]:[],start:start==null?'':d(start),due:due==null?'':d(due),colour,bucketId:bucketIds[i],completed:status===100?d(-1):''}));
}
function readDemoList(key, fallback) {
  try {
    const stored = JSON.parse(localStorage.getItem(key));
    return Array.isArray(stored) ? stored : fallback;
  } catch { return fallback; }
}
function shown() {
  const query = $('search').value.trim().toLocaleLowerCase('de-CH');
  const owner = $('owner').value;
  const label = $('colour').value;
  const bucket = $('bucketFilter').value;
  return tasks.filter(task => task.title.toLocaleLowerCase('de-CH').includes(query) &&
    (!owner || (owner === 'none' ? !task.owners.length : task.owners.includes(owner))) &&
    (!label || task.colour === label) && (!bucket || task.bucketId === bucket));
}
function allCounts(list) {
  return [list.filter(t=>t.status===0).length,list.filter(t=>t.status===50).length,list.filter(t=>t.status===100).length,list.filter(t=>isLate(t)).length];
}
function render() {
  const list = shown();
  const counts = allCounts(list);
  $('metrics').replaceChildren(...['Offen','In Arbeit','Erledigt','Überfällig'].map((label,i)=>{
    const card=el('div',null,'metric');
    card.append(el('b',synced||demo?counts[i]:'–'),el('span',label));
    return card;
  }));
  $('heading').textContent = {board:'Aufgabenübersicht',gantt:'Gantt-Zeitplan',report:'GL-Bericht',guide:'Anleitung'}[tab];
  renderConnection();
  $('new').disabled = !demo && (!synced || !account);
  for (const id of ['taskActions','taskFilters','metrics']) $(id).hidden = tab === 'guide';
  $('groupControl').hidden = tab !== 'board';
  $('refresh').hidden = demo || !account;
  $('archive').hidden = demo || !synced || !config.folderId;
  $('download').disabled = !demo && !synced;
  for (const name of ['board','gantt','report','guide']) $(name).hidden = name!==tab;
  for (const button of document.querySelectorAll('[data-tab]')) button.dataset.tab===tab ? button.setAttribute('aria-current','page') : button.removeAttribute('aria-current');
  if (tab === 'board') {
    if(demo||synced) renderBoard(list);
    else $('board').replaceChildren();
  }
  if (tab === 'gantt') renderGantt(list);
  if (tab === 'report') renderReport(list);
}
function renderConnection() {
  const status=synced
    ? 'Datenstand '+synced.toLocaleTimeString('de-CH',{timeZone:tz,hour:'2-digit',minute:'2-digit'})
    : account&&connectionIssue?'Synchronisation unterbrochen'
      : (!authReady||account?'Verbindung wird aufgebaut':'Bitte anmelden');
  $('mode').textContent=demo?'Vorschau · Beispieldaten auf diesem Gerät':'Microsoft Planner · '+status;
  const issue=connectionIssue||bucketIssue;
  $('connectionIssue').hidden=!issue;
  $('connectionIssue').textContent=issue;
  $('quickSignIn').hidden=demo||Boolean(account)||!msal||!authReady;
}
function appendTaskAttachments(container,task) {
  const count=task.raw?.referenceCount;
  if(!Number.isSafeInteger(count)||count<1) return;
  const label=count===1?'1 Anhang':count+' Anhänge';
  const indicator=el('span',count,'task-attachments');
  indicator.setAttribute('role','img');
  indicator.setAttribute('aria-label',label);
  indicator.title=label;
  container.append(indicator);
}
function bucketChip(bucket) {
  const chip = el('span', bucket.name, 'bucket-chip');
  chip.style.setProperty('--bucket-colour', bucketColour(bucket.colour).hex);
  return chip;
}
function renderBoard(list) {
  const byBucket = $('group').value === 'bucket';
  $('board').dataset.group = byBucket ? 'bucket' : 'status';
  const groups = byBucket
    ? buckets.filter(bucket => !$('bucketFilter').value || $('bucketFilter').value === bucket.id)
      .map(bucket => ({name:bucket.name, colour:bucket.colour, items:list.filter(task => task.bucketId === bucket.id)}))
    : Object.entries(labels).map(([key,name]) => ({name,items:list.filter(task => task.status === Number(key))}));
  if (byBucket) {
    const other = list.filter(task => !buckets.some(bucket => bucket.id === task.bucketId));
    if (other.length || !groups.length) groups.push({name:'Weitere Aufgaben',items:other});
  }
  $('board').replaceChildren(...groups.map(({name, colour, items})=>{
    const column=el('section',null,'column');
    if (colour) column.style.setProperty('--bucket-colour', bucketColour(colour).hex);
    const heading=el('h2',name);
    heading.append(el('span',items.length,'count'));
    column.append(heading);
    if (!items.length) column.append(el('p','Keine Aufgaben','empty'));
    for (const task of items) {
      const card=el('article',null,'task');
      card.style.setProperty('--task-colour',color(task));
      const open=action(task.title,()=>openEditor(task),'open');
      const meta=el('span',null,'meta');
      meta.append(el('span',ownerLabel(task)));
      const bucket = byBucket ? null : buckets.find(item => item.id === task.bucketId);
      if (bucket) meta.append(bucketChip(bucket));
      if (task.raw?.referenceCount) meta.append(el('span','📎 '+task.raw.referenceCount));
      if (task.raw?.hasDescription || task.remark) meta.append(el('span','Bemerkung'));
      if(task.startTime) meta.append(el('span','Start '+dateLabel(task.start,task.startTime)));
      if(task.due) meta.append(el('span','Fällig '+dateLabel(task.due,task.dueTime),isLate(task)?'late':''));
      appendTaskAttachments(meta,task);
      open.append(meta);
      card.append(open);
      if (task.status<100) {
        const complete=action('✓',()=>runBusy(complete,()=>persist({...task,status:100},task)),'done');
        complete.setAttribute('aria-label', task.title+' abschliessen');
        card.append(complete);
      }
      column.append(card);
    }
    return column;
  }));
}
function period() {
  const anchor=new Date(dayNumber(focusDay)*dayMS);
  const y=anchor.getUTCFullYear(), m=anchor.getUTCMonth();
  const scale=$('scale').value;
  if (scale==='day') {
    const day=dayNumber(focusDay);
    return {start:day,end:day,shift:n=>dayISO(day+n),width:56,hourly:true};
  }
  if (scale==='week') {
    const start=dayNumber(focusDay)-(anchor.getUTCDay()+6)%7;
    return {start,end:start+6,shift:n=>dayISO(start+n*7),width:54};
  }
  const length=scale==='quarter'?3:1;
  const base=length===3?m-m%3:m;
  return {start:Date.UTC(y,base,1)/dayMS,end:Date.UTC(y,base+length,1)/dayMS-1,
    shift:n=>dayISO(Date.UTC(y,base+n*length,1)/dayMS),width:length===3?21:32};
}
function renderGantt(list) {
  const {start,end,width,hourly}=period();
  const current=dayNumber(today());
  const columns=hourly?24:end-start+1;
  const minute=timeNumber(clock(Date.now()));
  const dateFmt=new Intl.DateTimeFormat('de-CH',{timeZone:'UTC',day:'numeric',month:'numeric'});
  const dated=list.filter(t=>t.start||t.due);
  const rows=dated.map(t=>({task:t,from:dayNumber(t.start||t.due),to:dayNumber(t.due||t.start)}))
    .filter(t=>t.to>=start&&t.from<=end&&(!hourly||t.from===start||t.to>start||t.task.dueTime!=='00:00'))
    .sort((a,b)=>a.from-b.from ||
      timeNumber((a.task.start?a.task.startTime:a.task.dueTime)||'00:00')-
      timeNumber((b.task.start?b.task.startTime:b.task.dueTime)||'00:00') || a.to-b.to);
  $('range').textContent=hourly?short(focusDay)+' · Schweizer Zeit':short(dayISO(start))+' – '+short(dayISO(end));
  $('undated').textContent=list.length-dated.length+' Aufgaben ohne Termin · '+(dated.length-rows.length)+' ausserhalb des Zeitraums';
  const grid=el('div',null,hourly?'g-grid g-hour-grid':'g-grid');
  grid.style.setProperty('--days',columns);
  grid.style.setProperty('--cell',width+'px');
  function place(node,row,col,until) {
    node.style.gridRow=row;
    node.style.gridColumn=until ? col+' / '+until : col;
    grid.append(node);
  }
  place(el('strong','Aufgabe','g-name g-head'),1,1);
  for(let column=0;column<columns;column++) {
    const day=start+column;
    const now=hourly?current===start&&column===Math.floor(minute/60):day===current;
    const label=el('div',hourly?null:now?'Heute':dateFmt.format(day*dayMS),'g-date g-head'+(now?' now':''));
    if(hourly) {
      const slot=hourSlot(focusDay,column);
      const time=timeText(column*60);
      const button=action(time,()=>openEditor(null,slot),'g-add-hour');
      button.disabled=!slot||$('new').disabled;
      button.setAttribute('aria-label','Aufgabe am '+short(focusDay)+' um '+time+' erstellen');
      if(!slot) button.title='Diese Stunde entfällt wegen der Zeitumstellung.';
      label.append(button);
    } else if(now) {
      label.title=short(today());
    }
    place(label,1,column+2);
  }
  if (!rows.length) place(el('p','Keine Aufgaben im Zeitraum','g-name'),2,1);
  rows.forEach(({task,from,to},i)=>{
    const row=i+2;
    const name=el('div',null,'g-name');
    const open=action(task.title,()=>openEditor(task));
    appendTaskAttachments(open,task);
    name.append(open);
    place(name,row,1);
    for(let column=0;column<columns;column++) {
      const wd=new Date((hourly?start:start+column)*dayMS).getUTCDay();
      place(el('div',null,'g-cell'+(task.status===100?' complete':wd===0||wd===6?' weekend':'')),row,column+2);
    }
    const bar=action(ownerLabel(task),()=>openEditor(task),'bar');
    bar.style.setProperty('--task-colour',color(task));
    bar.title=task.title+' · '+[dateLabel(task.start,task.startTime),dateLabel(task.due,task.dueTime)].filter(label=>label!=='–').join(' – ');
    bar.setAttribute('aria-label',bar.title);
    if(hourly) {
      const startTime=task.startTime||(!task.start?task.dueTime:'');
      const dueTime=task.dueTime||(!task.due?task.startTime:'');
      const first=from===start&&startTime?timeNumber(startTime):0;
      const last=to===start&&dueTime?timeNumber(dueTime):1440;
      const caption=[from===start?startTime:'',to===start?dueTime:''].filter(Boolean);
      if(caption.length) bar.textContent=[...new Set(caption)].join('–')+' · '+ownerLabel(task);
      const track=el('div',null,'g-hour-track');
      const span=Math.max(10,last-first);
      bar.style.left=Math.min(first,1440-span)/14.4+'%';
      bar.style.width=span/14.4+'%';
      track.append(bar);
      place(track,row,2,'-1');
    } else {
      place(bar,row,Math.max(from,start)-start+2,Math.min(to,end)-start+3);
    }
  });
  if(current>=start&&current<=end) {
    const line=el('div',null,hourly?'g-current g-hour-current':'g-current');
    line.style.gridRow='2 / '+(Math.max(rows.length,1)+2);
    line.style.gridColumn=hourly?'2 / -1':current-start+2;
    if(hourly) {
      line.style.setProperty('--now',minute/14.4+'%');
      line.setAttribute('aria-label','Aktuelle Uhrzeit '+clock(Date.now()));
    }
    grid.append(line);
  }
  const timeline=$('timeline');
  const key=$('scale').value+':'+start;
  const scrollLeft=renderedPeriod===key?timeline.scrollLeft:hourly?Math.max(0,(current===start?Math.floor(minute/60):7)-1)*width:0;
  timeline.replaceChildren(grid);
  timeline.scrollLeft=scrollLeft;
  renderedPeriod=key;
}
function reportRows(list) {
  return [...list].sort((a,b)=>Number(Boolean(isLate(b)))-Number(Boolean(isLate(a))) ||
    a.status-b.status || (a.due||'9999').localeCompare(b.due||'9999') ||
    (a.dueTime||'24:00').localeCompare(b.dueTime||'24:00') || a.title.localeCompare(b.title,'de-CH'))
    .map(t=>[t.title,ownerLabel(t),labels[t.status]+(isLate(t)?' · überfällig':''),dateLabel(t.due,t.dueTime),short(t.completed)]);
}
function renderReport(list) {
  const table=el('table');
  const head=table.createTHead().insertRow();
  for (const label of ['Aufgabe','Zuständig','Status','Fällig','Abschluss']) head.append(el('th',label));
  const body=table.createTBody();
  for (const row of reportRows(list)) {
    const tr=body.insertRow();
    for (const val of row) tr.append(el('td',val));
  }
  $('reportBody').replaceChildren(list.length ? table : el('p','Keine Aufgaben für den gewählten Filter','empty'));
}
function bucketText(bucket) {
  const tone = bucketColour(bucket.colour);
  return [tone.symbol,bucket.name].filter(Boolean).join(' ');
}
function fillBucketSelect(bucketId) {
  const select = $('taskBucket');
  const existing = el('optgroup');
  existing.label = 'Vorhandene Buckets';
  for (const bucket of buckets) existing.append(new Option(bucketText(bucket),bucket.id));
  if (bucketId && !buckets.some(bucket => bucket.id === bucketId)) {
    existing.append(new Option('Aktueller Bucket',bucketId));
  }
  const choices = el('optgroup');
  choices.label = 'Vorgegebene Buckets';
  for (const bucket of selectableBuckets(buckets).slice(buckets.length)) {
    choices.append(new Option(bucketText(bucket),bucket.id));
  }
  select.replaceChildren(new Option('Bucket auswählen',''),existing,choices);
  select.value = bucketId || defaultBucket || '';
}
function setBuckets(list) {
  buckets = list;
  defaultBucket = buckets.find(bucket => bucket.id === config.bucketId)?.id || buckets[0]?.id;
  const filter = $('bucketFilter');
  const current = filter.value;
  filter.replaceChildren(new Option('Alle',''),...buckets.map(bucket => new Option(bucketText(bucket),bucket.id)));
  filter.value = buckets.some(bucket => bucket.id === current) ? current : '';
}
function bucketColourOptions(select) {
  select.replaceChildren(...colours.map(tone => new Option([tone.symbol,tone.name].filter(Boolean).join(' '),tone.key)));
}
function bucketMessage(text, error=false) {
  $('bucketMessage').textContent = text;
  $('bucketMessage').hidden = !text;
  $('bucketMessage').toggleAttribute('data-error',error);
}
function renderBucketManager() {
  const form = $('bucketForm');
  const ready = demo || Boolean(account && synced);
  form.hidden = !ready;
  $('noBuckets').hidden = Boolean(buckets.length) || !ready;
  if (!ready) bucketMessage('Melde dich mit Microsoft an, um Buckets zu verwalten.');
  $('savedBuckets').replaceChildren(...buckets.map(bucket => {
    const row = el('li');
    const select = el('select');
    select.setAttribute('aria-label','Farbe für '+bucket.name);
    bucketColourOptions(select);
    select.value = bucket.colour;
    select.onchange = () => runBucketWrite(select,async () => {
      try {
        await changeBucketColour(bucket,select.value);
        bucketMessage('Bucket-Farbe gespeichert.');
      } catch (error) {
        select.value = bucket.colour;
        throw error;
      }
    });
    row.append(bucketChip(bucket),select);
    return row;
  }));
}
function renderGuideTables() {
  for (const {name,symbol,description} of presets) {
    const row = el('tr');
    row.append(el('td',[symbol,name].filter(Boolean).join(' ')),el('td',description));
    $('guideBuckets').append(row);
  }
  for (const {name,symbol,meaning} of colours.slice(1)) {
    const row = el('tr');
    row.append(el('td',`${symbol} ${name}`),el('td',meaning));
    $('guideColours').append(row);
  }
}
function remarkEnabled(enabled) {
  $('remark').contentEditable = String(enabled);
  $('remark').setAttribute('aria-readonly',String(!enabled));
  $('remarkTools').disabled = !enabled;
}
function remarkStatus(message, reload=false) {
  $('remarkState').textContent = message;
  $('remarkState').hidden = !message;
  $('reloadRemark').hidden = !reload;
}
function displayRemark(value) {
  showRemark($('remark'),value);
  resetRemarkSelection();
  remarkInitial = readRemark($('remark'));
  remarkConflict = false;
  remarkEnabled(true);
  remarkStatus('');
}
async function loadRemark(task) {
  const version = ++remarkRequest;
  remarkDetails = null;
  if (!task || demo) {
    displayRemark(task?.remark || '');
    return;
  }
  remarkEnabled(false);
  remarkStatus('Bemerkung wird aus Microsoft Planner geladen …');
  try {
    const details = await graph(taskPath(task.id)+'/details');
    if (version !== remarkRequest) return;
    remarkDetails = details;
    loadFiles(details.references);
    displayRemark(details.description || '');
  } catch (error) {
    if (version === remarkRequest) remarkStatus(error.temporary
      ? 'Die Bemerkung ist vorübergehend nicht verfügbar.' : 'Die Bemerkung konnte nicht geladen werden.',true);
  }
}
function openEditor(task,slot) {
  if (saving) return;
  resetFiles();
  $('files').hidden=demo;
  editTask=task;
  remarkConflict = false;
  remarkInitial = '';
  const f=$('taskForm').elements;
  const schedule=task||slot||(tab==='gantt'&&$('scale').value==='day'?{start:focusDay,due:focusDay}:{});
  $('editTitle').textContent=task?'Aufgabe bearbeiten':'Neue Aufgabe';
  for(const key of ['title','status','colour']) f[key].value=task?.[key]??(key==='status'?0:'');
  for(const key of ['start','startTime','due','dueTime']) f[key].value=schedule[key]??'';
  for(const key of Object.keys(people)) f[key].checked=task?.owners.includes(key)??false;
  fillBucketSelect(task?.bucketId);
  $('formError').hidden=true;
  $('remark').replaceChildren();
  $('editor').showModal();
  loadRemark(task);
}
async function requestToken(scopes){
  return msal.acquireTokenSilent({account,scopes}).catch(error=>{
    if(scopes.includes('Files.ReadWrite.All')&&error instanceof window.msal.InteractionRequiredAuthError) {
      return msal.acquireTokenPopup({account,scopes});
    }
    throw error;
  });
}
async function graph(path, options={}, scopes=['Tasks.ReadWrite']) {
  const url=new URL(path.startsWith('https://')?path:graphBase+path);
  if(url.origin!=='https://graph.microsoft.com') throw new Error('Ungültiger Microsoft-Link.');
  const token=await requestToken(scopes);
  const send=auth=>fetchPlanner(url,{...options,headers:{Authorization:'Bearer '+auth.accessToken,...options.headers}});
  let response=await send(token);
  if(response.status===401&&!options.method) {
    response=await send(await msal.acquireTokenSilent({account,scopes,forceRefresh:true}));
  }
  if(!response.ok) {
    const error=new Error(response.status===412?'Die Aufgabe wurde gleichzeitig geändert. Bitte neu öffnen.':
      response.status===401?'Die Microsoft-Anmeldung ist abgelaufen. Bitte nochmals anmelden.':
      response.status===403?'Microsoft verweigert den Zugriff. Gruppenmitgliedschaft und App-Freigabe prüfen.':
      'Microsoft Graph meldet HTTP '+response.status+'.');
    error.status=response.status;
    throw error;
  }
  return response.status===204 ? null : response.json();
}
async function allGraph(path, scopes) {
  const list=[];
  while(path) {
    const page=await graph(path,{},scopes);
    list.push(...page.value);
    path=page['@odata.nextLink'];
  }
  return list;
}
const graphPath = () => '/planner/plans/'+encodeURIComponent(config.planId);
const taskPath = id => '/planner/tasks/'+encodeURIComponent(id);
function fromGraph(t) {
  const start=plannerSchedule(t.startDateTime,'start');
  const due=plannerSchedule(t.dueDateTime,'due');
  return {id:t.id,title:t.title,bucketId:t.bucketId,status:statusOf(t.percentComplete),start:start.day,startTime:start.time,
    due:due.day,dueTime:due.time,completed:t.completedDateTime?iso(t.completedDateTime):'',
    colour:palette.find(([key])=>t.appliedCategories?.[key])?.[0]||'',
    owners:Object.keys(t.assignments||{}).map(id=>Object.keys(people).find(key=>config.users[key]===id)||id), raw:t};
}
function requirePlanAccount(users) {
  if(!Object.values(users||{}).includes(account?.localAccountId)) {
    throw Object.assign(new Error('Bitte eines der beiden berechtigten Microsoft-Konten verwenden.'),{status:403});
  }
}
async function readPlanTasks() {
  if(!config.planId) return connectPlan();
  requirePlanAccount(config.users);
  return allGraph(graphPath()+'/tasks');
}
async function refreshTaskBucket() {
  const sequence = writeSequence;
  try {
    const list=await allGraph(graphPath()+'/buckets');
    if (sequence !== writeSequence || saving) return;
    setBuckets(list.map(bucketFromGraph));
    bucketCheckedAt=Date.now();
    bucketIssue='';
  } catch {
    if(!buckets.length) bucketIssue='Die Aufgaben sind geladen. Die Buckets werden automatisch erneut abgefragt.';
  }
  if ($('bucketManager').open) renderBucketManager();
  render();
}
function saveDemoBuckets(list) {
  localStorage.setItem(demoBucketsKey,JSON.stringify(list));
  setBuckets(list);
}
async function ensureBucket(name,colour) {
  name = name.trim();
  if (!name) throw new Error('Gib dem Bucket einen Namen.');
  const plannerName = plannerBucketName(name,colour);
  if (plannerName.length > 255) throw new Error('Der Bucket-Name ist zu lang.');
  const list = demo ? buckets : (await allGraph(graphPath()+'/buckets')).map(bucketFromGraph);
  const existing = list.find(bucket => nameKey(bucket.name) === nameKey(name));
  if (existing) {
    setBuckets(list);
    return {bucket:existing,created:false};
  }
  if (demo) {
    const bucket = {id:crypto.randomUUID(),name,colour};
    saveDemoBuckets([...list,bucket]);
    return {bucket,created:true};
  }
  const raw = await writeTask('/planner/buckets','POST',{name:plannerName,planId:config.planId,orderHint:' !'});
  const bucket = bucketFromGraph(raw);
  setBuckets([...list,bucket]);
  bucketCheckedAt = Date.now();
  return {bucket,created:true};
}
async function changeBucketColour(bucket,colour) {
  if (demo) {
    saveDemoBuckets(buckets.map(item => item.id === bucket.id ? {...item,colour} : item));
    return;
  }
  const path = '/planner/buckets/'+encodeURIComponent(bucket.id);
  const name = plannerBucketName(bucket.name,colour);
  if (name.length > 255) throw new Error('Der Bucket-Name ist für diese Kennzeichnung zu lang.');
  const current = bucket.etag ? bucket : bucketFromGraph(await graph(path));
  const raw = await writeTask(path,'PATCH',{name},current.etag,true);
  const updated = bucketFromGraph(raw || await graph(path));
  setBuckets(buckets.map(item => item.id === bucket.id ? updated : item));
}
async function resolveBucket(value) {
  if (!value) throw new Error('Wähle einen vorhandenen oder vorgegebenen Bucket.');
  const preset = presets.find(item => item.id === value);
  if (!preset) return value;
  const result = await ensureBucket(preset.name,preset.colour);
  return result.bucket.id;
}
async function runBucketWrite(control,operation) {
  if (saving || (!demo && !(account && synced))) return;
  saving = control.disabled = true;
  writeSequence++;
  bucketMessage('');
  let reload = false;
  try {
    await operation();
    if (!demo) planRevision('POST').catch(()=>{});
  } catch (error) {
    reload = Boolean(error.temporary || error.status === 412);
    bucketMessage(error.temporary ? 'Die Änderung konnte noch nicht bestätigt werden. Die Buckets werden abgeglichen.' :
      error.status === 412 ? 'Der Bucket wurde gleichzeitig geändert. Die aktuelle Farbe wird geladen.' : error.message,true);
  } finally {
    saving = control.disabled = false;
  }
  renderBucketManager();
  if (reload) await refreshTaskBucket();
  render();
  applyAppUpdate();
}
async function sync() {
  if(!account||!authReady) return;
  syncRequested=true;
  if(saving) return;
  syncInFlight ||= (async()=>{
    while(syncRequested&&account&&!saving) {
      syncRequested=false;
      const sequence=writeSequence;
      const list=await readPlanTasks();
      if(sequence!==writeSequence||saving) {
        syncRequested=true;
        continue;
      }
      const firstSync=!synced;
      tasks=list.map(fromGraph);
      synced=new Date();
      msal.setActiveAccount(account);
      localStorage.setItem(accountKey,account.homeAccountId);
      connectionIssue='';
      if (!defaultBucket && list.some(task => task.bucketId === config.bucketId)) defaultBucket = config.bucketId;
      retryAt=failureCount=0;
      clearTimeout(retryTimer);
      renderAccount();
      render();
      if(firstSync&&$('preferences').open) refreshPushSettings();
      if(!bucketCheckedAt||Date.now()-bucketCheckedAt>60000) await refreshTaskBucket();
    }
  })().finally(()=>{syncInFlight=null;});
  return syncInFlight;
}
function plannerFailed(error) {
  const microsoftBusy=['temporarily_unavailable','server_error','no_network_connectivity'].includes(error.errorCode);
  if(error.temporary||microsoftBusy||!navigator.onLine) {
    connectionIssue=navigator.onLine
      ? 'Microsoft Planner ist vorübergehend nicht erreichbar'+(error.status===503?' (HTTP 503)':'')+'. Der Abgleich wird automatisch erneut versucht.'
      : 'Verbindung unterbrochen. Der Planer synchronisiert automatisch, sobald du wieder online bist.';
    const delay=Math.max(error.retryAt-Date.now()||0,Math.min(60000,2500*2**Math.min(failureCount++,5)));
    retryAt=Date.now()+delay;
    clearTimeout(retryTimer);
    retryTimer=setTimeout(()=>{if(activePage()) refreshPlanner();},Math.min(delay+50,2147483647));
    renderConnection();
    return;
  }
  const interactionRequired=window.msal?.InteractionRequiredAuthError;
  if(error.status===401||error.status===403||error.noPlan||(interactionRequired&&error instanceof interactionRequired)) {
    account=null;
    tasks=[];
    synced=null;
    setBuckets([]);
    bucketCheckedAt=0;
    bucketIssue='';
    stopPlanWatch();
    renderAccount();
  }
  connectionIssue=error.message;
  render();
}
async function refreshPlanner({manual=false}={}) {
  if(!account||!authReady||(!manual&&(!activePage()||Date.now()<retryAt))) return;
  if(manual) bucketCheckedAt=0;
  try {
    await sync();
    if(synced) watchPlan();
  } catch(error) {plannerFailed(error);}
}
async function persistRemark(id, edit) {
  const path = taskPath(id)+'/details';
  const base = edit.details || await graph(path);
  if ((base.description || '') === edit.text) return;
  if (!edit.details && base.description) {
    throw Object.assign(new Error('Die Bemerkung wurde gleichzeitig geändert. Dein Entwurf bleibt im Feld.'),{status:412});
  }
  try {
    await writeTask(path,'PATCH',{description:edit.text},base['@odata.etag']);
  } catch (error) {
    if (error.status !== 412) throw error;
    const latest = await graph(path);
    if ((latest.description || '') === edit.text) return;
    if ((latest.description || '') !== (base.description || '')) {
      throw Object.assign(new Error('Die Bemerkung wurde gleichzeitig geändert. Dein Entwurf bleibt im Feld.'),{status:412});
    }
    await writeTask(path,'PATCH',{description:edit.text},latest['@odata.etag']);
  }
}
async function persist(task, previous, remarkEdit) {
  if(saving) throw new Error('Eine Änderung wird bereits gespeichert.');
  const schedule=scheduleChanges(task,previous);
  if(demo) {
    const bucketId = previous?.bucketId === task.bucketId && previous ? task.bucketId : await resolveBucket(task.bucketId);
    const updated={...task,bucketId,id:task.id||crypto.randomUUID(),remark:remarkEdit?.text??previous?.remark??'',
      completed:task.status===100?(previous?.completed||today()):''};
    const next=previous?tasks.map(t=>t.id===previous.id?updated:t):[...tasks,updated];
    localStorage.setItem(demoTasksKey,JSON.stringify(next));
    tasks=next;
    render();
    return {task:updated};
  }
  if(!account) throw new Error('Bitte zuerst Microsoft Planner verbinden.');
  let created=false;
  let changed=false;
  let completionId;
  let saved=previous;
  let remarkError;
  saving=true;
  writeSequence++;
  try {
    const base=previous?.raw;
    const changes={...schedule};
    if(!base || previous.title!==task.title) changes.title=task.title;
    if(!previous || previous.bucketId!==task.bucketId) changes.bucketId=await resolveBucket(task.bucketId);
    const assignments={};
    for(const key of Object.keys(people)) {
      const id=config.users[key];
      if(task.owners.includes(key) && !base?.assignments?.[id]) assignments[id]={'@odata.type':'#microsoft.graph.plannerAssignment',orderHint:' !'};
      if(!task.owners.includes(key) && base?.assignments?.[id]) assignments[id]=null;
    }
    if(Object.keys(assignments).length) changes.assignments=assignments;
    if((previous?.colour||'')!==task.colour) {
      const categories={...(base?.appliedCategories||{})};
      for(const [key] of palette) if(key&&categories[key]) categories[key]=false;
      if(task.colour) categories[task.colour]=true;
      changes.appliedCategories=categories;
    }
    if(previous) {
      if(previous.status!==task.status) changes.percentComplete=task.status;
      if(Object.keys(changes).length) {
        const result=await writeTask(taskPath(task.id),'PATCH',changes,base['@odata.etag'],true);
        saved=result ? fromGraph(result) : {...task,bucketId:changes.bucketId??task.bucketId};
        changed=true;
      }
      if(changes.percentComplete===100) completionId=task.id;
    } else {
      const result=await writeTask('/planner/tasks','POST',{planId:config.planId,...changes});
      saved=fromGraph(result);
      created=true;
      changed=true;
      if(task.status) {
        try {
          const fresh=result['@odata.etag']?result:await graph(taskPath(result.id));
          const updated=await writeTask(taskPath(result.id),'PATCH',{percentComplete:task.status},fresh['@odata.etag'],true);
          saved=updated?fromGraph(updated):{...saved,status:task.status};
          if(task.status===100) completionId=result.id;
        } catch {
          msg('Die Aufgabe wurde erstellt. Den Status anschliessend in der vorhandenen Aufgabe setzen.');
        }
      }
    }
    if (remarkEdit) {
      try {
        await persistRemark(saved.id,remarkEdit);
        changed=true;
      } catch (error) { remarkError=error; }
    }
  } catch(error) {
    if(error.status===412) {
      saving=false;
      await refreshPlanner();
    }
    if(error.temporary) {
      plannerFailed(error);
      throw new Error('Microsoft hat das Speichern noch nicht bestätigt. Prüfe den Plan nach der automatischen Synchronisation.');
    }
    throw error;
  } finally { saving=false; }
  if(changed) planRevision('POST').catch(()=>{});
  if(completionId && config.pushEnabled && config.pushFromApp) {
    notifyCompletion(completionId).catch(()=>msg('Aufgabe gespeichert. Die Push-Meldung konnte gerade nicht ausgelöst werden.'));
  }
  await sync().then(watchPlan).catch(error=>{
    plannerFailed(error);
    msg((created?'Erstellt':'Gespeichert')+' in Microsoft Planner. Die Ansicht wird automatisch abgeglichen.',true);
  });
  return {task:tasks.find(item => item.id === saved.id) || saved,remarkError};
}
function writeTask(path,method,body,tag,returnRepresentation=false) {
  const headers={'Content-Type':'application/json'};
  if(method==='PATCH') {
    if(!tag) throw new Error('Versionsstand fehlt. Bitte die Ansicht neu laden.');
    headers['If-Match']=tag;
    if(returnRepresentation) headers.Prefer='return=representation';
  }
  return graph(path,{method,headers,body:JSON.stringify(body)});
}
async function runBusy(button, operation) {
  busyOperations++;
  button.disabled=true;
  try { await operation(); }
  catch(error) { msg(error.message); }
  finally {
    button.disabled=false;
    busyOperations--;
    applyAppUpdate();
  }
}
async function signIn() {
  signInRunning=true;
  if (localStorage.getItem(accountKey) === 'signed-out') localStorage.removeItem(accountKey);
  try {await msal.loginRedirect({scopes:signInScopes,prompt:'select_account',redirectStartPage:location.href});}
  finally {signInRunning=false;}
}
async function signOut() {
  const previous = account;
  localStorage.setItem(accountKey,'signed-out');
  account = null;
  tasks = [];
  synced = null;
  writeSequence++;
  bucketCheckedAt = 0;
  setBuckets([]);
  stopPlanWatch();
  renderAccount();
  render();
  await msal.logoutPopup({account:previous,postLogoutRedirectUri:redirectUri,mainWindowRedirectUri:appHome});
}
const sha=async value=>new Uint8Array(await crypto.subtle.digest('SHA-256',new TextEncoder().encode(value)));
const hex=bytes=>Array.from(bytes,byte=>byte.toString(16).padStart(2,'0')).join('');
async function planMatches(id) {
  return typeof id==='string'&&/^[A-Za-z0-9_-]{1,128}$/.test(id)&&hex(await sha(id))===config.planFingerprint;
}
async function connectPlan() {
  const candidates=[launchPlan,sessionStorage.getItem('navolta-launch-plan'),
    localStorage.getItem('navolta-connected-plan'),localStorage.getItem('navolta-plan-link')];
  let requested;
  for(const id of candidates) {
    if(await planMatches(id)) {requested=id;break;}
  }
  let plans=[];
  if(requested) {
    plans=[{id:requested}];
  } else {
    const memberships=await allGraph('/me/memberOf?$select=id',['User.Read']);
    for(const item of memberships) {
      if(hex(await sha(item.id))!==config.groupFingerprint) continue;
      plans=await allGraph('/groups/'+encodeURIComponent(item.id)+'/planner/plans');
      break;
    }
  }

  for(const plan of plans) {
    if(!(await planMatches(plan.id))) continue;
    const decode=value=>Uint8Array.from(atob(value),char=>char.charCodeAt(0));
    const key=await crypto.subtle.importKey('raw',await sha('Navolta Planer Konfiguration v1:'+plan.id),'AES-GCM',false,['decrypt']);
    const clear=await crypto.subtle.decrypt({name:'AES-GCM',iv:decode(config.iv)},key,decode(config.protectedConfig));
    const details=JSON.parse(new TextDecoder().decode(clear));
    requirePlanAccount(details.users);
    // A successful task read also confirms Microsoft grants this account access to the plan.
    const list=await allGraph('/planner/plans/'+encodeURIComponent(plan.id)+'/tasks');
    Object.assign(config,details,{planId:plan.id});
    localStorage.setItem('navolta-connected-plan',plan.id);
    return list;
  }
  throw Object.assign(new Error('Bitte den Link für «Navolta GL – Aufgaben» mit dem freigegebenen Microsoft-Konto öffnen.'),{noPlan:true});
}
function renderAccount() {
  $('signin').hidden=Boolean(account)||!authReady||!msal;
  $('signout').hidden=!account;
  $('account').textContent=account?.username||'Kein Microsoft-Konto angemeldet.';
  $('plannerLink').hidden=!account||!config.planId||!synced;
  $('folderLink').hidden=!account||!config.folderUrl||!synced;
  if(account&&config.planId&&synced) {
    $('plannerLink').href='https://planner.cloud.microsoft/ui/web/plan/'+encodeURIComponent(config.planId)+'/view/board?tid='+encodeURIComponent(config.tenantId);
    if(config.folderUrl) $('folderLink').href=config.folderUrl;
  }
}
async function setupMicrosoft() {
  if (!config.clientId || (!config.planId && !config.planFingerprint)) throw new Error('Die Microsoft-Konfiguration fehlt in der Bereitstellung.');
  if(!window.msal) {
    await new Promise((resolve,reject)=>{
      const s=el('script');s.src='./vendor/msal-browser.min.js';s.onload=resolve;
      s.onerror=()=>reject(new Error('Die Microsoft-Anmeldebibliothek konnte nicht geladen werden.'));
      document.head.append(s);
    });
  }
  msal=new window.msal.PublicClientApplication({
    auth:{clientId:config.clientId,authority:'https://login.microsoftonline.com/'+config.tenantId,redirectUri,navigateToLoginRequestUrl:true},
    cache:{cacheLocation:'localStorage'}
  });
  await msal.initialize();
  if(await planMatches(launchPlan)) localStorage.setItem('navolta-plan-link',launchPlan);
  const result=await msal.handleRedirectPromise().catch(error=>{
    connectionIssue=error.message;
    return null;
  });
  const previous = localStorage.getItem(accountKey);
  if (result?.account) {
    account = result.account;
  } else if (previous !== 'signed-out') {
    const accounts = msal.getAllAccounts({tenantId:config.tenantId});
    account = accounts.find(item => item.homeAccountId === previous) || (accounts.length === 1 ? accounts[0] : null);
    if (!account && !connectionIssue && navigator.onLine) {
      const session = await msal.ssoSilent({scopes:signInScopes}).catch(()=>null);
      account = session?.account || null;
    }
  }
  authReady=true;
  renderAccount();
  render();
  await refreshPlanner();
  applyAppUpdate();
}
function pushEndpoint(path) {
  return new URL(path,config.pushOrigin||location.origin);
}
async function planRevision(method,after,signal) {
  if(!config.pushOrigin||!account||!config.planId) return null;
  const url=pushEndpoint('/api/plan-revision');
  if(Number.isSafeInteger(after)) url.searchParams.set('after',after);
  const token=await msal.acquireTokenSilent({account,scopes:['User.Read']});
  const timeout=AbortSignal.timeout(method==='POST'?12000:25000);
  const response=await fetch(url,{
    method,cache:'no-store',headers:{Authorization:'Bearer '+token.accessToken},
    signal:signal?(AbortSignal.any?.([signal,timeout])||signal):timeout,keepalive:method==='POST'
  });
  if(!response.ok) throw new Error('Der Plan konnte nicht sofort abgeglichen werden.');
  const {revision}=await response.json();
  return Number.isSafeInteger(revision)&&revision>=0?revision:null;
}
function stopPlanWatch() {
  planWatch?.abort();
  planWatch=null;
}
function watchPlan() {
  if(!activePage()||planWatch||!account||!config.planId||!config.pushOrigin) return;
  const watch=planWatch=new AbortController();
  (async()=>{
    while(!watch.signal.aborted&&activePage()&&account) {
      try {
        const start=Date.now();
        const revision=await planRevision('GET',seenRevision,watch.signal);
        if(watch.signal.aborted) break;
        if(revision===null) throw new Error('Ungültige Planversion');
        if(revision!==seenRevision) {
          seenRevision=revision;
          await refreshPlanner();
        } else if(Date.now()-start<1000) await wait(1000);
      } catch {
        if(!watch.signal.aborted) await wait(15000);
      }
    }
  })().finally(()=>{if(planWatch===watch) planWatch=null;});
}
async function pushRequest(path, method, payload) {
  const token=await msal.acquireTokenSilent({account,scopes:['User.Read']});
  const headers={'Content-Type':'application/json',Authorization:'Bearer '+token.accessToken};
  const response=await fetch(pushEndpoint(path),{method,headers,body:JSON.stringify(payload),signal:AbortSignal.timeout(12000)});
  if(response.status===409) throw new Error('Dieses Gerät ist bereits für das andere Konto angemeldet.');
  if(!response.ok) {
    const error=new Error(response.status===410?'Diese Geräteanmeldung ist abgelaufen. Schalte Push aus und wieder ein.':'Der Push-Dienst konnte den Vorgang nicht abschliessen. Bitte nochmals versuchen.');
    error.status=response.status;
    throw error;
  }
  return response.json();
}
async function notifyCompletion(id) {
  const token=await msal.acquireTokenSilent({account,scopes:['User.Read','Tasks.ReadWrite']});
  const headers={'Content-Type':'application/json',Authorization:'Bearer '+token.accessToken};
  for(let attempt=0;attempt<3;attempt++) {
    const response=await fetch(pushEndpoint('/api/complete-app'),{
      method:'POST',headers,body:JSON.stringify({id}),signal:AbortSignal.timeout(20000)
    }).catch(()=>null);
    if(response?.ok) return;
    if(response && ![409,429,502,503,504].includes(response.status)) break;
    await new Promise(resolve=>setTimeout(resolve,600*(attempt+1)));
  }
  throw new Error('Push konnte nicht ausgelöst werden.');
}
function browserSupportsPush() {
  return !demo && config.pushEnabled && 'Notification' in window && 'serviceWorker' in navigator && 'PushManager' in window;
}
function getPushKey() {
  pushKeyRequest ||= fetch(pushEndpoint('/api/key'),{signal:AbortSignal.timeout(9000)}).then(async response=>{
    if(!response.ok) throw new Error('Der Push-Dienst ist derzeit nicht erreichbar.');
    const {key}=await response.json();
    return Uint8Array.from(atob(key.replace(/-/g,'+').replace(/_/g,'/')),character=>character.charCodeAt(0));
  }).catch(error=>{pushKeyRequest=null;throw error;});
  return pushKeyRequest;
}
function pushPreferenceKey() {
  return appKey+'-push-'+account.localAccountId;
}
function showPushState(active) {
  const blocked=Notification.permission==='denied';
  $('push').checked=active;
  $('pushTest').hidden=!active||blocked;
  $('pushNote').textContent=blocked?pushPermissionMessage():active
    ? 'Push ist auf diesem Gerät eingeschaltet. Neue Meldungen erscheinen auch bei geschlossener App.'
    : 'Push ist auf diesem Gerät ausgeschaltet. Hier kannst du ihn einschalten.';
}
function pushPermissionMessage() {
  return android
    ? 'Benachrichtigungen sind blockiert. Erlaube sie für Navolta oder Chrome in den Handy-Einstellungen und in Chrome für diese Seite.'
    : 'Benachrichtigungen sind blockiert. Erlaube sie in den Geräte- oder Browser-Einstellungen.';
}
function refreshPushSettings() {
  if(settingPush||pushInspection) return;
  pushInspection=currentPush().catch(error=>{$('pushNote').textContent=error.message;})
    .finally(()=>{pushInspection=null;});
}
async function currentPush() {
  const button=$('push');
  button.disabled=true;
  $('pushTest').hidden=true;
  if(!account || !config.pushEnabled) {
    $('pushNote').textContent='Melde dich mit Microsoft an, um Push für dieses Gerät zu verwalten.';
    return;
  }
  if(!browserSupportsPush()) {
    $('pushNote').textContent=android
      ? 'Öffne den Planer in Chrome und installiere ihn als App, um Push einzuschalten.'
      : 'Auf iPhone und iPad die App zuerst zum Home-Bildschirm hinzufügen und dort öffnen.';
    return;
  }
  // Device push uses the Microsoft account. It does not depend on Planner task availability.
  if(!synced) {
    $('pushNote').textContent='Microsoft-Konto für Push wird geprüft.';
    await pushRequest('/api/plan-revision','GET');
  }
  const registration=await Promise.race([navigator.serviceWorker.ready,wait(5000).then(()=>null)]);
  if(!registration) {
    $('pushNote').textContent='Die App bereitet Push vor. Bitte öffne die Einstellungen erneut.';
    return;
  }
  let subscription=await registration.pushManager.getSubscription();
  const previouslyEnabled=localStorage.getItem(pushPreferenceKey())==='on';
  const active=Boolean(subscription)&&previouslyEnabled;
  if(active&&Notification.permission!=='denied') {
    try {
      const state=await pushRequest('/api/subscription/status','POST',subscription);
      if(!state.enabled) await pushRequest('/api/subscription','PUT',subscription);
    } catch(error) {
      // The previous consent remains recorded so a temporary outage can be retried.
      $('push').checked=true;
      $('pushNote').textContent=error.message;
      $('pushTest').hidden=true;
      pushContext={registration,subscription,applicationServerKey:null};
      button.disabled=false;
      return;
    }
  }
  let applicationServerKey;
  try {if(Notification.permission!=='denied') applicationServerKey=await getPushKey();}
  catch(error) {
    if(!active) throw error;
  }
  if(!active && !subscription) localStorage.removeItem(pushPreferenceKey());
  pushContext={registration,subscription,applicationServerKey};
  showPushState(active);
  button.disabled=false;
}
async function clearLocalNotices() {
  const state=await serviceMessage('notifications:clear');
  if(state) showNotifications(state);
}
async function setPush(enabled) {
  const {registration,applicationServerKey}=pushContext;
  let {subscription}=pushContext;
  if(enabled) {
    if(Notification.permission==='denied') {
      throw new Error(pushPermissionMessage());
    }
    if(!applicationServerKey && !subscription) throw new Error('Der Push-Dienst ist momentan nicht erreichbar.');
    const existing=subscription;
    // Subscribe directly from the switch gesture. iOS can show its permission prompt here.
    subscription ||= await registration.pushManager.subscribe({userVisibleOnly:true,applicationServerKey});
    try {await pushRequest('/api/subscription','PUT',subscription);}
    catch(error) {
      if(!existing) await subscription.unsubscribe().catch(()=>{});
      throw error;
    }
    localStorage.setItem(pushPreferenceKey(),'on');
  } else {
    if(subscription) {
      const deleted=await pushRequest('/api/subscription','DELETE',subscription).then(()=>true,()=>false);
      const unsubscribed=await subscription.unsubscribe().then(()=>true,()=>false);
      if(!deleted && !unsubscribed) throw new Error('Push konnte nicht ausgeschaltet werden. Bitte versuche es erneut.');
    }
    localStorage.removeItem(pushPreferenceKey());
    subscription=null;
    await clearLocalNotices().catch(()=>{});
  }
  pushContext.subscription=subscription;
  showPushState(enabled);
}
async function serviceMessage(type) {
  if(!('serviceWorker' in navigator)) return null;
  const registration=await navigator.serviceWorker.getRegistration();
  const worker=type==='app:version'?navigator.serviceWorker.controller:registration?.active;
  if(!worker) return null;
  return new Promise((resolve,reject)=>{
    const channel=new MessageChannel();
    const timeout=setTimeout(()=>{channel.port1.close();reject(new Error('Meldungen konnten nicht geladen werden.'));},5000);
    channel.port1.onmessage=event=>{
      clearTimeout(timeout);
      channel.port1.close();
      resolve(event.data);
    };
    worker.postMessage({type},[channel.port2]);
  });
}
function showNotifications(state={items:[],count:0}) {
  const notificationItems=Array.isArray(state.items)?state.items:[];
  const count=Number.isSafeInteger(state.count)&&state.count>0?state.count:0;
  $('noticeBadge').textContent=count>99?'99+':String(count);
  $('noticeBadge').hidden=count===0;
  $('noticeButton').setAttribute('aria-label',count?'Meldungen öffnen, '+count+' ungelesen':'Meldungen öffnen');
  $('notificationRead').hidden=count===0;
  $('notificationEmpty').hidden=notificationItems.length!==0;
  $('notificationList').hidden=notificationItems.length===0;
  $('notificationList').replaceChildren(...notificationItems.map(item=>{
    const row=el('li');
    const time=el('time',notificationDate.format(new Date(item.at)));
    time.dateTime=new Date(item.at).toISOString();
    row.append(el('strong',item.test?'Testmeldung':'Aufgabe abgeschlossen'),time);
    return row;
  }));
  const apply=count?navigator.setAppBadge?.(count):navigator.clearAppBadge?.();
  apply?.catch(()=>{});
}
async function refreshNotices() {
  const state=await serviceMessage('notifications:read');
  if(state) showNotifications(state);
}
const viewKey=appKey+'-view-after-update';
function restoreView() {
  const saved=sessionStorage.getItem(viewKey);
  if(!saved) return;
  sessionStorage.removeItem(viewKey);
  try {
    const previous=JSON.parse(saved);
    if(['board','gantt','report','guide'].includes(previous.tab)) tab=previous.tab;
    if(/^\d{4}-\d{2}-\d{2}$/.test(previous.day)) focusDay=previous.day;
    for(const id of ['scale','search','owner','colour','group']) if (previous[id] != null) $(id).value=previous[id];
  } catch { /* Use the normal opening view. */ }
}
function applyAppUpdate() {
  if(pendingRelease<=release||!pendingRelease||!activePage()||!authReady||signInRunning||
    reloading||saving||settingPush||busyOperations||document.querySelector('dialog[open]')) return;
  const applied=sessionStorage.getItem(appKey+'-applied-release');
  if(applied===String(pendingRelease)) return;
  const controls=Object.fromEntries(['scale','search','owner','colour','group'].map(id=>[id,$(id).value]));
  sessionStorage.setItem(viewKey,JSON.stringify({tab,day:focusDay,...controls}));
  sessionStorage.setItem(appKey+'-applied-release',String(pendingRelease));
  reloading=true;
  location.reload();
}
async function readAppVersion() {
  const info=await serviceMessage('app:version').catch(()=>null);
  if(Number.isSafeInteger(info?.version)&&info.version>release) {
    pendingRelease=info.version;
    applyAppUpdate();
  }
}
async function checkAppUpdate() {
  if(!workerRegistration||!activePage()||Date.now()-lastUpdateCheck<8000) return;
  lastUpdateCheck=Date.now();
  await workerRegistration.update().catch(()=>{});
  await readAppVersion();
}
function resumeApp() {
  if(!activePage()) {
    stopPlanWatch();
    return;
  }
  if(!synced||Date.now()-synced>3500) refreshPlanner();
  else watchPlan();
  checkAppUpdate();
  applyAppUpdate();
  if($('preferences').open) refreshPushSettings();
}
function installInstructions() {
  const copyEdgeLink=copyDesktopInstallLink();
  const alreadyInstalled=installed()&&!androidEdge&&!copyEdgeLink;
  const caption = androidEdge?'App-Link für Chrome kopieren' : copyEdgeLink?'App-Link für Edge kopieren':'App installieren';
  const hint = android
    ? alreadyInstalled
      ? 'Der App-Symbolindikator erscheint bei erlaubten Benachrichtigungen gemäss deinen Android-Einstellungen.'
      : 'Öffne denselben Link in Chrome. Wähle im Menü «App installieren» und öffne danach das grüne Navolta-Symbol. Auf Samsung kannst du den App-Symbolindikator in den Handy-Einstellungen einschalten.'
    : alreadyInstalled?'Navolta Planer GL ist als App geöffnet.'
      : appleMobile?'Öffne den Planer in Safari und wähle «Teilen → Zum Home-Bildschirm».'
        : windowsInstallHint;
  for (const id of ['install','guideInstall']) {
    $(id).hidden=alreadyInstalled;
    $(id).textContent=caption;
    $(id+'Hint').textContent=hint;
  }
}
async function requestInstall(hint) {
  if (androidEdge || copyDesktopInstallLink()) {
    const link = new URL(appHome);
    link.searchParams.set('app',appKey);
    const plan=config.planId||localStorage.getItem('navolta-plan-link')||launchPlan;
    if(await planMatches(plan)) link.hash='plan='+encodeURIComponent(plan);
    await navigator.clipboard.writeText(link.href);
    hint.textContent=androidEdge ? 'Link kopiert. Öffne ihn in Chrome und wähle «App installieren».' : 'Link kopiert. '+windowsInstallHint;
  } else if (installPrompt) {
    const prompt=installPrompt;
    installPrompt=null;
    await prompt.prompt();
  } else if (!appleMobile && typeof navigator.install === 'function') {
    await navigator.install().catch(()=>{hint.textContent=windowsInstallHint;});
  } else {
    hint.textContent=appleMobile ? 'Öffne den Planer in Safari und wähle «Teilen → Zum Home-Bildschirm».' : windowsInstallHint;
  }
}
async function pdf() {
  const list=shown();
  return makeReport({
    demo, date:short(today()), counts:allCounts(list), rows:reportRows(list),
    filter:[$('search').value.trim(),...['owner','colour','bucketFilter'].filter(id=>$(id).value).map(id=>$(id).selectedOptions[0].text)].filter(Boolean).join(' / ')
  });
}
function filename() { return 'Navolta_Statusbericht_'+today()+'_'+new Date().toISOString().slice(11,23).replace(/[:.]/g,'')+'Z.pdf'; }
function wire() {
  for(const [key,name] of palette) {
    if(key) $('colour').add(new Option(name,key));
    $('taskForm').elements.colour.add(new Option(name,key));
  }
  bucketColourOptions($('newBucketColour'));
  renderGuideTables();
  installInstructions();
  for(const button of document.querySelectorAll('[data-tab]')) button.onclick=()=>{tab=button.dataset.tab;render();};
  for(const link of document.querySelectorAll('.guide-index a')) link.onclick=event=>{
    event.preventDefault();
    $(link.hash.slice(1)).scrollIntoView({block:'start'});
  };
  for(const button of document.querySelectorAll('.cancel')) button.onclick=()=>{
    if (!saving) button.closest('dialog').close();
  };
  for(const dialog of document.querySelectorAll('dialog')) {
    dialog.addEventListener('close',applyAppUpdate);
    dialog.addEventListener('cancel',event=>{if(saving||dialog.querySelector('form[inert]')) event.preventDefault();});
  }
  $('editor').addEventListener('close',()=>{remarkRequest++;resetRemarkSelection();resetFiles();});
  resetRemarkSelection = wireRemark($('remark'),$('remarkTools'),$('remarkSize'),()=>{
    remarkStatus(readRemark($('remark')).length > remarkLimit ? 'Kürze die Bemerkung. Inklusive Formatierung sind höchstens 4000 Zeichen möglich.' : '');
  });
  $('reloadRemark').onclick=()=>loadRemark(editTask);
  for(const id of ['owner','colour','scale','bucketFilter','group']) $(id).onchange=render;
  $('search').oninput=render;
  $('prev').onclick=()=>{focusDay=period().shift(-1);render();};
  $('next').onclick=()=>{focusDay=period().shift(1);render();};
  $('today').onclick=()=>{focusDay=today();render();};
  $('new').onclick=()=>openEditor();
  $('manageBuckets').onclick=()=>{
    bucketMessage('');
    renderBucketManager();
    $('bucketManager').showModal();
  };
  $('bucketForm').onsubmit=event=>{
    event.preventDefault();
    const data = new FormData(event.target);
    runBucketWrite(event.submitter,async()=>{
      const {bucket,created} = await ensureBucket(data.get('name'),data.get('colour'));
      bucketMessage(created ? `«${bucket.name}» ist jetzt auswählbar.` : `«${bucket.name}» ist bereits vorhanden.`);
      event.target.reset();
    });
  };
  $('refresh').onclick=()=>runBusy($('refresh'),async()=>{msg('');await refreshPlanner({manual:true});});
  $('settings').onclick=()=>{
    $('preferences').showModal();
    installInstructions();
    refreshPushSettings();
  };
  $('signin').onclick=()=>runBusy($('signin'),signIn);
  $('quickSignIn').onclick=()=>runBusy($('quickSignIn'),signIn);
  $('signout').onclick=()=>runBusy($('signout'),signOut);
  $('push').disabled=true;
  $('pushNote').textContent=demo?'Melde dich im gemeinsamen Plan an, um Push einzuschalten.':'Melde dich mit Microsoft an, um Push für dieses Gerät zu verwalten.';
  $('push').onchange=async()=> {
    const desired=$('push').checked;
    settingPush=true;
    $('push').disabled=true;
    try {await setPush(desired);}
    catch(error) {
      $('push').checked=!desired;
      $('pushNote').textContent=Notification.permission==='denied'||error.name==='NotAllowedError'||/permission denied/i.test(error.message)
        ?pushPermissionMessage()
        :error.message;
    } finally {
      $('push').disabled=false;
      settingPush=false;
      applyAppUpdate();
    }
  };
  $('pushTest').onclick=async()=>{
    const button=$('pushTest');
    button.disabled=true;
    try {
      await pushRequest('/api/test','POST',pushContext.subscription);
      $('pushNote').textContent='Testmeldung an dieses Gerät gesendet.';
    } catch(error) {$('pushNote').textContent=error.message;}
    finally {button.disabled=false;}
  };
  $('noticeButton').onclick=()=>{
    if(!$('notificationCenter').open) $('notificationCenter').showModal();
    refreshNotices().catch(()=>{});
  };
  $('notificationRead').onclick=()=>runBusy($('notificationRead'),clearLocalNotices);
  if('serviceWorker' in navigator) {
    navigator.serviceWorker.addEventListener('message',event=>{
      if(event.data?.type==='notifications:update') showNotifications(event.data.state);
      if(event.data?.type==='notifications:open') $('noticeButton').click();
    });
    navigator.serviceWorker.addEventListener('controllerchange',()=>{
      refreshNotices().catch(()=>{});
      readAppVersion();
      if($('preferences').open) refreshPushSettings();
    });
  }
  window.addEventListener('pageshow',()=>{
    resumeApp();
    refreshNotices().catch(()=>{});
    if(new URLSearchParams(location.search).has('meldungen') && !$('notificationCenter').open) {
      $('notificationCenter').showModal();
    }
  });
  window.addEventListener('focus',resumeApp);
  window.addEventListener('online',resumeApp);
  window.addEventListener('offline',()=>{
    stopPlanWatch();
    if(account) plannerFailed(new Error('Offline'));
  });
  document.addEventListener('visibilitychange',resumeApp);
  for (const id of ['install','guideInstall']) $(id).onclick=()=>runBusy($(id),()=>requestInstall($(id+'Hint')));
  $('taskForm').onsubmit=async event=>{
    event.preventDefault();
    if (remarkConflict) return;
    const button=event.submitter;
    const data=new FormData(event.target);
    const owners=Object.keys(people).filter(key=>data.has(key));
    const task={...editTask,title:data.get('title').trim(),start:data.get('start'),startTime:data.get('startTime'),
      due:data.get('due'),dueTime:data.get('dueTime'),status:Number(data.get('status')),colour:data.get('colour'),
      bucketId:data.get('bucketId'),owners};
    if(!task.title) return;
    button.disabled=true;
    $('formError').hidden=true;
    try {
      const remark = $('remark').isContentEditable ? readRemark($('remark')) : remarkInitial;
      if (remark.length > remarkLimit && remark !== remarkInitial) throw new Error('Kürze die Bemerkung auf höchstens 4000 Zeichen inklusive Formatierung.');
      $('taskForm').inert=true;
      if(hasFiles()){
        if(!config.driveId||!config.folderId) throw new Error('Der SharePoint-Ordner ist nicht eingerichtet.');
        button.textContent='Zugriff prüfen …';
        await requestToken(['Files.ReadWrite.All']).catch(()=>{throw new Error('Bitte Microsoft-Zugriff auf SharePoint bestätigen und Pop-ups erlauben. Danach erneut speichern.');});
      }
      button.textContent='Speichern …';
      const outcome = await persist(task,editTask,remark === remarkInitial ? null : {text:remark,details:remarkDetails});
      if (outcome.remarkError) {
        editTask = outcome.task;
        fillBucketSelect(editTask.bucketId);
        const conflict = outcome.remarkError.status === 412;
        if (conflict) {
          remarkConflict = true;
          remarkEnabled(false);
        }
        remarkStatus(conflict ? outcome.remarkError.message : 'Die Bemerkung konnte noch nicht bestätigt werden. Dein Entwurf bleibt im Feld.',conflict);
        $('formError').textContent='Die Aufgabe ist gespeichert. Die Bemerkung ist noch offen.';
        $('formError').hidden=false;
        return;
      }
      if(hasFiles()){
        editTask=outcome.task;
        fillBucketSelect(editTask.bucketId);
        if(remark!==remarkInitial){
          remarkInitial=remark;
          remarkDetails={...remarkDetails,description:remark};
        }
        button.textContent='Dateien hochladen …';
        try{
          await saveFiles(config,taskPath(editTask.id)+'/details',graph,writeTask);
          planRevision('POST').catch(()=>{});
          refreshPlanner().catch(()=>{});
        }catch(error){
          $('fileStatus').textContent='Upload oder Verknüpfung ausstehend.';
          $('formError').textContent='Aufgabe gespeichert. Anhänge noch offen. '+error.message+' Bitte erneut speichern.';
          $('formError').hidden=false;
          return;
        }
      }
      $('editor').close();
    }
    catch(error) {
      $('formError').textContent=error.status===412?'Die Aufgabe wurde inzwischen geändert. Schliesse das Formular und öffne sie erneut.':error.message;
      $('formError').hidden=false;
    } finally {$('taskForm').inert=false;button.textContent='Speichern';button.disabled=false;applyAppUpdate();}
  };
  $('download').onclick=()=>runBusy($('download'),async()=>{
    const url=URL.createObjectURL(await pdf());
    const link=el('a');link.href=url;link.download=filename();link.click();
    setTimeout(()=>URL.revokeObjectURL(url),60000);
  });
  $('archive').onclick=()=>runBusy($('archive'),async()=>{
    const path='/drives/'+encodeURIComponent(config.driveId)+'/items/'+encodeURIComponent(config.folderId)+':/'+encodeURIComponent(filename())+':/content';
    await graph(path,{method:'PUT',headers:{'Content-Type':'application/pdf'},body:await pdf()},['Files.ReadWrite.All']);
    msg('PDF im SharePoint-Ordner abgelegt.',true);
  });
  window.addEventListener('beforeinstallprompt',event=>{event.preventDefault();installPrompt=event;});
  window.addEventListener('appinstalled',installInstructions);
}
wire();
restoreView();
if('serviceWorker' in navigator) {
  navigator.serviceWorker.register('./sw.js',{updateViaCache:'none'}).then(registration=>{
    workerRegistration=registration;
    resumeApp();
    return refreshNotices();
  }).catch(()=>{});
  setInterval(()=>{checkAppUpdate();applyAppUpdate();},15000);
}
if(demo) {
  tasks=readDemoList(demoTasksKey,sample());
  const demoIds = ['sample-akontos','sample-bestellungen','sample-simon','sample-gl','sample-projekte'];
  const demoPresets = [presets[0],presets[1],presets[2],presets[5],presets[8]];
  setBuckets(readDemoList(demoBucketsKey,demoPresets.map((bucket,index)=>({...bucket,id:demoIds[index]}))));
  $('account').textContent='Private Vorschau mit Beispieldaten.';
}
render();
if(!demo) {
  setInterval(()=>refreshPlanner(),25000);
  setupMicrosoft().catch(error=>{authReady=true;renderAccount();plannerFailed(error);});
}
