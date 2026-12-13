export const zone = 'Europe/Zurich';
export const dayMS = 86400000;
const minuteMS = 60000;
const dayFormat = new Intl.DateTimeFormat('en-CA',{timeZone:zone,year:'numeric',month:'2-digit',day:'2-digit'});
const clockFormat = new Intl.DateTimeFormat('en-GB',{timeZone:zone,hour:'2-digit',minute:'2-digit',hourCycle:'h23'});
const shortFormat = new Intl.DateTimeFormat('de-CH',{timeZone:'UTC',day:'2-digit',month:'2-digit',year:'numeric'});

export const iso = value => {
  const {year,month,day} = Object.fromEntries(dayFormat.formatToParts(new Date(value)).map(({type,value})=>[type,value]));
  return year+'-'+month+'-'+day;
};
export const today = () => iso(Date.now());
export const clock = value => clockFormat.format(new Date(value));
export const dayNumber = value => Date.parse(value+'T00:00:00Z')/dayMS;
export const dayISO = value => new Date(value*dayMS).toISOString().slice(0,10);
export const short = value => value ? shortFormat.format(dayNumber(value)*dayMS) : '–';
export const timeNumber = value => Number(value.slice(0,2))*60+Number(value.slice(3));
export const timeText = minutes => String(Math.floor(minutes/60)).padStart(2,'0')+':'+String(minutes%60).padStart(2,'0');
export const dateLabel = (day,time) => day ? short(day)+(time?' '+time:'') : '–';

function zurichInstant(day,time) {
  const nominal=Date.parse(day+'T'+time+':00Z');
  if(!Number.isFinite(nominal)) return null;
  // Resolve both offsets around a clock change. A repeated time uses its first occurrence.
  const candidates=new Set([-dayMS,dayMS].map(delta=>{
    const sample=nominal+delta;
    const local=Date.parse(iso(sample)+'T'+clock(sample)+':00Z');
    return nominal-(local-sample);
  }));
  return [...candidates].sort((a,b)=>a-b).find(value=>iso(value)===day&&clock(value)===time)??null;
}

function dateOnly(value,kind) {
  const date=new Date(value);
  const seconds=date.getUTCSeconds();
  if(kind==='due'&&seconds===59&&clock(value)==='23:59') return true;
  return value%minuteMS===0 && (clock(value)==='00:00' ||
    (date.getUTCMinutes()===0 && [0,12].includes(date.getUTCHours())));
}

export function plannerSchedule(value,kind) {
  const instant=Date.parse(value);
  if(!Number.isFinite(instant)) return {day:'',time:''};
  return {day:iso(instant),time:dateOnly(instant,kind)?'':clock(instant)};
}

function plannerDateTime(day,time,kind) {
  if(!day) return null;
  const instant=zurichInstant(day,time||(kind==='due'?'23:59':'00:00'));
  if(instant===null) throw new Error('Diese Uhrzeit gibt es am gewählten Tag wegen der Zeitumstellung in der Schweiz nicht.');
  // Date-only tasks in the earlier app used noon UTC. Planner also uses midnight.
  const extraSeconds=time ? Number(dateOnly(instant,kind)) : kind==='due'?59:0;
  return new Date(instant+extraSeconds*1000).toISOString();
}

export function scheduleChanges(task,previous) {
  const changes={};
  const raw=previous?.raw;
  for(const [key,label] of [['start','den Start'],['due','die Fälligkeit']]) {
    const time=task[key+'Time']||'';
    if(time&&!task[key]) throw new Error('Wähle für '+label+' auch ein Datum.');
    if(!raw||task[key]!==previous[key]||time!==(previous[key+'Time']||'')) {
      changes[key+'DateTime']=plannerDateTime(task[key],time,key);
    }
  }
  const from=Object.hasOwn(changes,'startDateTime')?changes.startDateTime:raw?.startDateTime;
  const to=Object.hasOwn(changes,'dueDateTime')?changes.dueDateTime:raw?.dueDateTime;
  if(Object.keys(changes).length&&from&&to&&Date.parse(from)>Date.parse(to)) {
    if(task.start>task.due || (task.startTime&&task.dueTime)) {
      throw new Error('Der Start liegt nach der Fälligkeit.');
    }
    // An unchanged legacy date-only field can be stored at noon or midnight.
    if(!task.startTime) changes.startDateTime=plannerDateTime(task.start,'','start');
    if(!task.dueTime) changes.dueDateTime=plannerDateTime(task.due,'','due');
  }
  return changes;
}

export function isPastDue(task,now=Date.now()) {
  if(task.status===100||!task.due) return false;
  if(!task.dueTime) return task.due<iso(now);
  const saved=Date.parse(task.raw?.dueDateTime);
  const instant=Number.isFinite(saved)?saved:zurichInstant(task.due,task.dueTime);
  return instant!==null&&instant<now;
}

export function hourSlot(day,hour) {
  const startTime=timeText(hour*60);
  const start=zurichInstant(day,startTime);
  if(start===null) return null;
  const end=start+60*minuteMS;
  const due=iso(end), dueTime=clock(end);
  // On the autumn clock change the same local hour occurs twice.
  return {start:day,startTime,due,dueTime:dueTime===startTime?timeText((hour+1)*60):dueTime};
}
