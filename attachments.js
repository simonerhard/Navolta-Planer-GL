const byId=id=>document.getElementById(id);
const picker=byId('filePicker'), list=byId('fileList'), zone=byId('fileZone');
const note=text=>byId('fileStatus').textContent=text;
const pending=[];
let existing=[];
const encodeKey=url=>url.replace(/[.:%@#]/g,c=>'%'+c.charCodeAt(0).toString(16).toUpperCase());
function decoded(key){
  return key.replace(/%(2e|3a|25|40|23)/ig,(_,hex)=>String.fromCharCode(parseInt(hex,16)));
}
function link(url,label){
  const a=document.createElement('a');
  a.textContent=label;
  if(/^https?:\/\//i.test(url)){
    a.href=url;
    a.target='_blank';
    a.rel='noopener noreferrer';
  }
  return a;
}
function render(){
  list.replaceChildren();
  for(const [key,value] of existing){
    const url=decoded(key);
    const row=document.createElement('li');
    row.append(link(url,value.alias||url));
    list.append(row);
  }
  for(const item of pending){
    const row=document.createElement('li');
    const name=item.url?link(item.url,item.file.name):document.createElement('span');
    name.textContent=item.file.name+' · '+(item.url?'in SharePoint, Verknüpfung offen':Math.max(1,Math.ceil(item.file.size/1024))+' KB');
    const remove=document.createElement('button');
    remove.type='button';
    remove.textContent='Entfernen';
    remove.onclick=()=>{
      pending.splice(pending.indexOf(item),1);
      note(item.url?'Die Datei bleibt in SharePoint.':'');
      render();
    };
    row.append(name,remove);
    list.append(row);
  }
}
export function loadFiles(refs={}){
  existing=Object.entries(refs||{}).filter(([k,v])=>v&&!k.startsWith('@'));
  render();
}
export function resetFiles(){
  pending.length=0;
  picker.value='';
  note('');
  loadFiles();
}
function add(files){
  if(picker.form.inert)return;
  const errors=[];
  for(const file of files){
    if(existing.length+pending.length>=15){ errors.push('Maximal 15 Anhänge pro Aufgabe.'); break; }
    if(!file.size||file.size>50000000){errors.push(file.name+' ist leer oder grösser als 50 MB.');continue;}
    if(pending.some(i=>i.file.name===file.name&&i.file.lastModified===file.lastModified&&i.file.size===file.size))continue;
    const clean=file.name.replace(/["*:<>?\/\\|#%]/g,'_').replace(/[. ]+$/,'');
    const filename='GL-'+crypto.randomUUID().slice(0,12)+'-'+clean.slice(-120);
    pending.push({file,filename});
  }
  note(errors.join(' '));
  render();
}
byId('pickFiles').onclick=()=>picker.click();
picker.onchange=()=>{add(picker.files);picker.value='';};
zone.ondragover=e=>{e.preventDefault();zone.classList.add('over');};
zone.ondragleave=()=>zone.classList.remove('over');
zone.ondrop=e=>{e.preventDefault();zone.classList.remove('over');add(e.dataTransfer.files);};
export const hasFiles=()=>pending.length>0;
export async function saveFiles(config,path,graph,writeTask){
  const base='/drives/'+encodeURIComponent(config.driveId)+'/items/'+encodeURIComponent(config.folderId)+':/';
  for(let attempt=0;attempt<2;attempt++){
    const details=await graph(path);
    loadFiles(details.references);
    const linked=new Set(existing.map(([key])=>decoded(key)));
    const remaining=pending.filter(item=>!item.url||!linked.has(item.url));
    if(!remaining.length)return;
    if(existing.length+remaining.length>15) throw new Error('Maximal 15 Anhänge inklusive vorhandener Links. Entferne Dateien aus der Auswahl.');
    const references={};
    for(const [index,item] of remaining.entries()){
      if(!item.url){
        note('Hochladen '+(index+1)+' von '+remaining.length+' · '+item.file.name);
        const uploaded=await graph(base+encodeURIComponent(item.filename)+':/content',{
          method:'PUT',body:item.file,headers:{'Content-Type':'application/octet-stream'},signal:AbortSignal.timeout(300000)
        },['Files.ReadWrite.All']);
        if(!uploaded?.webUrl?.startsWith('https://'))throw new Error('SharePoint hat keinen Dateilink geliefert.');
        item.url=uploaded.webUrl;
        render();
      }
      references[encodeKey(item.url)]={'@odata.type':'microsoft.graph.plannerExternalReference',alias:item.file.name.slice(-120),type:'Other'};
    }
    note('Dateien mit Aufgabe verknüpfen …');
    try{
      await writeTask(path,'PATCH',{references},details['@odata.etag']);
      return;
    }catch(error){
      if(error.status!==412||attempt)throw error;
    }
  }
}
