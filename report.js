const encoder = new TextEncoder();
const bytes = text => encoder.encode(text);
const rgbGreen = '0.09 0.25 0.21';
const rgbMuted = '0.28 0.36 0.34';
const extra = new Map([['€',128],['’',146],['‘',145],['–',150],['—',151],['„',132],['“',147],['”',148],['…',133],['•',149]]);
function pdfString(text) {
  return Array.from(String(text).normalize('NFC'), char => {
    const code = extra.get(char) ?? char.codePointAt(0);
    if (code < 32 || code === 127 || code > 255) return '?';
    if (code >= 128) return '\\' + code.toString(8).padStart(3,'0');
    return char === '(' || char === ')' || char === '\\' ? '\\' + char : char;
  }).join('');
}
function wrap(value, maxWidth, fontSize) {
  const ctx = document.createElement('canvas').getContext('2d');
  ctx.font = fontSize + 'px Arial';
  const lines = [];
  let line = '';
  for (const word of String(value).split(/\s+/u)) {
    const joined = line ? line+' '+word : word;
    if (ctx.measureText(joined).width <= maxWidth) {
      line = joined;
      continue;
    }
    if(line) lines.push(line);
    line = '';
    for(const char of word) {
      if(line && ctx.measureText(line+char).width>maxWidth) {lines.push(line);line='';}
      line+=char;
    }
  }
  return [...lines,line];
}
function txt(x,y,value,size=10,bold=false,color=rgbMuted) {
  return `BT /${bold?'B':'R'} ${size} Tf ${color} rg 1 0 0 1 ${x} ${y} Tm (${pdfString(value)}) Tj ET\n`;
}
const positions = [43, 248, 337, 440, 499];
const widths = [194, 79, 93, 50, 53];

export async function makeReport({demo,date,counts,rows,filter}) {
  const response = await fetch(new URL('./report-logo.jpg',import.meta.url));
  if(!response.ok) throw new Error('Das Navolta-Logo ist für den PDF-Export nicht verfügbar.');
  const logo = new Uint8Array(await response.arrayBuffer());
  const pages=[];
  let y;
  let page;
  function begin() {
    page = 'q 145 0 0 33.5 408 768 cm /Logo Do Q\n';
    page += txt(42,787,'NAVOLTA AG  /  GESCHÄFTSLEITUNG',10,true,rgbGreen);
    page += txt(42,751,'Statusbericht Aufgaben',24,true,rgbGreen);
    page += txt(42,728,(demo?'Vorschau · Beispieldaten · ':'Datenquelle Microsoft Planner · ')+date);
    const filterLines=wrap('Filter · '+filter,500,9).slice(0,3);
    filterLines.forEach((line,i)=>{ page+=txt(42,709-i*12,line,9); });
    const summaryY=682-(filterLines.length-1)*12;
    page += `0.92 0.96 0.93 rg 42 ${summaryY-29} 511 34 re f\n`;
    counts.forEach((count,i)=>{page+=txt(53+i*127,summaryY-15,count+' '+['offen','in Arbeit','erledigt','überfällig'][i],11,true,rgbGreen);});
    y=summaryY-54;
    ['Aufgabe','Zuständig','Status','Fällig','Abschluss'].forEach((label,i)=>{page+=txt(positions[i],y,label,9,true,rgbGreen);});
    y-=19;
  }
  function finish() { pages.push(page); }
  begin();
  if(!rows.length) page+=txt(43,y,'Keine Aufgaben für den gewählten Filter.');
  for(const row of rows) {
    const columns = row.map((cell,i)=>wrap(cell,widths[i],9));
    const height = Math.max(...columns.map(column=>column.length))*12+11;
    if(y-height<61) {finish();begin();}
    columns.forEach((lines,col)=>lines.forEach((value,line)=>{page+=txt(positions[col],y-line*12,value,9);}));
    y-=height;
    page+=`0.86 0.90 0.88 RG 0.4 w 42 ${y+10} m 553 ${y+10} l S\n`;
  }
  finish();
  const objects = [];
  const stream = (data, specs='') => [bytes(`<< /Length ${data.length} ${specs} >>\nstream\n`),data,bytes('\nendstream')];
  objects.push('<< /Type /Catalog /Pages 2 0 R >>');
  objects.push(`<< /Type /Pages /Count ${pages.length} /Kids [${pages.map((_,i)=>(6+i*2)+' 0 R').join(' ')}] >>`);
  objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>');
  objects.push('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding /WinAnsiEncoding >>');
  objects.push(stream(logo,'/Type /XObject /Subtype /Image /Width 700 /Height 162 /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode'));
  pages.forEach((content,i)=>{
    const streamId=7+i*2;
    objects.push(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595.28 841.89] /Resources << /Font << /R 3 0 R /B 4 0 R >> /XObject << /Logo 5 0 R >> >> /Contents ${streamId} 0 R >>`);
    objects.push(stream(bytes(content+txt(42,38,'Navolta AG · Geschäftsleitung',9)+txt(493,38,'Seite '+(i+1)+' / '+pages.length,9))));
  });
  const parts=[bytes('%PDF-1.4\n'),new Uint8Array([37,181,182,183,184,10])];
  let offset=parts.reduce((sum,part)=>sum+part.length,0);
  const offsets=[0];
  objects.forEach((object,i)=>{
    offsets.push(offset);
    const data=[bytes((i+1)+' 0 obj\n'),...(typeof object==='string'?[bytes(object)]:object),bytes('\nendobj\n')];
    parts.push(...data);
    offset+=data.reduce((sum,part)=>sum+part.length,0);
  });
  parts.push(bytes('xref\n0 '+offsets.length+'\n0000000000 65535 f \n'+offsets.slice(1).map(n=>String(n).padStart(10,'0')+' 00000 n \n').join('')+
    'trailer\n<< /Size '+offsets.length+' /Root 1 0 R >>\nstartxref\n'+offset+'\n%%EOF\n'));
  return new Blob(parts,{type:'application/pdf'});
}
