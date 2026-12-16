export type Align='left'|'center'|'right'|'justify';
export type Font='Arial'|'Times New Roman'|'Courier New';
export type Run={text:string,bold?:boolean,italic?:boolean,underline?:boolean,size:number,font:Font};
export type Paragraph={kind:'p',runs:Run[],align:Align,gap:number};
export type Table={kind:'table',rows:{paragraphs:Paragraph[],header:boolean,span:number}[][]};
export type Block=Paragraph|Table;
export type RichOptions={tamanho:number,alinhamento:Align};
const tags=new Set('p div br b strong i em u s strike span font h1 h2 h3 h4 h5 h6 ul ol li table thead tbody tfoot tr td th blockquote'.split(' '));
const blocked=new Set('script style iframe object embed svg math img input button form link meta head noscript video audio'.split(' '));
const xml=(s:string)=>s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&apos;');
export function plainHtml(text:string){
 const lines=text.replace(/\r\n?/g,'\n').split('\n'); let html='';
 const cells=(s:string)=>s.trim().split(/\t+| {2,}/).map(v=>v.trim());
 for(let i=0;i<lines.length;){const parts=cells(lines[i]);let j=i;
  if(parts.length>1){while(j<lines.length&&cells(lines[j]).length===parts.length)j++}
  if(j-i>=2){html+='<table><tbody>'+lines.slice(i,j).map((row,k)=>'<tr>'+cells(row).map(v=>'<'+(k?'td':'th')+'>'+xml(v)+'</'+(k?'td':'th')+'>').join('')+'</tr>').join('')+'</tbody></table>';i=j}
  else {html+='<p>'+(xml(lines[i])||'<br>')+'</p>';i++}
 }
 return html;
}
function fontName(name:string):Font|undefined {const s=name.toLowerCase();if(/courier|mono/.test(s))return 'Courier New';if(/times|georgia|serif/.test(s)&&!/sans-serif/.test(s))return 'Times New Roman';if(s.trim())return 'Arial'}
function sizeOf(s:string){const n=parseFloat(s);if(!Number.isFinite(n))return undefined;const v=s.endsWith('px')?n*.75:s.endsWith('pt')?n:undefined;return v===undefined?undefined:Math.min(30,Math.max(8,Math.round(v*2)/2))}
const htmlFontSizes=[0,8,10,12,14,18,24,30];
function cleanStyle(el:HTMLElement){
 const s=el.style, out:string[]=[];
 const a=s.textAlign||el.getAttribute('align')||'';if(['left','center','right','justify'].includes(a))out.push('text-align:'+a);
 const font=s.fontFamily||el.getAttribute('face')||'';if(font)out.push('font-family:'+fontName(font));
 const size=sizeOf(s.fontSize)||(el.tagName==='FONT'?htmlFontSizes[Number(el.getAttribute('size'))]:undefined);if(size)out.push('font-size:'+size+'pt');
 if(s.fontWeight==='bold'||Number(s.fontWeight)>=600)out.push('font-weight:bold');
 if(s.fontStyle==='italic')out.push('font-style:italic');
 if((s.textDecoration+' '+s.textDecorationLine).includes('underline'))out.push('text-decoration:underline');
 return out.join(';');
}
export function sanitize(html:string){
 const doc=document.createElement('template');doc.innerHTML=html;const out=document.createElement('div');
 function copy(n:Node,parent:Node){if(n.nodeType===Node.TEXT_NODE){parent.appendChild(document.createTextNode(n.textContent||''));return}
  if(n.nodeType!==Node.ELEMENT_NODE)return;
  const el=n as HTMLElement,tag=el.tagName.toLowerCase();if(blocked.has(tag))return;
  if(!tags.has(tag)){Array.from(el.childNodes).forEach(c=>copy(c,parent));return}
  const target=document.createElement(tag==='font'?'span':tag);const style=cleanStyle(el);if(style)target.setAttribute('style',style);
  if(['td','th'].includes(tag)){const span=Math.min(10,Math.max(1,Number(el.getAttribute('colspan'))||1));if(span>1)target.setAttribute('colspan',String(span))}
  Array.from(el.childNodes).forEach(c=>copy(c,target));parent.appendChild(target);
 }
 Array.from(doc.content.childNodes).forEach(n=>copy(n,out));return out.innerHTML;
}
export function htmlPlain(html:string){const el=document.createElement('div');el.innerHTML=sanitize(html);return el.textContent?.replace(/\u00a0/g,' ')||''}
const paragraph=(runs:Run[],align:Align,gap=2):Paragraph=>({kind:'p',runs,align,gap});
export function parseRich(html:string,opts:RichOptions):Block[]{
 const root=document.createElement('div');root.innerHTML=sanitize(html);
 const base:Run={text:'',size:opts.tamanho||12,font:'Arial'};
 const out:Block[]=[];
 function style(el:HTMLElement,prev:Run):Run{
  const t=el.tagName.toLowerCase(),s=el.style;const heading=/^h[1-6]$/.test(t);
  return {...prev,bold:prev.bold||['b','strong','th'].includes(t)||heading||s.fontWeight==='bold',italic:prev.italic||['i','em'].includes(t)||s.fontStyle==='italic',underline:prev.underline||t==='u'||s.textDecoration.includes('underline'),size:sizeOf(s.fontSize)||(heading?Math.max(prev.size, t==='h1'?18:t==='h2'?16:14):prev.size),font:fontName(s.fontFamily)||prev.font};
 }
 function align(el:HTMLElement,prev:Align):Align{return ['left','right','center','justify'].includes(el.style.textAlign)?el.style.textAlign as Align:prev}
 const blocks=new Set(['P','DIV','H1','H2','H3','H4','H5','H6','BLOCKQUOTE','UL','OL','TABLE','LI']);
 function collect(parent:Node,result:Block[],initial:Run,alignment:Align,depth=0){
  let runs:Run[]=[];
  const flush=(force=false)=>{if(force||runs.length){result.push(paragraph(runs,alignment));runs=[]}};
  function walk(n:Node,st:Run,al:Align){
   if(n.nodeType===Node.TEXT_NODE){const text=(n.textContent||'').replace(/\u00a0/g,' ').replace(/[\r\n\t]+/g,' ');if(text.trim()||runs.length)runs.push({...st,text});return}
   if(n.nodeType!==Node.ELEMENT_NODE)return;const e=n as HTMLElement,tag=e.tagName;const next=style(e,st),a=align(e,al);
   if(tag==='BR'){runs.push({...next,text:'\n'});return}
   if(tag==='TABLE'){
    flush();const rows=Array.from(e.querySelectorAll('tr')).filter(r=>r.closest('table')===e).map(tr=>Array.from(tr.children).filter(c=>['TD','TH'].includes(c.tagName)).map(c=>{
     const cell=c as HTMLElement,ps:Block[]=[];collect(cell,ps,style(cell,next),align(cell,'left'),depth);
     return {paragraphs:ps.flatMap(p=>p.kind==='p'?[p]:[]),header:c.tagName==='TH',span:Math.min(10,Math.max(1,Number(c.getAttribute('colspan'))||1))};
    })).filter(r=>r.length);if(rows.length)result.push({kind:'table',rows});return
   }
   if(tag==='UL'||tag==='OL'){flush();Array.from(e.children).filter(li=>li.tagName==='LI').forEach((li,i)=>{
    const temporary:Block[]=[];collect(li,temporary,style(li as HTMLElement,next),a,depth+1);
    const prefix='  '.repeat(Math.min(depth,4))+(tag==='OL'?(i+1)+'. ':'• ');
    if(temporary[0]?.kind==='p')temporary[0].runs.unshift({...next,text:prefix});else temporary.unshift(paragraph([{...next,text:prefix}],a));
    result.push(...temporary);
   });return}
   if(blocks.has(tag)){flush();const before=result.length;collect(e,result,next,a,depth);if(result.length===before)result.push(paragraph([],a));return}
   Array.from(e.childNodes).forEach(c=>walk(c,next,a));
  }
  Array.from(parent.childNodes).forEach(n=>walk(n,initial,alignment));flush();
 }
 collect(root,out,base,opts.alinhamento||'justify');return out;
}
export function tableWidths(t:Table,total:number){
 const n=Math.max(...t.rows.map(r=>r.reduce((sum,c)=>sum+c.span,0)),1);
 const weights=Array(n).fill(5) as number[];
 for(const row of t.rows){let i=0;for(const c of row){const len=c.paragraphs.map(p=>p.runs.map(r=>r.text).join('')).join(' ').length;for(let j=0;j<c.span;j++)weights[i+j]=Math.max(weights[i+j],Math.min(50,len/c.span));i+=c.span}}
 const sum=weights.reduce((a,b)=>a+b,0);return weights.map(x=>total*(.55*x/sum+.45/n));
}
export function wordXml(blocks:Block[]){
 const run=(r:Run)=>'<w:r><w:rPr><w:rFonts w:ascii="'+r.font+'" w:hAnsi="'+r.font+'"/>'+ (r.bold?'<w:b/>':'')+(r.italic?'<w:i/>':'')+(r.underline?'<w:u w:val="single"/>':'')+'<w:sz w:val="'+Math.round(r.size*2)+'"/></w:rPr>'+r.text.split('\n').map(t=>'<w:t xml:space="preserve">'+xml(t)+'</w:t>').join('<w:br/>')+'</w:r>';
 const p=(x:Paragraph,inCell=false)=>'<w:p><w:pPr><w:spacing w:after="'+(inCell?45:100)+'" w:line="276" w:lineRule="auto"/><w:jc w:val="'+(x.align==='justify'?'both':x.align)+'"/></w:pPr>'+x.runs.map(run).join('')+'</w:p>';
 return blocks.map(b=>{
  if(b.kind==='p')return p(b);
  const widths=tableWidths(b,9638);const borders=['top','left','bottom','right','insideH','insideV'].map(x=>'<w:'+x+' w:val="single" w:sz="4" w:color="CBD5E1"/>').join('');
  return '<w:tbl><w:tblPr><w:tblW w:w="9638" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders>'+borders+'</w:tblBorders><w:tblCellMar><w:top w:w="85" w:type="dxa"/><w:left w:w="100" w:type="dxa"/><w:bottom w:w="85" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>'+widths.map(w=>'<w:gridCol w:w="'+Math.round(w)+'"/>').join('')+'</w:tblGrid>'+b.rows.map((row,ri)=>{let col=0;return '<w:tr>'+ (ri===0&&row.every(c=>c.header)?'<w:trPr><w:tblHeader/></w:trPr>':'')+row.map(c=>{const w=widths.slice(col,col+c.span).reduce((a,b)=>a+b,0);col+=c.span;return '<w:tc><w:tcPr><w:tcW w:w="'+Math.round(w)+'" w:type="dxa"/>'+(c.span>1?'<w:gridSpan w:val="'+c.span+'"/>':'')+(c.header?'<w:shd w:fill="EDF2F7"/>':'')+'</w:tcPr>'+ (c.paragraphs.length?c.paragraphs.map(x=>p(x,true)).join(''):'<w:p/>')+'</w:tc>'}).join('')+'</w:tr>'}).join('')+'</w:tbl><w:p><w:pPr><w:spacing w:after="80"/></w:pPr></w:p>';
 }).join('');
}
