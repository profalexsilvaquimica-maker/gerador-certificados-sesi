'use client';
import {useState, useMemo, ChangeEvent} from 'react';
import * as XLSX from 'xlsx';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';

type DataRow=Record<string,string>;
const FIXED=['ANO_CONCLUSAO','DIA_EMISSAO','MES_EMISSAO','ANO_EMISSAO','NUMERO_REGISTRO','LIVRO','FOLHA','DATA_REGISTRO','CURSO','NACIONALIDADE'];
const SUGGESTIONS: Record<string,string[]> = {
 NOME_ALUNO:['nome_aluno','nome do aluno','aluno','nome'],NOME_MAE:['nome_mae','nome mãe','mãe','nome da mãe','nomemae'],NOME_PAI:['nome_pai','nome pai','pai','nome do pai','nomepai'],DATA_NASCIMENTO:['data_nascimento','data de nascimento','nascimento','dtnascimento'],CIDADE_NASCIMENTO:['cidade_nascimento','cidade de nascimento','naturalidade','natural'],UF_NASCIMENTO:['uf_nascimento','estado nascimento','uf naturalidade'],DIA_NASCIMENTO:['data_nascimento','data de nascimento','nascimento','dtnascimento'],MES_NASCIMENTO:['data_nascimento','data de nascimento','nascimento','dtnascimento'],ANO_NASCIMENTO:['data_nascimento','data de nascimento','nascimento','dtnascimento'],NUMERO_REGISTRO:['numero_registro','número do registro','registro','numero registro','registro escolar'],LIVRO:['livro','numero livro','número do livro'],FOLHA:['folha','numero folha','número da folha'],DATA_REGISTRO:['data_registro','data registro','data do registro'],ANO_CONCLUSAO:['ano_conclusao','ano de conclusão','ano letivo'],SEXO:['sexo'],NACIONALIDADE:['nacionalidade']
};
function normal(s:string){return s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]/g,'')}
function fileName(s:string){return (s||'aluno').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-zA-Z0-9_-]+/g,'_').slice(0,70)}
function saveBlob(blob:Blob,name:string){const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000)}
function validateExcelRow(row:DataRow){return Object.values(row).some(v=>String(v).trim())}
function getTags(buffer:ArrayBuffer){
 const zip=new PizZip(buffer);
 const names=Object.keys(zip.files).filter(n=>/^word\/(document|header\d+|footer\d+)\.xml$/.test(n));
 const tags=new Set<string>();
 for(const n of names){
 const xml=new DOMParser().parseFromString(zip.file(n)!.asText(),'application/xml');
 const paragraphs=Array.from(xml.getElementsByTagNameNS('*','p'));
 for(const p of paragraphs){
 const t=Array.from(p.getElementsByTagNameNS('*','t')).map(x=>x.textContent||'').join('');
 for(const m of t.matchAll(/\{\{\s*([\wÀ-ÿ-]+)\s*\}\}/g))tags.add(m[1]);
 }
 }
 return Array.from(tags);
}
function docxWithData(buffer:ArrayBuffer, data:DataRow):Blob {const zip=new PizZip(buffer);const doc=new Docxtemplater(zip,{paragraphLoop:true,linebreaks:true,delimiters:{start:'{{',end:'}}'},nullGetter:()=>''});doc.render(data);return new Blob([doc.getZip().generate({type:'arraybuffer',compression:'DEFLATE'})],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'})}
const MONTHS=['JANEIRO','FEVEREIRO','MARÇO','ABRIL','MAIO','JUNHO','JULHO','AGOSTO','SETEMBRO','OUTUBRO','NOVEMBRO','DEZEMBRO'];
function extendedDate(value:string){const t=String(value||'').trim();const m=t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);if(!m)return t;const d=Number(m[1]),mo=Number(m[2]),y=Number(m[3]);const check=new Date(Date.UTC(y,mo-1,d));if(check.getUTCFullYear()!==y||check.getUTCMonth()!==mo-1||check.getUTCDate()!==d)return t;return String(d).padStart(2,'0')+' de '+MONTHS[mo-1]+' de '+y;}
function birthDatePart(tag:string,value:string){const t=String(value||'').trim();const m=t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);if(!m)throw Error('Data de nascimento inválida: '+(t||'campo vazio'));const d=Number(m[1]),mo=Number(m[2]),y=Number(m[3]);const check=new Date(Date.UTC(y,mo-1,d));if(check.getUTCFullYear()!==y||check.getUTCMonth()!==mo-1||check.getUTCDate()!==d)throw Error('Data de nascimento inválida: '+t);return tag==='DIA_NASCIMENTO'?String(d).padStart(2,'0'):tag==='MES_NASCIMENTO'?MONTHS[mo-1]:String(y)}
function formattedValue(tag:string,value:string){const t=String(value??'').trim();if(/(?:DATA|DT).*NASCIMENTO|DATA_EMISSAO/.test(tag))return extendedDate(t);return t.toLocaleUpperCase('pt-BR');}

// Render the generated DOCX locally, in an isolated frame to avoid app CSS.
async function renderDocument(blob:Blob,frame:HTMLIFrameElement){
 const {renderAsync}=await import('docx-preview');
 const d=frame.contentDocument;
 if(!d)throw Error('Não foi possível preparar a visualização.');
 d.body.replaceChildren();d.body.style.margin='0';
 await renderAsync(blob,d.body,undefined,{inWrapper:true,breakPages:true,ignoreLastRenderedPageBreak:false,renderAltChunks:false,useBase64URL:true});
 await d.fonts.ready;
 await Promise.all(Array.from(d.images).map(img=>img.decode().catch(()=>{throw Error('Uma imagem do modelo não pôde ser renderizada.')})));
 return Array.from(d.querySelectorAll<HTMLElement>('section.docx'));
}
async function pdfWithData(blob:Blob,existing?:InstanceType<typeof import('jspdf').jsPDF>):Promise<Blob>{
 const [{default:html2canvas},{jsPDF}]=await Promise.all([import('html2canvas'),import('jspdf')]);
 const frame=document.createElement('iframe');
 frame.title='Renderização local do PDF';frame.style.cssText='position:fixed;left:0;top:0;width:2400px;height:1800px;border:0;pointer-events:none;z-index:-1;';
 document.body.appendChild(frame);
 try{
 const pages=await renderDocument(blob,frame);
 if(!pages.length)throw Error('Nenhuma página foi encontrada no modelo.');
 let pdf:InstanceType<typeof jsPDF>|undefined=existing;
 for(const page of pages){
 const rect=page.getBoundingClientRect();const w=rect.width*72/96,h=rect.height*72/96;
 if(!w||!h)throw Error('Dimensões inválidas da página.');
 const canvas=await html2canvas(page,{scale:3,backgroundColor:'#ffffff',logging:false,allowTaint:false});
 const orientation=w>h?'landscape':'portrait';
 if(!pdf)pdf=new jsPDF({unit:'pt',format:[w,h],orientation,compress:true});
 else pdf.addPage([w,h],orientation);
 pdf.addImage(canvas.toDataURL('image/png'),'PNG',0,0,w,h,undefined,'FAST');
 canvas.width=0;canvas.height=0;
 }
 return existing?new Blob():pdf!.output('blob');
 }finally{frame.remove()}
}


async function combineWord(blobs:Blob[]):Promise<Blob>{
 if(blobs.length===1)return blobs[0];
 const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
 const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
 const pkg='http://schemas.openxmlformats.org/package/2006/relationships';
 const parser=new DOMParser(),serializer=new XMLSerializer();
 const parse=(z:PizZip,path:string)=>{const file=z.file(path);if(!file)throw Error('Parte Word ausente: '+path);const x=parser.parseFromString(file.asText(),'application/xml');if(x.getElementsByTagName('parsererror').length)throw Error('XML inválido no modelo Word');return x};
 const zips=await Promise.all(blobs.map(async b=>new PizZip(await b.arrayBuffer())));
 const out=zips[0],path='word/document.xml',rp='word/_rels/document.xml.rels';
 const base=parse(out,path),body=base.getElementsByTagNameNS(ns,'body')[0];
 const relationships=parse(out,rp);
 const contentTypes=parse(out,'[Content_Types].xml');
 const terminal=Array.from(body.children).find(e=>e.namespaceURI===ns&&e.localName==='sectPr');
 if(!terminal)throw Error('Modelo sem configuração de página. Use arquivos individuais.');
 body.removeChild(terminal);
 const sectionFor=(x:Element)=>{const p=base.createElementNS(ns,'w:p'),pp=base.createElementNS(ns,'w:pPr');const sec=base.importNode(x,true);let type=Array.from(sec.children).find(e=>e.namespaceURI===ns&&e.localName==='type');if(!type){type=base.createElementNS(ns,'w:type');const after=Array.from(sec.children).find(e=>!['headerReference','footerReference','footnotePr','endnotePr'].includes(e.localName));sec.insertBefore(type,after||null)}type.setAttributeNS(ns,'w:val','nextPage');pp.appendChild(sec);p.appendChild(pp);return p};
 let last=terminal;
 const used=new Set(Array.from(relationships.documentElement.children).map(e=>e.getAttribute('Id')));
 let seq=0;
 for(let i=1;i<zips.length;i++){
 const src=zips[i],doc=parse(src,path),b=doc.getElementsByTagNameNS(ns,'body')[0];
 const sr=parse(src,rp);const remap=new Map<string,string>();
 for(const rr of Array.from(sr.documentElement.children)){
 const target=rr.getAttribute('Target')||'',id=rr.getAttribute('Id')||'',kind=rr.getAttribute('Type')||'';
 if(!/\/(header|footer)$/.test(kind))continue;
 if(!/^(?:\.\/)?(?:header|footer)\d+\.xml$/.test(target))throw Error('Cabeçalho ou rodapé não compatível com Word único. Use PDF único.');
 const clean=target.replace(/^\.\//,'');const newName='batch'+i+'_'+clean;
 const part=src.file('word/'+clean);if(!part)throw Error('Cabeçalho ou rodapé ausente.');
 out.file('word/'+newName,part.asUint8Array());
 const side=src.file('word/_rels/'+clean+'.rels');if(side)out.file('word/_rels/'+newName+'.rels',side.asUint8Array());
 const ct=Array.from(contentTypes.documentElement.children).find(e=>e.getAttribute('PartName')==='/word/'+clean);
 if(ct){const copy=ct.cloneNode(true) as Element;copy.setAttribute('PartName','/word/'+newName);contentTypes.documentElement.appendChild(copy)}
 let nid:string;do{nid='rIdBatch'+(++seq)}while(used.has(nid));used.add(nid);
 const copy=relationships.createElementNS(pkg,'Relationship');copy.setAttribute('Id',nid);copy.setAttribute('Type',kind);copy.setAttribute('Target',newName);relationships.documentElement.appendChild(copy);remap.set(id,nid);
 }
 body.appendChild(sectionFor(last));
 const nodes=Array.from(b.children);
 const next=nodes.find(e=>e.namespaceURI===ns&&e.localName==='sectPr');if(!next)throw Error('Modelo sem seção final.');
 for(const node of nodes){
 const copy=base.importNode(node,true);
 for(const el of [copy,...Array.from(copy.getElementsByTagName('*'))]){
 for(const a of Array.from(el.attributes)){if(a.namespaceURI===rel&&remap.has(a.value))el.setAttributeNS(rel,a.name,remap.get(a.value)!)}
 // Drawing and bookmark IDs must be distinct across the repeated document.
 if(el.localName==='docPr'&&el.hasAttribute('id'))el.setAttribute('id',String(1000000*i+Number(el.getAttribute('id'))));
 if(el.namespaceURI===ns&&['bookmarkStart','bookmarkEnd'].includes(el.localName)){const id=el.getAttributeNS(ns,'id');if(id!==null)el.setAttributeNS(ns,'w:id',String(1000000*i+Number(id)))}
 }
 if(node===next)last=copy;else body.appendChild(copy);
 }
 }
 body.appendChild(last);out.file(path,serializer.serializeToString(base));out.file(rp,serializer.serializeToString(relationships));out.file('[Content_Types].xml',serializer.serializeToString(contentTypes));
 return new Blob([out.generate({type:'arraybuffer',compression:'DEFLATE'})],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}

export default function Home(){
 const [rows,setRows]=useState<DataRow[]>([]),[cols,setCols]=useState<string[]>([]),[excelName,setExcelName]=useState(''),[template,setTemplate]=useState<ArrayBuffer|null>(null),[templateName,setTemplateName]=useState(''),[tags,setTags]=useState<string[]>([]),[mapping,setMapping]=useState<Record<string,string>>({}),[defaults,setDefaults]=useState<Record<string,string>>({ANO_CONCLUSAO:'2025',CURSO:'ENSINO MÉDIO',NACIONALIDADE:'BRASILEIRA'}),[search,setSearch]=useState(''),[selected,setSelected]=useState<number[]>([]),[message,setMessage]=useState(''),[busy,setBusy]=useState(false);
 const [format,setFormat]=useState<'word'|'pdf'|'both'>('word');
 const [organization,setOrganization]=useState<'individual'|'combined'>('individual');
 const [progress,setProgress]=useState(0);
 const [previewUrl,setPreviewUrl]=useState('');
 const [previewName,setPreviewName]=useState('');
 async function preview(){if(!template||!tags.length||!selected.length){setMessage(blockReason);return;}setBusy(true);setMessage('');try{const i=selected[0];const pdf=await pdfWithData(docxWithData(template,collectData(i)));if(previewUrl)URL.revokeObjectURL(previewUrl);setPreviewUrl(URL.createObjectURL(pdf));setPreviewName(Object.values(rows[i])[0]||'Aluno');}catch(e){setMessage('Erro na prévia: '+(e as Error).message)}finally{setBusy(false)}}
 function closePreview(){if(previewUrl)URL.revokeObjectURL(previewUrl);setPreviewUrl('')}
 const [registryOverrides,setRegistryOverrides]=useState<Record<number,DataRow>>({});const [registryEditing,setRegistryEditing]=useState<number|null>(null);
 const candidates=useMemo(()=>rows.map((r,i)=>({r,i})).filter(({r})=>cols.some(c=>String(r[c]||'').toLowerCase().includes(search.toLowerCase()))),[rows,cols,search]);
 async function loadExcel(e:ChangeEvent<HTMLInputElement>){const f=e.target.files?.[0];if(!f)return;try{setMessage('');const wb=XLSX.read(await f.arrayBuffer(),{type:'array',cellDates:true});const sheet=wb.Sheets[wb.SheetNames[0]];const grid=XLSX.utils.sheet_to_json<(string|number|null)[]>(sheet,{header:1,defval:'',raw:false});let headerIndex=grid.findIndex(r=>r.some(x=>['nome','nome aluno','nome_aluno','nome do aluno'].includes(normal(String(x)).replace('nomealuno','nome aluno'))));if(headerIndex<0)headerIndex=0;const rawHeaders=(grid[headerIndex]||[]).map((x,i)=>String(x).trim()||`Coluna_${i+1}`);const filled=grid.slice(headerIndex+1).map(arr=>Object.fromEntries(rawHeaders.map((h,i)=>[h,String(arr[i]??'').trim()]))).filter(validateExcelRow);if(!filled.length)throw Error('A planilha não contém alunos nas linhas após o cabeçalho.');setRows(filled);setCols(rawHeaders);setExcelName(f.name);setSelected([]);setRegistryOverrides({});setRegistryEditing(null);setMapping(old=>{const n=Object.fromEntries(Object.entries(old).filter(([,v])=>rawHeaders.includes(v)));for(const k of [...tags,...Object.keys(SUGGESTIONS)])if(!n[k]){const match=rawHeaders.find(h=>(SUGGESTIONS[k]||[k]).some(term=>normal(h)===normal(term)))||rawHeaders.find(h=>normal(h)===normal(k));if(match)n[k]=match}return n});setMessage(`Planilha importada: ${filled.length} linhas. Confira a linha de cabeçalhos e os campos vinculados.`)}catch(err){setMessage('Erro ao ler Excel: '+(err as Error).message)}e.target.value=''}
 async function loadTemplate(e:ChangeEvent<HTMLInputElement>){const f=e.target.files?.[0];if(!f)return;try{const buffer=await f.arrayBuffer();const t=getTags(buffer);setTemplate(buffer);setTemplateName(f.name);setTags(t);setMapping(old=>{const n={...old};for(const k of t)if(!n[k]){const match=cols.find(h=>(SUGGESTIONS[k]||[k]).some(term=>normal(h)===normal(term)))||cols.find(h=>normal(h)===normal(k));if(match)n[k]=match}return n});setMessage(t.length?`Modelo carregado: ${t.length} campos encontrados.`:'Modelo carregado, mas nenhum campo {{NOME_DO_CAMPO}} encontrado. Inclua marcadores no Word e carregue novamente.')}catch(err){setMessage('Erro ao ler modelo: '+(err as Error).message)}e.target.value=''}
 const fields=useMemo(()=>Array.from(new Set([...tags,...Object.keys(SUGGESTIONS).filter(k=>mapping[k])])),[tags,mapping]);
 const REGISTRY_FIELDS=['NUMERO_REGISTRO','LIVRO','FOLHA','DATA_REGISTRO'] as const;
 function registryField(i:number,tag:string){const override=registryOverrides[i]?.[tag];if(override!==undefined)return override;const col=mapping[tag]||cols.find(c=>(SUGGESTIONS[tag]||[tag]).some(term=>normal(c)===normal(term)));if(col)return String(rows[i]?.[col]??'').trim();return String(defaults[tag]??'').trim()}
 function updateRegistry(i:number,tag:string,value:string){setRegistryOverrides(old=>({...old,[i]:{...(old[i]||{}),[tag]:value}}))}
 function collectData(i:number):DataRow{const r=rows[i];const out:DataRow={};const field=(tag:string)=>{if(REGISTRY_FIELDS.includes(tag as typeof REGISTRY_FIELDS[number]))return registryField(i,tag);const col=mapping[tag]||cols.find(c=>(SUGGESTIONS[tag]||[tag]).some(term=>normal(c)===normal(term)));return col?String(r[col]??'').trim():String(defaults[tag]??'').trim()};for(const tag of tags){if(REGISTRY_FIELDS.includes(tag as typeof REGISTRY_FIELDS[number])){const value=registryField(i,tag).trim();if(!value)throw Error('Registro escolar incompleto: '+tag+' para aluno '+(field('NOME_ALUNO')||String(i+1)));if(tag==='DATA_REGISTRO'&&!/^\d{2}\/\d{2}\/\d{4}$/.test(value))throw Error('Data do registro deve estar em DD/MM/AAAA para aluno '+(field('NOME_ALUNO')||String(i+1)));out[tag]=value;continue}if(tag==='FILIACAO'&&!mapping[tag]){const pai=field('NOME_PAI'),mae=field('NOME_MAE');if(!pai&&!mae)throw Error('Filiação não informada para o aluno '+(field('NOME_ALUNO')||String(i+1)));out[tag]=[pai,mae].filter(Boolean).map(v=>v.toLocaleUpperCase('pt-BR')).join(' e ')}else if(['DIA_NASCIMENTO','MES_NASCIMENTO','ANO_NASCIMENTO'].includes(tag)){out[tag]=birthDatePart(tag,field(tag)||field('DATA_NASCIMENTO'))}else{out[tag]=formattedValue(tag,field(tag))}}return out}
 const blockReason=!rows.length?'Importe a planilha Excel.':!template?'Importe o modelo Word (.docx).':!tags.length?'O modelo Word não contém marcadores reconhecidos, como {{NOME_ALUNO}}.':!selected.length?'Selecione pelo menos um aluno.':'';
 async function generate(){
 if(!template||!rows.length||!tags.length||!selected.length){setMessage(blockReason);return}
 setBusy(true);setProgress(0);setMessage('');
 try{
 const items=[...selected].sort((a,b)=>a-b).map(i=>({i,data:collectData(i)}));
 const zip=new PizZip();const combined=organization==='combined'&&items.length>1;
 const single=items.length===1&&format!=='both';
 const words:Blob[]=[];
 let joinedPdf:InstanceType<typeof import('jspdf').jsPDF>|undefined;
 for(const {i,data} of items){
 const doc=docxWithData(template,data);
 const name='Certificado_'+(items.length>1?String(i+1).padStart(4,'0')+'_':'')+fileName(rows[i][mapping.NOME_ALUNO]||Object.values(rows[i])[0]);
 if(format!=='pdf'){if(combined)words.push(doc);else if(single)saveBlob(doc,name+'.docx');else zip.file(name+'.docx',await doc.arrayBuffer())}
 if(format!=='word'){
 if(combined){
 if(!joinedPdf){const {jsPDF}=await import('jspdf');joinedPdf=new jsPDF({unit:'pt',compress:true});}
 await pdfWithData(doc,joinedPdf);
 }else{const pdf=await pdfWithData(doc);if(single)saveBlob(pdf,name+'.pdf');else zip.file(name+'.pdf',await pdf.arrayBuffer())}
 }
 setProgress(p=>p+1);await new Promise(resolve=>setTimeout(resolve,0));
 }
 if(combined){
 const word=format!=='pdf'?await combineWord(words):undefined;
 if(joinedPdf)joinedPdf.deletePage(1);
 const pdf=joinedPdf?.output('blob');
 if(format==='both'&&word&&pdf){zip.file('Certificados.docx',await word.arrayBuffer());zip.file('Certificados.pdf',await pdf.arrayBuffer());saveBlob(new Blob([zip.generate({type:'arraybuffer',compression:'DEFLATE'})],{type:'application/zip'}),'Certificados.zip')}
 else if(word)saveBlob(word,'Certificados.docx');
 else if(pdf)saveBlob(pdf,'Certificados.pdf');
 }else if(!single)saveBlob(new Blob([zip.generate({type:'arraybuffer',compression:'DEFLATE'})],{type:'application/zip'}),'Certificados_em_lote.zip');
 setMessage(items.length+' certificado(s) gerado(s). Confira dados e layout antes de emitir.');
 }catch(err){setMessage('Não foi possível gerar: '+(err as Error).message)}finally{setBusy(false)}
 }

 return <main><header><div className="shell top"><div className="identity"><img className="schoolLogo" width="200" height="69" alt="SESI — Escola SESI Ananindeua" src="data:image/webp;base64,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"/><div className="brandTitle"><span>SECRETARIA ESCOLAR</span><h1>Gerador de certificados</h1></div></div><span className="version">v2.3</span></div></header>
 <div className="shell workspace"><a href="/" style={{display:"inline-block",marginBottom:16,color:"#174a9c",fontWeight:600,textDecoration:"none"}}>← Central de Documentos</a>
 <section className="imports">
 <label className="fileControl excelCard"><span className="fileIcon">XLS</span><div className="fileBody"><strong>Planilha de alunos</strong><small>{excelName||'Excel · .xls ou .xlsx'}</small><span className="chooseFile">{excelName?'Trocar planilha':'Importar planilha'}</span></div><input aria-label="Importar planilha" type="file" accept=".xls,.xlsx" onChange={loadExcel} disabled={busy}/></label>
 <label className="fileControl wordCard"><span className="fileIcon">DOC</span><div className="fileBody"><strong>Modelo de certificado</strong><small>{templateName||'Word · .docx'}</small><span className="chooseFile">{templateName?'Trocar modelo':'Importar modelo'}</span></div><input aria-label="Importar modelo" type="file" accept=".docx" onChange={loadTemplate} disabled={busy}/></label>
 </section>
 {tags.length>0&&<details className="panel"><summary>Configurar campos ({tags.length})</summary><div className="fieldGrid">{tags.map(tag=><div className="field" key={tag}><label>{tag.replaceAll('_',' ')}</label><select disabled={busy} value={mapping[tag]||''} onChange={e=>setMapping(m=>({...m,[tag]:e.target.value}))}><option value="">Valor fixo</option>{cols.map(c=><option key={c} value={c}>{c}</option>)}</select>{!mapping[tag]&&<input disabled={busy} placeholder="Valor fixo" value={defaults[tag]||''} onChange={e=>setDefaults(d=>({...d,[tag]:e.target.value}))}/>}</div>)}</div></details>}
 {rows.length>0&&<section className="panel"><div className="listHeading"><h2>Alunos</h2><span>{selected.length} de {rows.length} selecionados</span></div><div className="actions"><input className="search" placeholder="Pesquisar aluno" value={search} disabled={busy} onChange={e=>setSearch(e.target.value)}/><button className="outline" disabled={busy} onClick={()=>setSelected(rows.map((_,i)=>i))}>Todos</button>{search&&<button className="outline" disabled={busy} onClick={()=>setSelected(s=>Array.from(new Set([...s,...candidates.map(x=>x.i)])))}>Resultados</button>}<button className="outline" disabled={busy} onClick={()=>setSelected([])}>Limpar</button></div>
 <div className="students"><table><tbody>{candidates.map(({r,i})=><tr key={i}><td><label className="studentCheck"><input type="checkbox" disabled={busy} checked={selected.includes(i)} onChange={()=>setSelected(s=>s.includes(i)?s.filter(x=>x!==i):[...s,i])}/><span>{r[mapping.NOME_ALUNO]||Object.values(r)[0]||('Linha '+(i+2))}</span></label></td></tr>)}</tbody></table></div></section>}
 {rows.length>0&&<details className="panel"><summary>Registro escolar individual</summary><select className="format" disabled={busy} value={registryEditing===null?'':String(registryEditing)} onChange={e=>setRegistryEditing(e.target.value===''?null:Number(e.target.value))}><option value="">Escolher aluno</option>{rows.map((r,i)=><option key={i} value={i}>{r[mapping.NOME_ALUNO]||Object.values(r)[0]||("Linha "+(i+2))}</option>)}</select>{registryEditing!==null&&<div className="fieldGrid">{REGISTRY_FIELDS.map(tag=><div className="field" key={tag}><label>{tag.replaceAll('_',' ')}</label><input disabled={busy} value={registryField(registryEditing,tag)} placeholder={tag==='DATA_REGISTRO'?'DD/MM/AAAA':''} onChange={e=>updateRegistry(registryEditing,tag,e.target.value)}/></div>)}</div>}</details>}
 <section className="panel emission"><h2>Emitir certificados</h2><div className="emitBar"><div className="formatOptions" role="group" aria-label="Formato">{(['word','pdf','both'] as const).map(v=><button key={v} type="button" disabled={busy} aria-pressed={format===v} className={format===v?'primary':'outline'} onClick={()=>setFormat(v)}>{v==='word'?'Word':v==='pdf'?'PDF':'Word + PDF'}</button>)}</div><div className="formatOptions" role="group" aria-label="Organização dos arquivos">{(['individual','combined'] as const).map(v=><button key={v} type="button" disabled={busy} aria-pressed={organization===v} className={organization===v?'primary':'outline'} onClick={()=>setOrganization(v)}>{v==='individual'?'Individuais':'Arquivo único'}</button>)}</div><div className="outputActions"><button className="outline" onClick={preview} disabled={busy}>Prévia</button><button className="primary" onClick={generate} disabled={busy}>{busy?'Processando…':'Gerar '+(selected.length||'')+' certificado(s)'}</button></div></div>{blockReason&&<p className="inlineWarning">{blockReason}</p>}{busy&&<progress max={selected.length||1} value={progress}/>}{message&&<div className="notice" role="status">{message}</div>}</section>
 {previewUrl&&<div className="previewOverlay" role="dialog" aria-modal="true" aria-label="Prévia"><div className="previewBar"><strong>{previewName}</strong><button className="outline" onClick={closePreview}>Fechar</button></div><iframe title="Prévia PDF" src={previewUrl}/></div>}
 <details className="help"><summary>Ajuda</summary><p>Importe Excel e Word (.docx) com marcadores como <code>{'{{NOME_ALUNO}}'}</code>. Confira os campos e registros antes da emissão. O PDF é uma renderização local e pode diferir do Word; confira a prévia. Nenhum arquivo é enviado ao servidor.</p></details></div></main>
}
