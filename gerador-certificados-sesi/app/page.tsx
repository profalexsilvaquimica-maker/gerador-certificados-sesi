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
async function pdfWithData(blob:Blob):Promise<Blob>{
 const [{default:html2canvas},{jsPDF}]=await Promise.all([import('html2canvas'),import('jspdf')]);
 const frame=document.createElement('iframe');
 frame.title='Renderização local do PDF';frame.style.cssText='position:fixed;left:0;top:0;width:2400px;height:1800px;border:0;pointer-events:none;z-index:-1;';
 document.body.appendChild(frame);
 try{
 const pages=await renderDocument(blob,frame);
 if(!pages.length)throw Error('Nenhuma página foi encontrada no modelo.');
 let pdf:InstanceType<typeof jsPDF>|undefined;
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
 return pdf!.output('blob');
 }finally{frame.remove()}
}

export default function Home(){
 const [rows,setRows]=useState<DataRow[]>([]),[cols,setCols]=useState<string[]>([]),[excelName,setExcelName]=useState(''),[template,setTemplate]=useState<ArrayBuffer|null>(null),[templateName,setTemplateName]=useState(''),[tags,setTags]=useState<string[]>([]),[mapping,setMapping]=useState<Record<string,string>>({}),[defaults,setDefaults]=useState<Record<string,string>>({ANO_CONCLUSAO:'2025',CURSO:'ENSINO MÉDIO',NACIONALIDADE:'BRASILEIRA'}),[search,setSearch]=useState(''),[selected,setSelected]=useState<number[]>([]),[message,setMessage]=useState(''),[busy,setBusy]=useState(false);
 const [format,setFormat]=useState<'word'|'pdf'|'both'>('word');
 const [progress,setProgress]=useState(0);
 const [previewUrl,setPreviewUrl]=useState('');
 const [previewName,setPreviewName]=useState('');
 async function preview(){if(!template||!tags.length||!selected.length){setMessage(blockReason);return;}setBusy(true);setMessage('');try{const i=selected[0];const pdf=await pdfWithData(docxWithData(template,collectData(i)));if(previewUrl)URL.revokeObjectURL(previewUrl);setPreviewUrl(URL.createObjectURL(pdf));setPreviewName(Object.values(rows[i])[0]||'Aluno');}catch(e){setMessage('Erro na prévia: '+(e as Error).message)}finally{setBusy(false)}}
 function closePreview(){if(previewUrl)URL.revokeObjectURL(previewUrl);setPreviewUrl('')}
 const [registryOverrides,setRegistryOverrides]=useState<Record<number,DataRow>>({});const [registryEditing,setRegistryEditing]=useState<number|null>(null);
 const candidates=useMemo(()=>rows.map((r,i)=>({r,i})).filter(({r})=>cols.some(c=>String(r[c]||'').toLowerCase().includes(search.toLowerCase()))).slice(0,100),[rows,cols,search]);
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
 const items=selected.map(i=>({i,data:collectData(i)}));
 const zip=new PizZip();const single=items.length===1&&format!=='both';
 for(const {i,data} of items){
 const doc=docxWithData(template,data);
 const name='Certificado_'+(items.length>1?String(i+1).padStart(4,'0')+'_':'')+fileName(Object.values(rows[i])[0]);
 if(format!=='pdf'){if(single)saveBlob(doc,name+'.docx');else zip.file(name+'.docx',await doc.arrayBuffer())}
 if(format!=='word'){const pdf=await pdfWithData(doc);if(single)saveBlob(pdf,name+'.pdf');else zip.file(name+'.pdf',await pdf.arrayBuffer())}
 setProgress(p=>p+1);await new Promise(resolve=>setTimeout(resolve,0));
 }
 if(!single)saveBlob(new Blob([zip.generate({type:'arraybuffer',compression:'DEFLATE'})],{type:'application/zip'}),'Certificados_em_lote.zip');
 setMessage(items.length+' certificado(s) gerado(s). Confira dados e layout antes de emitir.');
 }catch(err){setMessage('Não foi possível gerar: '+(err as Error).message)}finally{setBusy(false)}
 }

 return <main><header><div className="shell top"><div className="identity"><span className="logo">S</span><div><strong>SESI • Gestão Documental</strong><small>Gerador de certificados e documentos escolares</small></div></div><span className="version">Versão 2.0 • Local no navegador</span></div></header><div className="shell"><section className="hero"><h1>Gerador de certificados</h1><p>Importe, confira e gere em Word ou PDF.</p></section><section className="stats"><div><span>Alunos importados</span><b>{rows.length}</b></div><div><span>Campos no Word</span><b>{tags.length}</b></div><div><span>Selecionados</span><b>{selected.length}</b></div></section><div className="two"><section className="panel"><div className="head"><span className="step">1</span><div><h2>Planilha de alunos</h2><p>Excel .xls ou .xlsx • Primeira aba</p></div></div><label className="upload">📊 Escolher arquivo Excel<input type="file" accept=".xls,.xlsx" onChange={loadExcel}/></label><p className="filename">{excelName||'Nenhuma planilha selecionada'}</p>{cols.length>0&&<p className="muted">Colunas identificadas: {cols.slice(0,12).join(' · ')}{cols.length>12?'…':''}</p>}</section><section className="panel"><div className="head"><span className="step">2</span><div><h2>Modelo Word</h2><p>.docx com campos como {'{{NOME_ALUNO}}'}</p></div></div><label className="upload">📄 Escolher modelo Word<input type="file" accept=".docx" onChange={loadTemplate}/></label><p className="filename">{templateName||'Nenhum modelo selecionado'}</p>{tags.length>0&&<p className="muted">Marcadores: {tags.join(' · ')}</p>}</section></div>{tags.length>0&&<details className="panel mapping" open><summary>3. Correspondência dos campos ({tags.length})</summary><div className="head"><span className="step">3</span><div><h2>Correspondência dos campos</h2><p>Para cada marcador do Word, escolha a coluna correspondente do Excel ou informe um valor fixo.</p></div></div>{tags.length===0?<div className="empty">Carregue um modelo Word com marcadores. Exemplo: <code>{'{{NOME_ALUNO}}'}</code>, <code>{'{{NOME_MAE}}'}</code> e <code>{'{{ANO_CONCLUSAO}}'}</code>.</div>:<div className="fieldGrid">{tags.map(tag=><div className="field" key={tag}><label>{'{{'+tag+'}}'}</label><select value={mapping[tag]||''} onChange={e=>setMapping(m=>({...m,[tag]:e.target.value}))}><option value="">Valor fixo / deixar em branco</option>{cols.map(c=><option key={c} value={c}>{c}</option>)}</select>{!mapping[tag]&&<input placeholder="Valor fixo para todos os alunos" value={defaults[tag]||''} onChange={e=>setDefaults(d=>({...d,[tag]:e.target.value}))}/>}</div>)}</div>}</details>}<section className="panel"><div className="head"><span className="step">4</span><div><h2>Selecionar alunos</h2><p>Pesquise, selecione individualmente ou escolha os alunos filtrados.</p></div></div><div className="actions"><input className="search" placeholder="Pesquisar na planilha…" value={search} onChange={e=>setSearch(e.target.value)}/><button className="outline" onClick={()=>setSelected(s=>Array.from(new Set([...s,...candidates.map(x=>x.i)])))}>Selecionar resultados</button><button className="outline" onClick={()=>setSelected(rows.map((_,i)=>i))} disabled={!rows.length}>Selecionar todos ({rows.length})</button><button className="outline" onClick={()=>setSelected([])}>Limpar seleção</button></div>{rows.length===0?<div className="empty">Os alunos aparecerão aqui depois da importação.</div>:<div className="students"><table><thead><tr><th></th><th>Aluno / primeira coluna</th><th>Informações da planilha</th></tr></thead><tbody>{candidates.map(({r,i})=><tr key={i} onClick={()=>setSelected(s=>s.includes(i)?s.filter(x=>x!==i):[...s,i])}><td><input type="checkbox" checked={selected.includes(i)} readOnly/></td><td><b>{Object.values(r)[0]||`Linha ${i+2}`}</b></td><td>{cols.slice(1,4).map(c=>r[c]).filter(Boolean).join(' • ').slice(0,105)}</td></tr>)}</tbody></table></div>}
 {rows.length>0&&<details style={{marginTop:12}}><summary>Registro escolar por aluno</summary><p className="muted">Selecione um aluno na lista e clique em Editar registro. Se a planilha já tiver registro, livro, folha e data, os campos serão preenchidos automaticamente; as edições abaixo prevalecem apenas para esse aluno.</p><div className="actions"><select value={registryEditing===null?'':String(registryEditing)} onChange={e=>setRegistryEditing(e.target.value===''?null:Number(e.target.value))}><option value="">Escolha o aluno para editar</option>{rows.map((r,i)=><option key={i} value={i}>{Object.values(r)[0]||'Linha '+(i+2)}</option>)}</select></div>{registryEditing!==null&&<div className="fieldGrid">{REGISTRY_FIELDS.map(tag=><div className="field" key={tag}><label>{tag.replaceAll('_',' ')}</label><input value={registryField(registryEditing,tag)} placeholder={tag==='DATA_REGISTRO'?'DD/MM/AAAA':'Preencher registro escolar'} onChange={e=>updateRegistry(registryEditing,tag,e.target.value)}/></div>)}</div>}</details>}{rows.length>100&&<p className="muted">Exibindo os 100 primeiros resultados. Use a pesquisa para encontrar outros alunos.</p>}</section><section className="panel result"><div><h2>Gerar certificados</h2><label htmlFor="format">Formato de saída</label><select id="format" className="format" value={format} disabled={busy} onChange={e=>setFormat(e.target.value as 'word'|'pdf'|'both')}><option value="word">Word (.docx)</option><option value="pdf">PDF (.pdf)</option><option value="both">Word + PDF</option></select>{format!=='word'&&<p>PDF renderizado no navegador. Confira a prévia: elementos complexos do Word podem apresentar diferenças.</p>}{blockReason&&<p role="status" style={{color:'#a14212',fontWeight:600}}>{blockReason}</p>}{busy&&<p role="status">Processando {progress} de {selected.length}…</p>}</div><div className="outputActions"><button className="outline" onClick={preview} disabled={busy}>Prévia do primeiro aluno</button><button className="primary" onClick={generate} disabled={busy}>{busy?'Processando…':'Gerar '+selected.length+' certificado(s)'}</button></div></section>{previewUrl&&<div className="previewOverlay" role="dialog" aria-modal="true" aria-label="Prévia do certificado"><div className="previewBar"><strong>{previewName}</strong><button className="outline" onClick={closePreview}>Fechar prévia</button></div><iframe title="Prévia PDF" src={previewUrl}/></div>}{message&&<div className="notice" role="status">{message}</div>}<details className="help"><summary>Ajuda: como preparar o modelo Word</summary><p>Abra o certificado no Word, substitua somente os dados variáveis por marcadores: onde estiver o nome do aluno, escreva <code>{'{{NOME_ALUNO}}'}</code>; onde estiver o nome da mãe, <code>{'{{NOME_MAE}}'}</code>; e assim sucessivamente. Para formatar a data de nascimento com dia, mês e ano em negrito e sublinhado, use <code>{'{{DIA_NASCIMENTO}}'}</code> de <code>{'{{MES_NASCIMENTO}}'}</code> de <code>{'{{ANO_NASCIMENTO}}'}</code> e formate apenas os três marcadores no Word (deixe os dois 'de' sem sublinhado). Salve como <strong>.docx</strong>. Preserve as demais formatações e imagens. Ao importar esse modelo, os campos aparecerão para associação com a planilha.</p><p><strong>Atenção:</strong> a aplicação não verifica se o estudante concluiu o curso. Ano de conclusão, registro escolar, livro, folha e datas devem ser confirmados pelo responsável antes da emissão. Os arquivos são processados no navegador e não são enviados para um servidor por este protótipo.</p></details><footer>Protótipo operacional • Sem banco de dados ou login • Uso interno supervisionado</footer></div></main>
}
