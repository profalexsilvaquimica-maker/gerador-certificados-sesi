'use client';
import SchoolLogo from '../school-logo';

import {useState,useRef,useEffect} from 'react';
import {useRegistry,norm,readAcademic,enrollmentKey,formatFrequency,Enrollment,Entry} from '../declaracoes/registry';
import PizZip from 'pizzip';
const disciplines=['LÍNGUA PORTUGUESA','ARTES','EDUCAÇÃO FÍSICA','GEOGRAFIA','HISTÓRIA','CIÊNCIAS','C.F.B.','HISTÓRIA E GEOGRAFIA','MATEMÁTICA','CIDADANIA MORAL E ÉTICA','LÍNGUA EST. MOD. (INGLÊS)','EDUCAÇÃO TECNOLÓGICA','PROJETO DE APRENDIZAGEM'];
const years=Array.from({length:9},(_,i)=>i+1);
type Column={key:string,ano:string,escola:string,cidade:string,frequencia:string,carga:string,notas:Record<string,string>,avisos:string[],etapas:string[]};
const blank=():Column=>({key:'',ano:'',escola:'',cidade:'',frequencia:'',carga:'',notas:{},avisos:[],etapas:[]});
function discipline(n:string){const v=norm(n).replace(/[^a-z0-9 ]/g,' ').replace(/\s+/g,' ').trim();if(v.includes('historia')&&v.includes('geografia'))return disciplines[7];if(v.includes('portugues'))return disciplines[0];if(v.startsWith('arte'))return disciplines[1];if(v.includes('educacao fisica'))return disciplines[2];if(v==='geografia')return disciplines[3];if(v==='historia')return disciplines[4];if(v==='ciencias')return disciplines[5];if(v==='c f b'||v==='cfb'||v.includes('ciencias fisicas e biologicas'))return disciplines[6];if(v.includes('cidadania')&&v.includes('etica'))return disciplines[9];if(v.includes('ingles'))return disciplines[10];if(v.includes('educacao tecnologica'))return disciplines[11];if(v.includes('projeto de aprendizagem'))return disciplines[12];if(v.includes('matematica'))return disciplines[8];return ''}
function numeric(v:string){return /^\d+(?:[.,]\d+)?$/.test(v)&&Number.isFinite(Number(v.replace(',','.')))}
function numberDisplay(v:string){if(!numeric(v))return v;return Number(v.replace(',','.')).toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2,useGrouping:false})}
function printNumber(value:string,kind:'note'|'frequency'|'hours'){const v=value.trim().replace(/\s*%$/,'');if(!numeric(v))return value;const n=Number(v.replace(',','.'));return n.toLocaleString('pt-BR',{minimumFractionDigits:kind==='hours'?0:2,maximumFractionDigits:kind==='hours'?4:2,useGrouping:false})+(kind==='frequency'?'%':'')}
function series(m:Enrollment){const h=m.habilitacao.match(/([1-9])\s*[º°ª]?\s*ano/i);if(h)return Number(h[1]);const s=Number(m.serie);return s>=1&&s<=9?s:0}
export default function Historicos(){
 const {registry,error,academicRead}=useRegistry();const [search,setSearch]=useState(''),[student,setStudent]=useState<Entry|null>(null),[columns,setColumns]=useState<Column[]>(years.map(blank)),[message,setMessage]=useState(''),[busy,setBusy]=useState(false),[confirmed,setConfirmed]=useState(false),[model,setModel]=useState<ArrayBuffer|null>(null),[modelName,setModelName]=useState(''),[personal,setPersonal]=useState({nome:'',nascimento:'',cidade:'',uf:'',pai:'',mae:''}),[obs,setObs]=useState(''),[date,setDate]=useState(new Date().toISOString().slice(0,10));const request=useRef(0);
 const [modelStatus,setModelStatus]=useState('Verificando modelo institucional...');
 const modelRequest=useRef(0);
 function validateModel(buffer:ArrayBuffer){const zip=new PizZip(buffer);const xml=zip.file('word/document.xml')?.asText()||'';if(!xml.includes('{{NOME}}')||!xml.includes('{{FILIACAO}}')||!xml.includes('{{DATA_EMISSAO}}'))throw Error('Selecione o modelo institucional preparado para o sistema.');return buffer}
 useEffect(()=>{const token=++modelRequest.current;let live=true;(async()=>{try{const res=await fetch('/modelo-historico-fundamental.docx',{cache:'no-cache'});if(!res.ok)throw Error('Modelo não publicado');const buffer=validateModel(await res.arrayBuffer());if(live&&modelRequest.current===token){setModel(buffer);setModelName('Modelo institucional — Ensino Fundamental');setModelStatus('Modelo institucional carregado automaticamente.')}return}catch{}try{const saved=localStorage.getItem('sesi-modelo-historico-ef-v1');if(saved){const bytes=Uint8Array.from(atob(saved),c=>c.charCodeAt(0));const buffer=validateModel(bytes.buffer);if(live&&modelRequest.current===token){setModel(buffer);setModelName('Modelo institucional — Ensino Fundamental');setModelStatus('Modelo institucional local carregado automaticamente.')}return}}catch{}if(live&&modelRequest.current===token)setModelStatus('Selecione o modelo institucional uma única vez, ou publique o arquivo na pasta public do projeto.');})();return()=>{live=false}},[]);
 async function loadModel(f:File){const token=++modelRequest.current;setConfirmed(false);try{const b=validateModel(await f.arrayBuffer());if(modelRequest.current!==token)return;setModel(b);setModelName(f.name);const bytes=new Uint8Array(b);let binary='';for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));try{localStorage.setItem('sesi-modelo-historico-ef-v1',btoa(binary));setModelStatus('Modelo salvo neste navegador. Será carregado automaticamente nas próximas emissões.')}catch{setModelStatus('Modelo carregado nesta sessão. Não foi possível salvar uma cópia local.')}}catch(e){setMessage(e instanceof Error?e.message:'Falha ao carregar modelo.')}}
 const candidates=student?(registry.matriculas||[]).filter(m=>m.aluno===student.id&&['ef i','ef ii'].includes(norm(m.curso))):[];
 const opts=(i:number)=>candidates.filter(m=>series(m)===i+1);
 function update(i:number,p:Partial<Column>){setConfirmed(false);setColumns(prev=>prev.map((c,j)=>i===j?{...c,...p}:c))}
 async function loadColumn(m:Enrollment):Promise<Column>{
 const c:Column={...blank(),key:enrollmentKey(m),ano:m.ano,escola:'ESCOLA SESI ANANINDEUA',cidade:'ANANINDEUA/PA'};
 const a=await academicRead(c.key);if(!a){c.avisos.push('Sem dados acadêmicos importados.');return c}
 c.frequencia=formatFrequency(a.frequencia);c.carga=printNumber(a.carga,'hours');
 if(a.xml){const doc=new DOMParser().parseFromString(a.xml,'application/xml');if(doc.querySelector('parsererror')){c.avisos.push('XML inválido.');return c}
 for(const d of Array.from(doc.querySelectorAll('RESULTADOS > D'))){const name=d.getAttribute('N')||'',target=discipline(name);const es=Array.from(d.querySelectorAll('E'));c.etapas.push(name+': '+es.map(e=>(e.getAttribute('N')||e.getAttribute('C'))+' = '+(e.getAttribute('V')??'—')).join(' | '));if(!target){c.avisos.push('Disciplina não mapeada: '+name);continue}
 const final=es.filter(e=>e.getAttribute('T')==='N'&&e.getAttribute('V')!==null&&/^(resultado final|nota final|media final|media anual dos bimestres(?: \(mab\))?|media anual)$/i.test(norm(e.getAttribute('N')||'')));
 const strong=final.filter(e=>/^(resultado final|nota final|media final)$/i.test(norm(e.getAttribute('N')||'')));
 const selected=strong.length?strong:final;const vals=[...new Set(selected.map(e=>e.getAttribute('V')||'').filter(numeric))];
 if(vals.length===1&&!c.notas[target])c.notas[target]=numberDisplay(vals[0]);else if(vals.length!==1)c.avisos.push('Conferir média de '+name);else if(c.notas[target]!==numberDisplay(vals[0])){delete c.notas[target];c.avisos.push('Resultados conflitantes: '+name)}
 }}
 if(!c.frequencia)c.avisos.push('Frequência anual ausente ou inválida.');if(!c.carga)c.avisos.push('Carga horária anual ausente.');return c
 }
 async function choose(a:Entry){const token=++request.current;setStudent(a);setSearch(a.nome);setConfirmed(false);setPersonal({nome:a.nome,nascimento:a.nascimento||'',cidade:a.cidade||'',uf:a.uf||'',pai:a.pai||'',mae:a.mae||''});setObs('');setColumns(years.map(blank));setBusy(true);setMessage('');try{const ms=(registry.matriculas||[]).filter(m=>m.aluno===a.id&&['ef i','ef ii'].includes(norm(m.curso)));const result=await Promise.all(years.map(async y=>{const matches=ms.filter(m=>series(m)===y);if(matches.length===1)return loadColumn(matches[0]);const c=blank();if(matches.length>1)c.avisos.push('Selecione a matrícula desta série.');return c}));if(request.current===token)setColumns(result)}catch{if(request.current===token)setMessage('Falha na leitura acadêmica. Confira o armazenamento local.')}finally{if(request.current===token)setBusy(false)}}
 async function chooseEnrollment(i:number,k:string){setConfirmed(false);if(!k){update(i,blank());return}const m=candidates.find(m=>enrollmentKey(m)===k);if(!m)return;setBusy(true);try{update(i,await loadColumn(m))}catch{setMessage('Não foi possível ler a matrícula.')}finally{setBusy(false)}}
 function generate(){setMessage('');if(!confirmed||!model)return;try{
 const zip=new PizZip(model);const part=zip.file('word/document.xml');if(!part)throw Error('Modelo Word inválido.');
 const doc=new DOMParser().parseFromString(part.asText(),'application/xml');const ns='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
 const tables=Array.from(doc.getElementsByTagNameNS(ns,'tbl'));if(tables.length<2)throw Error('Modelo incompatível: tabelas ausentes.');
 const direct=(e:Element,n:string)=>Array.from(e.children).filter(x=>x.localName===n&&x.namespaceURI===ns);
 const getText=(e:Element)=>Array.from(e.getElementsByTagNameNS(ns,'t')).map(t=>t.textContent||'').join('');
 function replace(e:Element,v:string){const ts=Array.from(e.getElementsByTagNameNS(ns,'t'));if(!ts.length)throw Error('Campo do modelo sem texto editável.');ts[0].textContent=v;ts[0].setAttribute('xml:space','preserve');ts.slice(1).forEach(t=>t.textContent='')}
 const grade=tables.find(t=>getText(t).includes('FREQUÊNCIA ANUAL')&&getText(t).includes('MATEMÁTICA'));const traj=tables.find(t=>getText(t).includes('ESTABELECIMENTO DE ENSINO')&&getText(t).includes('CIDADE/UF'));if(!grade||!traj)throw Error('Tabelas institucionais não reconhecidas.');
 // The institutional tables were floating; use normal text flow so observations always follow both tables.
 for(const table of [grade,traj]){
 const pr=direct(table,'tblPr')[0];if(!pr)continue;
 for(const n of ['tblpPr','tblOverlap'])for(const x of direct(pr,n))x.remove();
 let jc=direct(pr,'jc')[0];if(!jc){jc=doc.createElementNS(ns,'w:jc');pr.insertBefore(jc,Array.from(pr.children).find(x=>['tblCellSpacing','tblInd','tblBorders','shd','tblLayout','tblCellMar','tblLook'].includes(x.localName))||null)}jc.setAttributeNS(ns,'w:val','center');
 }
 if(grade.parentNode===traj.parentNode){
 let node=grade.nextElementSibling;while(node&&node!==traj){const next=node.nextElementSibling;if(node.localName==='p'&&!getText(node).trim()&&!node.getElementsByTagNameNS(ns,'drawing').length&&!node.getElementsByTagNameNS(ns,'pict').length)node.remove();node=next}
 const gap=doc.createElementNS(ns,'w:p'),pp=doc.createElementNS(ns,'w:pPr'),sp=doc.createElementNS(ns,'w:spacing');for(const [k,v] of [['before','0'],['after','0'],['line','60'],['lineRule','exact']])sp.setAttributeNS(ns,'w:'+k,v);pp.appendChild(sp);gap.appendChild(pp);traj.parentNode!.insertBefore(gap,traj);
 }
 // Equalize the nine grade columns without changing the table total width or typography.
 const grid=direct(grade,'tblGrid')[0];const gridCols=grid?direct(grid,'gridCol'):[];
 if(gridCols.length===11){
 const widths=gridCols.slice(2).map(c=>Number(c.getAttributeNS(ns,'w')));const total=widths.reduce((a,b)=>a+b,0);
 if(widths.every(w=>w>0)){
 const base=Math.floor(total/9),extra=total%9;
 const uniform=years.map((_,i)=>base+(i<extra?1:0));
 gridCols.slice(2).forEach((c,i)=>c.setAttributeNS(ns,'w:w',String(uniform[i])));
 for(const row of direct(grade,'tr')){
 let col=0;for(const cell of direct(row,'tc')){const pr=direct(cell,'tcPr')[0];const span=pr?Number(direct(pr,'gridSpan')[0]?.getAttributeNS(ns,'val')||1):1;const width=pr&&direct(pr,'tcW')[0];if(width&&col>=2&&col+span<=11){width.setAttributeNS(ns,'w:w',String(uniform.slice(col-2,col-2+span).reduce((a,b)=>a+b,0)));width.setAttributeNS(ns,'w:type','dxa')}col+=span}
 }
 }
 }
 function centerCell(cell:Element,horizontal:boolean){
 const elem=(n:string)=>doc.createElementNS(ns,'w:'+n);
 const set=(e:Element,n:string,v:string)=>e.setAttributeNS(ns,'w:'+n,v);
 function ensure(parent:Element,n:string,before:string[]){let child=direct(parent,n)[0];if(!child){child=elem(n);parent.insertBefore(child,Array.from(parent.children).find(x=>before.includes(x.localName))||null)}return child}
 const tcPr=ensure(cell,'tcPr',['p','tbl']);
 const va=ensure(tcPr,'vAlign',['hideMark','headers','cellIns','cellDel','cellMerge','tcPrChange']);set(va,'val','center');
 if(horizontal){
 const mar=ensure(tcPr,'tcMar',['textDirection','tcFitText','vAlign','hideMark','headers','cellIns','cellDel','cellMerge','tcPrChange']);
 for(const side of ['top','left','bottom','right']){const m=ensure(mar,side,[]);set(m,'w','0');set(m,'type','dxa')}
 }
 for(const para of direct(cell,'p')){
 const pp=ensure(para,'pPr',['r','hyperlink','bookmarkStart','bookmarkEnd']);
 const spacing=ensure(pp,'spacing',['ind','contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','rPr','sectPr','pPrChange']);set(spacing,'before','0');set(spacing,'after','0');
 if(horizontal){const ind=ensure(pp,'ind',['contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','rPr','sectPr','pPrChange']);for(const at of Array.from(ind.attributes))ind.removeAttributeNode(at);set(ind,'left','0');set(ind,'right','0');set(ind,'firstLine','0');const jc=ensure(pp,'jc',['textDirection','textAlignment','textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange']);set(jc,'val','center');}

 }
 }
 for(const row of direct(grade,'tr')){
 const cells=direct(row,'tc');const label=cells.find(c=>disciplines.includes(getText(c).trim())||['FREQUÊNCIA ANUAL %','CARGA HORÁRIA ANUAL'].includes(getText(c).trim()));if(!label)continue;
 const name=getText(label).trim(),pos=cells.indexOf(label);if(cells.length-pos-1!==9)throw Error('Número de colunas inesperado na tabela de notas.');
 centerCell(label,false);
 const kind=name==='FREQUÊNCIA ANUAL %'?'frequency':name==='CARGA HORÁRIA ANUAL'?'hours':'note';
 years.forEach((_,i)=>{const c=columns[i],v=kind==='frequency'?c.frequencia:kind==='hours'?c.carga:c.notas[name]||'';const cell=cells[pos+i+1];replace(cell,printNumber(v,kind));centerCell(cell,true)});
 }
 for(const row of direct(traj,'tr')){const cells=direct(row,'tc');const n=Number(getText(cells[0]||row).match(/^([1-9])\s*[º°ª]/)?.[1]);if(!n)continue;if(cells.length!==4)throw Error('Estrutura da trajetória incompatível.');const c=columns[n-1];replace(cells[1],c.ano);replace(cells[2],c.escola);replace(cells[3],c.cidade)}
 const birth=personal.nascimento.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);const longDate=(d:Date)=>d.toLocaleDateString('pt-BR',{day:'numeric',month:'long',year:'numeric'}).toUpperCase();
 const fields:Record<string,string>={NOME:personal.nome.toUpperCase(),NASCIMENTO:birth?longDate(new Date(+birth[3],+birth[2]-1,+birth[1])):personal.nascimento,CIDADE:personal.cidade.toUpperCase(),UF:personal.uf.toUpperCase(),FILIACAO:[personal.pai,personal.mae].filter(Boolean).join(' E ').toUpperCase(),OBSERVACAO:obs,DATA_EMISSAO:longDate(new Date(date+'T12:00:00'))};
 const counts:Record<string,number>={};for(const t of Array.from(doc.getElementsByTagNameNS(ns,'t'))){const match=(t.textContent||'').match(/^\{\{([A-Z_]+)\}\}$/);if(match&&Object.prototype.hasOwnProperty.call(fields,match[1])){t.textContent=fields[match[1]];t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');counts[match[1]]=(counts[match[1]]||0)+1}}
 if(Object.keys(fields).some(k=>!counts[k]))throw Error('Use o modelo institucional preparado para o sistema. Campos automáticos não reconhecidos.');
 zip.file('word/document.xml',new XMLSerializer().serializeToString(doc));const blob=zip.generate({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='Histórico Escolar - '+personal.nome+'.docx';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);setMessage('Documento gerado. Confira a formatação e todos os resultados antes de assinar.');
 }catch(e){setMessage(e instanceof Error?e.message:'Falha ao gerar histórico.')}}
 return <main className="central historyPage"><header><div className="shell top"><div className="identity"><SchoolLogo/><div className="brandTitle"><span>SECRETARIA ESCOLAR</span><h1>Históricos escolares</h1></div></div></div></header><div className="shell workspace"><a className="centralBack" href="/">Central de Documentos</a><section className="panel"><h2>Ensino Fundamental — 1º ao 9º ano</h2><p>Selecione o aluno e confira os resultados importados. Dados ausentes não são considerados zero. Use * somente para disciplina não cursada.</p>{error&&<p role="alert">{error}</p>}<label className="historySearch">Pesquisar aluno por nome ou RA<input placeholder="Digite nome ou RA do aluno" value={search} onChange={e=>setSearch(e.target.value)}/></label>{search.trim()&&search!==student?.nome&&<div className="historySuggestions">{registry.alunos.filter(a=>norm(a.nome+' '+(a.ra||'')).includes(norm(search))).slice(0,15).map(a=><button className="outline" key={a.id} disabled={busy} onClick={()=>void choose(a)}>{a.nome} · {a.ra}</button>)}</div>}{student&&<div className="historySelected"><strong>{student.nome}</strong><span>RA: {student.ra||"Não informado"}</span></div>}<a className="historyLink" href="/cadastros">Gerenciar cadastros e importação</a></section>{busy&&<p role="status">Carregando resultados...</p>}{student&&<><section className="panel"><h2>Identificação</h2><div className="centralGrid docFields">{(Object.keys(personal) as (keyof typeof personal)[]).map(k=><label key={k}>{({nome:'Nome',nascimento:'Nascimento',cidade:'Cidade de nascimento',uf:'UF',pai:'Pai',mae:'Mãe'})[k]}<input value={personal[k]} onChange={e=>{setConfirmed(false);setPersonal(p=>({...p,[k]:e.target.value}))}}/></label>)}</div></section><section className="panel"><h2>Matrículas e resultados</h2><div className="historyTableWrap" tabIndex={0} aria-label="Tabela de resultados por série"><table className="historyTable"><colgroup><col className="historySubjectCol"/>{years.map(y=><col key={y}/>)}</colgroup><thead><tr><th>Disciplina</th>{years.map((y,i)=><th key={y}>{y}º ano<select disabled={busy} aria-label={"Matrícula do "+y+"º ano"} value={columns[i].key} onChange={e=>void chooseEnrollment(i,e.target.value)}><option value="">Manual</option>{opts(i).map(m=><option key={enrollmentKey(m)} value={enrollmentKey(m)}>{m.ano} · {m.situacao}</option>)}</select></th>)}</tr></thead><tbody>{disciplines.map(d=><tr key={d}><th scope="row">{d}</th>{columns.map((c,i)=><td key={i}><input aria-label={d+' '+(i+1)+'º ano'} className={c.notas[d]?"":"historyEmpty"} value={c.notas[d]||''} onChange={e=>update(i,{notas:{...c.notas,[d]:e.target.value}})} onBlur={e=>{const v=e.target.value.trim();if(numeric(v))update(i,{notas:{...c.notas,[d]:numberDisplay(v)}})}}/></td>)}</tr>)}{(['frequencia','carga'] as const).map(k=><tr key={k} className="historyTotal"><th scope="row">{k==='frequencia'?'Frequência anual %':'Carga horária anual'}</th>{columns.map((c,i)=><td key={i}><input aria-label={(k==="frequencia"?"Frequência":"Carga horária")+" "+(i+1)+"º ano"} className={c[k]?"":"historyEmpty"} value={c[k]} onBlur={e=>{const v=e.target.value.trim().replace(/%$/,"");if(numeric(v))update(i,{[k]:printNumber(v,k==="frequencia"?"frequency":"hours")})}} onChange={e=>update(i,{[k]:e.target.value})}/></td>)}</tr>)}</tbody></table></div>{columns.map((c,i)=><details className="historyDetails" key={i}><summary>{i+1}º ano — {c.avisos.length} avisos de conferência</summary>{c.avisos.map((v,j)=><p key={j}>{v}</p>)}{c.etapas.map((v,j)=><p key={j}>{v}</p>)}</details>)}<p>Frequências e cargas horárias importadas são provisórias até conferência institucional. As médias automáticas são sugestões baseadas nos nomes das etapas, não resultados homologados.</p></section><section className="panel"><h2>Trajetória escolar</h2>{columns.map((c,i)=><div className="centralGrid docFields" key={i}><label>{i+1}º ano — Ano letivo<input value={c.ano} onChange={e=>update(i,{ano:e.target.value})}/></label><label>Estabelecimento<input value={c.escola} onChange={e=>update(i,{escola:e.target.value})}/></label><label>Cidade/UF<input value={c.cidade} onChange={e=>update(i,{cidade:e.target.value})}/></label></div>)}</section><section className="panel"><h2>Emissão</h2><div className="historyEmissionFields"><label>Observações<textarea placeholder="Digite as observações do histórico escolar..." rows={4} value={obs} onChange={e=>{setConfirmed(false);setObs(e.target.value)}}/></label><label>Data de emissão<input type="date" value={date} onChange={e=>{setConfirmed(false);setDate(e.target.value)}}/></label></div><div className="historyModel"><div><strong>{modelName||"Modelo institucional"}</strong><p role="status">{modelStatus}</p></div><label className="historyModelButton">{model?"Trocar modelo":"Selecionar modelo"}<input type="file" accept=".docx" onChange={e=>{const f=e.target.files?.[0];if(f)void loadModel(f);e.target.value=""}}/></label></div><label className="historyConfirm"><input type="checkbox" checked={confirmed} onChange={e=>setConfirmed(e.target.checked)}/> Conferi os resultados, as lacunas, a trajetória e os dados pessoais para emissão.</label><button className="moduleButton" disabled={!confirmed||!model||busy||!date} onClick={generate}>Gerar histórico em Word</button><p>As edições desta tela não alteram os cadastros originais e não são salvas automaticamente.</p>{message&&<p role="status">{message}</p>}</section></>}</div><style jsx global>{`
.historyPage .historySearch{display:grid;gap:8px;font-weight:600;max-width:720px;margin:18px 0 10px}
.historyPage .historySearch input,.historyPage .historyEmissionFields input,.historyPage .historyEmissionFields textarea{box-sizing:border-box;width:100%;border:1px solid #cbd5e1;border-radius:9px;background:#fff;padding:11px 13px;font:inherit;color:#17324d;outline:none}
.historyPage .historySearch input:focus,.historyPage .historyEmissionFields input:focus,.historyPage .historyEmissionFields textarea:focus,.historyPage .historyTable input:focus,.historyPage .historyTable select:focus{border-color:#2563a6;box-shadow:0 0 0 2px #dbeafe;outline:none}
.historyPage .historySuggestions{display:grid;gap:5px;max-width:720px;max-height:260px;overflow:auto;margin:8px 0}
.historyPage .historySuggestions button{text-align:left;padding:10px 14px;border:1px solid #dbe3ee;border-radius:8px;background:#f8fafc;color:#173d70;cursor:pointer}
.historyPage .historySuggestions button:hover{background:#e8f0fa}
.historyPage .historySelected{display:flex;flex-wrap:wrap;align-items:center;gap:12px;background:#edf4fc;border:1px solid #d5e3f4;padding:12px 16px;border-radius:9px;margin:12px 0;color:#173d70}
.historyPage .historySelected span,.historyPage .historyLink{font-size:13px}
.historyPage .historyLink{display:inline-block;margin-top:8px}
.historyPage .historyTableWrap{overflow:auto;max-height:76vh;border:1px solid #d8e2ef;border-radius:10px;margin:16px 0;background:#fff}
.historyPage .historyTable{width:100%;min-width:980px;table-layout:fixed;border-collapse:separate;border-spacing:0;font-size:12px;color:#17324d}
.historyPage .historySubjectCol{width:190px}
.historyPage .historyTable th,.historyPage .historyTable td{padding:6px;border-right:1px solid #e3eaf2;border-bottom:1px solid #e3eaf2;vertical-align:middle}
.historyPage .historyTable thead th{position:sticky;top:0;z-index:3;background:#e8f0fa;color:#123c70;font-weight:700;text-align:center;padding:9px 5px}
.historyPage .historyTable tr>th:first-child{position:sticky;left:0;z-index:2;text-align:left;background:#fff;padding-left:10px;overflow-wrap:break-word}
.historyPage .historyTable thead tr>th:first-child{z-index:4;background:#e8f0fa}
.historyPage .historyTable tbody tr:nth-child(even) td,.historyPage .historyTable tbody tr:nth-child(even)>th{background:#f5f8fc}
.historyPage .historyTable input,.historyPage .historyTable select{box-sizing:border-box;min-width:0;width:100%;height:32px;padding:4px;border:1px solid #cad6e4;border-radius:6px;background:#fff;color:#17324d;font:inherit;text-align:center;font-variant-numeric:tabular-nums}
.historyPage .historyTable select{margin-top:5px;text-overflow:ellipsis}
.historyPage .historyTable input.historyEmpty{background:#fff9ed;border-color:#e9d9b7}
.historyPage .historyTable .historyTotal td,.historyPage .historyTable .historyTotal>th{background:#e8f0fa!important;font-weight:700}
.historyPage .historyDetails{border-bottom:1px solid #e3eaf2;padding:9px 3px}
.historyPage .historyDetails summary{cursor:pointer;color:#174477;font-weight:600}
.historyPage .historyEmissionFields{display:grid;grid-template-columns:minmax(0,1fr) minmax(160px,220px);gap:18px;align-items:start;margin:16px 0}
.historyPage .historyEmissionFields label{display:grid;gap:8px;font-weight:600}
.historyPage .historyEmissionFields textarea{resize:vertical;min-height:100px}
.historyPage .historyModel{display:flex;align-items:center;justify-content:space-between;gap:14px;flex-wrap:wrap;background:#f0f5fb;border:1px solid #d8e4f1;border-radius:10px;padding:14px;margin:16px 0}
.historyPage .historyModel p{margin:4px 0 0;font-size:13px}
.historyPage .historyModelButton{position:relative;display:inline-flex;align-items:center;border:1px solid #bdcde1;border-radius:7px;padding:8px 12px;background:#fff;color:#174477;font-size:13px;font-weight:600;cursor:pointer;overflow:hidden}
.historyPage .historyModelButton input{position:absolute;inset:0;opacity:0;width:100%;cursor:pointer}
.historyPage .historyModelButton:focus-within{outline:2px solid #2563a6}
.historyPage .historyConfirm{display:flex;align-items:flex-start;gap:9px;line-height:1.5;margin:18px 0}
.historyPage .historyConfirm input{width:17px;height:17px;flex:none;margin-top:3px}
@media(max-width:650px){.historyPage .historyEmissionFields{grid-template-columns:1fr}.historyPage .historySubjectCol{width:155px}}
`}</style></main>
}
