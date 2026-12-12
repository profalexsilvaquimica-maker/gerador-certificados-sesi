'use client';
import {useState,useEffect,useRef} from 'react';
import PizZip from 'pizzip';
import * as XLSX from 'xlsx';

type ZipEntry={offset:number,size:number,expanded:number,method:number};
async function zipIndex(file:File){
 const tailStart=Math.max(0,file.size-65557),tail=new DataView(await file.slice(tailStart).arrayBuffer());
 let end=-1;for(let i=tail.byteLength-22;i>=0;i--){if(tail.getUint32(i,true)===0x06054b50&&i+22+tail.getUint16(i+20,true)===tail.byteLength){end=i;break}}
 if(end<0)throw Error('Arquivo XLSX inválido.');
 const count=tail.getUint16(end+10,true),size=tail.getUint32(end+12,true),offset=tail.getUint32(end+16,true);
 const buf=await file.slice(offset,offset+size).arrayBuffer(),view=new DataView(buf),entries=new Map<string,ZipEntry>();
 let at=0;for(let i=0;i<count;i++){if(view.getUint32(at,true)!==0x02014b50)throw Error('Índice ZIP inválido.');const n=view.getUint16(at+28,true),extra=view.getUint16(at+30,true),comment=view.getUint16(at+32,true);const name=new TextDecoder().decode(new Uint8Array(buf,at+46,n));entries.set(name,{method:view.getUint16(at+10,true),size:view.getUint32(at+20,true),expanded:view.getUint32(at+24,true),offset:view.getUint32(at+42,true)});at+=46+n+extra+comment}
 return entries;
}
async function* xmlChunks(file:File,e:ZipEntry){
 const h=new DataView(await file.slice(e.offset,e.offset+30).arrayBuffer());if(h.getUint32(0,true)!==0x04034b50)throw Error('Entrada ZIP inválida.');
 const start=e.offset+30+h.getUint16(26,true)+h.getUint16(28,true);
 const raw=file.slice(start,start+e.size).stream();
 const stream=e.method===0?raw:e.method===8?raw.pipeThrough(new DecompressionStream('deflate-raw')):null;
 if(!stream)throw Error('Compressão XLSX não suportada.');
 const reader=stream.getReader(),decoder=new TextDecoder();try{while(true){const q=await reader.read();if(q.done)break;const t=decoder.decode(q.value,{stream:true});if(t)yield t}const end=decoder.decode();if(end)yield end}finally{reader.releaseLock()}
}
async function* xmlElements(file:File,e:ZipEntry,tag:string){
 let pending='';const open=new RegExp('<'+tag+'(?=[\\s/>])'),close='</'+tag+'>';
 for await(const chunk of xmlChunks(file,e)){pending+=chunk;let pos=0;
 while(true){const m=open.exec(pending.slice(pos));if(!m){pending=pending.slice(Math.max(pos,pending.length-tag.length-2));break}const start=pos+m.index;const head=pending.indexOf('>',start);if(head<0){pending=pending.slice(start);break}
 if(pending[head-1]==='/'){yield pending.slice(start,head+1);pos=head+1;continue}
 const end=pending.indexOf(close,head+1);if(end<0){pending=pending.slice(start);break}yield pending.slice(start,end+close.length);pos=end+close.length;
 }
 }
 if(open.test(pending))throw Error('XML interno incompleto no Excel.');
}
function unxml(s:string){return s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi,(all,v:string)=>{if(v[0]==='#'){const n=v[1].toLowerCase()==='x'?parseInt(v.slice(2),16):Number(v.slice(1));return Number.isFinite(n)&&n>=0&&n<=0x10ffff?String.fromCodePoint(n):all}return ({amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"} as Record<string,string>)[v]??all}).replace(/_x([0-9A-Fa-f]{4})_/g,(_,v:string)=>String.fromCharCode(parseInt(v,16)))}
function texts(xml:string){let value='';for(const m of xml.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g))value+=unxml(m[1]);return value}
function attr(xml:string,name:string){return new RegExp('(?:^|\\s)'+name+'="([^"]*)"').exec(xml)?.[1]||''}
async function readLargeRM(file:File,progress:(s:string)=>void):Promise<unknown[][]|null>{
 if(!/\.xlsx$/i.test(file.name))return null;
 const entries=await zipIndex(file),shared=entries.get('xl/sharedStrings.xml'),sheet=entries.get('xl/worksheets/sheet1.xml');
 if(!shared||!sheet||Math.max(shared.expanded,sheet.expanded)<20000000)return null;
 const strings:string[]=[];progress('Lendo textos do Excel em partes...');
 for await(const part of xmlElements(file,shared,'si')){strings.push(texts(part));if(strings.length%1000===0){progress('Textos lidos: '+strings.length.toLocaleString('pt-BR'));await new Promise<void>(r=>setTimeout(r,0))}}
 const matrix:unknown[][]=[];progress('Lendo matrículas em partes...');
 for await(const part of xmlElements(file,sheet,'row')){
 const row:string[]=[];
 for(const cell of part.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)){
 const address=attr(cell[1],'r'),col=address.match(/^[A-Z]+/)?.[0];if(!col)continue;
 let i=0;for(const c of col)i=i*26+c.charCodeAt(0)-64;
 const t=attr(cell[1],'t'),body=cell[2]||'',v=/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(body)?.[1]||'';
 if(t==='s'&&v!==''&&strings[Number(v)]===undefined)throw Error('Referência de texto inválida no Excel.');
 row[i-1]=t==='s'&&v!==''?strings[Number(v)]:t==='inlineStr'?texts(body):unxml(v);
 }
 if(row.some(v=>v!==''))matrix.push(row);
 if(matrix.length%250===0){progress('Matrículas lidas: '+Math.max(0,matrix.length-1).toLocaleString('pt-BR'));await new Promise<void>(r=>setTimeout(r,0))}
 }
 if(!matrix.length||!matrix[0].includes('RESULTADOS_DISCIPLINAS'))throw Error('Formato de exportação acadêmica RM não reconhecido.');
 strings.length=0;return matrix;
}

export type Entry={id:string,nome:string,turma?:string,segmento?:string,turno?:string,ano?:string,cargo?:string,ra?:string,responsavel?:string,cpf?:string,nascimento?:string,mae?:string,pai?:string,cidade?:string,uf?:string,nacionalidade?:string,cpfAluno?:string,sexo?:string,email?:string,telefone1?:string,telefone2?:string,telefone3?:string};
export type Enrollment={aluno:string,turma:string,periodo:string,ano:string,situacao:string,curso:string,habilitacao:string,serie:string,codSituacao:string,codEscolaridade:string,codTurno:string,codHabilitacao:string,escola:string};
export type Registry={alunos:Entry[],turmas:Entry[],funcionarios:Entry[],matriculas?:Enrollment[]};
export function formatFrequency(value:string|undefined){if(!value?.trim())return '';const n=Number(value.replace(',','.'));return Number.isFinite(n)&&n>=0&&n<=100?n.toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2})+'%':''}
export type AcademicRecord={xml:string,frequencia:string,carga:string};
export const enrollmentKey=(m:Enrollment)=>JSON.stringify([m.aluno,m.turma,m.periodo,m.curso,m.habilitacao,m.serie,m.situacao,m.codSituacao,m.codHabilitacao]);
function academicDB():Promise<IDBDatabase>{return new Promise((resolve,reject)=>{const q=indexedDB.open('sesi-academico-v1',1);q.onupgradeneeded=()=>{if(!q.result.objectStoreNames.contains('resultados'))q.result.createObjectStore('resultados')};q.onsuccess=()=>resolve(q.result);q.onerror=()=>reject(q.error);q.onblocked=()=>reject(Error('Banco acadêmico bloqueado. Feche outras abas.'))})}
export async function readAcademic(k:string):Promise<AcademicRecord|undefined>{const db=await academicDB();try{return await new Promise((resolve,reject)=>{const q=db.transaction('resultados','readonly').objectStore('resultados').get(k);q.onsuccess=()=>resolve(q.result);q.onerror=()=>reject(q.error)})}finally{db.close()}}
async function writeAcademic(items:Map<string,AcademicRecord>){const db=await academicDB();try{const iterator=items.entries();while(true){const batch:[string,AcademicRecord][]=[];for(let i=0;i<50;i++){const v=iterator.next();if(v.done)break;batch.push(v.value)}if(!batch.length)break;await new Promise<void>((resolve,reject)=>{const tx=db.transaction('resultados','readwrite');tx.oncomplete=()=>resolve();tx.onerror=()=>reject(tx.error);tx.onabort=()=>reject(tx.error||Error('Gravação cancelada'));const store=tx.objectStore('resultados');for(const [k,v] of batch)store.put(v,k)});await new Promise<void>(resolve=>setTimeout(resolve,0))}}finally{db.close()}}
export const empty:Registry={alunos:[],turmas:[],funcionarios:[]};
const key='sesi-central-cadastros-v1';
export const norm=(s:string)=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim();
export function useRegistry(){
 const [registry,setRegistry]=useState<Registry>(empty);
 const [error,setError]=useState('');
 useEffect(()=>{function read(){try{const s=localStorage.getItem(key);setRegistry(s?JSON.parse(s.startsWith('ZIP:')?new PizZip(s.slice(4),{base64:true}).file('cadastros.json')!.asText():s):empty)}catch{setError('Não foi possível ler os cadastros locais.')}}read();window.addEventListener('storage',read);return()=>window.removeEventListener('storage',read)},[]);
 function save(next:Registry){try{const zip=new PizZip();zip.file('cadastros.json',JSON.stringify(next));localStorage.setItem(key,'ZIP:'+zip.generate({type:'base64',compression:'DEFLATE'}));setRegistry(next);setError('');return true}catch{setError('Não foi possível salvar neste navegador.');return false}}
 return {registry,save,error};
}
export function RegistryPanel({registry,save}:{registry:Registry,save:(r:Registry)=>boolean}){
 const picker=useRef<HTMLInputElement>(null);
 const [loading,setLoading]=useState(false);
 const [saving,setSaving]=useState(false);const [academicView,setAcademicView]=useState<{key:string,data?:AcademicRecord,error?:string}|null>(null);
 const [pending,setPending]=useState<{data:Registry,added:number,updated:number,classes:number,records:number,errors:string[],academic:Map<string,AcademicRecord>,academicErrors:string[],frequency:number,hours:number}|null>(null);
 const columns=['RA','NOME_ALUNO','DATA_NASCIMENTO','NOME_MAE','NOME_PAI','TURMA','SEGMENTO','TURNO','ANO_LETIVO','RESPONSAVEL_FINANCEIRO','CPF_RESPONSAVEL'];
 function downloadModel(){const book=XLSX.utils.book_new();const sheet=XLSX.utils.aoa_to_sheet([columns]);sheet['!cols']=columns.map(c=>({wch:Math.max(c.length+3,18)}));XLSX.utils.book_append_sheet(book,sheet,'Alunos');XLSX.writeFile(book,'Modelo_Cadastro_Alunos_SESI.xlsx')}
 async function importFile(file:File){setPending(null);setMsg('');setLoading(true);try{
 let matrix=await readLargeRM(file,setMsg);
 if(!matrix){const book=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true,cellHTML:false,cellStyles:false,cellFormula:false,cellText:false,dense:true,sheets:0});const sheet=book.Sheets[book.SheetNames[0]];matrix=XLSX.utils.sheet_to_json<unknown[]>(sheet,{header:1,defval:'',raw:false,blankrows:false,dateNF:'dd/mm/yyyy'});}
 if(!matrix.length)throw Error('Planilha vazia.');
 const headers=Array.from(matrix[0],v=>norm(String(v??'')).replace(/[^a-z0-9]+/g,'_'));
 const rm=headers.includes('matricula')&&headers.includes('periodo_letivo');
 const required=rm?['matricula','nome_aluno','turma','curso','turno','periodo_letivo']:['ra','nome_aluno','turma','segmento','turno','ano_letivo'];
 if(required.some(k=>!headers.includes(k)))throw Error('Colunas obrigatórias ausentes: '+required.filter(k=>!headers.includes(k)).join(', '));
 const next:Registry={...registry,alunos:registry.alunos.map(a=>({...a})),turmas:registry.turmas.map(a=>({...a})),matriculas:[...(registry.matriculas||[])]};
 const persons=new Map(next.alunos.filter(a=>a.ra).map(a=>[a.ra!,a]));
 const classKey=(name:string,year:string,segment:string,shift:string)=>[norm(name),year,norm(segment),norm(shift)].join('|');
 const classesByKey=new Map(next.turmas.map(t=>[classKey(t.nome,t.ano||'',t.segmento||'',t.turno||''),t]));
 const recordKey=enrollmentKey;
 const academic=new Map<string,AcademicRecord>();const academicErrors:string[]=[];let frequency=0,hours=0;const hasAcademic=headers.includes('resultados_disciplinas');
 const records=new Map((next.matriculas||[]).map(m=>[recordKey(m),m]));
 const added=new Set<string>(),updated=new Set<string>();let classes=0,valid=0;const errors:string[]=[];
 function yearOf(p:string){const full=p.match(/20\d{2}/g);if(full)return full[full.length-1];if(/^NEANA20\/21$/i.test(p))return '2021';const dated=p.match(/^\d{2}-\d{2}-(\d{2})/);if(dated)return '20'+dated[1];const short=p.match(/(?:ANA|\.|CIEN|ROB|FLLC|FTC)(\d{2})(?:[.1-9:]*)$/i);return short?'20'+short[1]:''}
 function segmentOf(c:string){const v=norm(c);if(v==='ef i')return 'Ensino Fundamental – Anos Iniciais';if(v==='ef ii')return 'Ensino Fundamental – Anos Finais';if(v==='em'||v.startsWith('nem-'))return 'Ensino Médio';if(v.includes('eja'))return 'EJA';return 'Outros cursos'}
 const priority=(m:Enrollment)=>Number(m.ano||0)*100+(({Matriculado:9,'Pré Matrícula':8,Aprovado:7} as Record<string,number>)[m.situacao]||0);
 const latest=new Map<string,Enrollment>();for(const m of records.values()){const prev=latest.get(m.aluno);if(!prev||priority(m)>priority(prev))latest.set(m.aluno,m)}
 for(let i=1;i<matrix.length;i++){if(i%100===0){setMsg('Conferindo '+i+' de '+(matrix.length-1)+' matrículas...');await new Promise<void>(resolve=>setTimeout(resolve,0))}const row=matrix[i];matrix[i]=[];const get=(k:string)=>String(row[headers.indexOf(k)]??'').trim();const ra=get(rm?'matricula':'ra'),nome=get('nome_aluno'),turma=get('turma'),periodo=get(rm?'periodo_letivo':'ano_letivo'),ano=rm?yearOf(periodo):periodo,curso=get('cod_curso')||get('curso'),segmento=rm?segmentOf(curso):get('segmento'),turno=get('turno');
 if(!ra||!nome||!turma||!periodo||!segmento||!turno){errors.push('Registro '+i+': dados obrigatórios ausentes.');continue}
 const ck=classKey(turma,ano,segmento,turno);let t=classesByKey.get(ck);if(!t){t={id:crypto.randomUUID(),nome:turma,segmento,turno,ano};classesByKey.set(ck,t);next.turmas.push(t);classes++}
 const old=persons.get(ra);const entry:Entry={...old,id:old?.id||crypto.randomUUID(),ra,nome,turma:old?.turma||t.id};
 const m:Enrollment={aluno:entry.id,turma:t.id,periodo,ano,situacao:get('situacao_matricula')||'Não informada',curso,habilitacao:get('habilitacao'),serie:get('cod_serie'),codSituacao:get('cod_situacao_aluno'),codEscolaridade:get('cod_escolaridade'),codTurno:get('cod_turno'),codHabilitacao:get('cod_habilitacao'),escola:get('codigo_escola')};
 records.set(recordKey(m),m);valid++;
 if(hasAcademic){const xml=get('resultados_disciplinas'),frequencia=get('frequencia_anual'),carga=get('carga_horaria_anual');let validXml=true;if(xml){validXml=xml.length<32767&&/^<RESULTADOS(?:\s[^>]*)?>[\s\S]*<\/RESULTADOS>$|^<RESULTADOS\s*\/>$/.test(xml);if(!validXml)academicErrors.push('Linha '+(i+1)+': XML acadêmico incompleto ou no limite do Excel.');}if(validXml&&(xml||frequencia||carga)){academic.set(recordKey(m),{xml,frequencia,carga});if(frequencia)frequency++;if(carga)hours++;}}

 const previous=latest.get(entry.id);const preferred=!previous||priority(m)>=priority(previous);
 const optional={nascimento:'data_nascimento',mae:'nome_mae',pai:'nome_pai',responsavel:'responsavel_financeiro',cpf:'cpf_responsavel',cidade:'cidade_nascimento',uf:'uf_nascimento',nacionalidade:'nacionalidade',cpfAluno:'cpf',sexo:'sexo',email:'email',telefone1:'telefone_1',telefone2:'telefone_2',telefone3:'telefone_3'} as const;
 for(const k of Object.keys(optional) as (keyof typeof optional)[]){const v=get(optional[k]);if(v&&(preferred||!entry[k]))entry[k]=v}
 if(preferred){entry.turma=t.id;latest.set(entry.id,m)}else if(old)entry.nome=old.nome;
 if(!old)added.add(ra);else if(!added.has(ra))updated.add(ra);persons.set(ra,entry);
 }
 next.alunos=[...next.alunos.filter(a=>!a.ra),...persons.values()];next.matriculas=[...records.values()];
 setMsg('Conferência concluída. Confira os totais antes de confirmar.');setPending({data:next,added:added.size,updated:updated.size,classes,records:valid,errors,academic,academicErrors,frequency,hours});
 }catch(e){setMsg(e instanceof Error?e.message:'Erro ao importar a planilha.')}finally{setLoading(false)}}
 async function confirmImport(){if(!pending||saving)return;setSaving(true);setMsg('');try{if(pending.academic.size)await writeAcademic(pending.academic);if(!save(pending.data))throw Error('Dados acadêmicos gravados, mas o cadastro não foi salvo. Confira o espaço local e repita a importação.');setMsg('Importação concluída. '+pending.academic.size+' vínculos acadêmicos gravados.');setPending(null)}catch(e){setMsg(e instanceof Error?e.message:'Falha ao salvar importação.')}finally{setSaving(false)}}
 async function showAcademic(m:Enrollment){const k=enrollmentKey(m);setAcademicView({key:k});try{const data=await readAcademic(k);setAcademicView(p=>p?.key===k?{key:k,data,error:data?undefined:'Sem resultados acadêmicos importados para este vínculo.'}:p)}catch{setAcademicView(p=>p?.key===k?{key:k,error:'Falha ao ler os resultados acadêmicos.'}:p)}}
 const [tab,setTab]=useState<'alunos'|'turmas'|'funcionarios'>('alunos');
 const [draft,setDraft]=useState<Entry>({id:'',nome:''});
 const [search,setSearch]=useState('');
 const [year,setYear]=useState('');const [status,setStatus]=useState('');const [segment,setSegment]=useState('');const [shift,setShift]=useState('');const [page,setPage]=useState(0);const [expanded,setExpanded]=useState('');
 const [msg,setMsg]=useState('');
 const change=(k:keyof Entry,v:string)=>setDraft(p=>({...p,[k]:v}));
 function submit(){if(!draft.nome.trim()||(tab==='turmas'&&(!draft.segmento||!draft.turno||!draft.ano))||(tab==='funcionarios'&&!((draft.cargo||'').trim()))||(tab==='alunos'&&!draft.turma)){setMsg('Preencha os campos obrigatórios.');return}if(registry[tab].some(a=>a.id!==draft.id&&(tab==='alunos'&&(draft.ra||'').trim()?a.ra===(draft.ra||'').trim():norm(a.nome)===norm(draft.nome)&&(tab==='turmas'?a.ano===draft.ano:tab==='alunos'?a.turma===draft.turma:true)))){setMsg('Cadastro já existente.');return}const row={...draft,nome:draft.nome.trim(),ra:draft.ra?.trim(),id:draft.id||crypto.randomUUID()};if(save({...registry,[tab]:[...registry[tab].filter(a=>a.id!==row.id),row]})){setDraft({id:'',nome:''});setMsg('Cadastro salvo neste navegador.')}} 
 const byClass=new Map(registry.turmas.map(t=>[t.id,t]));const byStudent=new Map<string,Enrollment[]>();for(const m of registry.matriculas||[]){const list=byStudent.get(m.aluno)||[];list.push(m);byStudent.set(m.aluno,list)}
 const match=(m:Enrollment)=> (!year||m.ano===year)&&(!status||m.situacao===status)&&(!segment||byClass.get(m.turma)?.segmento===segment)&&(!shift||byClass.get(m.turma)?.turno===shift);
 const filtered=registry[tab].filter(a=>norm(a.nome+' '+(a.ra||'')).includes(norm(search))&&(tab!=='alunos'||!(year||status||segment||shift)||(byStudent.get(a.id)||[]).some(match))).sort((a,b)=>a.nome.localeCompare(b.nome,'pt-BR'));const pages=Math.max(1,Math.ceil(filtered.length/50));const currentPage=Math.min(page,pages-1);
 const labels={alunos:'Alunos',turmas:'Turmas',funcionarios:'Funcionários'};
 return <section className="panel registry"><h2>Cadastros</h2><p>Dados locais deste navegador. Não há sincronização entre computadores. Use somente em equipamento autorizado.</p><div className="registryTabs">{(Object.keys(labels) as ('alunos'|'turmas'|'funcionarios')[]).map(t=><button key={t} className={tab===t?'primary':'outline'} onClick={()=>{setTab(t);setPending(null);setDraft({id:'',nome:''});setSearch('');setPage(0);setMsg('')}}>{labels[t]}</button>)}</div>{tab==='alunos'&&<><div className="registryTabs"><button className="outline" onClick={downloadModel}>Baixar Excel modelo</button><button className="primary" disabled={loading} onClick={()=>picker.current?.click()}>{loading?"Lendo planilha...":"Importar Excel"}</button><input hidden type="file" accept=".xlsx,.xls" ref={picker} onChange={e=>{const f=e.target.files?.[0];if(f)void importFile(f);e.target.value=''}}/></div><p>Aceita o Excel Completo SGE do RM diretamente ou a planilha modelo. Um cadastro por RA, com matrículas de todos os períodos preservadas. Aceita também as colunas acadêmicas da versão Notas 5; resultados armazenados em IndexedDB neste navegador. Confira os dados antes de importar.</p>{loading&&<p role="status">Processando registros do Excel...</p>}{msg&&<p role="status">{msg}</p>}{pending&&<section className="panel"><h3>Conferência da importação</h3><p>{pending.added} novos alunos · {pending.updated} atualizações · {pending.classes} novas turmas · {pending.records} registros de matrícula processados · {pending.errors.length} registros rejeitados.</p><p>{pending.academic.size} vínculos com dados acadêmicos · {pending.frequency} frequências · {pending.hours} cargas horárias · {pending.academicErrors.length} XML incompletos ou no limite.</p>{pending.academicErrors.length>0&&<details><summary>Ver problemas acadêmicos</summary>{pending.academicErrors.slice(0,100).map((e,i)=><p key={i}>{e}</p>)}</details>}{pending.errors.length>0&&<details><summary>Ver registros rejeitados</summary>{pending.errors.map((e,i)=><p key={i}>{e}</p>)}</details>}<div className="registryTabs"><button className="primary" disabled={saving||pending.added+pending.updated===0||pending.academicErrors.length>0} onClick={()=>void confirmImport()}>{saving?'Gravando...':'Confirmar importação'}</button><button className="outline" disabled={saving} onClick={()=>setPending(null)}>Cancelar</button></div></section>}</>}<div className="centralGrid docFields"><label>{tab==='turmas'?'Código da turma':'Nome'}<input value={draft.nome} onChange={e=>change('nome',e.target.value)}/></label>{tab==='turmas'&&<><label>Segmento<select value={draft.segmento||''} onChange={e=>change('segmento',e.target.value)}><option value="">Selecionar</option>{['Ensino Fundamental','Ensino Fundamental – Anos Iniciais','Ensino Fundamental – Anos Finais','Ensino Médio','Educação Infantil','EJA','Outros cursos'].map(v=><option key={v}>{v}</option>)}</select></label><label>Turno<select value={draft.turno||''} onChange={e=>change('turno',e.target.value)}><option value="">Selecionar</option>{['Manhã','Tarde','Integral','Noite','Intermediário'].map(v=><option key={v}>{v}</option>)}</select></label><label>Ano letivo<input value={draft.ano||''} onChange={e=>change('ano',e.target.value)} maxLength={4} inputMode="numeric"/></label></>}{tab==='alunos'&&<><label>RA<input value={draft.ra||''} onChange={e=>change('ra',e.target.value)}/></label><label>Turma<select value={draft.turma||''} onChange={e=>change('turma',e.target.value)}><option value="">Selecionar turma</option>{registry.turmas.map(t=><option key={t.id} value={t.id}>{t.nome} — {t.ano}</option>)}</select></label><label>Data de nascimento<input placeholder="DD/MM/AAAA" value={draft.nascimento||''} onChange={e=>change('nascimento',e.target.value)}/></label><label>Nome da mãe<input value={draft.mae||''} onChange={e=>change('mae',e.target.value)}/></label><label>Nome do pai<input value={draft.pai||''} onChange={e=>change('pai',e.target.value)}/></label><label>Responsável financeiro<input value={draft.responsavel||''} onChange={e=>change('responsavel',e.target.value)}/></label>{([['cidade','Cidade de nascimento'],['uf','UF de nascimento'],['nacionalidade','Nacionalidade (código RM)'],['cpfAluno','CPF do aluno'],['sexo','Sexo'],['email','E-mail'],['telefone1','Telefone 1'],['telefone2','Telefone 2'],['telefone3','Telefone 3']] as [keyof Entry,string][]).map(([k,label])=><label key={k}>{label}<input value={draft[k]||''} onChange={e=>change(k,e.target.value)}/></label>)}<label>CPF do responsável<input value={draft.cpf||''} onChange={e=>change('cpf',e.target.value)}/></label></>}{tab==='funcionarios'&&<label>Cargo<input value={draft.cargo||''} onChange={e=>change('cargo',e.target.value)}/></label>}</div><div className="registryTabs"><button className="primary" onClick={submit}>Salvar cadastro</button><button className="outline" onClick={()=>{setDraft({id:'',nome:''});setMsg('')}}>Limpar</button></div>{msg&&<p role="status">{msg}</p>}{tab==='alunos'&&<div className="centralGrid docFields">{([{label:'Ano letivo',value:year,set:setYear,options:[...new Set((registry.matriculas||[]).map(m=>m.ano).filter(Boolean))].sort().reverse()},{label:'Situação',value:status,set:setStatus,options:[...new Set((registry.matriculas||[]).map(m=>m.situacao))].sort()},{label:'Segmento',value:segment,set:setSegment,options:[...new Set(registry.turmas.map(t=>t.segmento||'').filter(Boolean))].sort()},{label:'Turno',value:shift,set:setShift,options:[...new Set(registry.turmas.map(t=>t.turno||'').filter(Boolean))].sort()}]).map(f=><label key={f.label}>{f.label}<select value={f.value} onChange={e=>{f.set(e.target.value);setPage(0)}}><option value="">Todos</option>{f.options.map(v=><option key={v}>{v}</option>)}</select></label>)}</div>}<p>{filtered.length} registros encontrados{tab==='alunos'?' · '+(registry.matriculas||[]).length+' matrículas no cadastro':''}</p><label className="docSearch">Pesquisar cadastro<input value={search} onChange={e=>{setSearch(e.target.value);setPage(0)}} placeholder="Digite para filtrar"/></label>{filtered.slice(currentPage*50,(currentPage+1)*50).map(a=><div key={a.id}><div className="registryRow"><span>{a.nome} {tab==='alunos'?' · '+(registry.turmas.find(t=>t.id===a.turma)?.nome||'Sem turma'):tab==='turmas'?' · '+a.ano+' · '+a.turno:' · '+a.cargo}</span>{tab==='alunos'&&<button className="outline" onClick={()=>setExpanded(expanded===a.id?'':a.id)}>Matrículas</button>}<button className="outline" onClick={()=>{setDraft({...a});setMsg('Editando cadastro.')}}>Editar</button><button className="outline" onClick={()=>{if(tab==='turmas'&&(registry.alunos.some(s=>s.turma===a.id)||(registry.matriculas||[]).some(m=>m.turma===a.id))){setMsg('Turma vinculada a alunos. Altere os vínculos antes de excluir.');return}if(confirm('Excluir este cadastro?'))save({...registry,[tab]:registry[tab].filter(x=>x.id!==a.id),matriculas:tab==='alunos'?(registry.matriculas||[]).filter(m=>m.aluno!==a.id):registry.matriculas})}}>Excluir</button></div>{tab==='alunos'&&expanded===a.id&&<div style={{padding:12,background:'#edf2f9'}}>{(byStudent.get(a.id)||[]).sort((a,b)=>b.ano.localeCompare(a.ano)).map((m,i)=><div key={i}><p>{m.ano||'Ano não identificado'} · {m.periodo} · {byClass.get(m.turma)?.nome} · {m.curso} · {m.situacao} <button className="outline" onClick={()=>void showAcademic(m)}>Dados acadêmicos</button></p>{academicView?.key===enrollmentKey(m)&&<div>{academicView.error?<p>{academicView.error}</p>:academicView.data?<><p>Frequência: {formatFrequency(academicView.data.frequencia)||'Não informada'} · Carga horária: {academicView.data.carga||'Não informada'}</p>{Array.from(new DOMParser().parseFromString(academicView.data.xml||'<RESULTADOS/>','application/xml').querySelectorAll('RESULTADOS > D')).map((d,j)=><details key={j}><summary>{d.getAttribute('N')||d.getAttribute('C')} — {d.querySelectorAll('E').length} etapas</summary>{Array.from(d.querySelectorAll('E')).map((e,k)=><p key={k}>{e.getAttribute('N')||e.getAttribute('C')} ({e.getAttribute('T')||'?'}) — {e.getAttribute('V')??'Sem lançamento'}</p>)}</details>)}</>:<p>Carregando...</p>}</div>}</div>)}</div>}</div>)}<div className="registryTabs"><button className="outline" disabled={currentPage===0} onClick={()=>setPage(currentPage-1)}>Anterior</button><span>Página {currentPage+1} de {pages}</span><button className="outline" disabled={currentPage+1>=pages} onClick={()=>setPage(currentPage+1)}>Próxima</button></div></section>
}
