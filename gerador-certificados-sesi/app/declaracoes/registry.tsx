'use client';
import {useState,useEffect,useRef} from 'react';
import * as XLSX from 'xlsx';
export type Entry={id:string,nome:string,turma?:string,segmento?:string,turno?:string,ano?:string,cargo?:string,ra?:string,responsavel?:string,cpf?:string,nascimento?:string,mae?:string,pai?:string};
export type Registry={alunos:Entry[],turmas:Entry[],funcionarios:Entry[]};
export const empty:Registry={alunos:[],turmas:[],funcionarios:[]};
const key='sesi-central-cadastros-v1';
export const norm=(s:string)=>s.normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim();
export function useRegistry(){
 const [registry,setRegistry]=useState<Registry>(empty);
 const [error,setError]=useState('');
 useEffect(()=>{function read(){try{const s=localStorage.getItem(key);setRegistry(s?JSON.parse(s):empty)}catch{setError('Não foi possível ler os cadastros locais.')}}read();window.addEventListener('storage',read);return()=>window.removeEventListener('storage',read)},[]);
 function save(next:Registry){try{localStorage.setItem(key,JSON.stringify(next));setRegistry(next);setError('');return true}catch{setError('Não foi possível salvar neste navegador.');return false}}
 return {registry,save,error};
}
export function RegistryPanel({registry,save}:{registry:Registry,save:(r:Registry)=>boolean}){
 const picker=useRef<HTMLInputElement>(null);
 const [pending,setPending]=useState<{data:Registry,added:number,updated:number,classes:number,errors:string[]}|null>(null);
 const columns=['RA','NOME_ALUNO','DATA_NASCIMENTO','NOME_MAE','NOME_PAI','TURMA','SEGMENTO','TURNO','ANO_LETIVO','RESPONSAVEL_FINANCEIRO','CPF_RESPONSAVEL'];
 function downloadModel(){const book=XLSX.utils.book_new();const sheet=XLSX.utils.aoa_to_sheet([columns]);sheet['!cols']=columns.map(c=>({wch:Math.max(c.length+3,18)}));XLSX.utils.book_append_sheet(book,sheet,'Alunos');XLSX.writeFile(book,'Modelo_Cadastro_Alunos_SESI.xlsx')}
 async function importFile(file:File){setPending(null);setMsg('');try{
 const book=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});
 const sheet=book.Sheets[book.SheetNames[0]];
 const matrix=XLSX.utils.sheet_to_json<unknown[]>(sheet,{header:1,defval:'',raw:false,blankrows:false,dateNF:'dd/mm/yyyy'});
 if(!matrix.length)throw Error('Planilha vazia.');
 const headers=matrix[0].map(v=>norm(String(v)).replace(/[^a-z0-9]+/g,'_'));
 const required=['ra','nome_aluno','turma','segmento','turno','ano_letivo'];
 if(required.some(k=>!headers.includes(k)))throw Error('Colunas obrigatórias ausentes: '+required.filter(k=>!headers.includes(k)).join(', '));
 const next:Registry={alunos:registry.alunos.map(a=>({...a})),turmas:registry.turmas.map(a=>({...a})),funcionarios:registry.funcionarios};
 let added=0,updated=0,classes=0;const errors:string[]=[];const seen=new Set<string>();
 const segments=['Ensino Fundamental','Ensino Médio','Educação Infantil','EJA'];
 const shifts=['Manhã','Tarde','Integral','Noite'];
 for(let i=1;i<matrix.length;i++){const row=matrix[i];const get=(k:string)=>String(row[headers.indexOf(k)]??'').trim();const ra=get('ra'),nome=get('nome_aluno'),turma=get('turma'),ano=get('ano_letivo');const segmento=segments.find(x=>norm(x)===norm(get('segmento')));const turno=shifts.find(x=>norm(x)===norm(get('turno')));if(!ra||!nome||!turma||!segmento||!turno||!/^\d{4}$/.test(ano)){errors.push('Registro '+i+': dados obrigatórios ausentes ou inválidos.');continue}
 if(seen.has(ra)){errors.push('Registro '+i+': RA repetido na planilha.');continue}
 const existing=next.turmas.find(t=>norm(t.nome)===norm(turma)&&t.ano===ano);
 if(existing&&(existing.segmento!==segmento||existing.turno!==turno)){errors.push('Registro '+i+': turma com segmento ou turno conflitante.');continue}
 seen.add(ra);const t=existing||{id:crypto.randomUUID(),nome:turma,segmento,turno,ano};if(!existing){next.turmas.push(t);classes++}
 const old=next.alunos.find(a=>a.ra===ra);
 const entry:Entry={...old,id:old?.id||crypto.randomUUID(),ra,nome,turma:t.id};
 const optional={nascimento:'data_nascimento',mae:'nome_mae',pai:'nome_pai',responsavel:'responsavel_financeiro',cpf:'cpf_responsavel'} as const;
 for(const k of Object.keys(optional) as (keyof typeof optional)[]){const v=get(optional[k]);if(v)entry[k]=v}
 if(old){next.alunos=next.alunos.map(a=>a.id===old.id?entry:a);updated++}else{next.alunos.push(entry);added++}
 }setPending({data:next,added,updated,classes,errors});
 }catch(e){setMsg(e instanceof Error?e.message:'Erro ao importar a planilha.')}}
 const [tab,setTab]=useState<keyof Registry>('alunos');
 const [draft,setDraft]=useState<Entry>({id:'',nome:''});
 const [search,setSearch]=useState('');
 const [msg,setMsg]=useState('');
 const change=(k:keyof Entry,v:string)=>setDraft(p=>({...p,[k]:v}));
 function submit(){if(!draft.nome.trim()||(tab==='turmas'&&(!draft.segmento||!draft.turno||!draft.ano))||(tab==='funcionarios'&&!draft.cargo?.trim())||(tab==='alunos'&&!draft.turma)){setMsg('Preencha os campos obrigatórios.');return}if(registry[tab].some(a=>a.id!==draft.id&&(tab==='alunos'&&draft.ra?.trim()?a.ra===draft.ra.trim():norm(a.nome)===norm(draft.nome)&&(tab==='turmas'?a.ano===draft.ano:tab==='alunos'?a.turma===draft.turma:true)))){setMsg('Cadastro já existente.');return}const row={...draft,nome:draft.nome.trim(),ra:draft.ra?.trim(),id:draft.id||crypto.randomUUID()};if(save({...registry,[tab]:[...registry[tab].filter(a=>a.id!==row.id),row]})){setDraft({id:'',nome:''});setMsg('Cadastro salvo neste navegador.')}} 
 const labels={alunos:'Alunos',turmas:'Turmas',funcionarios:'Funcionários'};
 return <section className="panel registry"><h2>Cadastros</h2><p>Dados locais deste navegador. Não há sincronização entre computadores. Use somente em equipamento autorizado.</p><div className="registryTabs">{(Object.keys(labels) as (keyof Registry)[]).map(t=><button key={t} className={tab===t?'primary':'outline'} onClick={()=>{setTab(t);setPending(null);setDraft({id:'',nome:''});setSearch('');setMsg('')}}>{labels[t]}</button>)}</div>{tab==='alunos'&&<><div className="registryTabs"><button className="outline" onClick={downloadModel}>Baixar Excel modelo</button><button className="primary" onClick={()=>picker.current?.click()}>Importar Excel</button><input hidden type="file" accept=".xlsx,.xls" ref={picker} onChange={e=>{const f=e.target.files?.[0];if(f)void importFile(f);e.target.value=''}}/></div><p>Use RA único por aluno. A importação atualiza pelo RA e cria turmas pelo código e ano letivo. Preserve zeros iniciais formatando RA e CPF como texto no Excel.</p>{pending&&<section className="panel"><h3>Conferência da importação</h3><p>{pending.added} novos alunos · {pending.updated} atualizações · {pending.classes} novas turmas · {pending.errors.length} registros rejeitados.</p>{pending.errors.length>0&&<details><summary>Ver registros rejeitados</summary>{pending.errors.map((e,i)=><p key={i}>{e}</p>)}</details>}<div className="registryTabs"><button className="primary" disabled={pending.added+pending.updated===0} onClick={()=>{if(save(pending.data)){setMsg('Importação concluída.');setPending(null)}}}>Confirmar importação</button><button className="outline" onClick={()=>setPending(null)}>Cancelar</button></div></section>}</>}<div className="centralGrid docFields"><label>{tab==='turmas'?'Código da turma':'Nome'}<input value={draft.nome} onChange={e=>change('nome',e.target.value)}/></label>{tab==='turmas'&&<><label>Segmento<select value={draft.segmento||''} onChange={e=>change('segmento',e.target.value)}><option value="">Selecionar</option>{['Ensino Fundamental','Ensino Médio','Educação Infantil','EJA'].map(v=><option key={v}>{v}</option>)}</select></label><label>Turno<select value={draft.turno||''} onChange={e=>change('turno',e.target.value)}><option value="">Selecionar</option>{['Manhã','Tarde','Integral','Noite'].map(v=><option key={v}>{v}</option>)}</select></label><label>Ano letivo<input value={draft.ano||''} onChange={e=>change('ano',e.target.value)} maxLength={4} inputMode="numeric"/></label></>}{tab==='alunos'&&<><label>RA<input value={draft.ra||''} onChange={e=>change('ra',e.target.value)}/></label><label>Turma<select value={draft.turma||''} onChange={e=>change('turma',e.target.value)}><option value="">Selecionar turma</option>{registry.turmas.map(t=><option key={t.id} value={t.id}>{t.nome} — {t.ano}</option>)}</select></label><label>Data de nascimento<input placeholder="DD/MM/AAAA" value={draft.nascimento||''} onChange={e=>change('nascimento',e.target.value)}/></label><label>Nome da mãe<input value={draft.mae||''} onChange={e=>change('mae',e.target.value)}/></label><label>Nome do pai<input value={draft.pai||''} onChange={e=>change('pai',e.target.value)}/></label><label>Responsável financeiro<input value={draft.responsavel||''} onChange={e=>change('responsavel',e.target.value)}/></label><label>CPF do responsável<input value={draft.cpf||''} onChange={e=>change('cpf',e.target.value)}/></label></>}{tab==='funcionarios'&&<label>Cargo<input value={draft.cargo||''} onChange={e=>change('cargo',e.target.value)}/></label>}</div><div className="registryTabs"><button className="primary" onClick={submit}>Salvar cadastro</button><button className="outline" onClick={()=>{setDraft({id:'',nome:''});setMsg('')}}>Limpar</button></div>{msg&&<p role="status">{msg}</p>}<label className="docSearch">Pesquisar cadastro<input value={search} onChange={e=>setSearch(e.target.value)} placeholder="Digite para filtrar"/></label>{registry[tab].filter(a=>norm(a.nome+' '+(a.ra||'')).includes(norm(search))).sort((a,b)=>a.nome.localeCompare(b.nome,'pt-BR')).map(a=><div className="registryRow" key={a.id}><span>{a.nome} {tab==='alunos'?' · '+(registry.turmas.find(t=>t.id===a.turma)?.nome||'Sem turma'):tab==='turmas'?' · '+a.ano+' · '+a.turno:' · '+a.cargo}</span><button className="outline" onClick={()=>{setDraft({...a});setMsg('Editando cadastro.')}}>Editar</button><button className="outline" onClick={()=>{if(tab==='turmas'&&registry.alunos.some(s=>s.turma===a.id)){setMsg('Turma vinculada a alunos. Altere os vínculos antes de excluir.');return}if(confirm('Excluir este cadastro?'))save({...registry,[tab]:registry[tab].filter(x=>x.id!==a.id)})}}>Excluir</button></div>)}</section>
}
