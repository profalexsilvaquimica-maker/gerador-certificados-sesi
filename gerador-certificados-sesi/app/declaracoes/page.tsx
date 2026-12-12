'use client';
import SchoolLogo from '../school-logo';

import {useState,useRef,useEffect} from 'react';
import {useRegistry,norm} from './registry';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
const types=['Declaração de escolaridade','Declaração de escolaridade com valores','Recibo de pagamento','Declaração de pagamento'];
const ids=['01','02','03','04'];
const common=['NOME_ALUNO','TURMA','SEGMENTO','TURNO','DATA_EMISSAO','ASSINATURA','CARGO'];
const required=(t:string)=>[...common,...(t===types[0]?['ANO_LETIVO']:t===types[1]?['ANO_LETIVO','VALOR','VALOR_EXTENSO','MENSALIDADE','MENSALIDADE_EXTENSO']:['RESPONSAVEL','CPF','REFERENCIA','VALOR','VALOR_EXTENSO'])];
const fields=['NOME_ALUNO','TURMA','SEGMENTO','TURNO','ANO_LETIVO','RESPONSAVEL','CPF','REFERENCIA','VALOR','VALOR_EXTENSO','MENSALIDADE','MENSALIDADE_EXTENSO','DATA_EMISSAO','ASSINATURA','CARGO'];
function moneyParts(raw:string){
 const s=raw.trim().replace(/^R\$\s*/,'').replace(/\s/g,'');
 if(!/^(?:\d+|\d{1,3}(?:\.\d{3})+)(?:,\d{0,2})?$/.test(s))return null;
 const [whole,fraction='']=s.split(',');const reais=Number(whole.replace(/\./g,''));const centavos=Number(fraction.padEnd(2,'0'));
 return Number.isSafeInteger(reais)&&reais<=999999999999999?{reais,centavos}:null;
}
function numberWords(n:number):string{
 const u=['zero','um','dois','três','quatro','cinco','seis','sete','oito','nove','dez','onze','doze','treze','quatorze','quinze','dezesseis','dezessete','dezoito','dezenove'];
 const d=['','','vinte','trinta','quarenta','cinquenta','sessenta','setenta','oitenta','noventa'];
 const c=['','cento','duzentos','trezentos','quatrocentos','quinhentos','seiscentos','setecentos','oitocentos','novecentos'];
 function small(x:number):string{if(x<20)return u[x];if(x<100)return d[Math.floor(x/10)]+(x%10?' e '+u[x%10]:'');if(x===100)return 'cem';return c[Math.floor(x/100)]+(x%100?' e '+small(x%100):'')}
 if(n<1000)return small(n);
 const scales=[['',''],['mil','mil'],['milhão','milhões'],['bilhão','bilhões'],['trilhão','trilhões']];
 const groups:{value:number,words:string}[]=[];let i=0;
 while(n>0){const v=n%1000;if(v)groups.unshift({value:v,words:i===0?small(v):i===1&&v===1?'mil':small(v)+' '+scales[i][v===1?0:1]});n=Math.floor(n/1000);i++}
 return groups.map((g,j)=>j===0?g.words:((j===groups.length-1&&(g.value<100||g.value%100===0))?' e ':', ')+g.words).join('');
}
function moneyWords(raw:string){const p=moneyParts(raw);if(!p)return '';const {reais,centavos}=p;const parts:string[]=[];if(reais||!centavos)parts.push(numberWords(reais)+(reais===1?' real':reais>=1000000&&reais%1000000===0?' de reais':' reais'));if(centavos)parts.push(numberWords(centavos)+(centavos===1?' centavo':' centavos'));const s=parts.join(' e ');return s.charAt(0).toUpperCase()+s.slice(1)}
function formatMoney(raw:string){const p=moneyParts(raw);return p? p.reais.toLocaleString('pt-BR')+','+String(p.centavos).padStart(2,'0'):raw}
export default function Declaracoes(){
 const {registry,save,error}=useRegistry();

 const [studentId,setStudentId]=useState('');
 const [classId,setClassId]=useState('');
 const [staffId,setStaffId]=useState('');
 const [studentOpen,setStudentOpen]=useState(false);
 const [staffOpen,setStaffOpen]=useState(false);
 const [tipo,setTipo]=useState(types[0]);
 const [data,setData]=useState<Record<string,string>>({});
 useEffect(()=>{const d=new Date();setData(p=>({...p,DATA_EMISSAO:p.DATA_EMISSAO||[d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-')}))},[]);
 function selectClass(id:string){setClassId(id);const t=registry.turmas.find(x=>x.id===id);setData(p=>({...p,TURMA:t?.nome||'',SEGMENTO:t?.segmento||'',TURNO:t?.turno||'',ANO_LETIVO:t?.ano||''}))}
 function selectStudent(id:string){const a=registry.alunos.find(x=>x.id===id);if(!a)return;setStudentId(id);setStudentOpen(false);selectClass(a.turma||'');setData(p=>({...p,NOME_ALUNO:a.nome,RESPONSAVEL:a.responsavel||'',CPF:a.cpf||''}))}
 function saveStudent(){if(!data.NOME_ALUNO?.trim()||!classId){setMessage('Informe o nome e selecione uma turma cadastrada.');return}if(registry.alunos.some(a=>a.id!==studentId&&norm(a.nome)===norm(data.NOME_ALUNO)&&a.turma===classId)){setMessage('Aluno já cadastrado nesta turma. Selecione o cadastro existente.');return}const current=registry.alunos.find(a=>a.id===studentId);const id=studentId||crypto.randomUUID();if(save({...registry,alunos:[...registry.alunos.filter(a=>a.id!==id),{...current,id,nome:data.NOME_ALUNO.trim(),turma:classId}]})){setStudentId(id);setStudentOpen(false);setMessage('Aluno salvo neste navegador.')}}
 function selectStaff(id:string){const a=registry.funcionarios.find(x=>x.id===id);if(!a)return;setStaffId(id);setStaffOpen(false);setData(p=>({...p,ASSINATURA:a.nome,CARGO:a.cargo||''}))}
 function saveStaff(){if(!data.ASSINATURA?.trim()||!data.CARGO?.trim()){setMessage('Informe o nome e cargo.');return}if(registry.funcionarios.some(a=>a.id!==staffId&&norm(a.nome)===norm(data.ASSINATURA))){setMessage('Funcionário já cadastrado. Selecione o cadastro existente.');return}const id=staffId||crypto.randomUUID();if(save({...registry,funcionarios:[...registry.funcionarios.filter(a=>a.id!==id),{id,nome:data.ASSINATURA.trim(),cargo:data.CARGO.trim()}]})){setStaffId(id);setStaffOpen(false);setMessage('Funcionário salvo neste navegador.')}}

 const [models,setModels]=useState<Record<string,ArrayBuffer>>({});
 const [message,setMessage]=useState('');
 const picker=useRef<HTMLInputElement>(null);
 const [builtIn,setBuiltIn]=useState(false);
 const [checking,setChecking]=useState(true);
 useEffect(()=>{let active=true;fetch('/modelos-declaracoes.json',{cache:'no-cache'}).then(async res=>{if(!res.ok)throw new Error('Modelos ainda não publicados');const pack=await res.json() as Record<string,string>;const loaded:Record<string,ArrayBuffer>={};types.forEach((t,i)=>{const bytes=Uint8Array.from(atob(pack[ids[i]]),c=>c.charCodeAt(0));new PizZip(bytes);loaded[t]=bytes.buffer;});if(active){setModels(loaded);setBuiltIn(true)}}).catch(()=>{}).finally(()=>{if(active)setChecking(false)});return()=>{active=false}},[]);
 function set(k:string,v:string){setData(prev=>({...prev,[k]:v,...((k==='VALOR'||k==='MENSALIDADE')?{[k+'_EXTENSO']:moneyWords(v)}:{})}))}
 function finishMoney(k:string){setData(prev=>({...prev,[k]:formatMoney(prev[k]||'')}))}
 async function load(f:File){try{const b=await f.arrayBuffer();const zip=new PizZip(b);const xml=zip.file('word/document.xml')?.asText()||'';const plain=new DOMParser().parseFromString(xml,'text/xml').documentElement.textContent||'';const title=tipo===types[1]?types[0]:tipo;if(!plain.includes(title.toUpperCase())||required(tipo).some(k=>!plain.includes('{{'+k+'}}')))throw new Error('Modelo incompatível com o tipo selecionado.');setModels(prev=>({...prev,[tipo]:b}));setMessage('Modelo carregado: '+f.name)}catch(e){setMessage(e instanceof Error?e.message:'Arquivo Word inválido.')}}
 function generate(){try{const missing=required(tipo).filter(k=>!data[k]?.trim());if(missing.length)throw new Error('Preencha os campos: '+missing.map(k=>k.replaceAll('_',' ')).join(', '));const model=models[tipo];if(!model)throw new Error('Selecione o modelo Word com marcadores.');const doc=new Docxtemplater(new PizZip(model),{paragraphLoop:true,linebreaks:true,delimiters:{start:'{{',end:'}}'}});const values=Object.fromEntries(fields.map(k=>[k,data[k]||'']));if(/^\d{4}-\d{2}-\d{2}$/.test(values.DATA_EMISSAO))values.DATA_EMISSAO=values.DATA_EMISSAO.split('-').reverse().join('/');const date=values.DATA_EMISSAO.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);if(date){const d=new Date(Number(date[3]),Number(date[2])-1,Number(date[1]));if(d.getDate()!==Number(date[1])||d.getMonth()!==Number(date[2])-1)throw new Error('Data de emissão inválida.');values.DATA_EMISSAO=d.toLocaleDateString('pt-BR',{day:'numeric',month:'long',year:'numeric'})}doc.render(values);const blob=doc.getZip().generate({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=tipo+'.docx';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);setMessage('Documento gerado. Confira antes de assinar.')}catch(e){setMessage(e instanceof Error?e.message:'Falha ao gerar documento.')}}
 return <main className="central"><header><div className="shell top"><div className="identity"><SchoolLogo/><div className="brandTitle"><span>SECRETARIA ESCOLAR</span><h1>Declarações e recibos</h1></div></div></div></header><div className="shell workspace"><a href="/" className="centralBack">Central de Documentos</a><div className="registryTabs"><a className="centralBack" href="/cadastros">Gerenciar cadastros</a></div>{error&&<p role="alert">{error}</p>}<section className="panel"><h2>Tipo de documento</h2><select value={tipo} onChange={e=>{setTipo(e.target.value);setMessage('')}}>{types.map(t=><option key={t}>{t}</option>)}</select><p>Preenchimento manual ou por cadastro local, sem conexão com o RM.</p>{checking?<p>Verificando modelos institucionais...</p>:builtIn?<p role="status" style={{color:'#19824b'}}>Modelo institucional carregado automaticamente.</p>:<><p>Os modelos automáticos ainda não estão publicados. Use temporariamente o modelo correspondente.</p><button className="moduleButton" onClick={()=>picker.current?.click()}>{models[tipo]?'Trocar modelo Word':'Selecionar modelo Word'}</button><input hidden type="file" accept=".docx" ref={picker} onChange={e=>{const f=e.target.files?.[0];if(f)void load(f);e.target.value=''}}/></>}</section><section className="panel"><h2>Dados do documento</h2><p>Pesquise pelo nome ou RA, ou preencha para emissão avulsa. Os cadastros são locais deste navegador.</p><div className="centralGrid docFields">
 <div className="docAutocomplete"><label>Nome do aluno<input value={data.NOME_ALUNO||''} onFocus={()=>setStudentOpen(true)} onChange={e=>{setStudentId('');setStudentOpen(true);setClassId('');setData(p=>({...p,NOME_ALUNO:e.target.value,TURMA:'',SEGMENTO:'',TURNO:'',ANO_LETIVO:'',RESPONSAVEL:'',CPF:''}))}} placeholder="Digite nome ou RA" autoComplete="off"/></label>{studentOpen&&data.NOME_ALUNO?.trim()&&<div className="docSuggestions">{registry.alunos.filter(a=>norm(a.nome+' '+(a.ra||'')).includes(norm(data.NOME_ALUNO))).slice(0,12).map(a=><button key={a.id} type="button" onClick={()=>selectStudent(a.id)}>{a.nome} — {registry.turmas.find(t=>t.id===a.turma)?.nome||'Sem turma'}</button>)}<button type="button" onClick={()=>setStudentOpen(false)}>Usar nome digitado / novo aluno</button></div>}</div>
 <label>Turma<select value={classId} onChange={e=>selectClass(e.target.value)}><option value="">Preenchimento avulso</option>{registry.turmas.map(t=><option key={t.id} value={t.id}>{t.nome} — {t.ano}</option>)}</select>{!classId&&<input placeholder="Código da turma" value={data.TURMA||''} onChange={e=>set('TURMA',e.target.value)}/>}</label>
 <label>Segmento<select value={data.SEGMENTO||''} disabled={!!classId} onChange={e=>set('SEGMENTO',e.target.value)}><option value="">Selecionar</option>{['Ensino Fundamental','Ensino Médio','Educação Infantil','EJA'].map(v=><option key={v}>{v}</option>)}</select></label>
 <label>Turno<select value={data.TURNO||''} disabled={!!classId} onChange={e=>set('TURNO',e.target.value)}><option value="">Selecionar</option>{['Manhã','Tarde','Integral','Noite'].map(v=><option key={v}>{v}</option>)}</select></label>
 <label>Ano letivo<input value={data.ANO_LETIVO||''} readOnly={!!classId} maxLength={4} inputMode="numeric" onChange={e=>set('ANO_LETIVO',e.target.value)}/></label>
 <div className="registryTabs"><button type="button" className="outline" onClick={saveStudent} disabled={!data.NOME_ALUNO?.trim()||!classId}>{studentId?'Atualizar aluno':'Cadastrar aluno'}</button><a className="moduleButton" href="/cadastros">Gerenciar turmas</a></div>
 <label>Data de emissão<input type="date" value={data.DATA_EMISSAO||''} onChange={e=>set('DATA_EMISSAO',e.target.value)}/></label>
 <div className="docAutocomplete"><label>Responsável pela assinatura<input value={data.ASSINATURA||''} onFocus={()=>setStaffOpen(true)} onChange={e=>{setStaffId('');setStaffOpen(true);setData(p=>({...p,ASSINATURA:e.target.value,CARGO:''}))}} autoComplete="off"/></label>{staffOpen&&data.ASSINATURA?.trim()&&<div className="docSuggestions">{registry.funcionarios.filter(a=>norm(a.nome).includes(norm(data.ASSINATURA))).slice(0,12).map(a=><button type="button" key={a.id} onClick={()=>selectStaff(a.id)}>{a.nome} — {a.cargo}</button>)}<button type="button" onClick={()=>setStaffOpen(false)}>Usar nome digitado / novo funcionário</button></div>}</div>
 <label>Cargo<input value={data.CARGO||''} onChange={e=>set('CARGO',e.target.value)}/></label><div className="registryTabs"><button type="button" className="outline" disabled={!data.ASSINATURA?.trim()||!data.CARGO?.trim()} onClick={saveStaff}>{staffId?'Atualizar funcionário':'Cadastrar funcionário'}</button></div>
 {required(tipo).filter(k=>!common.includes(k)&&k!=='ANO_LETIVO').map(k=><label key={k}>{k.replaceAll('_',' ')}<input value={data[k]||''} inputMode={k==='VALOR'||k==='MENSALIDADE'?'decimal':'text'} onChange={e=>set(k,e.target.value)} onBlur={()=>{if(k==='VALOR'||k==='MENSALIDADE')finishMoney(k)}}/></label>)}</div><button className="moduleButton" disabled={checking||!models[tipo]} onClick={generate}>Gerar Word</button>{message&&<p role="status">{message}</p>}</section></div></main>
}
