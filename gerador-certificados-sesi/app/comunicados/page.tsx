'use client';
import {useState,useEffect,useRef,useCallback} from 'react';
import './comunicados.css';
import Link from 'next/link';
import SchoolLogo from '../school-logo';
import {useCentralAuth,centralRequest} from '../auth-gate';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
import {saveAs} from 'file-saver';
import RichEditor from './rich-editor';
import {plainHtml,parseRich,wordXml} from './rich-content';
import {drawRichPdf} from './pdf-rich';

type Draft={tipo:string,assunto:string,destinatario:string,turma:string,cidade:string,data:string,texto:string,html?:string,assinatura:string,tamanho:number,alinhamento:'left'|'justify'|'center',modelo:boolean};
type Row={id:string,dados:Draft,revisao:number,atualizado_em:string,excluido:boolean};
type Turma={id:string,dados:{nome:string,ano?:string,turno?:string,segmento?:string}};
const today=()=>new Intl.DateTimeFormat('sv-SE',{timeZone:'America/Belem'}).format(new Date());
const blank=():Draft=>({tipo:'Geral',assunto:'',destinatario:'Pais e responsáveis',turma:'',cidade:'Ananindeua',data:today(),texto:'',assinatura:'GESTÃO ESCOLAR',tamanho:12,alinhamento:'justify',modelo:false});
const examples=[{tipo:'Reunião de pais e responsáveis',texto:'Prezados pais e responsáveis,\n\nConvidamos para uma reunião que acontecerá no dia [data], às [horário], na escola.\n\nContamos com a presença de todos.'},{tipo:'Aviso de feriado',texto:'Informamos que não haverá atividades escolares no dia [data], em razão de [motivo]. As aulas retornarão no dia [data].'},{tipo:'Evento escolar',texto:'Convidamos a comunidade escolar para [evento], que acontecerá no dia [data], às [horário], em [local].'},{tipo:'Aviso pedagógico',texto:'Informamos que [orientação]. Solicitamos a atenção de todos para [informações complementares].'}];
const tipos=['Geral',...examples.map(m=>m.tipo),'Material didático','Calendário escolar','Comunicado administrativo','Outros'];
const tipoDe=(d:Draft)=>d.tipo|| (tipos.includes(d.assunto)?d.assunto:'Geral');
const fmtDate=(d:string)=>d?new Intl.DateTimeFormat('pt-BR',{dateStyle:'long',timeZone:'UTC'}).format(new Date(d+'T12:00:00Z')):'';
const recipient=(d:Draft)=>d.destinatario+(d.turma?' — '+d.turma:'');
const filename=(d:Draft)=>('Comunicado - '+d.assunto).replace(/[\\/:*?"<>|]/g,'-').slice(0,120);
async function getImage(src:string){return new Promise<HTMLImageElement>((resolve,reject)=>{const im=new Image();im.onload=()=>resolve(im);im.onerror=()=>reject(Error('Não foi possível carregar o papel timbrado.'));im.src=src})}
async function makePdf(d:Draft){
 const {jsPDF}=await import('jspdf');
 const [head,foot]=await Promise.all([getImage('/comunicado-cabecalho.png'),getImage('/comunicado-rodape.png')]);
 const pdf=new jsPDF({orientation:'portrait',unit:'mm',format:'a4'});let y=42;
 const letterhead=()=>{pdf.addImage(head,'PNG',20,5,170,170*head.height/head.width);pdf.addImage(foot,'PNG',20,292-170*foot.height/foot.width,170,170*foot.height/foot.width)};
 letterhead();
 const next=()=>{pdf.addPage();letterhead();y=42};
 const line=(text:string,size:number,bold=false,align:'left'|'center'|'right'|'justify'='left',gap=3)=>{
  pdf.setFont('helvetica',bold?'bold':'normal');pdf.setFontSize(size);
  const h=size*.3528*1.35;
  for(const p of text.split('\n')){
   const lines:string[]=pdf.splitTextToSize(p,170);
   if(!lines.length)lines.push('');
   lines.forEach((s,i)=>{if(y+h>253)next();if(align==='justify'&&i<lines.length-1&&s.includes(' ')){const words=s.trim().split(/ +/);const gap=(170-words.reduce((n,w)=>n+pdf.getTextWidth(w),0))/Math.max(1,words.length-1);let x=20;for(const w of words){pdf.text(w,x,y);x+=pdf.getTextWidth(w)+gap}}else pdf.text(s,align==='center'?105:align==='right'?190:20,y,{align:align==='justify'?'left':align});y+=h});
  }
  y+=gap;
 };
 line(d.cidade+', '+fmtDate(d.data)+'.',11,false,'right',5);
 line(d.assunto,16,true,'center',6);
 line(recipient(d),12,true,'left',6);y=drawRichPdf(pdf,parseRich(d.html??plainHtml(d.texto),d),y,next)+6;
 line(d.assinatura,12,true,'center');return pdf;
}
async function makeWord(d:Draft){
 const res=await fetch('/comunicado-modelo.docx');if(!res.ok)throw Error('Modelo Word indisponível.');
 const zip=new PizZip(await res.arrayBuffer());
 const marker='CD_RICH_BODY_8D48CC';
 const doc=new Docxtemplater(zip,{paragraphLoop:true,linebreaks:true});doc.render({...d,texto:marker,data:fmtDate(d.data),destinatario:recipient(d)});
 const result=doc.getZip();const xml=result.file('word/document.xml')!.asText();
 const para=xml.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)?.find(p=>p.includes(marker));
 if(!para)throw Error('Não foi possível inserir o corpo formatado no Word.');
 result.file('word/document.xml',xml.replace(para,()=>wordXml(parseRich(d.html??plainHtml(d.texto),d))));
 return result.generate({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}
export default function Comunicados(){
 const {session,check}=useCentralAuth();
 const canEdit=['admin','editor'].includes(session.role);
 const [draft,setDraft]=useState<Draft>(blank),[editing,setEditing]=useState<Row|null>(null),[rows,setRows]=useState<Row[]>([]),[turmas,setTurmas]=useState<Turma[]>([]),[search,setSearch]=useState(''),[year,setYear]=useState(''),[status,setStatus]=useState(''),[error,setError]=useState(''),[busy,setBusy]=useState(false),[loaded,setLoaded]=useState(false),[preview,setPreview]=useState(''),[historyMode,setHistoryMode]=useState<'comunicados'|'modelos'>('comunicados');
 const previewRef=useRef(''),serialRef=useRef(0);
 const load=useCallback(async()=>{const serial=++serialRef.current;try{
  const list:Row[]=[];const classes:Turma[]=[];
  for(let offset=0;;offset+=500){const r=await centralRequest('/rest/v1/cd_comunicados?select=*&excluido=eq.false&order=atualizado_em.desc,id.asc&limit=500&offset='+offset,session.token);if(!r.ok)throw Error('Não foi possível consultar os comunicados.');const b=await r.json() as Row[];list.push(...b);if(b.length<500)break}
  for(let offset=0;;offset+=500){const r=await centralRequest('/rest/v1/cd_turmas?select=id,dados&order=id.asc&limit=500&offset='+offset,session.token);if(!r.ok)throw Error('Não foi possível carregar as turmas.');const b=await r.json() as Turma[];classes.push(...b);if(b.length<500)break}
  if(serial===serialRef.current){setRows(list);setTurmas(classes);setLoaded(true);setError('')}
 }catch(e){if(serial===serialRef.current)setError(e instanceof Error?e.message:'Falha de conexão.')}},[session.token]);
 useEffect(()=>{
  let stop=false,ws:WebSocket|null=null,retry:ReturnType<typeof setTimeout>,heartbeat:ReturnType<typeof setInterval>,serial=0;const topic='realtime:cd-comunicados';
  const refresh=()=>{if(!stop)void load()};
  function connect(){if(stop)return;const socket=new WebSocket('wss://uoaucxfboovoljdxrdbq.supabase.co/realtime/v1/websocket?apikey=sb_publishable_PepMqp8zGxEgb3M07Y0YDQ_oSoVuJYE&vsn=1.0.0');ws=socket;const send=(topic:string,event:string,payload:unknown)=>{if(socket.readyState===WebSocket.OPEN)socket.send(JSON.stringify({topic,event,payload,ref:String(++serial)}))};socket.onopen=()=>{send(topic,'phx_join',{config:{broadcast:{ack:false,self:false},presence:{key:''},postgres_changes:[{event:'*',schema:'public',table:'cd_comunicados'},{event:'*',schema:'public',table:'cd_sincronizacao',filter:'id=eq.base-inicial'}]},access_token:session.token});heartbeat=setInterval(()=>send('phoenix','heartbeat',{}),25000)};socket.onmessage=e=>{try{const m=JSON.parse(e.data);if(m.event==='postgres_changes'||(m.event==='phx_reply'&&m.topic===topic))refresh()}catch{}};socket.onerror=()=>socket.close();socket.onclose=()=>{clearInterval(heartbeat);if(!stop)retry=setTimeout(connect,1500)}}
  refresh();connect();const timer=setInterval(refresh,5000);window.addEventListener('focus',refresh);return()=>{stop=true;serialRef.current++;clearInterval(timer);clearInterval(heartbeat);clearTimeout(retry);ws?.close();window.removeEventListener('focus',refresh)}
 },[load,session.token]);
 useEffect(()=>()=>{if(previewRef.current)URL.revokeObjectURL(previewRef.current)},[]);
 const change=<K extends keyof Draft>(key:K,value:Draft[K])=>setDraft(p=>({...p,[key]:value}));
 const valid=!!(draft.assunto.trim()&&draft.destinatario.trim()&&draft.cidade.trim()&&draft.data&&draft.texto.trim()&&draft.assinatura.trim());
 function open(r:Row,copy=false){setEditing(copy?null:r);setDraft({...r.dados,tipo:tipoDe(r.dados),modelo:copy?false:r.dados.modelo,data:copy?today():r.dados.data});setStatus(copy?'Cópia criada. Salve para registrar.':'Editando comunicado.');window.scrollTo({top:0,behavior:'smooth'})}
 function reset(){setEditing(null);setDraft(blank());setStatus('')}
 async function persist(remove?:Row){
  if(!canEdit||busy||!loaded)return;
  if(remove&&!confirm('Excluir este item do histórico?'))return;
  if(!remove&&!valid)return;
  if(!remove&&JSON.stringify(draft).length>55000){setStatus('Comunicado muito extenso para salvar. Reduza o conteúdo ou divida em documentos menores.');return}
  setBusy(true);setStatus('');try{await check();const current=remove||editing;
   const path='/rest/v1/cd_comunicados'+(current?'?id=eq.'+current.id+'&revisao=eq.'+current.revisao+'&excluido=eq.false':'');
   const payload=remove?{excluido:true,revisao:remove.revisao+1,atualizado_em:new Date().toISOString()}:{dados:draft,revisao:current?current.revisao+1:1,atualizado_em:new Date().toISOString()};
   const r=await centralRequest(path,session.token,{method:current?'PATCH':'POST',headers:{'Content-Type':'application/json',Prefer:'return=representation'},body:JSON.stringify(payload)});
   if(!r.ok)throw Error('Não foi possível gravar no Supabase ('+r.status+').');
   const result=await r.json() as Row[];if(result.length!==1)throw Error('O item foi alterado em outro computador. Abra a versão mais recente.');
   if(remove){if(editing?.id===remove.id)reset();setStatus('Item excluído.')}else{setEditing(result[0]);setStatus('Salvo no Supabase.')}
   await load();
  }catch(e){setStatus(e instanceof Error?e.message:'Erro ao salvar.')}finally{setBusy(false)}
 }
 async function exportFile(format:'pdf'|'word'|'preview'){if(!valid||busy)return;setBusy(true);setStatus('');try{if(format==='word'){saveAs(await makeWord(draft),filename(draft)+'.docx')}else{const pdf=await makePdf(draft);if(format==='pdf')pdf.save(filename(draft)+'.pdf');else{if(previewRef.current)URL.revokeObjectURL(previewRef.current);previewRef.current=URL.createObjectURL(pdf.output('blob'));setPreview(previewRef.current)}}}catch(e){setStatus(e instanceof Error?e.message:'Erro de emissão.')}finally{setBusy(false)}}
 const cls=(t:Turma)=>[t.dados.nome,t.dados.ano,t.dados.turno].filter(Boolean).join(' — ');
 const years=[...new Set(turmas.map(t=>t.dados.ano||'').filter(Boolean))].sort().reverse();
 const filtered=rows.filter(r=>!!r.dados.modelo===(historyMode==='modelos')&&[tipoDe(r.dados),r.dados.assunto,r.dados.destinatario,r.dados.turma,r.dados.texto].join(' ').toLowerCase().includes(search.toLowerCase()));
 return <main className="central comunicados"><header><div className="shell top"><div className="identity"><SchoolLogo/><div className="brandTitle"><span>SECRETARIA ESCOLAR</span><h1>Gerador de Comunicados</h1></div></div><Link className="outline" href="/">Voltar à Central</Link></div></header>
 <div className="shell workspace"><div className="com-grid"><section className="panel com-form"><div className="listHeading"><h2>{editing?'Editar comunicado':'Novo comunicado'}</h2><button className="outline" onClick={reset} disabled={busy}>Novo / limpar</button></div>
 <label>Tipo de comunicado (classificação interna)<select value={draft.tipo} onChange={e=>change('tipo',e.target.value)}>{[...new Set([...tipos,draft.tipo])].filter(Boolean).map(tipo=><option key={tipo} value={tipo}>{tipo}</option>)}</select></label>
 {examples.some(m=>m.tipo===draft.tipo)&&<div className="actions"><button type="button" className="outline" disabled={busy} onClick={()=>{const modelo=examples.find(m=>m.tipo===draft.tipo);if(modelo&&(!draft.texto||confirm('Substituir o texto atual pelo modelo?')))setDraft(p=>({...p,texto:modelo.texto,html:undefined}))}}>Carregar texto do modelo</button></div>}
 <label>Assunto (título do documento)<input maxLength={200} value={draft.assunto} onChange={e=>change('assunto',e.target.value)} placeholder="Ex.: COMUNICADO – MATERIAL DIDÁTICO 2027"/></label>
 <label>Destinatários<input list="com-dest" maxLength={200} value={draft.destinatario} onChange={e=>change('destinatario',e.target.value)}/><datalist id="com-dest">{['Pais e responsáveis','Alunos','Professores','Colaboradores','Comunidade escolar'].map(x=><option key={x} value={x}/>)}</datalist></label>
 <div className="com-pair"><label>Ano da turma<select value={year} onChange={e=>setYear(e.target.value)}><option value="">Todos</option>{years.map(x=><option key={x}>{x}</option>)}</select></label><label>Turma (opcional)<select value={draft.turma} onChange={e=>change('turma',e.target.value)}><option value="">Todas / não especificar</option>{draft.turma&&!turmas.some(t=>cls(t)===draft.turma&&(!year||t.dados.ano===year))&&<option>{draft.turma}</option>}{turmas.filter(t=>!year||t.dados.ano===year).sort((a,b)=>cls(a).localeCompare(cls(b))).map(t=><option key={t.id} value={cls(t)}>{cls(t)}</option>)}</select></label></div>
 <div className="com-pair"><label>Cidade<input maxLength={100} value={draft.cidade} onChange={e=>change('cidade',e.target.value)}/></label><label>Data<input type="date" value={draft.data} onChange={e=>change('data',e.target.value)}/></label></div>
 <div className="com-pair"><label>Tamanho do texto<select value={draft.tamanho} onChange={e=>change('tamanho',Number(e.target.value))}>{[11,12,14,16].map(x=><option key={x} value={x}>{x} pt</option>)}</select></label><label>Alinhamento<select value={draft.alinhamento} onChange={e=>change('alinhamento',e.target.value as Draft['alinhamento'])}><option value="justify">Justificado</option><option value="left">Esquerda</option><option value="center">Centralizado</option></select></label></div>
 <RichEditor html={draft.html} text={draft.texto} size={draft.tamanho} align={draft.alinhamento} onChange={(html,texto)=>setDraft(p=>({...p,html,texto}))}/>
 <label>Assinatura / cargo<textarea rows={2} maxLength={500} value={draft.assinatura} onChange={e=>change('assinatura',e.target.value)}/></label>
 <label className="com-check"><input type="checkbox" checked={draft.modelo} onChange={e=>change('modelo',e.target.checked)}/> Salvar como modelo reutilizável</label>
 <div className="actions"><button className="primary" disabled={!valid||busy||!loaded||!canEdit} onClick={()=>void persist()}>{busy?'Aguarde...':editing?'Atualizar no Supabase':'Salvar no Supabase'}</button><button className="outline" disabled={!valid||busy} onClick={()=>void exportFile('preview')}>Visualizar PDF</button><button className="outline" disabled={!valid||busy} onClick={()=>void exportFile('word')}>Word</button><button className="outline" disabled={!valid||busy} onClick={()=>void exportFile('pdf')}>PDF</button></div>
 {status&&<p role="status" className="notice">{status}</p>}{error&&<p role="alert" className="inlineWarning">{error}</p>}{!canEdit&&<p>Conta somente para consulta e emissão.</p>}
 </section><section className="panel com-history"><div className="listHeading"><h2>Histórico</h2><span>{loaded?'Sincronizado':'Conectando...'}</span></div><div className="actions"><button className={historyMode==='comunicados'?'primary':'outline'} onClick={()=>setHistoryMode('comunicados')}>Comunicados</button><button className={historyMode==='modelos'?'primary':'outline'} onClick={()=>setHistoryMode('modelos')}>Modelos</button></div><input className="search" value={search} onChange={e=>setSearch(e.target.value)} placeholder="Pesquisar por tipo, assunto ou turma"/><p>{filtered.length} item(ns)</p>{filtered.map(r=><article className="com-item" key={r.id}><strong>{r.dados.assunto}</strong><small>{tipoDe(r.dados)} · {r.dados.data} · {recipient(r.dados)}</small><div className="actions"><button className="outline" disabled={busy} onClick={()=>open(r)}>{canEdit?'Editar':'Abrir'}</button><button className="outline" disabled={busy} onClick={()=>open(r,true)}>{r.dados.modelo?'Usar modelo':'Duplicar'}</button>{canEdit&&<button className="outline" disabled={busy} onClick={()=>void persist(r)}>Excluir</button>}</div></article>)}{loaded&&!filtered.length&&<p>Nenhum item encontrado.</p>}</section></div></div>
 {preview&&<div className="previewOverlay"><div className="previewBar"><strong>Prévia do comunicado</strong><button className="outline" onClick={()=>{setPreview('');URL.revokeObjectURL(previewRef.current);previewRef.current=''}}>Fechar</button></div><iframe src={preview} title="Prévia do comunicado em PDF"/></div>}
 </main>
}
