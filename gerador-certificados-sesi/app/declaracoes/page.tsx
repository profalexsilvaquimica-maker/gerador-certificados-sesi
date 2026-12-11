'use client';
import {useState,useRef} from 'react';
import PizZip from 'pizzip';
import Docxtemplater from 'docxtemplater';
const types=['Declaração de escolaridade','Declaração de escolaridade com valores','Recibo de pagamento','Declaração de pagamento'];
const fields=['NOME_ALUNO','TURMA','SEGMENTO','TURNO','ANO_LETIVO','RESPONSAVEL','CPF','REFERENCIA','VALOR','VALOR_EXTENSO','MENSALIDADE','MENSALIDADE_EXTENSO','DATA_EMISSAO','ASSINATURA','CARGO'];
export default function Declaracoes(){
 const [tipo,setTipo]=useState(types[0]);
 const [data,setData]=useState<Record<string,string>>({});
 const [models,setModels]=useState<Record<string,ArrayBuffer>>({});
 const [message,setMessage]=useState('');
 const picker=useRef<HTMLInputElement>(null);
 function set(k:string,v:string){setData(prev=>({...prev,[k]:v}))}
 async function load(f:File){try{const b=await f.arrayBuffer();new PizZip(b);setModels(prev=>({...prev,[tipo]:b}));setMessage('Modelo carregado: '+f.name)}catch{setMessage('Arquivo Word inválido.')}}
 function generate(){try{const model=models[tipo];if(!model)throw new Error('Selecione o modelo Word com marcadores.');const doc=new Docxtemplater(new PizZip(model),{paragraphLoop:true,linebreaks:true,delimiters:{start:'{{',end:'}}'}});doc.render(Object.fromEntries(fields.map(k=>[k,data[k]||''])));const blob=doc.getZip().generate({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download=tipo+'.docx';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);setMessage('Documento gerado. Confira antes de assinar.')}catch(e){setMessage(e instanceof Error?e.message:'Falha ao gerar documento.')}}
 return <main className="central"><header><div className="shell top"><div className="identity"><div className="brandTitle"><span>SECRETARIA ESCOLAR</span><h1>Declarações e recibos</h1></div></div></div></header><div className="shell workspace"><a href="/" className="centralBack">Central de Documentos</a><section className="panel"><h2>Tipo de documento</h2><select value={tipo} onChange={e=>{setTipo(e.target.value);setMessage('')}}>{types.map(t=><option key={t}>{t}</option>)}</select><p>Preenchimento manual, sem conexão com o RM.</p><button className="moduleButton" onClick={()=>picker.current?.click()}>{models[tipo]?'Trocar modelo Word':'Selecionar modelo Word'}</button><input hidden type="file" accept=".docx" ref={picker} onChange={e=>{const f=e.target.files?.[0];if(f)void load(f);e.target.value=''}}/><p>Use um modelo institucional anonimizado com marcadores. Nenhum documento é enviado ao servidor.</p></section><section className="panel"><h2>Dados do documento</h2><div className="centralGrid">{fields.filter(k=>tipo===types[0]?!['RESPONSAVEL','CPF','REFERENCIA','VALOR','VALOR_EXTENSO','MENSALIDADE','MENSALIDADE_EXTENSO'].includes(k):true).map(k=><label key={k} style={{display:'flex',flexDirection:'column',gap:6,fontSize:13}}>{k.replaceAll('_',' ')}<input value={data[k]||''} onChange={e=>set(k,e.target.value)}/></label>)}</div><button className="moduleButton" disabled={!models[tipo]} onClick={generate}>Gerar Word</button>{message&&<p role="status">{message}</p>}</section></div></main>
}
