'use client';
import {useState} from 'react';
import {useCentralAuth,centralRequest} from '../auth-gate';
export default function SyncPanel(){
 const {session,check}=useCentralAuth();
 const [busy,setBusy]=useState(false),[message,setMessage]=useState(''),[counts,setCounts]=useState<number[]|null>(null);
 async function inspect(){setBusy(true);setMessage('');setCounts(null);try{await check();const values=await Promise.all(['cd_alunos','cd_turmas','cd_funcionarios','cd_matriculas','cd_resultados'].map(async t=>{const r=await centralRequest('/rest/v1/'+t+'?select=*',session.token,{method:'HEAD',headers:{Prefer:'count=exact'}});if(!r.ok)throw Error('Falha ao consultar contagem.');const n=r.headers.get('content-range')?.split('/').pop();if(!n||!/^\d+$/.test(n))throw Error('Contagem indisponível.');return Number(n)}));setCounts(values);setMessage('Conexão verificada. Nenhum registro local foi enviado ou alterado.')}catch(e){setMessage(e instanceof Error?e.message:'Falha de conexão.')}finally{setBusy(false)}}
 return <section className="panel" style={{margin:'20px 0'}}><h2>Sincronização entre computadores</h2><p><strong style={{color:'#19824b'}}>Acesso autorizado</strong> — etapa de configuração.</p><p>Os cadastros continuam neste navegador.</p><button className="outline" disabled={busy} onClick={inspect}>{busy?'Verificando...':'Verificar conexão e contagens'}</button>{counts&&<div className="centralGrid">{['Alunos','Turmas','Funcionários','Matrículas','Resultados'].map((label,i)=><div key={label}><strong>{counts[i].toLocaleString('pt-BR')}</strong><p>{label} na nuvem</p></div>)}</div>}{message&&<p role="status">{message}</p>}<p style={{fontSize:13}}>A transferência de dados permanece desabilitada nesta etapa.</p></section>
}
