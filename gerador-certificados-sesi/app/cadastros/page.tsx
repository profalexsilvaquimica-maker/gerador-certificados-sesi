'use client';
import SchoolLogo from '../school-logo';

import SyncPanel from './sync-panel';
import {RegistryPanel,useRegistry} from '../declaracoes/registry';
export default function Cadastros(){const {registry,save,error,academicRead,ready}=useRegistry();return <main className="central"><header><div className="shell top"><div className="identity"><SchoolLogo/><div className="brandTitle"><span>SECRETARIA ESCOLAR</span><h1>Cadastros</h1></div></div></div></header><div className="shell workspace"><a className="centralBack" href="/">Central de Documentos</a><div className="centralGrid">{[['Alunos',registry.alunos.length],['Turmas',registry.turmas.length],['Funcionários',registry.funcionarios.length],['Matrículas',(registry.matriculas||[]).length]].map(([label,n])=><section key={label} className="panel"><h2>{label}</h2><strong style={{fontSize:26,color:'#174a9c'}}>{n}</strong></section>)}</div>{error&&<p role="alert">{error}</p>}<SyncPanel registry={registry}/>{ready&&<RegistryPanel registry={registry} save={save} academicRead={academicRead}/>}</div></main>}
