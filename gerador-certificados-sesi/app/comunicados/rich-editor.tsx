'use client';
import {useEffect,useRef,useState} from 'react';
import {plainHtml,sanitize} from './rich-content';

type Props={html?:string,text:string,size:number,align:'left'|'center'|'justify',onChange:(html:string,text:string)=>void};
export default function RichEditor({html,text,size,align,onChange}:Props){
 const editor=useRef<HTMLDivElement>(null),last=useRef<string|null>(null),range=useRef<Range|null>(null);
 const [rows,setRows]=useState(3),[cols,setCols]=useState(2);
 const content=html??plainHtml(text);
 useEffect(()=>{const el=editor.current;if(!el||last.current===content)return;el.innerHTML=sanitize(content);last.current=content;range.current=null},[content]);
 function remember(){const sel=window.getSelection();if(sel?.rangeCount&&editor.current?.contains(sel.getRangeAt(0).commonAncestorContainer))range.current=sel.getRangeAt(0).cloneRange()}
 function report(){const el=editor.current;if(!el)return;const value=sanitize(el.innerHTML);last.current=value;onChange(value,el.innerText.replace(/\u00a0/g,' '));remember()}
 function restore(){const el=editor.current;if(!el)return;el.focus();const sel=window.getSelection();if(range.current&&el.contains(range.current.commonAncestorContainer)){sel?.removeAllRanges();sel?.addRange(range.current)}else{const r=document.createRange();r.selectNodeContents(el);r.collapse(false);sel?.removeAllRanges();sel?.addRange(r)}}
 function command(cmd:string,val?:string){restore();document.execCommand(cmd,false,val);report()}
 function addTable(){const cells=Array.from({length:rows},(_,r)=>'<tr>'+Array.from({length:cols},()=>r===0?'<th>Coluna</th>':'<td><br></td>').join('')+'</tr>').join('');command('insertHTML','<table><tbody>'+cells+'</tbody></table><p><br></p>')}
 function addRow(){restore();const node=range.current?.startContainer;const e=node?.nodeType===1?node as Element:node?.parentElement;const tr=e?.closest('tr');if(!tr||!editor.current?.contains(tr))return;const next=tr.cloneNode(true) as HTMLTableRowElement;for(const c of Array.from(next.cells)){c.innerHTML='<br>'}tr.after(next);report()}
 const buttons=[['Negrito','B','bold'],['Itálico','I','italic'],['Sublinhado','U','underline'],['Alinhar à esquerda','≡','justifyLeft'],['Centralizar','≡','justifyCenter'],['Alinhar à direita','≡','justifyRight'],['Justificar','☰','justifyFull'],['Lista com marcadores','• Lista','insertUnorderedList'],['Lista numerada','1. Lista','insertOrderedList'],['Limpar formatação','Tx','removeFormat'],['Desfazer','↶','undo'],['Refazer','↷','redo']];
 return <div className="rich-wrap"><label id="com-rich-label">Texto do comunicado</label>
 <div className="rich-toolbar" role="toolbar" aria-label="Formatação de texto">
 <select aria-label="Fonte" defaultValue="" onMouseDown={remember} onChange={e=>{if(e.target.value)command('fontName',e.target.value);e.target.value=''}}><option value="">Fonte</option>{['Arial','Times New Roman','Courier New'].map(f=><option key={f}>{f}</option>)}</select>
 <select aria-label="Tamanho da seleção" defaultValue="" onMouseDown={remember} onChange={e=>{if(e.target.value)command('fontSize',e.target.value);e.target.value=''}}><option value="">Tamanho</option>{[[2,10],[3,12],[4,14],[5,18],[6,24],[7,30]].map(([v,n])=><option key={v} value={v}>{n} pt</option>)}</select>
 {buttons.map(([title,label,cmd])=><button type="button" key={cmd} title={title} aria-label={title} onMouseDown={e=>e.preventDefault()} onClick={()=>command(cmd)} className={'rich-'+cmd}>{label}</button>)}
 </div>
 <div className="rich-toolbar rich-table-tools"><span>Tabela:</span><select aria-label="Linhas" value={rows} onMouseDown={remember} onChange={e=>setRows(Number(e.target.value))}>{[2,3,4,5,6,8,10].map(n=><option key={n} value={n}>{n} linhas</option>)}</select><select aria-label="Colunas" value={cols} onMouseDown={remember} onChange={e=>setCols(Number(e.target.value))}>{[2,3,4,5,6].map(n=><option key={n} value={n}>{n} colunas</option>)}</select><button type="button" onMouseDown={e=>e.preventDefault()} onClick={addTable}>Inserir tabela</button><button type="button" onMouseDown={e=>e.preventDefault()} onClick={addRow}>+ Linha</button></div>
 <div ref={editor} className="rich-editor" role="textbox" aria-labelledby="com-rich-label" aria-multiline="true" contentEditable suppressContentEditableWarning spellCheck style={{fontSize:size+'pt',textAlign:align}} onInput={report} onKeyUp={remember} onMouseUp={remember} onBlur={remember} onPaste={e=>{e.preventDefault();const rich=e.clipboardData.getData('text/html');const plain=e.clipboardData.getData('text/plain');const value=rich?sanitize(rich):plainHtml(plain);document.execCommand('insertHTML',false,value||plainHtml(plain));report()}} onDrop={e=>{e.preventDefault()}} data-placeholder="Digite ou cole o conteúdo formatado aqui..."/>
 <small>Copie e cole o texto com a formatação original. Imagens, cores de fundo e elementos externos não são importados.</small></div>
}
