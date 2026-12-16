import type {jsPDF} from 'jspdf';
import {type Block,type Run,type Paragraph,tableWidths} from './rich-content';
type Piece={run:Run,text:string,width:number};
type Line={pieces:Piece[],height:number,align:Paragraph['align'],last:boolean};
const family=(r:Run)=>r.font==='Times New Roman'?'times':r.font==='Courier New'?'courier':'helvetica';
function select(pdf:jsPDF,r:Run){pdf.setFont(family(r),r.bold&&r.italic?'bolditalic':r.bold?'bold':r.italic?'italic':'normal');pdf.setFontSize(r.size)}
function layout(pdf:jsPDF,p:Paragraph,width:number):Line[]{
 const lines:Line[]=[];let pieces:Piece[]=[],used=0,h=4.5;
 const flush=(last=false)=>{while(pieces.length&&/^ +$/.test(pieces[pieces.length-1].text))pieces.pop();lines.push({pieces,height:h,align:p.align,last});pieces=[];used=0;h=4.5};
 for(const r of p.runs){select(pdf,r);
  for(const token of r.text.match(/\n|[^\S\n]+|[^\s]+/g)||[]){
   if(token==='\n'){flush(true);continue}
   const val=/^\s+$/.test(token)?' ':token;
   if(val===' '&&!pieces.length)continue;
   const w=pdf.getTextWidth(val);
   if(w+used>width&&pieces.length){flush();if(val===' ')continue}
   if(w>width){let part='';for(const ch of val){if(part&&pdf.getTextWidth(part+ch)>width){const sz=pdf.getTextWidth(part);pieces.push({run:r,text:part,width:sz});h=Math.max(h,r.size*.3528*1.32);flush();part=''}part+=ch}if(part){const sz=pdf.getTextWidth(part);pieces.push({run:r,text:part,width:sz});used+=sz;h=Math.max(h,r.size*.3528*1.32)}}
   else{pieces.push({run:r,text:val,width:w});used+=w;h=Math.max(h,r.size*.3528*1.32)}
  }
 }
 if(pieces.length||!lines.length)flush(true);else lines[lines.length-1].last=true;
 return lines;
}
function draw(pdf:jsPDF,line:Line,x:number,y:number,w:number){
 const tw=line.pieces.reduce((a,p)=>a+p.width,0);const spaces=line.pieces.filter(p=>p.text===' ').length;
 const extra=line.align==='justify'&&!line.last&&spaces?Math.max(0,(w-tw)/spaces):0;
 let xx=x+(line.align==='center'?Math.max(0,(w-tw)/2):line.align==='right'?Math.max(0,w-tw):0);
 const baseline=y+line.height*.78;
 for(const p of line.pieces){select(pdf,p.run);pdf.setTextColor(0);if(p.text!==' ')pdf.text(p.text,xx,baseline);if(p.run.underline){pdf.setDrawColor(0);pdf.setLineWidth(.15);pdf.line(xx,baseline+.6,xx+p.width,baseline+.6)}xx+=p.width+(p.text===' '?extra:0)}
}
export function drawRichPdf(pdf:jsPDF,blocks:Block[],start:number,newPage:()=>void){
 let y=start;const top=42,bottom=253;const advance=()=>{newPage();y=top};
 for(const b of blocks){if(b.kind==='p'){for(const l of layout(pdf,b,170)){if(y+l.height>bottom)advance();draw(pdf,l,20,y,170);y+=l.height}y+=b.gap;continue}
  const widths=tableWidths(b,170);for(const row of b.rows){
   let index=0;const cells=row.map(c=>{const w=widths.slice(index,index+c.span).reduce((a,b)=>a+b,0);index+=c.span;const lines=c.paragraphs.flatMap(p=>layout(pdf,p,Math.max(2,w-4)));return {w,lines,header:c.header}});
   const rowHeight=Math.max(6,...cells.map(c=>c.lines.reduce((a,b)=>a+b.height,0)+4));
   if(rowHeight<=bottom-top&&y+rowHeight>bottom)advance();
   const remaining=cells.map(c=>c.lines.slice());
   do{
    if(y+10>bottom)advance();const area=bottom-y-4;
    const selected=remaining.map(ls=>{const part:Line[]=[];let h=0;while(ls.length&&h+ls[0].height<=area){const l=ls.shift()!;part.push(l);h+=l.height}return {part,h}});
    if(remaining.some(ls=>ls.length)&&selected.every(s=>!s.part.length)){advance();continue}
    const height=Math.max(6,...selected.map(s=>s.h+4));let x=20;
    cells.forEach((c,i)=>{pdf.setLineWidth(.2);pdf.setDrawColor(195,204,215);if(c.header){pdf.setFillColor(237,242,247);pdf.rect(x,y,c.w,height,'FD')}else pdf.rect(x,y,c.w,height);let yy=y+2;for(const l of selected[i].part){draw(pdf,l,x+2,yy,c.w-4);yy+=l.height}x+=c.w});
    y+=height;if(remaining.some(ls=>ls.length))advance();
   }while(remaining.some(ls=>ls.length));
  }y+=4;
 }
 return y;
}
