import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Button, Segmented, Select } from 'antd';
import { ArrowLeftOutlined, ArrowRightOutlined, HighlightOutlined } from '@ant-design/icons';
import { strFromU8 } from 'fflate';
import { Workbook, colName, colNum } from '../lib/workbook';
import { colOf, rowOf } from '../lib/layout';
import type { CellChange, CellState } from '../lib/workbook';
import type { PayrollSheet } from '../lib/process';

type Range={row:number;col:number;rows:number;cols:number};
type SheetView={columns:number[];lastRow:number;merges:Map<string,Range>;covered:Set<string>;widths:Map<number,number>;heights:Map<number,number>;styles:Map<number,React.CSSProperties>;formats:Map<number,string>};
const coord=(ref:string)=>({row:rowOf(ref),col:colNum(colOf(ref))});
function sheetView(book:Workbook):SheetView{
  const merges=new Map<string,Range>(),covered=new Set<string>(),widths=new Map<number,number>(),heights=new Map<number,number>();
  const elements=(tag:string)=>Array.from(book.doc.getElementsByTagNameNS('*',tag));
  let lastRow=1,lastCol=1;
  for(const ref of book.cells.keys()){
    const p=coord(ref);
    if(book.value(ref)!==''||book.formulas.has(ref)||book.original.get(ref)?.value!==''){
      lastRow=Math.max(lastRow,p.row);lastCol=Math.max(lastCol,p.col);
    }
  }
  for(const cells of book.deletedRowCells.values())for(const cell of cells){
    if(cell.state.value!==''||cell.state.formula)lastCol=Math.max(lastCol,coord(cell.ref).col);
  }
  for(const el of elements('mergeCell')){
    const [a,b]=(el.getAttribute('ref')||'').split(':');
    if(!a||!b)continue;
    const start=coord(a),end=coord(b);
    if(!start.row||!end.row)continue;
    const range={...start,rows:end.row-start.row+1,cols:end.col-start.col+1};
    if(range.rows<1||range.cols<1||range.rows*range.cols>10000)continue;
    merges.set(a,range);lastRow=Math.max(lastRow,end.row);lastCol=Math.max(lastCol,end.col);
    for(let r=start.row;r<=end.row;r++)for(let c=start.col;c<=end.col;c++)if(r!==start.row||c!==start.col)covered.add(colName(c)+r);
  }
  for(const el of elements('col')){
    const min=Number(el.getAttribute('min')),max=Number(el.getAttribute('max')),w=Number(el.getAttribute('width'));
    for(let c=min;c<=Math.min(max,256);c++)if(w>0)widths.set(c,Math.max(48,Math.min(420,Math.round(w*7+5))));
  }
  for(const el of elements('row')){
    const h=Number(el.getAttribute('ht'));if(h>0)heights.set(Number(el.getAttribute('r')),Math.max(22,Math.min(90,h*4/3)));
  }
  const styles=new Map<number,React.CSSProperties>(),formats=new Map<number,string>();
  const data=book.files['xl/styles.xml'];
  if(data){
    const doc=new DOMParser().parseFromString(strFromU8(data),'application/xml');
    const nodes=(el:Element|Document,tag:string)=>Array.from(el.getElementsByTagNameNS('*',tag));
    const section=(tag:string)=>nodes(doc,tag)[0];
    const children=(el:Element|undefined)=>el?Array.from(el.children):[];
    const fonts=children(section('fonts')),fills=children(section('fills')),xfs=children(section('cellXfs'));
    const custom=new Map(nodes(doc,'numFmt').map(e=>[Number(e.getAttribute('numFmtId')),e.getAttribute('formatCode')||'']));
    const rgb=(el:Element|undefined)=>{const s=el?.getAttribute('rgb');return s&&/^[0-9a-f]{8}$/i.test(s)?'#'+s.slice(2):s&&/^[0-9a-f]{6}$/i.test(s)?'#'+s:undefined;};
    xfs.forEach((xf,i)=>{
      const font=fonts[Number(xf.getAttribute('fontId'))],fill=fills[Number(xf.getAttribute('fillId'))];
      const pattern=fill&&nodes(fill,'patternFill')[0],alignment=nodes(xf,'alignment')[0];
      const bg=pattern?.getAttribute('patternType')==='solid'?rgb(nodes(pattern,'fgColor')[0]):undefined;
      const fg=font?rgb(nodes(font,'color')[0]):undefined;
      const horizontal=alignment?.getAttribute('horizontal');
      styles.set(i,{backgroundColor:bg,color:fg,fontWeight:font&&nodes(font,'b').length?700:undefined,fontStyle:font&&nodes(font,'i').length?'italic':undefined,
        textAlign:horizontal==='center'?'center':horizontal==='right'?'right':horizontal==='left'?'left':undefined,
        whiteSpace:alignment?.getAttribute('wrapText')==='1'?'normal':undefined});
      formats.set(i,custom.get(Number(xf.getAttribute('numFmtId')))||String(xf.getAttribute('numFmtId')||''));
    });
  }
  return {columns:Array.from({length:Math.min(lastCol,256)},(_,i)=>i+1),lastRow,merges,covered,widths,heights,styles,formats};
}
function formatted(state:CellState,format?:string):string{
  if(typeof state.value!=='number')return state.value;
  const n=state.value;
  if(format&&(/R\$|\$\s*#/.test(format)))return n.toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
  if(format?.includes('%')||format==='9'||format==='10')return (n*100).toLocaleString('pt-BR',{maximumFractionDigits:2})+'%';
  return n.toLocaleString('pt-BR',{maximumFractionDigits:4});
}
function detailValue(s:CellState,reason=''){
  if(typeof s.value==='number'&&/Subtotal bruto/i.test(reason))return s.value.toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
  return s.value===''?'Vazio':formatted(s);
}
function SheetGrid({book,changes,selected,onSelect,selectedDeleted,onSelectDeleted}:{book:Workbook;changes:CellChange[];selected:string;onSelect:(ref:string)=>void;selectedDeleted:number|null;onSelectDeleted:(row:number)=>void}){
  const view=useMemo(()=>sheetView(book),[book]);
  const changed=useMemo(()=>new Set(changes.map(c=>c.ref)),[changes]);
  const scroller=useRef<HTMLDivElement>(null);
  const rows=useMemo(()=>Array.from({length:view.lastRow},(_,i)=>i+1),[view]);
  const displayRows=useMemo(()=>{
    const removed=new Map<number,number[]>();
    for(const original of book.deletedRows){
      const position=book.rowAfterDeletion(original);
      removed.set(position,[...(removed.get(position)||[]),original]);
    }
    const result:{row:number;deleted:boolean}[]=[];
    for(const row of rows){
      for(const original of removed.get(row)||[])result.push({row:original,deleted:true});
      result.push({row,deleted:false});
      removed.delete(row);
    }
    for(const originals of removed.values())for(const row of originals)result.push({row,deleted:true});
    return result;
  },[book,rows]);
  return <div className="sheet-scroll" ref={scroller}>
    <table className="sheet-table" style={{width:42+view.columns.reduce((sum,c)=>sum+(view.widths.get(c)||90),0)}}>
      <colgroup><col style={{width:42}}/>{view.columns.map(c=><col key={c} style={{width:view.widths.get(c)||90}}/>)}</colgroup>
      <thead><tr><th className="sheet-corner"/>{view.columns.map(c=><th key={c}>{colName(c)}</th>)}</tr></thead>
      <tbody>{displayRows.map(({row:r,deleted})=>{
        if(deleted){
          const cells=new Map((book.deletedRowCells.get(r)||[]).map(c=>[coord(c.ref).col,c]));
          const position=book.rowAfterDeletion(r);
          const mergedColumns=new Set<number>();
          for(const merge of view.merges.values()){
            if(merge.row<position&&merge.row+merge.rows>position)
              for(let c=merge.col;c<merge.col+merge.cols;c++)mergedColumns.add(c);
          }
          return <tr key={'deleted-'+r} data-deleted-row={r} className={'sheet-deleted-row'+(selectedDeleted===r?' is-selected':'')}
            onClick={()=>onSelectDeleted(r)} style={{height:24}}>
            <th className="sheet-row-number" title={'Linha original '+r+' removida'}>−{r}</th>
            {view.columns.map(c=>{
              if(mergedColumns.has(c))return null;
              const cell=cells.get(c),text=cell?formatted(cell.state,view.formats.get(cell.style)):'';
              return <td key={c} title={cell?cell.ref+' · Removida · '+text:'Linha removida'}>
                <div className="sheet-cell-text">{text}</div>
              </td>;
            })}
          </tr>;
        }
        return <tr key={'row-'+r} style={{height:view.heights.get(r)||24}}><th className="sheet-row-number">{r}</th>
        {view.columns.map(c=>{
          const ref=colName(c)+r;if(view.covered.has(ref))return null;
          const merge=view.merges.get(ref),state=book.state(ref),styleId=Number(book.cells.get(ref)?.getAttribute('s')||0);
          const text=formatted(state,view.formats.get(styleId)),isChanged=changed.has(ref);
          let spillWidth=view.widths.get(c)||90;
          if(typeof state.value==='string'&&text&&!merge){
            for(let next=c+1;next<=view.columns.length&&spillWidth<800;next++){
              const nextRef=colName(next)+r;
              if(book.value(nextRef)!==''||book.formulas.has(nextRef)||view.covered.has(nextRef)||view.merges.has(nextRef)||changed.has(nextRef))break;
              spillWidth+=view.widths.get(next)||90;
            }
          }
          const spill=typeof state.value==='string'&&!!text&&!merge&&spillWidth>(view.widths.get(c)||90);
          const extraRows=merge?book.deletedRows.filter(original=>{
            const position=book.rowAfterDeletion(original);
            return position>merge.row&&position<merge.row+merge.rows;
          }).length:0;
          return <td key={ref} rowSpan={merge?merge.rows+extraRows:undefined} colSpan={merge?.cols}
            className={(isChanged?'sheet-changed ':'')+(selected===ref?'sheet-selected':'')}
            style={view.styles.get(styleId)} data-ref={ref} title={ref+(isChanged?' · Alterada':'')+(text?' · '+text:'')}
            tabIndex={isChanged?0:undefined} onClick={()=>onSelect(ref)}
            onKeyDown={e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();onSelect(ref);}}}>
            <div className={'sheet-cell-text'+(spill?' sheet-spill':'')} style={spill?{width:Math.min(spillWidth-12,800)}:undefined}>{text}</div>
          </td>;
        })}
      </tr>;
      })}</tbody>
    </table>
  </div>;
}
export type ReviewFile='pay'|'measurement';
export function SpreadsheetReview({pay,measurement,paySheets=[],file:controlledFile,onFileChange,hasMeasurement,measurementNavigation}:{
  pay:Workbook;measurement:Workbook|null;paySheets?:PayrollSheet[];file?:ReviewFile;
  onFileChange?:(file:ReviewFile)=>void;hasMeasurement?:boolean;measurementNavigation?:React.ReactNode
}){
  const [localFile,setLocalFile]=useState<ReviewFile>('pay'),[selected,setSelected]=useState('');
  const file=controlledFile??localFile;
  const changeFile=(next:ReviewFile)=>{setLocalFile(next);onFileChange?.(next);setSelected('');};
  const [sheetIndex,setSheetIndex]=useState(0);
  const book=file==='pay'?(paySheets[sheetIndex]?.book||pay):measurement;
  const changes=useMemo(()=>book?.changes()||[],[book]);
  const byRef=useMemo(()=>new Map(changes.map(c=>[c.ref,c])),[changes]);
  const first=changes.find(c=>/Subtotal bruto/i.test(c.reason))||changes.find(c=>/Período/i.test(c.reason))||changes[0];
  const entries=useMemo(()=>[
    ...changes.map(c=>({value:c.ref,label:c.ref+' · '+c.reason})),
    ...(book?.deletedRows||[]).map(row=>({value:'deleted:'+row,label:'Linha '+row+' · Removida'}))
  ],[changes,book]);
  const current=selected||first?.ref||entries[0]?.value||'';
  const deleted=current.startsWith('deleted:')?Number(current.slice(8)):null;
  const change=byRef.get(current);
  const entryIndex=entries.findIndex(e=>e.value===current);
  const gridHost=useRef<HTMLDivElement>(null);
  const scrollToCell=(ref:string,behavior:ScrollBehavior)=>{
    const host=gridHost.current?.querySelector('.sheet-scroll') as HTMLElement|null;
    const isDeleted=ref.startsWith('deleted:');
    const cell=host?.querySelector(isDeleted?'[data-deleted-row="'+ref.slice(8)+'"]':'[data-ref="'+ref+'"]') as HTMLElement|null;
    if(!host||!cell)return;
    const a=host.getBoundingClientRect(),b=cell.getBoundingClientRect();
    const headerHeight=host.querySelector('thead')?.getBoundingClientRect().height||26;
    const rowHeaderWidth=host.querySelector('.sheet-corner')?.getBoundingClientRect().width||42;
    const top=host.scrollTop+b.top-a.top-(host.clientHeight+headerHeight-b.height)/2;
    const left=host.scrollLeft+b.left-a.left-(host.clientWidth+rowHeaderWidth-b.width)/2;
    host.scrollTo({top:Math.max(0,top),left:isDeleted?host.scrollLeft:Math.max(0,left),behavior});
  };
  useEffect(()=>{
    const initial=first?.ref||entries[0]?.value;
    if(!initial)return;
    const frame=requestAnimationFrame(()=>scrollToCell(initial,'instant'));
    return ()=>cancelAnimationFrame(frame);
  },[book,first?.ref,entries]);
  const select=(ref:string,scroll=false)=>{
    setSelected(ref);
    if(scroll)requestAnimationFrame(()=>scrollToCell(ref,'smooth'));
  };
  const move=(dir:number)=>{
    if(!entries.length)return;
    const i=entryIndex<0?(dir>0?0:entries.length-1):(entryIndex+dir+entries.length)%entries.length;
    select(entries[i].value,true);
  };
  return <div className="spreadsheet-review">
    <div className="sheet-controls">
      <div className="sheet-tabs">
        {(hasMeasurement||measurement)?<Segmented aria-label="Tipo de planilha" value={file} onChange={v=>changeFile(v as ReviewFile)} options={[{label:'Folha',value:'pay'},{label:'Medição',value:'measurement'}]}/>:<strong>Folha de pagamento</strong>}
        {file==='pay'&&paySheets.length>1&&<div className="sheet-worksheets">
          <span>Aba da folha</span>
          <Segmented aria-label="Aba da folha" value={sheetIndex}
            options={paySheets.map((sheet,i)=>({value:i,label:sheet.name}))}
            onChange={i=>{setSheetIndex(Number(i));setSelected('');}}/>
        </div>}
        {file==='measurement'&&measurementNavigation}
      </div>
      <div className="sheet-legend"><span/> {changes.length} células alteradas{book?.deletedRows.length?(' · '+book.deletedRows.length+' linhas removidas'):''}</div>
    </div>
    {!book?<div className="sheet-empty">Conclua os dados da medição para visualizar a planilha.</div>:<>
      <div className="cell-inspector">
        <div className="inspector-top"><div className="inspector-label"><HighlightOutlined/> <strong>{deleted!==null?'Linha '+deleted+' removida':current||'Sem alterações'}</strong></div>
          <div className="inspector-nav">
            <Select aria-label="Localizar alteração" size="small" showSearch optionFilterProp="label" placeholder="Localizar célula"
              popupMatchSelectWidth={false} classNames={{popup:{root:'adjustment-dropdown'}}}
              value={entryIndex>=0?current:undefined} onChange={ref=>select(ref,true)} options={entries}/>
            <Button size="small" icon={<ArrowLeftOutlined/>} aria-label="Alteração anterior" disabled={!entries.length} onClick={()=>move(-1)}/>
            <Button size="small" icon={<ArrowRightOutlined/>} aria-label="Próxima alteração" disabled={!entries.length} onClick={()=>move(1)}/>
          </div>
        </div>
        {deleted!==null?<p className="inspector-reason">{book.deletedRowReasons.get(deleted)||'Linha removida por estar sem funcionário e sem horas informadas.'} A linha vermelha mostra os valores originais.</p>:change?<><div className="inspector-values"><div><span>Antes</span><strong>{detailValue(change.before,change.reason)}</strong></div><ArrowRightOutlined/><div><span>Depois</span><strong>{detailValue(change.after,change.reason)}</strong></div></div>
          <p className="inspector-reason">{change.reason==='Recálculo de fórmula'?'Resultado atualizado após o recálculo das fórmulas dependentes.':change.reason}</p>
          {(change.before.formula||change.after.formula)&&<details className="inspector-formulas"><summary>Fórmulas</summary>
            <div>Antes <code>{change.before.formula?'='+change.before.formula:'—'}</code></div>
            <div>Depois <code>{change.after.formula?'='+change.after.formula:'—'}</code></div>
          </details>}</>:<p className="inspector-reason">{current?'Esta célula não foi alterada.':'Nenhuma célula foi alterada neste arquivo.'}</p>}
      </div>
      <div ref={gridHost}><SheetGrid key={file+'-'+sheetIndex} book={book} changes={changes} selected={current} onSelect={ref=>select(ref)} selectedDeleted={deleted} onSelectDeleted={row=>select('deleted:'+row)}/></div>
    </>}
  </div>;
}
