import { Workbook, norm, colNum } from './workbook';

export const rowOf=(ref:string)=>Number(ref.match(/\d+$/)?.[0]);
export const colOf=(ref:string)=>ref.replace(/\d+$/,'');
export const at=(col:string,row:number)=>col+row;
export const findText=(b:Workbook,pattern:RegExp)=>b.refs().find(ref=>typeof b.value(ref)==='string'&&pattern.test(norm(String(b.value(ref)))));
export const valueAt=(b:Workbook,ref?:string)=>ref?String(b.value(ref)):'';
export const months=['JANEIRO','FEVEREIRO','MARÇO','ABRIL','MAIO','JUNHO','JULHO','AGOSTO','SETEMBRO','OUTUBRO','NOVEMBRO','DEZEMBRO'];
export function getMonth(s:string):string{
  const n=norm(s), m=months.findIndex(x=>n.includes(norm(x))), y=n.match(/\b(20\d{2})\b/);
  if(m>=0&&y)return y[1]+'-'+String(m+1).padStart(2,'0');
  const numeric=n.match(/(?:^|[^\d])(0?[1-9]|1[0-2])[-/ .](20\d{2})(?:[^\d]|$)/);
  return numeric?numeric[2]+'-'+numeric[1].padStart(2,'0'):'';
}
export function headerColumns(b:Workbook,row:number){
  const cells=b.refsInRow(row).map(ref=>({col:colOf(ref),text:norm(String(b.value(ref)))}));
  return (pattern:RegExp)=>cells.find(c=>pattern.test(c.text))?.col;
}
export type MeasurementLayout={
  title:string; contract?:string; global?:string; period:string; month:string; secretary:string;
  header:number; columns:{id:string;description:string;type:string;hours:string;rate:string;total:string;monthly:string};
  rows:number[]; totalRow:number; signature?:string; signer?:string; position?:string;
  summary:{total?:string;labor?:string;supplies?:string};
};
export function measurementLayout(b:Workbook):MeasurementLayout{
  const title=findText(b,/^MEDICAO\s*N/), period=findText(b,/^PERIODO DA MEDICAO/),
    month=findText(b,/^MES DE REFERENCIA/), secretary=findText(b,/^SECRETARIA (?:MUNICIPAL|DE|DO|DA)/);
  const contract=findText(b,/^(ATA DE REGISTRO DE PRECOS|CONTRATO\b)/),global=findText(b,/^VALOR GLOBAL/);
  const header=b.rows().find(r=>{const c=headerColumns(b,r);return c(/^ITEM$/)&&c(/DESCRICAO/)&&c(/VALOR.*HORA/)&&c(/QTD.*HORA|QUANT.*HORA/);});
  if(!title||!period||!month||!secretary||!header)throw new Error('Não foi possível identificar os cabeçalhos da medição.');
  const c=headerColumns(b,header);
  const id=c(/^ITEM$/),description=c(/DESCRICAO/),type=c(/^TIPO$/),hours=c(/QTD.*HORA|QUANT.*HORA/),
    rate=c(/VALOR.*HORA/),total=c(/^TOTAL.*MES/),monthly=c(/^VALOR MENSAL/);
  if(!id||!description||!type||!hours||!rate||!total||!monthly)throw new Error('Colunas da medição incompletas.');
  const totalLabel=findText(b,/^TOTAL GERAL/);
  if(!totalLabel)throw new Error('Total geral da medição não encontrado.');
  const totalRow=rowOf(totalLabel);
  const rows=b.rows().filter(r=>r>header&&r<totalRow&&typeof b.value(at(id,r))==='number'&&typeof b.value(at(rate,r))==='number');
  if(!rows.length)throw new Error('A medição não contém itens com tarifa numérica.');
  const signature=findText(b,/^.+[, ]\s*\d{1,2} (?:DE |\/)/);
  const cnpj=findText(b,/^CNPJ\s*:/);
  let signer:string|undefined,position:string|undefined;
  if(cnpj){
    const r=rowOf(cnpj)-1, companyCol=colOf(cnpj);
    signer=b.refsInRow(r).find(ref=>colNum(colOf(ref))<colNum(companyCol)&&typeof b.value(ref)==='string'&&!!b.value(ref));
    if(signer)position=at(colOf(signer),r+1);
  }
  const summaryRef=(pattern:RegExp)=>{
    const label=findText(b,pattern);if(!label)return undefined;
    return b.refsInRow(rowOf(label)).find(ref=>colNum(colOf(ref))>colNum(colOf(label))&&(typeof b.value(ref)==='number'||b.formulas.has(ref)));
  };
  return {title,contract,global,period,month,secretary,header,columns:{id,description,type,hours,rate,total,monthly},rows,totalRow,signature,signer,position,
    summary:{total:summaryRef(/^VL\.? TOTAL DA MEDICAO|^VALOR TOTAL DA MEDICAO/),labor:summaryRef(/^REF\.? MAO DE OBRA/),supplies:summaryRef(/^REF\.? INSUMOS/)}};
}
