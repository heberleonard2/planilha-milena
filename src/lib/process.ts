import { Workbook, norm, colNum, colName } from './workbook';
import { at, colOf, rowOf, findText, getMonth, months, headerColumns, measurementLayout, valueAt } from './layout';

export const categories = ['Saúde','Educação','Limpeza Pública','Assistência Social','Construção Civil','Infraestrutura'] as const;
export type Category = typeof categories[number];
type Layout = { id:string; name:string; role:string; extra?:string; normal:string; hours?:string; rate:string; gross:string; net?:string; iss?:string; pay?:string; tax?:string; issRate:number; taxRate:number };
export type Worker = { row:number; role:string; hours:number; rate:number; key:string; group:number | null };
export type Issue = { type:'info'|'warning'; text:string; blocking?:boolean };
export type PayrollSheet = {name:string;book:Workbook};
export type PayrollGroup = {key:string;label:string;category:Category;sheetNames:string[];workers:Worker[];civil:boolean};
export type Payroll = { book:Workbook; sheets:PayrollSheet[]; groups:PayrollGroup[]; workers:Worker[]; issues:Issue[]; category:Category; month:string; total:number; extras:number; corrected:number; zeros:number; signer:string; position:string; title:string; signature:string };
export type Details = { number:string; start:string; end:string; month:string; contract:string; global:string; secretary:string; signer:string; position:string; signature:string };
export type Item = { row:number; description:string; rate:number; hours:number; total:number };

const num=(v:string|number)=>typeof v==='number'?v:NaN;
const near=(a:number,b:number)=>Math.abs(a-b)<0.00001;
const rowValues=(b:Workbook,r:number)=>[...b.cells.keys()].filter(k=>new RegExp('^[A-Z]+'+r+'$').test(k)).map(k=>[k.replace(/\d/g,''),b.value(k)] as const);
function layoutFrom(b:Workbook,r:number): Layout | null {
  const cells=rowValues(b,r).map(([c,v])=>[c,norm(String(v))] as const);
  const find=(s:RegExp)=>cells.find(([,v])=>s.test(v))?.[0];
  const extra=find(/HORA.*EXTRA/),normal=find(/HORA.*NORMAL/),hours=find(/TOTAL.*HORA/),rate=find(/VALOR.*HORA/),gross=find(/VALOR BRUTO/);
  const id=find(/^N[º°.]?$/),name=find(/^NOME$/),role=find(/^FUNCAO$/);
  const dailyRate=find(/(?:VL\.?|VALOR).*DIARIA/);
  const daily=find(/^DIARIA$/)||(!normal&&dailyRate&&colNum(dailyRate)>1?colName(colNum(dailyRate)-1):undefined);
  const quantity=normal||daily,unitRate=rate||dailyRate;
  const grossValue=gross||find(/VL\.?\s*BRUTO/);
  if((!daily&&(!extra||!hours))||!quantity||!unitRate||!grossValue||!id||!name||!role)return null;
  const iss=find(/ISS/),tax=find(/IMPOSTOS|TAXAS.*LUCRO/);
  const pct=(col:string|undefined, fallback:number)=>{const match=col?String(b.value(col+r)).match(/(\d+(?:[.,]\d+)?)\s*%/):null;return match?Number(match[1].replace(',','.'))/100:fallback;};
  return {id,name,role,extra:daily?undefined:extra,normal:quantity,hours:daily?undefined:hours,rate:unitRate,gross:grossValue,net:find(/(?:VALOR|VL\.?)\s*LIQUIDO/),iss,pay:find(/VALOR PAG/),tax,issRate:pct(iss,.03),taxRate:pct(tax,.25)};
}
function categoryOf(title:string):Category {
  const s=norm(title);
  if(/PREFEITURA|INFRAESTRUTURA/.test(s))return 'Infraestrutura';
  if(/CONSTRUCAO CIVIL|CONST\. CIVIL/.test(s))return 'Construção Civil';
  if(/SOCIAL|S\. SOCIAL/.test(s))return 'Assistência Social';
  if(/SAUDE/.test(s))return 'Saúde';
  if(/EDUCACAO/.test(s))return 'Educação';
  if(/LIMPEZA PUBLICA/.test(s))return 'Limpeza Pública';
  if(/CONSTRUCAO|OBRAS/.test(s))return 'Construção Civil';
  return 'Infraestrutura';
}
const monthNames=months;
const serviceTerms=[
  ['COPEIRA'],['ENCARREGADO'],['JARDIN'],['PEDREIR'],['PINTUR'],['SERRALH'],['SERVENTE'],
  ['LIMPEZA','CONSERVACAO'],['PORTARIA','RECEPCIONISTA','VIGILANCIA'],['CONDUTOR','MOTORISTA'],['OPERADOR DE MAQUINA','OPERADOR DE MAQUINAS']
];
export function serviceLabel(description:string):string {
  const text=description.replace(/^presta[çc][aã]o de servi[çc]os de\s+/i,'');
  return text.split(/,| para | incluindo | em apoio /i)[0].trim()||description;
}
function classify(role:string, rate:number, items:Item[]):number|null {
  const s=norm(role);
  const matches=items.map((item,i)=>{
    const desc=norm(item.description);
    const terms=serviceTerms.find(group=>group.some(t=>desc.includes(t)));
    const direct=terms?terms.some(t=>s.includes(t)):s.length>3&&desc.includes(s);
    return direct?i:-1;
  }).filter(i=>i>=0);
  const sameRate=matches.filter(i=>near(items[i].rate,rate));
  if(sameRate.length===1)return sameRate[0];
  return matches.length===1?matches[0]:null;
}
export function readMeasurement(book:Workbook):Item[] {
  const l=measurementLayout(book),c=l.columns;
  return l.rows.map(r=>({row:r,description:String(book.value(at(c.description,r))),rate:Number(book.value(at(c.rate,r))),hours:0,total:0}));
}
function referenceDate(month:string) {
  if(!month)return {start:'',end:''};
  const [y,m]=month.split('-').map(Number);
  return {start:month+'-01',end:month+'-'+String(new Date(y,m,0).getDate()).padStart(2,'0')};
}
function dateInText(text:string):string {
  const month=getMonth(text),day=text.match(/(?:,|\b)\s*(\d{1,2})\s+de\s+/i);
  if(!month||!day)return '';
  const d=String(+day[1]).padStart(2,'0');
  return +d>0 && +d<=Number(referenceDate(month).end.slice(-2))?month+'-'+d:'';
}
export function processPayroll(bytes:Uint8Array,filename='',referenceOverride=''):Payroll {
  const books=Workbook.openSheets(bytes);
  const payrollBooks=books.filter(book=>book.rows().some(row=>!!layoutFrom(book,row)));
  if(!payrollBooks.length)throw new Error('Não encontrei linhas de funcionários com os cabeçalhos de horas e valores esperados.');
  const titleMonths=payrollBooks.map(book=>getMonth(valueAt(book,findText(book,/^FOLHA\b/)))).filter(Boolean);
  if(!referenceOverride&&!getMonth(filename)&&new Set(titleMonths).size>1)
    throw new Error('As abas têm meses de referência diferentes. Informe uma referência única antes de processar.');
  const month=referenceOverride||getMonth(filename)||titleMonths[0]||'';
  const results=payrollBooks.map(book=>processPayrollSheet(book,filename,month));
  const first=results[0];
  const workers=results.flatMap(result=>result.workers);
  if(!workers.length)throw new Error('Não encontrei funcionários com horas informadas nas abas da folha.');
  if(books.length>1&&books.some(book=>book.deletedRows.length)&&books.some(book=>[...book.formulas.values()].some(f=>f.includes('!'))))
    throw new Error('Esta pasta contém fórmulas entre abas e linhas a remover. Revise essas referências antes de processar.');
  const issues=results.flatMap((result,i)=>result.issues.map(issue=>({
    ...issue,text:books.length>1?payrollBooks[i].sheetName+' · '+issue.text:issue.text
  })));
  for(const book of books.filter(b=>!payrollBooks.includes(b))){
    if(book.rows().some(row=>book.refsInRow(row).some(ref=>book.value(ref)!=='')))
      issues.push({type:'warning',blocking:true,text:'A aba '+book.sheetName+' não tem cabeçalhos de folha reconhecidos. Confira se contém dados a incluir.'});
  }
  const split=first.category==='Construção Civil'||first.category==='Saúde';
  const groups:PayrollGroup[]=split?results.map((result,i)=>{
    const name=payrollBooks[i].sheetName,n=norm(name+' '+result.title);
    let category:Category=first.category;
    if(first.category==='Construção Civil'){
      const sheet=norm(name);
      category=/SAUDE/.test(sheet)?'Saúde':/EDUCACAO/.test(sheet)?'Educação':/OBRAS|INFRA/.test(sheet)?'Infraestrutura':first.category;
    }
    const label=category+(/EMENDA/.test(n)?' · Emenda':'');
    return {key:'sheet-'+i,label,category,sheetNames:[name],workers:result.workers,civil:first.category==='Construção Civil'};
  }):[{key:'principal',label:first.category,category:first.category,sheetNames:payrollBooks.map(b=>b.sheetName),workers,civil:false}];
  return {...first,book:payrollBooks[0],sheets:payrollBooks.map(book=>({name:book.sheetName,book})),groups,workers,issues,month,
    total:results.reduce((n,r)=>n+r.total,0),extras:results.reduce((n,r)=>n+r.extras,0),
    corrected:results.reduce((n,r)=>n+r.corrected,0),zeros:results.reduce((n,r)=>n+r.zeros,0)};
}
function processPayrollSheet(book:Workbook,filename:string,referenceOverride:string):Omit<Payroll,'sheets'|'groups'> {
  const issues:Issue[]=[], workers:Worker[]=[];
  let originalTotal:number|undefined;
  const rows=book.rows();
  const titleRef=findText(book,/^FOLHA\b/);
  const title=valueAt(book,titleRef);
  const category=categoryOf(title+' '+filename);
  const titleMonth=getMonth(title), fileMonth=getMonth(filename);
  const month=referenceOverride||fileMonth||titleMonth;
  if(titleRef&&month&&titleMonth&&month!==titleMonth){
    const [y,m]=month.split('-');
    book.set(titleRef,title.replace(/(JANEIRO|FEVEREIRO|MARÇO|ABRIL|MAIO|JUNHO|JULHO|AGOSTO|SETEMBRO|OUTUBRO|NOVEMBRO|DEZEMBRO)\s*[/ -]?\s*20\d{2}/i,months[+m-1]+'/'+y),'Referência da folha ajustada ao mês selecionado');
    issues.push({type:'info',text:'Referência da folha ajustada ao mês identificado.'});
  }
  if(titleRef&&month&&!titleMonth){
    const [y,m]=month.split('-');book.set(titleRef,title+' - '+months[+m-1]+'/'+y,'Referência adicionada ao título da folha');
  }
  const footerRef=findText(book,/^.+[, ]\s*\d{1,2} DE /);
  const footer=valueAt(book,footerRef), footerDate=dateInText(footer);
  if(footerRef&&month&&footerDate&&footerDate.slice(0,7)!==month){
    const end=referenceDate(month).end;
    book.set(footerRef,footer.replace(/\d{1,2} de .+ de 20\d{2}/i,dateWritten(end)),'Data da folha ajustada à referência');
  }
  if(!month)issues.push({type:'warning',text:'Mês não identificado no título. Informe a referência.'});
  let layout:Layout|null=null, zeros=0, corrected=0;
  let total=0, extras=0;
  const groups: {rows:number[]; subtotal:number; layout:Layout}[]=[];
  let section:number[]=[], allRows:number[]=[];
  const emptyRows:number[]=[];
  let finalRow:number|undefined;
  book.materializeFormulas();
  for(const r of rows){
    const detected=layoutFrom(book,r);
    if(detected){layout=detected; section=[];continue;}
    if(!layout)continue;
    const label=String(book.refsInRow(r).map(ref=>book.value(ref)).find(v=>typeof v==='string'&&v.trim()) || '');
    const name=String(book.value(at(layout.name,r))).trim();
    if(typeof book.value(at(layout.id,r))==='number'&&!name&&!/^TOTAL/.test(norm(label))){
      const l=layout;
      const metadata=book.refsInRow(r).some(ref=>colOf(ref)!==l.id&&colNum(colOf(ref))<colNum(l.normal)&&String(book.value(ref)).trim()!=='');
      const hasHours=[l.normal,l.extra].some(c=>!!c&&book.value(c+r)!==''&&book.value(c+r)!==0);
      if(!metadata&&!hasHours)emptyRows.push(r);
      else issues.push({type:'warning',blocking:true,text:'Linha '+r+' tem dados sem nome. Confira a folha antes de gerar.'});
      continue;
    }
    if(typeof book.value(at(layout.id,r))==='number' && name && !/^TOTAL/.test(norm(label))){
      const l=layout;
      const noHours=[l.normal,l.extra].filter((c):c is string=>!!c).every(c=>{
        const value=book.value(c+r);
        return value===''||value===0;
      });
      if(noHours){
        emptyRows.push(r);
        book.deletedRowReasons.set(r,l.hours?'Item removido porque não possui horas normais nem horas extras.':'Item removido porque não possui quantidade de diárias.');
        continue;
      }
      if(l.extra&&book.value(l.extra+r)===''){book.set(l.extra+r,0,'Hora extra vazia preenchida com zero');zeros++;}
      let normal=num(book.value(l.normal+r));
      const extra=l.extra?num(book.value(l.extra+r)):0, rate=num(book.value(l.rate+r));
      if(book.value(l.normal+r)==='' && l.hours && book.value(l.hours+r)===0 && book.value(l.gross+r)===0){
        normal=0;
        issues.push({type:'info',text:'Linha '+r+': hora normal vazia considerada zero, pois os totais originais são zero.'});
      }
      if(!Number.isFinite(normal)||!Number.isFinite(extra)||!Number.isFinite(rate)){
        issues.push({type:'warning',blocking:true,text:'Linha '+r+' sem horas ou tarifa numérica. Corrija a folha antes de gerar.'});
        continue;
      }
      const hours=normal+extra, gross=hours*rate;
      const role=String(book.value(at(l.role,r))), key=norm(role)+' | '+rate.toFixed(2);
      workers.push({row:r,role,hours,rate,key,group:null});
      total+=gross;extras+=extra;section.push(r);allRows.push(r);
      const expected: [string|undefined,number,string][]=[
        [l.hours,hours,l.normal+r+'+'+(l.extra?l.extra+r:'0')],
        [l.gross,gross,(l.hours||l.normal)+r+'*'+l.rate+r],
        [l.iss,gross*l.issRate,l.gross+r+'*'+l.issRate],
        [l.pay,gross*(1-l.issRate),l.iss?l.gross+r+'-'+l.iss+r:l.gross+r],
        [l.tax,gross*(1-l.issRate)*l.taxRate,l.pay?l.pay+r+'*'+l.taxRate:'0'],
        [l.net,gross*(1-l.issRate)*(1-l.taxRate),l.pay&&l.tax?l.pay+r+'-'+l.tax+r:'0']
      ];
      const calculated=book.calculate().results;
      for(const [col,value,formula] of expected){
        if(!col)continue;
        const ref=col+r, actual=calculated.get(ref) ?? num(book.value(ref));
        if(!Number.isFinite(actual)||!near(actual,value)){
          book.setFormula(ref,formula,'Valor da linha corrigido pelas horas e tarifa');corrected++;
        }
      }
    } else {
      const rowRefs=book.refsInRow(r);
      const noText=!rowRefs.some(ref=>typeof book.value(ref)==='string'&&String(book.value(ref)).trim()!=='');
      const noHours=[layout.normal,layout.extra].filter((c):c is string=>!!c).every(c=>book.value(c+r)===''||book.value(c+r)===0);
      const allowed=new Set([layout.normal,layout.extra,layout.hours,layout.rate,layout.gross,layout.net,layout.iss,layout.pay,layout.tax].filter(Boolean));
      const noOtherData=rowRefs.every(ref=>book.value(ref)===''||allowed.has(colOf(ref)));
      if(section.length&&noText&&noHours&&noOtherData){emptyRows.push(r);continue;}
      const hasGross=book.value(layout.gross+r)!=='' || book.formulas.has(layout.gross+r);
      if(hasGross && section.length && !/^TOTAL GERAL$/.test(norm(label))){
        groups.push({rows:[...section],subtotal:r,layout});section=[];
      } else if(/^TOTAL GERAL/.test(norm(label)) && hasGross){finalRow=r;originalTotal=num(book.value(layout.gross+r));}
    }
  }
  const checkTotal=(r:number,rs:number[],l:Layout)=>{
    const cols=[l.hours||l.normal,l.gross,l.net,l.iss,l.pay,l.tax].filter((x):x is string=>!!x);
    const calc=book.calculate().results;
    for(const col of cols){
      const ref=col+r;
      // A merged label may cover the quantity column in the grand total.
      if(book.isMergedInterior(ref)||(!l.hours&&col===l.normal&&book.value(ref)===''&&!book.formulas.has(ref)))continue;
      const expected=rs.reduce((a,x)=>a+(calc.get(col+x)??(num(book.value(col+x))||0)),0);
      const actual=calc.get(ref)??num(book.value(ref));
      if(!Number.isFinite(actual)||!near(actual,expected)){
        const runs:number[][]=[];
        for(const x of rs){const last=runs[runs.length-1];if(last&&last[last.length-1]===x-1)last.push(x);else runs.push([x]);}
        const terms=runs.map(run=>run.length===1?col+run[0]:col+run[0]+':'+col+run[run.length-1]);
        book.setFormula(ref,'SUM('+terms.join(',')+')',col===l.gross?'Subtotal bruto corrigido para incluir todas as linhas do grupo':'Subtotal corrigido para incluir todas as linhas do grupo');corrected++;
      }
    }
  };
  for(const g of groups)checkTotal(g.subtotal,g.rows,g.layout);
  if(finalRow&&layout)checkTotal(finalRow,allRows,layout);
  const calc=book.calculate();
  if(calc.errors.length)issues.push({type:'warning',blocking:true,text:calc.errors.length+' fórmulas não puderam ser recalculadas. Confira no Excel.'});
  corrected+=book.refreshCaches(calc.results);
  if(originalTotal!==undefined && Number.isFinite(originalTotal) && !near(originalTotal,total)){
    const currency=(v:number)=>v.toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
    issues.push({type:'info',text:'Bruto geral original '+currency(originalTotal)+' corrigido para '+currency(total)+'.'});
  }
  if(zeros)issues.push({type:'info',text:zeros+' célula(s) vazia(s) de hora extra preenchida(s) com zero.'});
  if(corrected)issues.push({type:'info',text:corrected+' valor(es) ou fórmulas recalculado(s).'});
  const positionRef=book.refs().find(ref=>rowOf(ref)>(footerRef?rowOf(footerRef):Math.max(...rows)) && typeof book.value(ref)==='string' && /PREFEITO MUNICIPAL|SECRETARI[OA] MUNICIPAL|GESTOR[AO] DO|FISCAL DO|RESPONSAVEL/.test(norm(String(book.value(ref)))));
  const position=valueAt(book,positionRef);
  const signer=positionRef?valueAt(book,at(colOf(positionRef),rowOf(positionRef)-1)):'';

  book.deleteRows(emptyRows);
  for(const worker of workers)worker.row=book.rowAfterDeletion(worker.row);
  return {book,workers,issues,category,month,total,extras,corrected,zeros,signer,position,title,signature:footerDate.slice(0,7)===month?footerDate:referenceDate(month).end};
}
export function mapWorkers(workers:Worker[],items:Item[],overrides:Record<string,number>):Worker[]{
  return workers.map(w=>({...w,group:overrides[w.key]!==undefined?(overrides[w.key]<0?null:overrides[w.key]):classify(w.role,w.rate,items)}));
}
export function aggregate(workers:Worker[],items:Item[]):Item[]{
  const result=items.map(i=>({...i,hours:0,total:0}));
  for(const w of workers)if(w.group!==null && result[w.group])result[w.group].hours+=w.hours;
  result.forEach((item,i)=>{const rates=[...new Set(workers.filter(w=>w.group===i).map(w=>w.rate))];if(rates.length===1)item.rate=rates[0];});
  return result.map(i=>({...i,hours:Math.round(i.hours*1e8)/1e8,total:i.hours*i.rate}));
}
export function defaultDetails(pay:Payroll,template:Workbook,category:Category,templateName=''):Details {
  const l=measurementLayout(template), month=pay.month;
  const {start,end}=referenceDate(month);
  const secretaries:Record<Category,string>={'Saúde':'SECRETARIA MUNICIPAL DE SAÚDE','Educação':'SECRETARIA MUNICIPAL DE EDUCAÇÃO','Limpeza Pública':'SECRETARIA MUNICIPAL DE LIMPEZA PÚBLICA','Assistência Social':'SECRETARIA MUNICIPAL DE ASSISTÊNCIA SOCIAL','Construção Civil':'SECRETARIA MUNICIPAL DE OBRAS','Infraestrutura':'SECRETARIA MUNICIPAL DE INFRAESTRUTURA'};
  const internal=valueAt(template,l.title).match(/N[º°.]\s*(\d+)/i)?.[1]||'01';
  const named=templateName.match(/MEDI[CÇ][AÃ]O\s*(?:N[º°.]*\s*)?(\d+)/i)?.[1];
  const templateMonth=getMonth(valueAt(template,l.month)), nameMonth=getMonth(templateName);
  const monthIndex=(m:string)=>{const [y,n]=m.split('-').map(Number);return y*12+n;};
  let number=internal;
  if(named && nameMonth && nameMonth===templateMonth)number=named;
  if(month && templateMonth && monthIndex(month)>monthIndex(templateMonth)){
    const base=named&&nameMonth===templateMonth?named:internal;
    number=String(Number(base)+monthIndex(month)-monthIndex(templateMonth)).padStart(base.length,'0');
  }
  return {number,start,end,month,contract:valueAt(template,l.contract),global:valueAt(template,l.global),secretary:secretaries[category],
    signer:valueAt(template,l.signer),position:valueAt(template,l.position),signature:pay.signature||end};
}
const brDate=(d:string)=>{const [y,m,day]=d.split('-');return day+'/'+m+'/'+y;};
function monthLabel(m:string){const [y,n]=m.split('-');return monthNames[+n-1]+'/'+y;}
function dateWritten(d:string){const [y,m,day]=d.split('-');const name=monthNames[+m-1].toLowerCase();return Number(day)+' de '+name+' de '+y;}
const units=['zero','um','dois','três','quatro','cinco','seis','sete','oito','nove','dez','onze','doze','treze','quatorze','quinze','dezesseis','dezessete','dezoito','dezenove'];
const tens=['','','vinte','trinta','quarenta','cinquenta','sessenta','setenta','oitenta','noventa'];
const hundreds=['','cento','duzentos','trezentos','quatrocentos','quinhentos','seiscentos','setecentos','oitocentos','novecentos'];
function under1000(n:number):string{
  if(n<20)return units[n];if(n<100)return tens[Math.floor(n/10)]+(n%10?' e '+units[n%10]:'');
  if(n===100)return 'cem';return hundreds[Math.floor(n/100)]+(n%100?' e '+under1000(n%100):'');
}
function words(n:number):string{
  if(n<1000)return under1000(n);
  const scales=[['',''],['mil','mil'],['milhão','milhões'],['bilhão','bilhões']];
  const parts:{n:number;scale:number}[]=[];let k=0;
  while(n>0&&k<4){if(n%1000)parts.unshift({n:n%1000,scale:k});n=Math.floor(n/1000);k++;}
  return parts.map((p,i)=>{const text=p.scale===1&&p.n===1?'mil':under1000(p.n)+(p.scale?' '+scales[p.scale][p.n===1?0:1]:'');return (i?(p.n<100||p.n%100===0?' e ':', '):'')+text;}).join('');
}
function moneyWords(v:number){
  const cents=Math.round(v*100), reais=Math.floor(cents/100), c=cents%100;
  return (reais?words(reais)+(reais===1?' real':' reais'):'')+(reais&&c?' e ':'')+(c?words(c)+' centavo'+(c===1?'':'s'):'')||'zero reais';
}
export function prepareMeasurement(templateBytes:Uint8Array,items:Item[],d:Details) {
  const b=new Workbook(templateBytes),l=measurementLayout(b),c=l.columns;
  b.materializeFormulas();
  const replaceLabel=(ref:string,label:string,value:string,reason:string)=>b.set(ref,label+': '+value,reason);
  const oldTitle=valueAt(b,l.title);
  b.set(l.title,/N[º°.]\s*\d+/i.test(oldTitle)?oldTitle.replace(/(N[º°.]\s*)\d+/i,(_,prefix)=>prefix+d.number):'MEDIÇÃO Nº '+d.number,'Número da medição ajustado');
  if(l.contract&&d.contract)b.set(l.contract,d.contract,'Dados do contrato revisados');
  if(l.global&&d.global)b.set(l.global,d.global,'Valor global revisado');
  const period=d.start.slice(8)+' A '+d.end.slice(8)+'/'+d.end.slice(5,7)+'/'+d.end.slice(0,4);
  replaceLabel(l.period,'PERÍODO DA MEDIÇÃO',d.start.slice(0,7)===d.end.slice(0,7)?period:brDate(d.start)+' A '+brDate(d.end),'Período ajustado à referência');
  replaceLabel(l.month,'MÊS DE REFERÊNCIA',monthLabel(d.month),'Referência ajustada à folha');
  b.set(l.secretary,d.secretary,'Secretaria ajustada à categoria');
  for(const item of items){
    const r=item.row;
    b.set(at(c.hours,r),item.hours,'Horas agrupadas da folha');
    b.set(at(c.rate,r),item.rate,'Tarifa conferida na folha');
    b.setFormula(at(c.total,r),at(c.hours,r)+'*'+at(c.rate,r),'Total do item recalculado');
    b.setFormula(at(c.monthly,r),at(c.rate,r)+'*'+at(c.hours,r),'Valor mensal recalculado');
  }
  for(const col of [c.total,c.monthly]){
    const sorted=items.map(i=>i.row).sort((a,b)=>a-b),runs:number[][]=[];
    for(const r of sorted){const last=runs[runs.length-1];if(last&&last[last.length-1]===r-1)last.push(r);else runs.push([r]);}
    const terms=runs.map(run=>run.length===1?at(col,run[0]):at(col,run[0])+':'+at(col,run[run.length-1]));
    b.setFormula(at(col,l.totalRow),'SUM('+terms.join(',')+')','Total geral recalculado');
  }
  if(l.summary.total)b.setFormula(l.summary.total,at(c.monthly,l.totalRow),'Total da medição recalculado');
  if(l.summary.labor&&l.summary.total)b.setFormula(l.summary.labor,l.summary.total+'*60%','Mão de obra recalculada');
  if(l.summary.supplies&&l.summary.total)b.setFormula(l.summary.supplies,l.summary.total+'*40%','Insumos recalculados');
  const total=items.reduce((s,i)=>s+i.total,0);
  const totalLabel=b.refsInRow(l.totalRow).find(ref=>norm(String(b.value(ref))).startsWith('TOTAL GERAL'));
  if(totalLabel)b.set(totalLabel,'TOTAL GERAL: '+moneyWords(total).replace(/^./,s=>s.toUpperCase()),'Total por extenso atualizado');
  if(l.signature&&d.signature){
    const old=valueAt(b,l.signature),prefix=old.includes(',')?old.slice(0,old.indexOf(',')+1):'Irecê/Bahia,';
    b.set(l.signature,prefix+' '+dateWritten(d.signature),'Data da assinatura ajustada');
  }
  if(l.signer&&d.signer)b.set(l.signer,d.signer,'Responsável pela assinatura atualizado');
  if(l.position&&d.position)b.set(l.position,d.position,'Cargo atualizado');
  const calc=b.calculate();if(calc.errors.length)throw new Error('Não foi possível recalcular a medição.');
  b.refreshCaches(calc.results);return b;
}
export function generateMeasurement(templateBytes:Uint8Array,items:Item[],d:Details):Uint8Array{
  return prepareMeasurement(templateBytes,items,d).export();
}
