import assert from 'node:assert/strict';
import { zipSync, strToU8 } from 'fflate';
import { processPayroll } from '../src/lib/process';
import { matchModel } from '../src/lib/measurement-plans';
import type { MeasurementModel } from '../src/lib/measurement-plans';
import { Workbook } from '../src/lib/workbook';

const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const esc=(s:string)=>s.replace(/&/g,'&amp;').replace(/</g,'&lt;');
function fixture(title:string,names:string[],daily=false){
  const files:Record<string,Uint8Array>={};
  const put=(p:string,s:string)=>files[p]=strToU8(s);
  put('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  put('xl/workbook.xml',`<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets>${names.map((n,i)=>`<sheet name="${esc(n)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join('')}</sheets></workbook>`);
  put('xl/_rels/workbook.xml.rels',`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${names.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${rel}/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join('')}</Relationships>`);
  const text=(ref:string,s:string)=>`<c r="${ref}" t="inlineStr"><is><t>${esc(s)}</t></is></c>`;
  const num=(ref:string,n:number)=>`<c r="${ref}"><v>${n}</v></c>`;
  const headers=daily?['Nº','NOME','FUNÇÃO','DIÁRIA','VL. UNT. DIÁRIA','VL. BRUTO']:['Nº','NOME','FUNÇÃO','HORA NORMAL','HORA EXTRA','TOTAL HORAS','VALOR HORA','VALOR BRUTO'];
  names.forEach((name,i)=>{
    const cells=headers.map((h,c)=>text(String.fromCharCode(65+c)+'3',h)).join('');
    const quantity=daily?num('D4',10+i)+num('E4',20)+num('F4',(10+i)*20):num('D4',10+i)+num('E4',0)+num('F4',10+i)+num('G4',20)+num('H4',(10+i)*20);
    const total=daily?`<row r="5">${text('A5','TOTAL GERAL')}<c r="F5"><f>SUM(F4:F4)</f><v>${(10+i)*20}</v></c></row>`:'';
    const merges=daily?'<mergeCells count="1"><mergeCell ref="A5:E5"/></mergeCells>':'';
    put('xl/worksheets/sheet'+(i+1)+'.xml',`<worksheet xmlns="${ns}"><sheetData><row r="1">${text('A1','FOLHA '+title+' - DEZEMBRO/2026')}</row><row r="3">${cells}</row><row r="4">${num('A4',1)+text('B4','Pessoa teste')+text('C4','Pedreiro')+quantity}</row>${total}</sheetData>${merges}</worksheet>`);
  });
  return zipSync(files);
}
const civil=processPayroll(fixture('CONSTRUÇÃO CIVIL',['OBRAS','SAÚDE','EDUCAÇÃO'],true));
assert.deepEqual(civil.groups.map(g=>g.category),['Infraestrutura','Saúde','Educação']);
assert.deepEqual(civil.groups.map(g=>g.workers[0].hours),[10,11,12]);
assert.equal(civil.total,660);
for(const sheet of civil.sheets){
  assert.equal(sheet.book.isMergedInterior('D5'),true);
  assert.equal(sheet.book.value('D5'),'');
  assert.equal(sheet.book.formulas.has('D5'),false);
}
const education=processPayroll(fixture('EDUCAÇÃO',['Limpeza, Recepção','MOTORISTAS']));
assert.equal(education.groups.length,1);
assert.equal(education.groups[0].workers.length,2);
const health=processPayroll(fixture('SAÚDE',['SAÚDE','EMENDA']));
assert.deepEqual(health.groups.map(g=>g.label),['Saúde','Saúde · Emenda']);
const models:MeasurementModel[]=[
  {id:'main',category:'Saúde',amendment:false,name:'Saúde',bytes:new Uint8Array(),items:[],sourceIndex:0,sheetIndex:0,sheetCount:2},
  {id:'amend',category:'Saúde',amendment:true,name:'Emenda',bytes:new Uint8Array(),items:[],sourceIndex:0,sheetIndex:1,sheetCount:2}
];
assert.deepEqual(health.groups.map(g=>matchModel(g,models)),['main','amend']);
const original=fixture('SAÚDE',['SAÚDE','EMENDA']);
const extracted=Workbook.extractSheet(original,1);
assert.equal(Workbook.openSheets(extracted).length,1);
assert.equal(new Workbook(extracted).sheetName,'EMENDA');
console.log('Construção civil, educação, saúde e modelos por aba conferidos.');
