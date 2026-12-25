import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { Workbook, colName, colNum } from '../src/lib/workbook';
import { processPayroll, readMeasurement, mapWorkers, aggregate, defaultDetails, prepareMeasurement } from '../src/lib/process';
import { measurementLayout } from '../src/lib/layout';
const bytes=(p:string)=>new Uint8Array(readFileSync(p));
// Shift the worksheet to exercise header-based discovery.
function shifted(input:Uint8Array){
  const files=unzipSync(input),path='xl/worksheets/sheet1.xml';
  const doc=new DOMParser().parseFromString(strFromU8(files[path]),'application/xml');
  const move=(s:string)=>s.replace(/([A-Z]+)(\d+)/g,(_,c,r)=>colName(colNum(c)+2)+(+r+3));
  for(const el of Array.from(doc.getElementsByTagName('*'))){
    const tag=el.localName;
    if(tag==='row')el.setAttribute('r',String(Number(el.getAttribute('r'))+3));
    if(tag==='c')el.setAttribute('r',move(el.getAttribute('r')!));
    if(el.hasAttribute('ref'))el.setAttribute('ref',move(el.getAttribute('ref')!));
    if(tag==='f'&&el.textContent)el.textContent=move(el.textContent);
  }
  files[path]=strToU8(new XMLSerializer().serializeToString(doc));
  return zipSync(files);
}
const source=shifted(bytes('tests/fixtures/folha-prefeitura.xlsx'));
const template=shifted(bytes('public/templates/infraestrutura.xlsx'));
const pay=processPayroll(source,'','2027-02');
assert.equal(pay.month,'2027-02');
assert.equal(pay.workers.length,92);
assert.ok(pay.book.changes().some(c=>c.reason.includes('Referência')));
const book=new Workbook(template),items=readMeasurement(book),layout=measurementLayout(book);
const mapped=mapWorkers(pay.workers,items,{});
assert.equal(mapped.filter(w=>w.group===null).length,0);
const d=defaultDetails(pay,book,'Infraestrutura');
assert.equal(d.end,'2027-02-28');
assert.equal(d.number,'08');
const result=prepareMeasurement(template,aggregate(mapped,items),d);
const totalRef=layout.columns.monthly+layout.totalRow;
assert.ok(Math.abs(Number(result.value(totalRef))-pay.total)<0.00001);
assert.ok(result.changes().some(c=>c.ref===layout.month));
console.log('Layout deslocado, período automático e comparação conferidos.');
