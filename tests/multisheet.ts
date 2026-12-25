import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { Workbook } from '../src/lib/workbook';
import { processPayroll, readMeasurement, mapWorkers, aggregate, defaultDetails, prepareMeasurement } from '../src/lib/process';

const bytes=(path:string)=>new Uint8Array(readFileSync(path));
const files=unzipSync(bytes('tests/fixtures/folha-prefeitura.xlsx'));
const original=new Workbook(zipSync(files));
const firstTotal=processPayroll(zipSync(files)).total;
// A second independent worksheet with the same payroll layout.
original.set('J95',200);
original.refreshCaches(original.calculate().results);
const edited=unzipSync(original.export());
const sheetDoc=new DOMParser().parseFromString(strFromU8(edited[original.path]),'application/xml');
for(const tag of ['drawing','legacyDrawing','pageSetup','hyperlinks']){
  for(const el of Array.from(sheetDoc.getElementsByTagName(tag)))el.parentNode?.removeChild(el);
}
files['xl/worksheets/sheet2.xml']=strToU8(new XMLSerializer().serializeToString(sheetDoc));
const edit=(path:string,close:string,addition:string)=>{
  files[path]=strToU8(strFromU8(files[path]).replace(close,addition+close));
};
edit('xl/workbook.xml','</sheets>','<sheet name="Motorista" sheetId="99" r:id="rId99"/>');
edit('xl/_rels/workbook.xml.rels','</Relationships>','<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>');
edit('[Content_Types].xml','</Types>','<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
const pay=processPayroll(zipSync(files));
assert.equal(pay.sheets.length,2);
assert.equal(pay.sheets[1].name,'Motorista');
assert.ok(Math.abs(pay.total-(firstTotal*2+7*21.39))<0.00001);
assert.equal(pay.workers.length,182);
const exported=Workbook.openSheets(pay.book.export());
assert.equal(exported.length,2);
for(const sheet of exported)assert.equal(sheet.calculate().errors.length,0);
for(const sheet of pay.sheets)assert.deepEqual(sheet.book.deletedRows,[96,118,141]);
const template=bytes('public/templates/infraestrutura.xlsx');
const model=new Workbook(template),items=readMeasurement(model);
const mapped=mapWorkers(pay.workers,items,{});
assert.ok(mapped.every(w=>w.group!==null));
const combined=aggregate(mapped,items);
assert.ok(Math.abs(combined.reduce((s,i)=>s+i.total,0)-pay.total)<0.00001);
const measurement=prepareMeasurement(template,combined,defaultDetails(pay,model,pay.category));
assert.equal(Workbook.openSheets(measurement.export()).length,1);
console.log('Abas independentes reunidas em uma única medição e folha preservada.');
