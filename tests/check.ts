import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { unzipSync } from 'fflate';
import { Workbook } from '../src/lib/workbook';
import { processPayroll,readMeasurement,mapWorkers,aggregate,defaultDetails,generateMeasurement } from '../src/lib/process';
import { downloadNames } from '../src/lib/filenames';
assert.deepEqual(downloadNames('2026-12','Prefeitura','6'),{
  payroll:'DEZEMBRO 2026 - FOLHA INFRAESTRUTURA - ATA SRP 023-2026.xlsx',
  measurement:'MEDICAO 06 INFRAESTRUTURA - ATA SRP 023-2026 - DEZEMBRO 2026.xlsx'
});
assert.equal(downloadNames('2027-01','Assistência Social','12').measurement,
  'MEDICAO 12 ASSISTENCIA SOCIAL - ATA SRP 023-2026 - JANEIRO 2027.xlsx');
const bytes=(p:string)=>new Uint8Array(readFileSync(p));
const source=bytes('tests/fixtures/folha-prefeitura.xlsx');
const p=processPayroll(source);
const t=bytes('public/templates/infraestrutura.xlsx');
const template=new Workbook(t),items=readMeasurement(template);
const mapped=mapWorkers(p.workers,items,{});
const result=aggregate(mapped,items);
assert.equal(p.category,'Infraestrutura');
assert.equal(p.month,'2026-12');
assert.equal(p.workers.length,91);
assert.equal(p.zeros,4);
assert.equal(p.issues.some(i=>i.blocking),false);
assert.equal(mapped.filter(w=>w.group===null).length,0);
assert.ok(Math.abs(p.total-191360.227)<0.00001);
assert.ok(Math.abs(result.reduce((s,i)=>s+i.total,0)-p.total)<0.00001);
const measurement=generateMeasurement(t,result,defaultDetails(p,template,p.category));
const output=new Workbook(measurement);
assert.equal(readMeasurement(output).length,11);
assert.ok(Math.abs(Number(output.value('H23'))-p.total)<0.00001);
assert.ok(Math.abs(Number(output.value('H26'))+Number(output.value('H27'))-p.total)<0.00001);
assert.equal(output.calculate().errors.length,0);
const payroll=p.book.export(), reopened=new Workbook(payroll);
assert.ok(Math.abs(Number(reopened.value('N'+p.book.rowAfterDeletion(145)))-p.total)<0.00001);
assert.equal(reopened.calculate().errors.length,0);
for(const [original,changed] of [[source,payroll],[t,measurement]]){
  const a=unzipSync(original), b=unzipSync(changed);
  for(const part of ['xl/styles.xml','xl/theme/theme1.xml','xl/drawings/drawing1.xml','xl/media/image1.png']){
    if(a[part])assert.deepEqual(b[part],a[part],part+' deve permanecer intacto');
  }
}
console.log('Prefeitura: totais, fórmulas, vínculos e formatação conferidos.');
const details=defaultDetails(p,template,p.category);
assert.equal(details.signer,'Vagno Sousa de Oliveira');
assert.equal(details.position,'Secretário Mun. de Infraestrutura');
assert.equal(output.value('C30'),template.value('C30'));
assert.equal(output.value('C31'),template.value('C31'));

assert.deepEqual(p.book.deletedRows,[96,118,141]);
const originalBook=new Workbook(source);
for(const row of p.book.deletedRows){
  const cells=p.book.deletedRowCells.get(row);
  assert.ok(cells?.length);
  for(const cell of cells)assert.equal(cell.state.value,originalBook.value(cell.ref));
}
assert.equal(p.book.rowAfterDeletion(145),142);
assert.equal(reopened.calculate().errors.length,0);
assert.equal(reopened.value('B'+p.book.rowAfterDeletion(119)),originalBook.value('B119'));
assert.equal(reopened.value('B'+p.book.rowAfterDeletion(142)),originalBook.value('B142'));
const withExtra=new Workbook(source);
withExtra.set('K96',2);
assert.ok(!processPayroll(withExtra.export()).book.deletedRows.includes(96));
