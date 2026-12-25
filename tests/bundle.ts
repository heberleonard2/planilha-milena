import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {unzipSync,zipSync,strFromU8,strToU8} from 'fflate';
import {Workbook} from '../src/lib/workbook';
import {processPayroll,readMeasurement,defaultDetails,prepareMeasurement} from '../src/lib/process';
import {readModels,measurementReady,exportMeasurement} from '../src/lib/measurement-plans';
import type {MeasurementResult} from '../src/lib/measurement-plans';

const bytes=(p:string)=>new Uint8Array(readFileSync(p));
const template=bytes('public/templates/infraestrutura.xlsx');
const base=new Workbook(template),files=unzipSync(template);
const second=base.path.replace(/[^/]+\.xml$/,'sheet2.xml');
files[second]=files[base.path];
const relPath=(p:string)=>p.replace(/\/([^/]+)$/, '/_rels/$1.rels');
if(files[relPath(base.path)])files[relPath(second)]=files[relPath(base.path)];
const edit=(path:string,closing:string,addition:string)=>{
  files[path]=strToU8(strFromU8(files[path]).replace(closing,addition+closing));
};
edit('xl/workbook.xml','</sheets>','<sheet name="Segunda" sheetId="99" r:id="rId99"/>');
edit('xl/_rels/workbook.xml.rels','</Relationships>','<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>');
edit('[Content_Types].xml','</Types>','<Override PartName="/'+second+'" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
const sources=[{name:'Medição Infraestrutura.xlsx',bytes:zipSync(files)}];
const models=readModels(sources);
const pay=processPayroll(bytes('tests/fixtures/folha-prefeitura.xlsx'));
const results:Record<string,MeasurementResult>={};
for(const [i,model] of models.entries()){
  const book=new Workbook(model.bytes),items=readMeasurement(book);
  items[0].hours=i+1;items[0].total=(i+1)*items[0].rate;
  const group={...pay.groups[0],key:'group-'+i};
  const details=defaultDetails(pay,book,pay.category);
  results[group.key]={modelId:model.id,book:prepareMeasurement(model.bytes,items,details),details,group};
}
assert.equal(measurementReady('group-0',{'group-0':results['group-0']},models),false);
assert.equal(measurementReady('group-0',results,models),true);
const output=exportMeasurement('group-0',results,models,sources);
const sheets=Workbook.openSheets(output);
assert.equal(sheets.length,2);
assert.equal(sheets[0].value('E12'),1);
assert.equal(sheets[1].value('E12'),2);
assert.deepEqual(unzipSync(output)['xl/workbook.xml'],files['xl/workbook.xml']);
assert.deepEqual(unzipSync(output)['xl/styles.xml'],files['xl/styles.xml']);
console.log('Medição com duas abas exportada em um único arquivo.');
