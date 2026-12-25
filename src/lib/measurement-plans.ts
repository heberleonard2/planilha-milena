import { Workbook, norm } from './workbook';
import { measurementLayout, valueAt } from './layout';
import { unzipSync, zipSync } from 'fflate';
import { defaultDetails, readMeasurement } from './process';
import type { Category, Details, Item, Payroll, PayrollGroup } from './process';

export type MeasurementSource={bytes:Uint8Array;name:string};
export type MeasurementModel={id:string;bytes:Uint8Array;name:string;category:Category|null;amendment:boolean;items:Item[];
  sourceIndex:number;sheetIndex:number;sheetCount:number};
export type MeasurementResult={modelId:string|null;book:Workbook|null;details:Details;group:PayrollGroup};

function categoryFrom(text:string):Category|null {
  const s=norm(text);
  if(/INFRA|OBRAS|PREFEITURA/.test(s))return 'Infraestrutura';
  if(/SAUDE/.test(s))return 'Saúde';
  if(/EDUCACAO/.test(s))return 'Educação';
  if(/LIMPEZA|MEIO AMBIENTE/.test(s))return 'Limpeza Pública';
  if(/CONSTRUCAO CIVIL|CONST\. CIVIL/.test(s))return 'Construção Civil';
  if(/SOCIAL/.test(s))return 'Assistência Social';
  return null;
}

export function readModels(sources:MeasurementSource[]):MeasurementModel[]{
  return sources.flatMap((source,fileIndex)=>{
    const sheets=Workbook.openSheets(source.bytes);
    return sheets.map((sheet,sheetIndex)=>{
      const bytes=Workbook.extractSheet(source.bytes,sheetIndex);
      const book=new Workbook(bytes);
      const name=sheets.length>1?source.name.replace(/\.xlsx$/i,'')+' · '+sheet.sheetName.trim():source.name.replace(/\.xlsx$/i,'');
      return {id:fileIndex+':'+sheetIndex,bytes,name,sourceIndex:fileIndex,sheetIndex,sheetCount:sheets.length,
        category:categoryFrom(sheet.sheetName)||categoryFrom(source.name),
        amendment:/EMENDA/.test(norm(sheet.sheetName))||/EMENDA/.test(norm(source.name)),items:readMeasurement(book)};
    });
  });
}

// A multi-tab source is exported only when each original tab has one result.
export function measurementReady(groupKey:string,results:Record<string,MeasurementResult>,models:MeasurementModel[]):boolean {
  const result=results[groupKey],model=models.find(m=>m.id===result?.modelId);
  if(!result?.book||!model)return false;
  if(model.sheetCount===1)return true;
  return models.filter(m=>m.sourceIndex===model.sourceIndex).every(m=>{
    const matches=Object.values(results).filter(r=>r.modelId===m.id);
    return matches.length===1&&!!matches[0].book;
  });
}

export function exportMeasurement(groupKey:string,results:Record<string,MeasurementResult>,models:MeasurementModel[],sources:MeasurementSource[]):Uint8Array {
  if(!measurementReady(groupKey,results,models))throw new Error('Conclua a revisão de todas as abas deste arquivo.');
  const result=results[groupKey],model=models.find(m=>m.id===result.modelId)!;
  if(model.sheetCount===1)return result.book!.export();
  const files=unzipSync(sources[model.sourceIndex].bytes);
  for(const tab of models.filter(m=>m.sourceIndex===model.sourceIndex)){
    const corrected=Object.values(results).find(r=>r.modelId===tab.id)!.book!;
    const output=unzipSync(corrected.export());
    if(!output[corrected.path]||!files[corrected.path])throw new Error('Aba original não encontrada para exportação.');
    files[corrected.path]=output[corrected.path];
  }
  return zipSync(files,{level:6});
}

export function matchModel(group:PayrollGroup,models:MeasurementModel[]):string|null {
  const amendment=/EMENDA/.test(norm(group.label));
  const matches=models.filter(m=>m.category===group.category&&m.amendment===amendment);
  if(matches.length===1)return matches[0].id;
  if(models.length===1)return models[0].id;
  return null;
}

export function modelDetails(pay:Payroll,group:PayrollGroup,model:MeasurementModel):Details {
  const book=new Workbook(model.bytes);
  const details=defaultDetails(pay,book,group.category,model.name);
  if(model.category===group.category){
    // Preserve the wording of the supplied contract, including the department name.
    details.secretary=valueAt(book,measurementLayout(book).secretary);
  } else if(group.civil){
    details.secretary=details.secretary.replace(/SECRETARIA MUNICIPAL DE OBRAS/,'SECRETARIA MUNICIPAL DE INFRAESTRUTURA')+' - CONSTRUÇÃO CIVIL';
  }
  return details;
}
