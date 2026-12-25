import { months } from './layout';
import { norm } from './workbook';
import type { Category } from './process';

export function downloadNames(month:string,category:Category|'Prefeitura',number='01'){
  const [year,index]=month.split('-').map(Number);
  const reference=year&&index>=1&&index<=12?months[index-1]+' '+year:'SEM REFERENCIA';
  const secretary=norm(category==='Prefeitura'?'Infraestrutura':category);
  const measurementNumber=/^\d+$/.test(number.trim())?String(Number(number)).padStart(2,'0'):norm(number);
  return {
    payroll:reference+' - FOLHA '+secretary+' - ATA SRP 023-2026.xlsx',
    measurement:'MEDICAO '+measurementNumber+' '+secretary+' - ATA SRP 023-2026 - '+reference+'.xlsx'
  };
}
