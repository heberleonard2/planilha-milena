import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml') as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const resolvePart=(base:string,target:string)=>{
  if(target.startsWith('/'))return target.slice(1);
  const parts=base.split('/');parts.pop();
  for(const part of target.split('/')){
    if(part==='..')parts.pop();else if(part&&part!=='.')parts.push(part);
  }
  return parts.join('/');
};
const elements = (e: Document | Element, tag: string) => Array.from(e.getElementsByTagNameNS(NS, tag));
const direct = (e: Element, tag: string) => Array.from(e.childNodes).find(n => n.nodeType === 1 && (n as Element).localName === tag) as Element | undefined;
export const norm = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toUpperCase().trim();
export function colNum(s: string) { return [...s].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0); }
export function colName(n: number): string { return n <= 26 ? String.fromCharCode(64+n) : colName(Math.floor((n-1)/26))+String.fromCharCode(65+(n-1)%26); }
const split = (s: string) => { const m = /^([A-Z]+)(\d+)$/.exec(s); if (!m) throw new Error('Referência inválida: '+s); return [m[1], +m[2]] as const; };
function shiftFormula(f: string, from: string, to: string) {
  const [a, ar] = split(from), [b, br] = split(to);
  return f.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)/g, (_, ac, c, rr, r) => {
    const nc = colNum(c)+(ac ? 0 : colNum(b)-colNum(a)), nr = +r+(rr ? 0 : br-ar);
    if (nc < 1 || nr < 1) throw new Error('Referência compartilhada inválida.');
    return ac+colName(nc)+rr+nr;
  });
}
export type CellState = { value:string|number; formula?:string };
export type CellChange = { ref:string; before:CellState; after:CellState; reason:string };
export class Workbook {
  files: Record<string, Uint8Array>;
  doc: Document;
  path: string;
  cells = new Map<string, Element>();
  formulas = new Map<string, string>();
  strings: string[] = [];
  original = new Map<string,CellState>();
  reasons = new Map<string,string>();
  deletedRows:number[] = [];
  deletedRowCells = new Map<number, {ref:string; state:CellState; style:number}[]>();
  deletedRowReasons = new Map<number,string>();
  sheetName:string;
  sheetIndex:number;
  sheetId:string;
  private siblings:Workbook[]=[];
  static openSheets(bytes:Uint8Array):Workbook[]{
    const files=unzipSync(bytes);
    const book=parse(strFromU8(files['xl/workbook.xml']));
    const count=elements(book,'sheet').length;
    if(!count)throw new Error('Nenhuma aba encontrada.');
    const sheets=Array.from({length:count},(_,i)=>new Workbook(bytes,i,files));
    for(const sheet of sheets)sheet.siblings=sheets;
    return sheets;
  }
  // Make an independent workbook for one measurement tab.
  static extractSheet(bytes:Uint8Array,index:number):Uint8Array {
    const files=unzipSync(bytes);
    const book=parse(strFromU8(files['xl/workbook.xml']));
    const sheets=elements(book,'sheet');
    if(!sheets[index])throw new Error('Aba da medição não encontrada.');
    if(sheets.length===1)return bytes;
    const rels=parse(strFromU8(files['xl/_rels/workbook.xml.rels']));
    const types=parse(strFromU8(files['[Content_Types].xml']));
    const selected=sheets[index].getAttribute('r:id');
    const removedIds=new Set(sheets.filter((_,i)=>i!==index).map(s=>s.getAttribute('r:id')));
    const removedNames=sheets.filter((_,i)=>i!==index).map(s=>s.getAttribute('name')||'');
    for(const s of sheets)if(s.getAttribute('r:id')!==selected)s.parentNode?.removeChild(s);
    sheets[index].setAttribute('sheetId','1');
    const removedParts=new Set<string>();
    for(const rel of Array.from(rels.getElementsByTagName('Relationship'))){
      const type=rel.getAttribute('Type')||'',id=rel.getAttribute('Id'),target=rel.getAttribute('Target');
      if((removedIds.has(id)||type.endsWith('/calcChain'))&&target){
        const part=resolvePart('xl/workbook.xml',target);
        removedParts.add('/'+part);delete files[part];
        const pieces=part.split('/'),file=pieces.pop()!;
        delete files[pieces.join('/')+'/_rels/'+file+'.rels'];
        rel.parentNode?.removeChild(rel);
      }
    }
    for(const el of elements(book,'definedName')){
      const local=el.getAttribute('localSheetId'),text=el.textContent||'';
      if((local!==null&&local!==''&&Number(local)!==index)||
        removedNames.some(name=>name&&(text.includes("'"+name.replace(/'/g,"''")+"'!")||text.includes(name+'!'))))
        el.parentNode?.removeChild(el);
      else if(local!==null&&local!=='')el.setAttribute('localSheetId','0');
    }
    for(const el of elements(book,'workbookView'))el.setAttribute('activeTab','0');
    for(const el of Array.from(types.getElementsByTagName('Override')))
      if(removedParts.has(el.getAttribute('PartName')||''))el.parentNode?.removeChild(el);
    files['xl/workbook.xml']=strToU8(serialize(book));
    files['xl/_rels/workbook.xml.rels']=strToU8(serialize(rels));
    files['[Content_Types].xml']=strToU8(serialize(types));
    return zipSync(files,{level:6});
  }
  constructor(bytes: Uint8Array, sheetIndex?:number, files?:Record<string,Uint8Array>) {
    this.files = files||unzipSync(bytes);
    const read = (p: string) => { if (!this.files[p]) throw new Error('Arquivo Excel incompleto.'); return strFromU8(this.files[p]); };
    const book = parse(read('xl/workbook.xml'));
    const sheets = elements(book, 'sheet');
    if(sheetIndex===undefined&&sheets.length!==1)throw new Error('Selecione uma aba da pasta de trabalho.');
    this.sheetIndex=sheetIndex??0;
    const sheet=sheets[this.sheetIndex];
    if(!sheet)throw new Error('Aba não encontrada.');
    this.sheetName=sheet.getAttribute('name')||'Aba '+(this.sheetIndex+1);
    this.sheetId=sheet.getAttribute('sheetId')||String(this.sheetIndex+1);
    const id = sheet.getAttribute('r:id');
    const rels = parse(read('xl/_rels/workbook.xml.rels'));
    const rel = Array.from(rels.getElementsByTagName('Relationship')).find(r => r.getAttribute('Id') === id);
    const target = rel?.getAttribute('Target');
    if (!target) throw new Error('Aba não encontrada.');
    this.path = resolvePart('xl/workbook.xml',target);
    this.doc = parse(read(this.path));
    if (this.files['xl/sharedStrings.xml']) {
      this.strings = elements(parse(read('xl/sharedStrings.xml')), 'si').map(s => elements(s,'t').map(t => t.textContent || '').join(''));
    }
    const masters = new Map<string, { ref: string; formula: string }>();
    for (const c of elements(this.doc,'c')) {
      const ref = c.getAttribute('r') || ''; if (!ref) continue;
      this.cells.set(ref,c);
      const f = direct(c,'f');
      if (f?.getAttribute('t') === 'shared' && f.textContent) masters.set(f.getAttribute('si') || '', {ref, formula:f.textContent});
    }
    for (const [ref,c] of this.cells) {
      const f = direct(c,'f'); if (!f) continue;
      if (f.getAttribute('t') === 'shared') {
        const master = masters.get(f.getAttribute('si') || '');
        if (!master) throw new Error('Fórmula compartilhada sem origem.');
        this.formulas.set(ref,shiftFormula(master.formula,master.ref,ref));
      } else if (f.textContent) this.formulas.set(ref,f.textContent);
    }
    for (const ref of this.cells.keys()) this.original.set(ref,{value:this.value(ref),formula:this.formulas.get(ref)});
  }
  changes(): CellChange[] {
    const result:CellChange[]=[];
    for(const ref of this.cells.keys()){
      const before=this.original.get(ref) || {value:''};
      const after={value:this.value(ref),formula:this.formulas.get(ref)};
      const equal=typeof before.value==='number' && typeof after.value==='number'
        ? Math.abs(before.value-after.value)<0.000001 : before.value===after.value;
      if(!equal || before.formula!==after.formula)result.push({ref,before,after,reason:this.reasons.get(ref)||'Recálculo de fórmula'});
    }
    return result.sort((a,b)=>{const [ac,ar]=split(a.ref),[bc,br]=split(b.ref);return ar-br||colNum(ac)-colNum(bc);});
  }
  state(ref:string):CellState {return {value:this.value(ref),formula:this.formulas.get(ref)};}
  isMergedInterior(ref:string):boolean {
    const [column,row]=split(ref),col=colNum(column);
    return elements(this.doc,'mergeCell').some(el=>{
      const [start,end]=(el.getAttribute('ref')||'').split(':');
      if(!start||!end)return false;
      const [a,ar]=split(start),[b,br]=split(end);
      return row>=ar&&row<=br&&col>=colNum(a)&&col<=colNum(b)&&ref!==start;
    });
  }
  value(ref: string): string | number {
    const c = this.cells.get(ref); if (!c) return '';
    const t = c.getAttribute('t'), v = direct(c,'v')?.textContent || '';
    if (t === 's') return this.strings[+v] || '';
    if (t === 'inlineStr') return elements(c,'t').map(x=>x.textContent || '').join('');
    if (t === 'str' || t === 'e') return v;
    return v === '' ? '' : Number.isFinite(Number(v)) ? Number(v) : v;
  }
  private cell(ref: string): Element {
    const found = this.cells.get(ref); if (found) return found;
    const [,r] = split(ref);
    const data = elements(this.doc,'sheetData')[0];
    let row = elements(data,'row').find(x=>+x.getAttribute('r')! === r);
    if (!row) throw new Error('Linha inexistente: '+r);
    const c = this.doc.createElementNS(NS,'c'); c.setAttribute('r',ref);
    const col = colNum(split(ref)[0]);
    const next = Array.from(row.childNodes).find(n => n.nodeType === 1 && (n as Element).localName === 'c' && colNum(split((n as Element).getAttribute('r')!)[0]) > col);
    row.insertBefore(c,next || null); this.cells.set(ref,c); return c;
  }
  private clear(c: Element) {
    for (const n of Array.from(c.childNodes)) if (n.nodeType === 1 && ['v','f','is'].includes((n as Element).localName)) c.removeChild(n);
    c.removeAttribute('t');
  }
  set(ref: string, value: string | number, reason='Correção de valor') {
    this.reasons.set(ref,reason);
    const c = this.cell(ref); this.clear(c); this.formulas.delete(ref);
    if (typeof value === 'number') { const v=this.doc.createElementNS(NS,'v'); v.textContent=String(value); c.appendChild(v); }
    else { c.setAttribute('t','inlineStr'); const is=this.doc.createElementNS(NS,'is'), t=this.doc.createElementNS(NS,'t'); t.setAttribute('xml:space','preserve'); t.textContent=value; is.appendChild(t); c.appendChild(is); }
  }
  materializeFormulas() {
    for (const [ref,formula] of [...this.formulas]) {
      const f=direct(this.cells.get(ref)!,'f');
      if (f?.getAttribute('t') === 'shared') {
        for (const a of Array.from(f.attributes)) f.removeAttribute(a.name);
        f.textContent=formula;
      }
    }
  }
  setFormula(ref: string, formula: string, reason='Correção de fórmula ou subtotal') {
    this.reasons.set(ref,reason);
    const c=this.cell(ref); this.clear(c); const f=this.doc.createElementNS(NS,'f'); f.textContent=formula; c.appendChild(f); this.formulas.set(ref,formula);
  }
  rowAfterDeletion(row:number):number {
    return row-this.deletedRows.filter(r=>r<row).length;
  }
  // Remove unused employee rows and keep formulas and worksheet ranges aligned.
  deleteRows(rows:number[]) {
    if(!rows.length)return;
    if(this.deletedRows.length)throw new Error('As linhas já foram removidas.');
    this.materializeFormulas();
    this.deletedRows=[...new Set(rows)].sort((a,b)=>a-b);
    const removed=new Set(this.deletedRows);
    for(const row of this.deletedRows){
      this.deletedRowCells.set(row,this.refsInRow(row).map(ref=>({
        ref,
        state:this.original.get(ref)||this.state(ref),
        style:Number(this.cells.get(ref)?.getAttribute('s')||0)
      })));
    }
    const moveRef=(ref:string):string=>{
      const [c,r]=split(ref);
      return removed.has(r)?'':c+this.rowAfterDeletion(r);
    };
    const rewrite=(formula:string):string=>formula.replace(
      /(\$?[A-Z]{1,3}\$?)(\d+)(?::(\$?[A-Z]{1,3}\$?)(\d+))?/g,
      (_,c1:string,r1:string,c2?:string,r2?:string)=>{
        let a=Number(r1);
        if(c2&&r2){
          let z=Number(r2);
          while(a<=z&&removed.has(a))a++;
          while(z>=a&&removed.has(z))z--;
          return a>z?'0':c1+this.rowAfterDeletion(a)+':'+c2+this.rowAfterDeletion(z);
        }
        return removed.has(a)?'0':c1+this.rowAfterDeletion(a);
      });
    const range=(text:string):string=>text.split(/\s+/).filter(Boolean).map(part=>{
      const [a,b]=part.replace(/\$/g,'').split(':');
      if(!/^[A-Z]+\d+$/.test(a||''))return part;
      if(!b)return moveRef(a);
      const [ac,ar]=split(a),[bc,br]=split(b);
      let start=ar,end=br;
      while(start<=end&&removed.has(start))start++;
      while(end>=start&&removed.has(end))end--;
      return start>end?'':ac+this.rowAfterDeletion(start)+':'+bc+this.rowAfterDeletion(end);
    }).filter(Boolean).join(' ');
    const sheetData=elements(this.doc,'sheetData')[0];
    for(const row of elements(sheetData,'row')){
      const n=Number(row.getAttribute('r'));
      if(removed.has(n)){sheetData.removeChild(row);continue;}
      row.setAttribute('r',String(this.rowAfterDeletion(n)));
      for(const c of elements(row,'c')){
        const ref=c.getAttribute('r')||'';
        if(ref)c.setAttribute('r',moveRef(ref));
        const f=direct(c,'f');if(f?.textContent)f.textContent=rewrite(f.textContent);
      }
    }
    for(const el of Array.from(this.doc.getElementsByTagName('*'))){
      if(el.localName==='c'||el.localName==='f'||el.localName==='row')continue;
      for(const attr of ['ref','sqref','activeCell','topLeftCell']){
        const old=el.getAttribute(attr);if(!old)continue;
        const next=range(old);
        if(next)el.setAttribute(attr,next);
        else if(['mergeCell','hyperlink','conditionalFormatting','dataValidation'].includes(el.localName||''))el.parentNode?.removeChild(el);
      }
    }
    for(const tag of ['mergeCells','dataValidations']){
      for(const el of elements(this.doc,tag))if(el.hasAttribute('count'))el.setAttribute('count',String(Array.from(el.childNodes).filter(n=>n.nodeType===1).length));
    }
    const cells=new Map<string,Element>(),formulas=new Map<string,string>(),original=new Map<string,CellState>(),reasons=new Map<string,string>();
    for(const [ref,c] of this.cells){
      const next=moveRef(ref);if(!next)continue;
      cells.set(next,c);
      const f=this.formulas.get(ref);if(f!==undefined)formulas.set(next,rewrite(f));
      const before=this.original.get(ref);
      if(before)original.set(next,{...before,formula:before.formula?rewrite(before.formula):undefined});
      const reason=this.reasons.get(ref);if(reason)reasons.set(next,reason);
    }
    this.cells=cells;this.formulas=formulas;this.original=original;this.reasons=reasons;
    const bookDoc=parse(strFromU8(this.files['xl/workbook.xml']));
    for(const el of elements(bookDoc,'definedName')){
      if((el.getAttribute('name')||'').startsWith('_xlnm.Print_')&&
        el.getAttribute('localSheetId')===String(this.sheetIndex)&&el.textContent)el.textContent=rewrite(el.textContent);
    }
    this.files['xl/workbook.xml']=strToU8(serialize(bookDoc));
    const chain=this.files['xl/calcChain.xml'];
    if(chain){
      const doc=parse(strFromU8(chain));
      let sheetId=this.siblings[0]?.sheetId||'1';
      for(const c of elements(doc,'c')){
        sheetId=c.getAttribute('i')||sheetId;
        c.setAttribute('i',sheetId);
        if(sheetId!==this.sheetId)continue;
        const ref=c.getAttribute('r')||'';if(!ref)continue;
        const next=moveRef(ref);if(next)c.setAttribute('r',next);else c.parentNode?.removeChild(c);
      }
      this.files['xl/calcChain.xml']=strToU8(serialize(doc));
    }
    const sheetParts=this.path.split('/'),sheetFile=sheetParts.pop()!;
    const relPath=sheetParts.join('/')+'/_rels/'+sheetFile+'.rels';
    const drawingPaths:string[]=[];
    if(this.files[relPath]){
      const relDoc=parse(strFromU8(this.files[relPath]));
      for(const rel of Array.from(relDoc.getElementsByTagName('Relationship'))){
        if((rel.getAttribute('Type')||'').endsWith('/drawing')){
          const target=rel.getAttribute('Target');if(target)drawingPaths.push(resolvePart(this.path,target));
        }
      }
    }
    for(const path of drawingPaths){
      if(!this.files[path])continue;
      const doc=parse(strFromU8(this.files[path]));
      let changed=false;
      for(const el of Array.from(doc.getElementsByTagName('*')).filter(e=>e.localName==='row')){
        const n=Number(el.textContent),next=this.rowAfterDeletion(n+1)-1;
        if(Number.isFinite(n)&&next!==n){el.textContent=String(next);changed=true;}
      }
      if(changed)this.files[path]=strToU8(serialize(doc));
    }
  }
  refsInRow(row:number):string[] {
    return [...this.cells.keys()].filter(k=>split(k)[1]===row).sort((a,b)=>colNum(split(a)[0])-colNum(split(b)[0]));
  }
  refs():string[] {return [...this.cells.keys()].sort((a,b)=>{const [ac,ar]=split(a),[bc,br]=split(b);return ar-br||colNum(ac)-colNum(bc);});}
  rows(): number[] { return [...new Set([...this.cells.keys()].map(r=>split(r)[1]))].sort((a,b)=>a-b); }
  // Evaluate the arithmetic and SUM formulas used by the supplied workbooks.
  calculate() {
    const memo=new Map<string,number>(), visiting=new Set<string>();
    const evaluate=(ref: string): number => {
      if (memo.has(ref)) return memo.get(ref)!;
      if (visiting.has(ref)) throw new Error('Referência circular');
      const formula=this.formulas.get(ref);
      if (!formula) { const v=this.value(ref); return typeof v === 'number' ? v : 0; }
      visiting.add(ref);
      const tokens=formula.toUpperCase().replace(/\$/g,'').match(/SUM|[A-Z]+\d+|\d+(?:\.\d*)?|\.\d+|[()+\-*/%,:]/g) || [];
      if (tokens.join('') !== formula.toUpperCase().replace(/[\s$]/g,'')) throw new Error('Fórmula não suportada em '+ref);
      let i=0;
      const atom=(): number => {
        const t=tokens[i++];
        if (t === '-') return -atom();
        if (t === '+') return atom();
        if (t === '(') { const n=expr(); if(tokens[i++]!==')') throw new Error('Fórmula inválida'); return n; }
        if (t === 'SUM') {
          if(tokens[i++]!=='(') throw new Error('SUM inválido');
          let n=0;
          while (i<tokens.length && tokens[i]!==')') {
            if (/^[A-Z]+\d+$/.test(tokens[i]) && tokens[i+1]===':') {
              const [c1,r1]=split(tokens[i]); const [c2,r2]=split(tokens[i+2]); i+=3;
              for(let r=r1;r<=r2;r++) for(let c=colNum(c1);c<=colNum(c2);c++) n+=evaluate(colName(c)+r);
            } else n+=expr();
            if(tokens[i]===',') i++; else if(tokens[i]!==')') throw new Error('SUM inválido');
          }
          if(tokens[i++]!==')') throw new Error('SUM inválido'); return n;
        }
        if (/^[A-Z]+\d+$/.test(t || '')) return evaluate(t);
        if (t && !Number.isNaN(Number(t))) return Number(t);
        throw new Error('Fórmula inválida em '+ref);
      };
      const percent=()=>{ let n=atom(); while(tokens[i]==='%'){i++;n/=100;} return n; };
      const term=()=>{let n=percent(); while(tokens[i]==='*'||tokens[i]==='/'){const op=tokens[i++], b=percent(); n=op==='*'?n*b:n/b;} return n;};
      const expr=()=>{let n=term();while(tokens[i]==='+'||tokens[i]==='-'){const op=tokens[i++],b=term(); n=op==='+'?n+b:n-b;}return n;};
      const n=expr(); if(i!==tokens.length || !Number.isFinite(n)) throw new Error('Resultado inválido em '+ref);
      visiting.delete(ref); memo.set(ref,n); return n;
    };
    const results=new Map<string,number>(), errors: string[]=[];
    for (const ref of this.formulas.keys()) { try { results.set(ref,evaluate(ref)); } catch { errors.push(ref); visiting.clear(); } }
    return { results, errors };
  }
  refreshCaches(results: Map<string,number>) {
    let changed=0;
    for (const [ref,n] of results) {
      const old=this.value(ref);
      if (typeof old !== 'number' || Math.abs(old-n)>0.000001) changed++;
      const c=this.cells.get(ref)!; let v=direct(c,'v');
      if (!v) {v=this.doc.createElementNS(NS,'v'); c.appendChild(v);}
      c.removeAttribute('t'); v.textContent=String(n);
    }
    return changed;
  }
  export(): Uint8Array {
    for(const sheet of this.siblings.length?this.siblings:[this])
      this.files[sheet.path]=strToU8(serialize(sheet.doc));
    return zipSync(this.files,{level:6});
  }
}
