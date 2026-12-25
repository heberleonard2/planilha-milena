import React, { useMemo, useState } from 'react';
import { Alert, App, Button, Card, Collapse, ConfigProvider, DatePicker, Input, Select, Spin, Table, Upload } from 'antd';
import { ApartmentOutlined, ArrowLeftOutlined, CheckCircleOutlined, CloudUploadOutlined, DownloadOutlined, FileExcelOutlined, FileTextOutlined, PlayCircleOutlined } from '@ant-design/icons';
import ptBR from 'antd/locale/pt_BR';
import type { UploadProps } from 'antd';
import dayjs from 'dayjs';
import 'dayjs/locale/pt-br';
import { Workbook } from '../lib/workbook';
import { aggregate, categories, defaultDetails, mapWorkers, prepareMeasurement, processPayroll, readMeasurement, serviceLabel } from '../lib/process';
import type { Category, Details, Item, Payroll } from '../lib/process';
import { SpreadsheetReview } from './SpreadsheetReview';
import { downloadNames } from '../lib/filenames';

const brl=(v:number)=>v.toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
type Source={bytes:Uint8Array;name:string};
type Model={bytes:Uint8Array;items:Item[];name:string};
type PayrollSession={source:Source;measurement:null;pay:Payroll};
type MeasurementSession={source:Source;measurement:Source;pay:Payroll;model:Model;details:Details;category:Category};
type Session=PayrollSession|MeasurementSession;
async function getModel(_category:Category,measurement:Source):Promise<Model>{
  return {bytes:measurement.bytes,name:measurement.name,items:readMeasurement(new Workbook(measurement.bytes))};
}
function save(bytes:Uint8Array,name:string){
  const blob=new Blob([new Uint8Array(bytes).buffer],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
}
function Brand(){return <div className="brand"><div className="brand-mark"><ApartmentOutlined/></div><strong>Medições</strong></div>}
function UploadScreen({onProcess}:{onProcess:(s:Session)=>void}){
  const [pay,setPay]=useState<File|null>(null),[measurement,setMeasurement]=useState<File|null>(null);
  const [busy,setBusy]=useState(false),[error,setError]=useState('');
  const select=(kind:'pay'|'measurement'):UploadProps=>({
    accept:'.xlsx',showUploadList:false,multiple:false,
    beforeUpload:file=>{
      if(!file.name.toLowerCase().endsWith('.xlsx')){setError('Selecione um arquivo .xlsx.');return Upload.LIST_IGNORE;}
      setError('');if(kind==='pay')setPay(file);else setMeasurement(file);return Upload.LIST_IGNORE;
    }
  });
  const process=async()=>{
    if(!pay)return;setBusy(true);setError('');
    try{
      await new Promise<void>(resolve=>requestAnimationFrame(()=>setTimeout(resolve,0)));
      const source={bytes:new Uint8Array(await pay.arrayBuffer()),name:pay.name};
      const uploaded=measurement?{bytes:new Uint8Array(await measurement.arrayBuffer()),name:measurement.name}:null;
      const result=processPayroll(source.bytes,source.name);
      if(!uploaded){onProcess({source,measurement:null,pay:result});return;}
      const model=await getModel(result.category,uploaded);
      const details=defaultDetails(result,new Workbook(model.bytes),result.category,model.name);
      onProcess({source,measurement:uploaded,pay:result,model,details,category:result.category});
    }catch(e){setError((e as Error).message||'Não foi possível processar os arquivos.');}
    finally{setBusy(false);}
  };
  const zone=(kind:'pay'|'measurement',file:File|null)=>{
    const required=kind==='pay',remove=()=>required?setPay(null):setMeasurement(null);
    return <div className="upload-field">
      <div className="field-title">{required?'Folha de pagamento':'Medição'} <span>{required?'Obrigatória':'Opcional'}</span></div>
      <Upload.Dragger {...select(kind)} className="drop-zone" disabled={busy}>
        <div className="upload-symbol">{required?<FileExcelOutlined/>:<FileTextOutlined/>}</div>
        <strong>{file?'Substituir arquivo':'Selecionar arquivo'}</strong>
        <small>Arraste ou clique para escolher .xlsx</small>
      </Upload.Dragger>
      {file&&<div className="selected-file"><CheckCircleOutlined/><span title={file.name}>{file.name}</span><button onClick={remove} disabled={busy}>Remover</button></div>}
    </div>;
  };
  return <main className="upload-screen enter">
    <div className="upload-intro"><div className="intro-icon"><CloudUploadOutlined/></div><h1>Processar planilhas</h1><p>Envie a folha e, se tiver, a medição correspondente.</p></div>
    <Card className="upload-card">
      <div className="upload-grid">{zone('pay',pay)}{zone('measurement',measurement)}</div>
      {error&&<Alert className="upload-error" type="error" showIcon title={error}/>}
      <div className="upload-footer"><span>Arquivos XLSX</span><Button className="process-button" type="primary" size="small" icon={<PlayCircleOutlined/>} disabled={!pay} style={pay?{color:"#ffffff"}:undefined} loading={busy} onClick={process}>Processar</Button></div>
    </Card>
  </main>;
}
function PayrollResult({session,onReset}:{session:PayrollSession;onReset:()=>void}){
  const {message}=App.useApp();
  const {pay,source}=session;
  const blocked=pay.issues.some(i=>i.blocking);
  const changes=useMemo(()=>pay.book.changes().length,[pay]);
  const download=()=>{
    if(blocked)return;
    try{save(pay.book.export(),downloadNames(pay.month,pay.category).payroll);}
    catch(e){message.error((e as Error).message);}
  };
  return <main className="result-screen enter">
    <div className="result-heading"><div><h1>Resultado da folha</h1><p>{source.name}</p></div>
      <Button icon={<ArrowLeftOutlined/>} onClick={onReset}>Novo processamento</Button></div>
    <div className="result-stats">
      <div><span>Bruto conferido</span><strong>{brl(pay.total)}</strong></div>
      <div><span>Células alteradas</span><strong>{changes}</strong></div>
    </div>
    <div className="result-actions"><Button className="download-button payroll-download" type="dashed" size="small" icon={<DownloadOutlined/>} disabled={blocked} onClick={download}>Baixar folha corrigida (.xlsx)</Button></div>
    {blocked&&<Alert className="result-alert" type="warning" showIcon title="A folha possui pendências." description={pay.issues.filter(i=>i.blocking).map(i=>i.text).join(' ')}/>}
    <Card className="result-card" title={<div className="card-title"><h2>Revisão da folha</h2></div>}>
      <SpreadsheetReview pay={pay.book} measurement={null}/>
    </Card>
  </main>;
}
function ResultScreen({session,onReset}:{session:MeasurementSession;onReset:()=>void}){
  const {message}=App.useApp();
  const [category,setCategory]=useState(session.category),[model,setModel]=useState(session.model),[details,setDetails]=useState(session.details);
  const [reference,setReference]=useState('');
  const pay=useMemo(()=>reference?processPayroll(session.source.bytes,session.source.name,reference):session.pay,[reference,session]);
  const [overrides,setOverrides]=useState<Record<string,number>>({});
  const [configOpen,setConfigOpen]=useState<string[]>([]),[loading,setLoading]=useState(false);
  const mapped=useMemo(()=>mapWorkers(pay.workers,model.items,overrides),[pay,model,overrides]);
  const items=useMemo(()=>aggregate(mapped,model.items),[mapped,model]);
  const unmapped=mapped.filter(w=>w.group===null);
  const conflicts=items.filter((_,i)=>new Set(mapped.filter(w=>w.group===i).map(w=>w.rate)).size>1);
  const keys=[...new Map(mapped.map(w=>[w.key,w])).values()];
  const valid=!!details.month&&!!details.start&&!!details.end&&details.start<=details.end&&!!details.signature&&!!details.number.trim();
  const prepared=useMemo(()=>{
    if(!valid||unmapped.length||conflicts.length)return {book:null,error:''};
    try{return {book:prepareMeasurement(model.bytes,items,details),error:''};}catch(e){return {book:null,error:(e as Error).message};}
  },[valid,unmapped.length,conflicts.length,model,items,details]);
  const payChanges=useMemo(()=>pay.book.changes(),[pay]);
  const medChanges=useMemo(()=>prepared.book?.changes()??[],[prepared.book]);
  const total=items.reduce((s,i)=>s+i.total,0);
  const canDownload=!!prepared.book&&!pay.issues.some(i=>i.blocking)&&Math.abs(total-pay.total)<.01;
  const update=(key:keyof Details,value:string)=>{
    if(key==='month'&&value){
      const end=dayjs(value+'-01').endOf('month').format('YYYY-MM-DD');
      const template=new Workbook(model.bytes);
      const previousNumber=defaultDetails(pay,template,category,model.name).number;
      const nextNumber=defaultDetails({...pay,month:value},template,category,model.name).number;
      setReference(value);
      setDetails(d=>({...d,number:d.number===previousNumber?nextNumber:d.number,month:value,start:value+'-01',end,signature:d.signature.startsWith(d.month)?value+'-'+String(Math.min(Number(d.signature.slice(-2))||1,Number(end.slice(-2)))).padStart(2,'0'):d.signature}));
    }else setDetails(d=>({...d,[key]:value}));
  };
  const changeCategory=async(c:Category)=>{
    setLoading(true);
    try{
      const next=await getModel(c,session.measurement);
      const d=defaultDetails(pay,new Workbook(next.bytes),c,next.name);
      setCategory(c);setModel(next);setOverrides({});setDetails(old=>({...old,secretary:d.secretary,contract:d.contract,global:d.global}));
    }catch(e){message.error((e as Error).message);}finally{setLoading(false);}
  };
  const download=(kind:'pay'|'measurement')=>{
    if(!canDownload||!prepared.book)return;
    try{
      const names=downloadNames(details.month,category,details.number);
      save(kind==='pay'?pay.book.export():prepared.book.export(),kind==='pay'?names.payroll:names.measurement);
    }
    catch(e){message.error((e as Error).message);}
  };
  const picker=(key:'month'|'start'|'end'|'signature',label:string)=><label>{label}
    <DatePicker picker={key==='month'?'month':'date'} format={key==='month'?'MM/YYYY':'DD/MM/YYYY'}
      value={details[key]?dayjs(details[key]):null} onChange={d=>update(key,d?d.format(key==='month'?'YYYY-MM':'YYYY-MM-DD'):'')} allowClear={false} style={{width:'100%'}} />
  </label>;
  return <main className="result-screen enter">
    <div className="result-heading"><div><h1>Resultado da conferência</h1><p>{session.source.name}</p></div>
      <Button icon={<ArrowLeftOutlined/>} onClick={onReset}>Novo processamento</Button></div>
    <div className="result-stats">
      <div><span>Bruto conferido</span><strong>{brl(pay.total)}</strong></div>
      <div><span>Medição</span><strong>{prepared.book?brl(total):'—'}</strong></div>
      <div><span>Células alteradas</span><strong>{payChanges.length+medChanges.length}</strong></div>
    </div>
    <div className="result-actions"><Button className="download-button payroll-download" type="dashed" size="small" icon={<DownloadOutlined/>} disabled={!canDownload} onClick={()=>download('pay')}>Baixar folha corrigida (.xlsx)</Button>
      <Button className="download-button measurement-download" type="dashed" size="small" icon={<DownloadOutlined/>} disabled={!canDownload} onClick={()=>download('measurement')}>Baixar medição corrigida (.xlsx)</Button></div>
    {!canDownload&&<Alert className="result-alert" type="warning" showIcon title={unmapped.length?'Há serviços sem vínculo. Revise os vínculos para gerar a medição.':conflicts.length?'Há tarifas diferentes no mesmo serviço. Revise os vínculos.':prepared.error||'Revise os dados e as pendências da folha.'}
      action={<Button size="small" onClick={()=>setConfigOpen(['config'])}>Revisar</Button>}/>}
    <Card className="result-card" title={<div className="card-title"><h2>Revisão da planilha</h2></div>}>
      <SpreadsheetReview pay={pay.book} measurement={prepared.book}/>
    </Card>
    <Collapse className="settings-collapse" activeKey={configOpen} onChange={v=>setConfigOpen(Array.isArray(v)?v:[v])} items={[{
      key:'config',label:'Dados da medição e vínculos',children:<Spin spinning={loading}>
        <div className="form-grid">
          <label>Categoria<Select value={category} options={categories.map(c=>({value:c,label:c}))} onChange={changeCategory}/></label>
          <label>Número<Input value={details.number} onChange={e=>update('number',e.target.value)}/></label>
          {picker('month','Referência')}{picker('start','Início')}{picker('end','Fim')}{picker('signature','Assinatura')}
          <label className="wide">Contrato / ata<Input value={details.contract} onChange={e=>update('contract',e.target.value)}/></label>
          <label className="wide">Valor global<Input value={details.global} onChange={e=>update('global',e.target.value)}/></label>
          <label className="wide">Secretaria<Input value={details.secretary} onChange={e=>update('secretary',e.target.value)}/></label>
          <label>Responsável<Input value={details.signer} onChange={e=>update('signer',e.target.value)}/></label>
          <label>Cargo<Input value={details.position} onChange={e=>update('position',e.target.value)}/></label>
        </div>
        <h3 className="mapping-title">Vínculos de serviços</h3>
        <Table size="small" rowKey="key" pagination={false} dataSource={keys} scroll={{x:560}} columns={[
          {title:'Função',dataIndex:'role'},{title:'Tarifa',dataIndex:'rate',render:brl},
          {title:'Serviço',width:230,render:(_,r)=><Select style={{width:'100%'}} value={r.group??-1} options={[{value:-1,label:'Selecionar'},...items.map((i,n)=>({value:n,label:serviceLabel(i.description)}))]} onChange={v=>setOverrides(o=>({...o,[r.key]:v}))}/>}
        ]}/>
        {pay.issues.filter(i=>i.blocking).map((i,n)=><Alert key={n} type="warning" title={i.text} showIcon/>)}
      </Spin>
    }]} />

  </main>;
}
function DashboardContent(){
  const [session,setSession]=useState<Session|null>(null);
  return <div className="app-shell"><header className="topbar"><Brand/></header>
    {session?(session.measurement
      ?<ResultScreen session={session} onReset={()=>setSession(null)}/>
      :<PayrollResult session={session} onReset={()=>setSession(null)}/>)
      :<UploadScreen onProcess={setSession}/>}
  </div>;
}
export default function Dashboard(){
  return <ConfigProvider locale={ptBR} componentSize="small" theme={{token:{colorPrimary:'#6951d8',borderRadius:10,fontFamily:'Inter, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif',colorText:'#252525',colorTextSecondary:'#70706f'}}}><App><DashboardContent/></App></ConfigProvider>;
}
