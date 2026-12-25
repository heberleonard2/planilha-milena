import React, { useEffect, useMemo, useRef, useState } from 'react';
import { Alert, App, Button, Card, Collapse, ConfigProvider, DatePicker, Input, Segmented, Select, Table, Upload } from 'antd';
import { ApartmentOutlined, ArrowLeftOutlined, CheckCircleOutlined, CloudUploadOutlined, DownloadOutlined, FileExcelOutlined, FileTextOutlined, PlayCircleOutlined } from '@ant-design/icons';
import ptBR from 'antd/locale/pt_BR';
import type { UploadProps } from 'antd';
import dayjs from 'dayjs';
import 'dayjs/locale/pt-br';
import { aggregate, mapWorkers, prepareMeasurement, processPayroll, serviceLabel } from '../lib/process';
import type { Details, Payroll, PayrollGroup } from '../lib/process';
import { readModels, matchModel, modelDetails } from '../lib/measurement-plans';
import type { MeasurementModel, MeasurementSource } from '../lib/measurement-plans';
import { SpreadsheetReview } from './SpreadsheetReview';
import { downloadNames } from '../lib/filenames';
import { norm } from '../lib/workbook';

const brl=(v:number)=>v.toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
type Source={bytes:Uint8Array;name:string};
type PayrollSession={source:Source;measurement:null;pay:Payroll};
type MeasurementSession={source:Source;measurement:MeasurementSource[];pay:Payroll;models:MeasurementModel[]};
type Session=PayrollSession|MeasurementSession;
function useReloadConfirmation(enabled:boolean){
  useEffect(()=>{
    if(!enabled)return;
    const confirm=(event:BeforeUnloadEvent)=>{
      event.preventDefault();
      event.returnValue='';
    };
    window.addEventListener('beforeunload',confirm);
    return ()=>window.removeEventListener('beforeunload',confirm);
  },[enabled]);
}
function save(bytes:Uint8Array,name:string){
  const blob=new Blob([new Uint8Array(bytes).buffer],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);
}
function Brand(){return <div className="brand"><div className="brand-mark"><ApartmentOutlined/></div><strong>Medições</strong></div>}
function UploadScreen({onProcess}:{onProcess:(s:Session)=>void}){
  const [pay,setPay]=useState<File|null>(null),[measurements,setMeasurements]=useState<File[]>([]);
  const [busy,setBusy]=useState(false),[error,setError]=useState('');
  useReloadConfirmation(!!pay||measurements.length>0);
  const select=(kind:'pay'|'measurement'):UploadProps=>({
    accept:'.xlsx',showUploadList:false,multiple:kind==='measurement',
    beforeUpload:file=>{
      if(!file.name.toLowerCase().endsWith('.xlsx')){setError('Selecione um arquivo .xlsx.');return Upload.LIST_IGNORE;}
      setError('');if(kind==='pay')setPay(file);else setMeasurements(old=>old.some(f=>f.name===file.name&&f.size===file.size)?old:[...old,file]);return Upload.LIST_IGNORE;
    }
  });
  const process=async()=>{
    if(!pay)return;setBusy(true);setError('');
    try{
      await new Promise<void>(resolve=>requestAnimationFrame(()=>setTimeout(resolve,0)));
      const source={bytes:new Uint8Array(await pay.arrayBuffer()),name:pay.name};
      const uploaded=await Promise.all(measurements.map(async file=>({bytes:new Uint8Array(await file.arrayBuffer()),name:file.name})));
      const result=processPayroll(source.bytes,source.name);
      if(!uploaded.length){onProcess({source,measurement:null,pay:result});return;}
      const models=readModels(uploaded);
      onProcess({source,measurement:uploaded,pay:result,models});
    }catch(e){setError((e as Error).message||'Não foi possível processar os arquivos.');}
    finally{setBusy(false);}
  };
  const zone=(kind:'pay'|'measurement',file:File|null)=>{
    const required=kind==='pay';
    return <div className="upload-field">
      <div className="field-title">{required?'Folha de pagamento':'Medição'} <span>{required?'Obrigatória':'Opcional'}</span></div>
      <Upload.Dragger {...select(kind)} className="drop-zone" disabled={busy}>
        <div className="upload-symbol">{required?<FileExcelOutlined/>:<FileTextOutlined/>}</div>
        <strong>{file?'Substituir arquivo':required?'Selecionar arquivo':'Selecionar arquivos'}</strong>
        <small>{required?'Arraste ou clique para escolher .xlsx':'Arraste uma ou mais medições .xlsx'}</small>
      </Upload.Dragger>
      {required&&file&&<div className="selected-file"><CheckCircleOutlined/><span title={file.name}>{file.name}</span><button onClick={()=>setPay(null)} disabled={busy}>Remover</button></div>}
      {!required&&measurements.map((f,i)=><div className="selected-file" key={f.name+f.size}><CheckCircleOutlined/><span title={f.name}>{f.name}</span><button onClick={()=>setMeasurements(old=>old.filter((_,n)=>n!==i))} disabled={busy}>Remover</button></div>)}
    </div>;
  };
  return <main className="upload-screen enter">
    <div className="upload-intro"><div className="intro-icon"><CloudUploadOutlined/></div><h1>Processar planilhas</h1><p>Envie a folha e, se tiver, as medições correspondentes.</p></div>
    <Card className="upload-card">
      <div className="upload-grid">{zone('pay',pay)}{zone('measurement',null)}</div>
      {error&&<Alert className="upload-error" type="error" showIcon title={error}/>}
      <div className="upload-footer"><span>Arquivos XLSX</span><Button className="process-button" type="primary" size="small" icon={<PlayCircleOutlined/>} disabled={!pay} style={pay?{color:"#ffffff"}:undefined} loading={busy} onClick={process}>Processar</Button></div>
    </Card>
  </main>;
}
function PayrollResult({session,onReset}:{session:PayrollSession;onReset:()=>void}){
  const {message}=App.useApp();
  const {pay,source}=session;
  const blocked=pay.issues.some(i=>i.blocking);
  const download=()=>{
    if(blocked)return;
    try{save(pay.book.export(),downloadNames(pay.month,pay.category).payroll);}
    catch(e){message.error((e as Error).message);}
  };
  return <main className="result-screen enter">
    <div className="result-heading"><div><h1>Resultado da folha</h1><p>{source.name}</p></div>
      <Button icon={<ArrowLeftOutlined/>} onClick={onReset}>Novo processamento</Button></div>
    <div className="result-actions"><Button className="download-button payroll-download" type="dashed" size="small" icon={<DownloadOutlined/>} disabled={blocked} onClick={download}>Baixar folha corrigida (.xlsx)</Button></div>
    {blocked&&<Alert className="result-alert" type="warning" showIcon title="A folha possui pendências." description={pay.issues.filter(i=>i.blocking).map(i=>i.text).join(' ')}/>}
    <Card className="result-card" title={<div className="card-title"><h2>Revisão da folha</h2></div>}>
      <SpreadsheetReview pay={pay.book} paySheets={pay.sheets} measurement={null}/>
    </Card>
  </main>;
}
function ResultScreen({session,onReset}:{session:MeasurementSession;onReset:()=>void}){
  const [reference,setReference]=useState(''),[active,setActive]=useState(0);
  const pay=useMemo(()=>reference?processPayroll(session.source.bytes,session.source.name,reference):session.pay,[reference,session]);
  return <main className="result-screen enter">
    <div className="result-heading"><div><h1>Resultado da conferência</h1><p>{session.source.name}</p></div>
      <Button icon={<ArrowLeftOutlined/>} onClick={onReset}>Novo processamento</Button></div>
    {pay.groups.length>1&&<div className="group-switcher">
      <strong>{pay.groups.length} medições</strong>
      <Segmented value={active} onChange={v=>setActive(Number(v))} options={pay.groups.map((g,i)=>({label:g.label,value:i}))}/>
    </div>}
    {pay.groups.map((group,i)=><GroupResult key={group.key} session={session} pay={pay} group={group}
      active={active===i} onReference={setReference}/>)}
  </main>;
}
function GroupResult({session,pay,group,active,onReference}:{session:MeasurementSession;pay:Payroll;group:PayrollGroup;active:boolean;onReference:(month:string)=>void}){
  const {message}=App.useApp();
  const models=session.models;
  const [modelId,setModelId]=useState(()=>matchModel(group,models));
  const model=models.find(m=>m.id===modelId)||models[0];
  const [details,setDetails]=useState(()=>modelDetails(pay,group,model));
  const [overrides,setOverrides]=useState<Record<string,number>>({});
  const [configOpen,setConfigOpen]=useState<string[]>([]);
  const settingsRef=useRef<HTMLDivElement>(null);
  const groupSheets=useMemo(()=>pay.sheets.filter(s=>group.sheetNames.includes(s.name)),[pay,group]);
  const previousMonth=useRef(pay.month);
  useEffect(()=>{
    const old=previousMonth.current;
    if(old===pay.month)return;
    previousMonth.current=pay.month;
    const before=modelDetails({...pay,month:old},group,model);
    const next=modelDetails(pay,group,model);
    setDetails(d=>({...d,month:next.month,start:next.start,end:next.end,
      number:d.number===before.number?next.number:d.number,
      signature:d.signature.startsWith(old)?next.signature:d.signature}));
  },[pay,group,model]);
  const mapped=useMemo(()=>mapWorkers(group.workers,model.items,overrides),[group,model,overrides]);
  const items=useMemo(()=>aggregate(mapped,model.items),[mapped,model]);
  const unmapped=mapped.filter(w=>w.group===null);
  const conflicts=items.filter((_,i)=>new Set(mapped.filter(w=>w.group===i).map(w=>w.rate)).size>1);
  const keys=[...new Map(mapped.map(w=>[w.key,w])).values()];
  const valid=!!modelId&&!!details.month&&!!details.start&&!!details.end&&details.start<=details.end&&!!details.signature&&!!details.number.trim();
  const prepared=useMemo(()=>{
    if(!valid||unmapped.length||conflicts.length)return {book:null,error:''};
    try{return {book:prepareMeasurement(model.bytes,items,details),error:''};}catch(e){return {book:null,error:(e as Error).message};}
  },[valid,unmapped.length,conflicts.length,model,items,details]);
  const total=items.reduce((s,i)=>s+i.total,0);
  const groupTotal=group.workers.reduce((s,w)=>s+w.hours*w.rate,0);
  const payBlocked=pay.issues.some(i=>i.blocking);
  const canDownload=!!prepared.book&&!payBlocked&&Math.abs(total-groupTotal)<.01;
  const update=(key:keyof Details,value:string)=>{
    if(key==='month'&&value){onReference(value);return;}
    setDetails(d=>({...d,[key]:value}));
  };
  const changeModel=(id:string)=>{
    const next=models.find(m=>m.id===id);
    if(!next)return;
    setModelId(id);setDetails(modelDetails(pay,group,next));setOverrides({});
  };
  const openSettings=()=>{
    setConfigOpen(['config']);
    requestAnimationFrame(()=>settingsRef.current?.scrollIntoView({behavior:'smooth',block:'start'}));
  };
  const download=(kind:'pay'|'measurement')=>{
    if(kind==='pay'&&payBlocked)return;
    if(kind==='measurement'&&(!canDownload||!prepared.book))return;
    try{
      const names=downloadNames(details.month,kind==='pay'?pay.category:group.category,details.number);
      const duplicate=pay.groups.filter(g=>g.category===group.category).length>1;
      const suffix=(group.civil&&group.category!=='Construção Civil'?' - CONSTRUCAO CIVIL':'')+
        (duplicate?(/EMENDA/.test(norm(group.label))?' - EMENDA':group.label===group.category?'':' - '+norm(group.label)):'');
      save(kind==='pay'?pay.book.export():prepared.book!.export(),kind==='pay'?names.payroll:names.measurement.replace('.xlsx',suffix+'.xlsx'));
    }catch(e){message.error((e as Error).message);}
  };
  const picker=(key:'month'|'start'|'end'|'signature',label:string)=><label>{label}
    <DatePicker picker={key==='month'?'month':'date'} format={key==='month'?'MM/YYYY':'DD/MM/YYYY'}
      value={details[key]?dayjs(details[key]):null} onChange={d=>update(key,d?d.format(key==='month'?'YYYY-MM':'YYYY-MM-DD'):'')} allowClear={false} style={{width:'100%'}} />
  </label>;
  return <section className="group-result" hidden={!active}>
    {active&&<>
      <div className="result-actions"><Button className="download-button payroll-download" type="dashed" size="small" icon={<DownloadOutlined/>} disabled={payBlocked} onClick={()=>download('pay')}>Baixar folha corrigida (.xlsx)</Button>
        <Button className="download-button measurement-download" type="dashed" size="small" icon={<DownloadOutlined/>} disabled={!canDownload} onClick={()=>download('measurement')}>Baixar medição · {group.label}</Button></div>
      {!canDownload&&<Alert className="result-alert" type="warning" showIcon title={!modelId?'Selecione o modelo desta medição.':unmapped.length?'Há serviços sem vínculo. Revise os vínculos para gerar a medição.':conflicts.length?'Há tarifas diferentes no mesmo serviço. Revise os vínculos.':prepared.error||'Revise os dados e as pendências da folha.'}
        action={<Button size="small" onClick={openSettings}>Revisar</Button>}/>}
      <Card className="result-card" title={<div className="card-title"><h2>Revisão da planilha</h2></div>}>
        <SpreadsheetReview pay={groupSheets[0]?.book||pay.book} paySheets={groupSheets} measurement={prepared.book}/>
      </Card>
      <div ref={settingsRef}><Collapse className="settings-collapse" activeKey={configOpen} onChange={v=>setConfigOpen(Array.isArray(v)?v:[v])} items={[{
        key:'config',label:'Dados da medição e vínculos',children:<>
          <div className="form-grid">
            {(models.length>1||pay.groups.length>1)&&<label className="wide">Modelo da medição
              <Select value={modelId||undefined} placeholder="Selecione o modelo correspondente"
                options={models.map(m=>({value:m.id,label:m.name}))} onChange={changeModel} popupMatchSelectWidth={false}
                classNames={{popup:{root:'adjustment-dropdown'}}}/>
            </label>}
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
        </>
      }]}/></div>
    </>}
  </section>;
}
function DashboardContent(){
  const [session,setSession]=useState<Session|null>(null);
  useReloadConfirmation(!!session);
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
