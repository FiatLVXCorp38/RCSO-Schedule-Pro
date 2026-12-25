import React, { useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import { CalendarDays, ClipboardList, FileUp, Printer, ArrowUpDown, Search, Shield, Users, FileSpreadsheet, Settings2, Plus, Trash2, Download, AlertTriangle } from 'lucide-react';

const MASTER_POSTS = [
 ['Lieutenant','Yes',3,[1,1,1]],['Administrative Sergeant','No',3,[0,1,0]],['Intake Sergeant','Yes',3,[1,1,0]],['ABF Sergeant','Yes',2,[1,1,1]],['CDE Sergeant','Yes',3,[1,1,1]],['Alpha Control','Yes',3,[1,1,0]],['Alpha Pod','Yes',3,[1,1,1]],['Bravo Control','Yes',3,[1,1,0]],
 ['Bravo Pod','Yes',3,[1,1,1]],['Charlie Control','Yes',3,[1,1,0]],['Charlie Pod','Yes',3,[1,1,1]],['Delta Control','Yes',3,[1,1,0]],['Delta Pod','Yes',3,[1,1,1]],['Echo Pod','Yes',3,[1,1,1]],['D/E Isolation','No',3,[0,0,0]],['F Control','Yes',3,[1,1,0]],
 ['F Pod','Yes',3,[1,1,1]],['Fsuicide','No',3,[0,0,0]],['Fprecautionary','No',3,[0,0,0]],['ABF Rover','Yes',3,[1,1,0]],['CDE Rover','Yes',3,[1,1,1]],['Visiting Security','No',3,[1,0,0]],['Visiting Waiting','Yes',3,[1,0,0]],['Visiting Booth','Yes',3,[1,0,0]],
 ['Visiting Strip','Yes',3,[1,0,0]],['Central Computer','Yes',3,[1,1,1]],['Central Panel','No',3,[1,1,0]],['Intake Desk','Yes',3,[1,1,1]],['Admissions','Yes',3,[1,1,1]],['Processing','Yes',3,[1,1,0]],['Intake Housing','Yes',3,[1,1,1]],['Suicide Watch','No',3,[0,0,0]],
 ['Precautionary Watch','No',3,[0,0,0]],['Programs','Yes',3,[1,1,0]],['Medical','Yes',3,[1,1,1]],['Food Service','Yes',3,[1,1,1]],['Inside Work','Yes',3,[1,1,0]],['Time Square','Yes',3,[1,1,0]],['Front Desk','Yes',3,[1,1,0]],['Court House','Yes',3,[1,0,0]],
 ['Community Service','Yes',3,[1,0,0]],['Hospital','No',3,[0,0,0]],['Computers','Yes',3,[1,0,0]],['K-9','No',3,[0,0,0]],['Security Watch','No',3,[0,0,0]],['Hallway','No',3,[0,0,0]],['Extra','No',3,[0,0,0]],['Training','No',3,[0,0,0]]
].map((p,i)=>({id:i+1,name:p[0],mandatory:p[1]==='Yes',max:p[2],shifts:p[3]}));
const POSITIONS = MASTER_POSTS.map((p,i)=>({...p, gridRow:Math.floor(i/8), gridCol:i%8}));
const STORAGE_KEY='rcso-schedule-pro-v01';
const emptyState={assignments:[],volunteers:[],ordered:[],preplanned:[],date:new Date().toISOString().slice(0,10),shift:'3x11',deficiency:'',headCountNotes:{},supervisor:'',printTime:''};
function loadState(){try{return {...emptyState,...JSON.parse(localStorage.getItem(STORAGE_KEY)||'{}')};}catch{return emptyState;}}
function norm(s){return String(s??'').toLowerCase().replace(/[^a-z0-9]/g,'');}
function parseRows(file, onDone, onError){
 const reader=new FileReader();
 reader.onload=e=>{
  try{
   const isCsv=file.name.toLowerCase().endsWith('.csv');
   const wb=XLSX.read(e.target.result,{type:isCsv?'string':'array'});
   const sheetName=wb.SheetNames.find(n=>norm(n)==='pastereport')||wb.SheetNames[0];
   if(!sheetName) throw new Error('No worksheet found in this report.');
   const rows=XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{defval:'',raw:false});
   onDone(rows);
  }catch(err){onError(err.message||'Could not read the report.');}
 };
 reader.onerror=()=>onError('Could not read that file.');
 if(file.name.toLowerCase().endsWith('.csv')) reader.readAsText(file);
 else reader.readAsArrayBuffer(file);
}
function parseOvertimeFile(file, kind, date, shift, onDone, onError){const reader=new FileReader();reader.onload=e=>{try{const wb=XLSX.read(e.target.result,{type:file.name.toLowerCase().endsWith('.csv')?'string':'array'});const sheetName=wb.SheetNames.find(n=>norm(n)==='overtimeworksheet');let records=[];if(sheetName){const rows=XLSX.utils.sheet_to_json(wb.Sheets[sheetName],{header:1,defval:''});for(let i=5;i<rows.length;i++){const r=rows[i]||[];const name=String(r[kind==='volunteers'?4:8]||'').trim();if(!name)continue;records.push({id:crypto.randomUUID(),name,date,shift,post:'',credit:r[kind==='volunteers'?5:9]||'',hours:8,status:String(r[kind==='volunteers'?6:10]||'Pending').trim()||'Pending',notes:''});}}else{const rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''});records=rows.map(r=>({id:crypto.randomUUID(),name:String(pick(r,['officer','employee','name','staff'])).trim(),date:String(pick(r,['date'])).trim()||date,shift:String(pick(r,['shift'])).trim()||shift,post:String(pick(r,['post','assignment'])).trim(),credit:Number(pick(r,['credit','creditnumber','creditno']))||'',hours:Number(pick(r,['hours','hour']))||8,status:String(pick(r,['status','acceptdecline','accepted','response'])).trim()||'Pending',notes:String(pick(r,['notes','reason'])).trim()})).filter(x=>x.name);}onDone(records);}catch(err){onError(err.message)}};reader.onerror=()=>onError('Could not read that file.');if(file.name.toLowerCase().endsWith('.csv'))reader.readAsText(file);else reader.readAsArrayBuffer(file);}
function pick(row, candidates){
 const keys=Object.keys(row);
 const wanted=candidates.map(norm);
 const key=keys.find(k=>wanted.includes(norm(k)));
 return key?row[key]:'';
}
function cleanOfficerName(value){
 return String(value??'').trim().replace(/\s+(OFF|LT|SGT|ADSGT)$/i,'').trim();
}
function SortHeader({label,field,sort,onSort}){return <th><button className="sorthead" onClick={()=>onSort(field)}>{label}<ArrowUpDown size={13}/>{sort.field===field&&<small>{sort.dir==='asc'?'↑':'↓'}</small>}</button></th>}
function App(){
 const [data,setData]=useState(loadState);const [tab,setTab]=useState('schedule');const [notice,setNotice]=useState('');const [query,setQuery]=useState('');const [statusFilter,setStatusFilter]=useState('All');const [shiftFilter,setShiftFilter]=useState('All');const [sortVol,setSortVol]=useState({field:'credit',dir:'asc'});const [sortOrd,setSortOrd]=useState({field:'credit',dir:'asc'});const [newOvertime,setNewOvertime]=useState({name:'',date:'',shift:'3x11',post:'',credit:'',hours:'8',status:'Pending',notes:''});const fileRef=useRef(null);const volunteerRef=useRef(null);const orderedRef=useRef(null);const [importPreview,setImportPreview]=useState([]);
 const update=(patch)=>setData(prev=>{const next={...prev,...patch};localStorage.setItem(STORAGE_KEY,JSON.stringify(next));return next;});
 const assignmentByPost=useMemo(()=>{const m={};for(const a of data.assignments){if(!m[a.post])m[a.post]=[];if(a.officer)m[a.post].push(a.officer);}return m;},[data.assignments]);
 const currentShiftIndex={'7x3':0,'3x11':1,'11x7':2}[data.shift]??1;
 const emptyPosts=POSITIONS.filter(p=>p.shifts[currentShiftIndex]&&p.mandatory&&!(assignmentByPost[p.name]||[]).length);
 const sortRows=(rows,sort)=>[...rows].sort((a,b)=>{let x=a[sort.field]??'',y=b[sort.field]??'';if(sort.field==='credit'||sort.field==='hours'){x=Number(x)||0;y=Number(y)||0;}else{x=String(x).toLowerCase();y=String(y).toLowerCase();}return (x>y?1:x<y?-1:0)*(sort.dir==='asc'?1:-1)});
 const toggleSort=(setter,sort,field)=>setter({field,dir:sort.field===field&&sort.dir==='asc'?'desc':'asc'});
 const filtered=(rows)=>rows.filter(r=>(!query||`${r.name} ${r.post} ${r.notes} ${r.credit}`.toLowerCase().includes(query.toLowerCase()))&&(statusFilter==='All'||r.status===statusFilter)&&(shiftFilter==='All'||r.shift===shiftFilter));
 const volunteers=sortRows(filtered(data.volunteers),sortVol),ordered=sortRows(filtered(data.ordered),sortOrd);
 const importFile=(file)=>{
  if(!file)return;
  parseRows(file,rows=>{
   const mapped=rows.map(r=>({
    post:String(pick(r,['post','assignment','position','job'])).trim(),
    officer:cleanOfficerName(pick(r,['officer','employee','name','staff','emp name','employee name']))
   })).filter(r=>r.post&&r.officer&&!['volunteer'].includes(norm(r.post)));
   const volunteerRows=rows.filter(r=>norm(pick(r,['job','post','assignment']))==='volunteer'&&cleanOfficerName(pick(r,['emp name','employee name','officer','employee','name','staff'])));
   setImportPreview(mapped);
   setNotice(`Report read: ${mapped.length} assigned officers${volunteerRows.length?`; ${volunteerRows.length} Volunteer roster entries were not assigned to a post`:''}. Review the post matches below.`);
  },err=>setNotice(`Import error: ${err}`));
 };
 const applyImport=()=>{
  const valid=importPreview.filter(r=>POSITIONS.some(p=>norm(p.name)===norm(r.post)));
  const unknown=importPreview.length-valid.length;
  update({assignments:valid.map(r=>({post:POSITIONS.find(p=>norm(p.name)===norm(r.post)).name,officer:r.officer}))});
  setNotice(`Imported ${valid.length} assignments into the matching posts${unknown?`; ${unknown} rows had post names not found in the Master Post Map`:''}.`);
  setImportPreview([]);
 };
 const addOT=(kind)=>{if(!newOvertime.name.trim()){setNotice('Enter an officer name first.');return;}const record={...newOvertime,id:crypto.randomUUID(),date:newOvertime.date||data.date,credit:newOvertime.credit===''?'':Number(newOvertime.credit),hours:Number(newOvertime.hours)||0};update({[kind]:[...data[kind],record]});setNewOvertime({...newOvertime,name:'',post:'',credit:'',notes:''});setNotice(`${kind==='volunteers'?'Volunteer':'Ordered'} overtime entry added.`);};
 const print=()=>window.print();
 const exportBackup=()=>{const blob=new Blob([JSON.stringify(data,null,2)],{type:'application/json'});const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=`RCSO-Schedule-Pro-backup-${data.date}.json`;a.click();URL.revokeObjectURL(a.href);};
 const importOvertime=(file,kind)=>{if(!file)return;parseOvertimeFile(file,kind,data.date,data.shift,records=>{update({[kind]:[...data[kind],...records]});setNotice(`Imported ${records.length} ${kind==='ordered'?'ordered':'volunteer'} overtime records.`);},err=>setNotice(`Import error: ${err}`));};
 const Nav=()=> <aside className="sidebar"><div className="brand"><div className="brandmark">LVX</div><div><b>RCSO</b><span>SCHEDULE PRO</span></div></div><div className="navlabel">OPERATIONS</div>{[['schedule',CalendarDays,'Daily Schedule'],['overtime',ClipboardList,'Overtime'],['imports',FileUp,'Import Reports'],['posts',Settings2,'Master Post Map']].map(([id,Icon,label])=><button key={id} className={`navitem ${tab.startsWith(id)?'active':''}`} onClick={()=>setTab(id)}><Icon size={17}/>{label}</button>)}<div className="sidefoot"><Shield size={15}/> Local prototype · v0.1</div></aside>;
 return <div className="app"><Nav/><main className="main"><header className="topbar"><div><div className="eyebrow">CORRECTIONS OPERATIONS</div><h1>{tab==='schedule'?'Daily Schedule':tab.startsWith('overtime')?'Overtime Management':tab==='imports'?'Report Import Center':'Master Post Map'}</h1></div><div className="topactions"><button className="btn secondary" onClick={exportBackup}><Download size={15}/> Backup data</button><button className="btn primary" onClick={print}><Printer size={15}/> Print current view</button></div></header>
 {notice&&<div className="notice" onClick={()=>setNotice('')}>{notice}<button aria-label="Dismiss">×</button></div>}
 {tab==='schedule'&&<>
  <section className="toolbar"><div className="field"><label>Schedule date</label><input type="date" value={data.date} onChange={e=>update({date:e.target.value})}/></div><div className="field"><label>Shift</label><select value={data.shift} onChange={e=>update({shift:e.target.value})}><option>7x3</option><option>3x11</option><option>11x7</option></select></div><div className="metric"><span>Assigned officers</span><b>{data.assignments.length}</b></div><div className="metric warning"><span>Mandatory vacancies</span><b>{emptyPosts.length}</b></div><div className="toolbar-spacer"/><button className="btn secondary" onClick={()=>setTab('imports')}><FileUp size={15}/> Import report</button><button className="btn primary" onClick={print}><Printer size={15}/> Print schedule</button></section>
  <section className="panel schedule-panel"><div className="panelhead"><div><h2>Assignment Report</h2><p>{new Date(data.date+'T12:00:00').toLocaleDateString(undefined,{weekday:'long',year:'numeric',month:'long',day:'numeric'})} · {data.shift}</p></div><span className="livepill">Working copy</span></div>
   <div className="schedule-grid">{POSITIONS.map(post=>{const people=assignmentByPost[post.name]||[];const required=post.shifts[currentShiftIndex]&&post.mandatory;return <div className={`postcell ${required&&!people.length?'vacant':''}`} key={post.id}><div className="postname">{post.name}</div><div className="officers">{people.length?people.map((name,i)=><div className="officer" key={i}>{name}</div>):<div className="emptyhint">{required?'VACANT':''}</div>}</div></div>})}</div>
   <div className="schedule-footer">
    <div className="vacancybox"><b>Empty Posts: {emptyPosts.length}</b><span>{emptyPosts.map(p=>p.name).join(' · ')||'None'}</span></div>
    <div className="bottom-notes">
     <div className="deficiency"><label>Record of Deficiency</label><textarea value={data.deficiency} onChange={e=>update({deficiency:e.target.value})} placeholder="Staffing deficiencies / notes..."/></div>
     <div className="headcount"><label>Head Count</label><div className="headcount-list">
      {[['Control Rooms',['Alpha Control','Bravo Control','Charlie Control','F Control']],['Central Computer',['Central Computer']],['Delta Pod',['Delta Pod']],['Echo Pod',['Echo Pod']],['Intake Housing',['Intake Housing']]].map(([group,posts])=>{
       const people=posts.flatMap(post=>(assignmentByPost[post]||[]).map(name=>({post,name}))).filter((v,i,a)=>a.findIndex(x=>x.name===v.name&&x.post===v.post)===i);
       return <div className="headcount-group" key={group}><b>{group}</b>{people.length?people.map(person=>{const key=`${person.post}::${person.name}`;return <div className="headcount-person" key={key}><span>{person.name}</span><input aria-label={`Head count note for ${person.name} at ${person.post}`} value={data.headCountNotes?.[key]||''} onChange={e=>update({headCountNotes:{...data.headCountNotes,[key]:e.target.value}})} placeholder="Notes"/></div>}):<div className="headcount-empty">No officer assigned</div>}</div>;
      })}
     </div></div>
    </div>
    <div className="signrow"><div><label>Date / Time</label><input type="text" value={data.printTime} onChange={e=>update({printTime:e.target.value})} placeholder="Enter time"/></div><div><label>Supervisor Signature</label><input type="text" value={data.supervisor} onChange={e=>update({supervisor:e.target.value})} placeholder="Supervisor name"/></div></div>
   </div>
  </section>
 </>}
 {tab==='overtime'&&<>
  <section className="toolbar"><div className="field"><label>Search</label><div className="searchbox"><Search size={15}/><input value={query} onChange={e=>setQuery(e.target.value)} placeholder="Officer, post, credit..."/></div></div><div className="field"><label>Status</label><select value={statusFilter} onChange={e=>setStatusFilter(e.target.value)}><option>All</option><option>Pending</option><option>Accepted</option><option>Declined</option><option>Split</option><option>Gave Away</option></select></div><div className="field"><label>Shift</label><select value={shiftFilter} onChange={e=>setShiftFilter(e.target.value)}><option>All</option><option>7x3</option><option>3x11</option><option>11x7</option></select></div><div className="toolbar-spacer"/><button className="btn secondary" onClick={()=>volunteerRef.current?.click()}><FileUp size={15}/> Import volunteers</button><input ref={volunteerRef} type="file" accept=".xlsx,.xls,.xlsm,.csv" hidden onChange={e=>{importOvertime(e.target.files?.[0],'volunteers');e.target.value='';}}/><button className="btn secondary" onClick={()=>orderedRef.current?.click()}><FileUp size={15}/> Import ordered</button><input ref={orderedRef} type="file" accept=".xlsx,.xls,.xlsm,.csv" hidden onChange={e=>{importOvertime(e.target.files?.[0],'ordered');e.target.value='';}}/><button className="btn primary" onClick={print}><Printer size={15}/> Print OT</button></section>
  <div className="ot-summary"><div className="metric"><span>Volunteer entries</span><b>{data.volunteers.length}</b></div><div className="metric"><span>Ordered entries</span><b>{data.ordered.length}</b></div><div className="metric"><span>Volunteer hours</span><b>{data.volunteers.reduce((s,r)=>s+(Number(r.hours)||0),0)}</b></div><div className="metric"><span>Ordered hours</span><b>{data.ordered.reduce((s,r)=>s+(Number(r.hours)||0),0)}</b></div></div>
  <OTTable title="Volunteer Overtime" kind="volunteers" rows={volunteers} sort={sortVol} onSort={f=>toggleSort(setSortVol,sortVol,f)} update={update} data={data}/>
  <OTTable title="Ordered Overtime" kind="ordered" rows={ordered} sort={sortOrd} onSort={f=>toggleSort(setSortOrd,sortOrd,f)} update={update} data={data}/>
  <section className="panel addpanel"><h3><Plus size={17}/> Add overtime record</h3><div className="formgrid"><Field label="Officer"><input value={newOvertime.name} onChange={e=>setNewOvertime({...newOvertime,name:e.target.value})} placeholder="Officer name"/></Field><Field label="Date"><input type="date" value={newOvertime.date||data.date} onChange={e=>setNewOvertime({...newOvertime,date:e.target.value})}/></Field><Field label="Shift"><select value={newOvertime.shift} onChange={e=>setNewOvertime({...newOvertime,shift:e.target.value})}><option>7x3</option><option>3x11</option><option>11x7</option></select></Field><Field label="Post"><input value={newOvertime.post} onChange={e=>setNewOvertime({...newOvertime,post:e.target.value})} placeholder="Post"/></Field><Field label="Credit #"><input type="number" value={newOvertime.credit} onChange={e=>setNewOvertime({...newOvertime,credit:e.target.value})}/></Field><Field label="Hours"><input type="number" value={newOvertime.hours} onChange={e=>setNewOvertime({...newOvertime,hours:e.target.value})}/></Field><Field label="Status"><select value={newOvertime.status} onChange={e=>setNewOvertime({...newOvertime,status:e.target.value})}><option>Pending</option><option>Accepted</option><option>Declined</option><option>Split</option><option>Gave Away</option></select></Field><Field label="Notes"><input value={newOvertime.notes} onChange={e=>setNewOvertime({...newOvertime,notes:e.target.value})} placeholder="Optional notes"/></Field></div><div className="formactions"><button className="btn secondary" onClick={()=>addOT('volunteers')}>Add volunteer</button><button className="btn primary" onClick={()=>addOT('ordered')}>Add ordered overtime</button></div></section>
 </>}
 {tab==='imports'&&<section className="panel importpanel"><div className="panelhead"><div><h2>Import staffing and overtime reports</h2><p>Accepts Excel workbooks and CSV files. The staffing import reads Job / Emp Name columns (including Assignment Reports) and matches each Job to the Master Post Map.</p></div><FileSpreadsheet size={28}/></div><div className="dropzone" onClick={()=>fileRef.current?.click()}><FileUp size={28}/><b>Choose an Excel or CSV report</b><span>Import a report from your existing workflow</span><input ref={fileRef} type="file" accept=".xlsx,.xls,.xlsm,.csv" onChange={e=>importFile(e.target.files?.[0])}/></div>{importPreview.length>0&&<><div className="previewhead"><b>Import preview · {importPreview.length} rows</b><button className="btn primary" onClick={applyImport}>Apply assignments</button></div><div className="tablewrap"><table><thead><tr><th>Post</th><th>Officer</th><th>Match</th></tr></thead><tbody>{importPreview.slice(0,50).map((r,i)=><tr key={i}><td>{r.post}</td><td>{r.officer}</td><td>{POSITIONS.some(p=>norm(p.name)===norm(r.post))?<span className="match">Matched</span>:<span className="nomatch">Unrecognized post</span>}</td></tr>)}</tbody></table></div></>}<div className="importnote"><AlertTriangle size={16}/> Imported assignments replace the current working schedule after you select “Apply assignments.” Export a backup before replacing data you need to keep.</div><h3>Overtime imports</h3><p className="muted">From the Overtime tab, import volunteer or ordered entries separately. Existing Excel workbooks with an OvertimeWorksheet tab are read from the matching Volunteer or Ordered columns. CSV files can use Officer, Date, Shift, Post, Credit #, Hours, Status, and Notes headings.</p></section>}
 {tab==='posts'&&<section className="panel"><div className="panelhead"><div><h2>Master Post Map</h2><p>Configuration based on the workbook's 48 post definitions.</p></div><Settings2 size={24}/></div><div className="tablewrap"><table><thead><tr><th>Post</th><th>Mandatory</th><th>Maximum officers</th><th>7x3</th><th>3x11</th><th>11x7</th></tr></thead><tbody>{POSITIONS.map(p=><tr key={p.id}><td>{p.name}</td><td>{p.mandatory?'Yes':'No'}</td><td>{p.max}</td>{p.shifts.map((v,i)=><td key={i}>{v?'Yes':'No'}</td>)}</tr>)}</tbody></table></div><p className="importnote"><AlertTriangle size={16}/> Post rules are loaded from the supplied workbook for the prototype. Editing these rules will be added after the print and import workflows are verified.</p></section>}
 </main></div>;
}
function Field({label,children}){return <label className="field"><span>{label}</span>{children}</label>}
function OTTable({title,kind,rows,sort,onSort,update,data}){const isVol=kind==='volunteers';const remove=id=>update({[kind]:data[kind].filter(r=>r.id!==id)});return <section className="panel otpanel"><div className="panelhead"><div><h2>{title}</h2><p>{rows.length} records · Click any column heading to sort</p></div><span className="countpill">{rows.length}</span></div><div className="tablewrap"><table><thead><tr><SortHeader label="Officer" field="name" sort={sort} onSort={onSort}/><SortHeader label="Date" field="date" sort={sort} onSort={onSort}/><SortHeader label="Shift" field="shift" sort={sort} onSort={onSort}/><SortHeader label="Post" field="post" sort={sort} onSort={onSort}/><SortHeader label="Credit #" field="credit" sort={sort} onSort={onSort}/><SortHeader label="Hours" field="hours" sort={sort} onSort={onSort}/><SortHeader label="Status" field="status" sort={sort} onSort={onSort}/><th>Notes</th><th></th></tr></thead><tbody>{rows.length?rows.map(r=><tr key={r.id}><td className="namecell">{r.name}</td><td>{r.date}</td><td>{r.shift}</td><td>{r.post}</td><td>{r.credit}</td><td>{r.hours}</td><td><select className="statusselect" value={r.status} onChange={e=>update({[kind]:data[kind].map(x=>x.id===r.id?{...x,status:e.target.value}:x)})}><option>Pending</option><option>Accepted</option><option>Declined</option><option>Split</option><option>Gave Away</option></select></td><td>{r.notes}</td><td><button className="iconbtn" title="Remove record" onClick={()=>remove(r.id)}><Trash2 size={14}/></button></td></tr>):<tr><td colSpan="9" className="emptytable">No records yet. Add an entry below or import an overtime report.</td></tr>}</tbody></table></div></section>}

export default App;