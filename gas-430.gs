const KEY='PMR430_SHEET_ID';
function setup(){
 const ss=SpreadsheetApp.create('視覚探索課題・筋弛緩法実験 430試行版');
 PropertiesService.getScriptProperties().setProperty(KEY,ss.getId());
 ss.getSheets()[0].setName('Participants');
 ['Trials','Events','Summary'].forEach(n=>ss.insertSheet(n));
 Logger.log(ss.getUrl());
}
function doPost(e){
 const lock=LockService.getScriptLock();lock.waitLock(30000);
 try{
 const s=JSON.parse(e.postData.contents).session;
 if(!s||s.version!=='0.2.0'||!s.id)throw Error('Invalid version');
 const ss=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty(KEY));
 const r=s.results||[], ev=s.events||[];
 const mins=(a,b)=>a&&b?(Date.parse(b)-Date.parse(a))/60000:'';
 const span=a=>a.length?mins(a[0].startedAt,a[a.length-1].endedAt):'';
 const phase=p=>r.filter(t=>t.phase===p);
 const participant={ID:s.id,Mode:s.mode,Completed:s.completed,Target:s.targetShape,BaseColor:s.baseColor,Started:s.startedAt,Finished:s.finishedAt,TotalMinutes:mins(s.startedAt,s.finishedAt),PracticeMinutes:span(phase('practice')),PreMinutes:span(phase('pre')),PMRMinutes:mins(s.pmrStart,s.pmrEnd),PostMinutes:span(phase('post')),Trials:r.length,Reloads:s.reloaded,TabLeaves:s.tabLeaveCount};
 function metrics(a){
 const q=a.filter(t=>t.type==='search'), valid=q.filter(t=>t.accuracy===1&&t.rtMs>=200&&t.rtMs<=1500), p=a.filter(t=>t.type==='probe'&&t.singleton);
 const avg=x=>x.length?x.reduce((u,v)=>u+v,0)/x.length:'';
 const rt=x=>avg(x.map(t=>t.rtMs)), present=valid.filter(t=>t.singleton), absent=valid.filter(t=>!t.singleton), rp=rt(present),ra=rt(absent);
 const target=avg(p.map(t=>100*Number(t.probeHitByPosition[t.targetIndex]))),single=avg(p.map(t=>100*Number(t.probeHitByPosition[t.singletonIndex]))),other=avg(p.flatMap(t=>t.probeHitByPosition.filter((v,i)=>i!==t.targetIndex&&i!==t.singletonIndex).map(v=>100*Number(v))));
 return {Accuracy:avg(q.map(t=>100*t.accuracy)),RT:rt(valid),RT_Present:rp,RT_Absent:ra,Interference:rp===''||ra===''?'':rp-ra,Target:target,NonSingleton:other,Singleton:single,Suppression:other===''||single===''?'':other-single,SearchN:q.length,RT_N:valid.length,RT_Present_N:present.length,RT_Absent_N:absent.length,ProbePresentN:p.length};
 }
 const summary={ID:s.id,Mode:s.mode,Completed:s.completed,TargetShape:s.targetShape};
 const groups={Pre:phase('pre'),Post:phase('post'),Pre1:phase('pre').filter(t=>t.block===1),Pre2:phase('pre').filter(t=>t.block===2),Post1:phase('post').filter(t=>t.block===1),Post2:phase('post').filter(t=>t.block===2)};
 const m=Object.fromEntries(Object.entries(groups).map(([k,v])=>[k,metrics(v)]));
 Object.keys(m.Pre).forEach(k=>Object.keys(m).forEach(g=>summary[g+'_'+k]=m[g][k]));
 function write(name,rows){
 if(!rows.length)return;
 const sh=ss.getSheetByName(name), incoming=[...new Set(rows.flatMap(row=>Object.keys(row)))];
 const keys=sh.getLastRow()?sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0]:[];
 incoming.forEach(k=>{if(!keys.includes(k))keys.push(k);});
 if(sh.getMaxColumns()<keys.length)sh.insertColumnsAfter(sh.getMaxColumns(),keys.length-sh.getMaxColumns());
 sh.getRange(1,1,1,keys.length).setValues([keys]);sh.setFrozenRows(1);
 const n=sh.getLastRow();if(n>1){const ids=sh.getRange(2,1,n-1,1).getValues();for(let i=ids.length-1;i>=0;i--)if(ids[i][0]===s.id)sh.deleteRow(i+2);}
 const values=rows.map(row=>keys.map(k=>{const v=row[k];return v==null?'':typeof v==='object'?JSON.stringify(v):v;}));
 const end=sh.getLastRow()+values.length;if(sh.getMaxRows()<end)sh.insertRowsAfter(sh.getMaxRows(),end-sh.getMaxRows());
 sh.getRange(sh.getLastRow()+1,1,values.length,keys.length).setValues(values);
 }
 write('Participants',[participant]);write('Trials',r.map(t=>({ID:s.id,...t,ProbeHitTop:t.probeHitByPosition?.[0],ProbeHitRight:t.probeHitByPosition?.[1],ProbeHitBottom:t.probeHitByPosition?.[2],ProbeHitLeft:t.probeHitByPosition?.[3],ProbeTargetHit:t.probeHitByPosition?.[t.targetIndex],ProbeSingletonCorrect:t.singleton?t.probeHitByPosition?.[t.singletonIndex]:null,ProbeNonSingletonCorrect:t.type==='probe'&&t.singleton?t.probeHitByPosition.filter((v,i)=>v&&i!==t.targetIndex&&i!==t.singletonIndex).length:null,ProbeFalseAlarmCount:t.probeFalseAlarms})));write('Events',ev.map(t=>({ID:s.id,event_id:t.event_id,kind:t.kind,at:t.at,details:t})));write('Summary',[summary]);
 return ContentService.createTextOutput('OK');
 }finally{lock.releaseLock();}
}
