function setup(){
 const p=PropertiesService.getScriptProperties();
 if(!p.getProperty('TOKEN'))p.setProperty('TOKEN',Utilities.getUuid());
 const ss=SpreadsheetApp.getActiveSpreadsheet();
 p.setProperty('SHEET_ID',ss.getId());
 ss.setSpreadsheetTimeZone('Asia/Kolkata');
 const tabs={'Completed Sets':['Date','Time','Set ID','Product','Books','Status','Device','Event ID'],'Scan Errors':['Date','Time','Barcode','Reason','Device','Event ID','Grade'],'Daily Summary':['Date','Completed Sets','Books','Errors'],'Grade Summary':['Date','Grade','Completed Sets','Books','Errors']};
 Object.keys(tabs).forEach(n=>{let s=ss.getSheetByName(n)||ss.insertSheet(n);if(!s.getLastRow())s.appendRow(tabs[n]);if(n==='Scan Errors')s.getRange(1,7).setValue('Grade');if(n==='Completed Sets')s.getRange(1,8).setValue('Event ID');s.setFrozenRows(1);});
 Logger.log('Sync token: '+p.getProperty('TOKEN'));
}
function doPost(e){
 const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
 const lock=LockService.getScriptLock();
 try{
 const j=JSON.parse(e.postData.contents),p=PropertiesService.getScriptProperties();
 if(!p.getProperty('TOKEN')||j.token!==p.getProperty('TOKEN')||! /^[a-f0-9-]{36}$/.test(j.id)||!['complete','error'].includes(j.type))return out({ok:false});
 const grade=j.grade===undefined?4:Number(j.grade);if(![3,4,5].includes(grade))return out({ok:false});
 lock.waitLock(20000);
 const ss=SpreadsheetApp.openById(p.getProperty('SHEET_ID')),complete=j.type==='complete',s=ss.getSheetByName(complete?'Completed Sets':'Scan Errors'),col=complete?8:6;
 const d=new Date(Number(j.timestamp)),day=Utilities.formatDate(d,'Asia/Kolkata','yyyy-MM-dd'),time=Utilities.formatDate(d,'Asia/Kolkata','HH:mm:ss');
 if(s.getLastRow()<2||!s.getRange(2,col,s.getLastRow()-1,1).createTextFinder(j.id).matchEntireCell(true).findNext()){
 const safe=v=>String(v||'').replace(/^[=+@-]/,"'$&");
 s.appendRow(complete?[day,time,Number(j.set),'Amplify G'+grade+' EVS',7,'Complete','L2s_PRO',j.id]:[day,time,safe(j.barcode),safe(j.reason),'L2s_PRO',j.id,grade]);
 }
 const summary=ss.getSheetByName('Daily Summary'),counts={};
 ['Completed Sets','Scan Errors'].forEach((n,i)=>{const sh=ss.getSheetByName(n);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,1).getValues().forEach(([v])=>{const k=v instanceof Date?Utilities.formatDate(v,'Asia/Kolkata','yyyy-MM-dd'):String(v);if(!counts[k])counts[k]=[0,0];counts[k][i]++;});});
 if(summary.getLastRow()>1)summary.getRange(2,1,summary.getLastRow()-1,4).clearContent();
 const rows=Object.keys(counts).sort().map(k=>[k,counts[k][0],counts[k][0]*7,counts[k][1]]);
 if(rows.length)summary.getRange(2,1,rows.length,4).setValues(rows);
 const gs=ss.getSheetByName('Grade Summary'),gc={};
 ['Completed Sets','Scan Errors'].forEach((n,i)=>{const sh=ss.getSheetByName(n);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,i===0?8:7).getValues().forEach(row=>{const v=row[0];const k=v instanceof Date?Utilities.formatDate(v,'Asia/Kolkata','yyyy-MM-dd'):String(v);const g=i===0?(String(row[3]).includes('G3')?3:String(row[3]).includes('G5')?5:4):([3,5].includes(Number(row[6]))?Number(row[6]):4);const id=k+'|'+g;if(!gc[id])gc[id]=[k,g,0,0];gc[id][2+i]++;});});
 if(gs.getLastRow()>1)gs.getRange(2,1,gs.getLastRow()-1,5).clearContent();
 const gr=Object.keys(gc).sort().map(k=>{const [d,g,c,e]=gc[k];return [d,g,c,c*7,e];});if(gr.length)gs.getRange(2,1,gr.length,5).setValues(gr);
 return out({ok:true});
 }catch(err){return out({ok:false});}finally{if(lock.hasLock())lock.releaseLock();}
}