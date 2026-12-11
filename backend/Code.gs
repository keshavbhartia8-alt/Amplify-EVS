function setup(){
 const p=PropertiesService.getScriptProperties();
 if(!p.getProperty('TOKEN'))p.setProperty('TOKEN',Utilities.getUuid());
 const ss=SpreadsheetApp.getActiveSpreadsheet();
 p.setProperty('SHEET_ID',ss.getId());
 ss.setSpreadsheetTimeZone('Asia/Kolkata');
 const tabs={'Completed Sets':['Date','Time','Set ID','Product','Books','Status','Device','Event ID'],'Scan Errors':['Date','Time','Barcode','Reason','Device','Event ID','Grade','Series','Product'],'Daily Summary':['Date','Completed Sets','Books','Errors'],'Grade Summary':['Date','Grade','Completed Sets','Books','Errors']};
 Object.keys(tabs).forEach(n=>{let s=ss.getSheetByName(n)||ss.insertSheet(n);if(!s.getLastRow())s.appendRow(tabs[n]);if(n==='Scan Errors')s.getRange(1,7,1,3).setValues([['Grade','Series','Product']]);if(n==='Completed Sets')s.getRange(1,8).setValue('Event ID');s.setFrozenRows(1);});
 wrapTab(ss);
 const master=ss.getSheetByName('SKU Master')||ss.insertSheet('SKU Master');
 if(!master.getLastRow()){master.appendRow(['Series','Grade','Product','Barcode','Active']);const rows=[];[3,4,5].forEach(g=>['AMPG'+g+'ENCBCB13525051','AMPG'+g+'ENCBGR13525051','AMPG'+g+'MACBCB13525051','AW0'+g+'GKCBMB13525051','TK0'+g+'HXCBMB13525051','AMP0'+g+'EVSGENBBOX13525051','AMPG'+g+'EVCBCB13525051'].forEach(c=>rows.push(['Amplify',g,'EVS',c,'Yes'])));master.getRange(2,1,rows.length,5).setValues(rows);master.setFrozenRows(1);}
 Logger.log('Sync token: '+p.getProperty('TOKEN'));
}
function doPost(e){
 const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
 const lock=LockService.getScriptLock();
 try{
 const j=JSON.parse(e.postData.contents),p=PropertiesService.getScriptProperties();
 if(!p.getProperty('TOKEN')||j.token!==p.getProperty('TOKEN'))return out({ok:false,error:'Invalid sync token'});
 if(j.type==='master'){const sh=SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getSheetByName('SKU Master');if(!sh)return out({ok:false,error:'SKU Master tab missing'});return out({ok:true,rows:sh.getDataRange().getDisplayValues().slice(1).filter(r=>r[4].trim().toLowerCase()==='yes')});}
 if(j.type==='wrap'){if(!/^[a-f0-9-]{36}$/.test(j.id)||!String(j.barcode||'').trim()||!Number.isFinite(Number(j.timestamp)))return out({ok:false,error:'Invalid wrap event'});lock.waitLock(20000);const sh=wrapTab(SpreadsheetApp.openById(p.getProperty('SHEET_ID')));const d=new Date(Number(j.timestamp));if(sh.getLastRow()<2||!sh.getRange(2,6,sh.getLastRow()-1,1).createTextFinder(j.id).matchEntireCell(true).findNext()){sh.appendRow([Utilities.formatDate(d,'Asia/Kolkata','yyyy-MM-dd'),Utilities.formatDate(d,'Asia/Kolkata','HH:mm:ss'),"'"+String(j.barcode).trim(),1,'L2s_PRO',j.id]);}return out({ok:true});}
 if(!/^[a-f0-9-]{36}$/.test(j.id)||!['complete','error'].includes(j.type))return out({ok:false});
 const grade=j.grade===undefined?'4':String(j.grade).trim(),series=String(j.series||'Amplify'),product=String(j.product||'EVS'),books=Number(j.books||7);
 if(!grade||grade.length>50||grade.includes('|')||!Number.isInteger(books)||books<1||books>1000)return out({ok:false});
 lock.waitLock(20000);
 const ss=SpreadsheetApp.openById(p.getProperty('SHEET_ID')),complete=j.type==='complete',s=ss.getSheetByName(complete?'Completed Sets':'Scan Errors'),col=complete?8:6;
 const d=new Date(Number(j.timestamp)),day=Utilities.formatDate(d,'Asia/Kolkata','yyyy-MM-dd'),time=Utilities.formatDate(d,'Asia/Kolkata','HH:mm:ss');
 if(s.getLastRow()<2||!s.getRange(2,col,s.getLastRow()-1,1).createTextFinder(j.id).matchEntireCell(true).findNext()){
 const safe=v=>String(v||'').replace(/^[=+@-]/,"'$&");
 s.appendRow(complete?[day,time,Number(j.set),safe(series+' G'+grade+' '+product),books,'Complete','L2s_PRO',j.id]:[day,time,safe(j.barcode),safe(j.reason),'L2s_PRO',j.id,grade,safe(series),safe(product)]);
 }
 const summary=ss.getSheetByName('Daily Summary'),counts={};
 ['Completed Sets','Scan Errors'].forEach((n,i)=>{const sh=ss.getSheetByName(n);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,5).getValues().forEach(([v,a,b,c,qty])=>{const k=v instanceof Date?Utilities.formatDate(v,'Asia/Kolkata','yyyy-MM-dd'):String(v);if(!counts[k])counts[k]=[0,0,0];counts[k][i]++;if(i===0)counts[k][2]+=Number(qty)||0;});});
 if(summary.getLastRow()>1)summary.getRange(2,1,summary.getLastRow()-1,4).clearContent();
 const rows=Object.keys(counts).sort().map(k=>[k,counts[k][0],counts[k][2],counts[k][1]]);
 if(rows.length)summary.getRange(2,1,rows.length,4).setValues(rows);
 const gs=ss.getSheetByName('Grade Summary'),gc={};
 ['Completed Sets','Scan Errors'].forEach((n,i)=>{const sh=ss.getSheetByName(n);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,i===0?8:9).getValues().forEach(row=>{const v=row[0];const k=v instanceof Date?Utilities.formatDate(v,'Asia/Kolkata','yyyy-MM-dd'):String(v);const g=i===0?((String(row[3]).match(/ G([^ ]+) /)||[])[1]||'4'):String(row[6]||'4');const id=k+'|'+g;if(!gc[id])gc[id]=[k,g,0,0,0];gc[id][2+i]++;if(i===0)gc[id][4]+=Number(row[4])||0;});});
 if(gs.getLastRow()>1)gs.getRange(2,1,gs.getLastRow()-1,5).clearContent();
 const gr=Object.keys(gc).sort().map(k=>{const [d,g,c,e,b]=gc[k];return [d,g,c,b,e];});if(gr.length)gs.getRange(2,1,gr.length,5).setValues(gr);
 return out({ok:true});
 }catch(err){return out({ok:false,error:'Backend error: '+err.message});}finally{if(lock.hasLock())lock.releaseLock();}
}
function doGet(){const out=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);try{const p=PropertiesService.getScriptProperties();const id=p.getProperty('SHEET_ID');if(!id)return out({ok:false,error:'Run setup first'});const sh=SpreadsheetApp.openById(id).getSheetByName('SKU Master');if(!sh)return out({ok:false,error:'SKU Master missing'});return out({ok:true,service:'Uolo Kitting',masterReady:true,tokenConfigured:!!p.getProperty('TOKEN')});}catch(e){return out({ok:false,error:'Spreadsheet access failed'});}}

function wrapTab(ss){const sh=ss.getSheetByName('Shrink Wrap Records')||ss.insertSheet('Shrink Wrap Records');if(!sh.getLastRow()){sh.appendRow(['Date','Time','SKU','Quantity','Device','Event ID']);sh.setFrozenRows(1);sh.getRange('C:C').setNumberFormat('@');}return sh;}
