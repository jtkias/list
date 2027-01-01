const WEB_URL=''; // paste the /exec URL here too (for unsubscribe links)
const SENDER='JT Kias';
const H=['date','book','name','email','whatsapp','source','status','tags','token','notified'];
const ss=()=>SpreadsheetApp.getActive();
const sh=n=>ss().getSheetByName(n)||ss().insertSheet(n);
const rows=n=>{const v=sh(n).getDataRange().getValues(),h=v.shift();return v.map((r,i)=>{const o={row:i+2};h.forEach((k,j)=>o[k]=r[j]);return o;});};
function setup(){
  if(!sh('Waitlist').getLastRow())sh('Waitlist').appendRow(H);
  if(!sh('Books').getLastRow()){sh('Books').appendRow(['id','title','blurb','cover','link','channel','thanks','subject','message','launch_subject','launch_message','active']);
  sh('Books').appendRow(['seek-miracles','Seek Miracles','Start the year with faith. Join the waiting list and we’ll tell you the day you can get the book.','https://jtkias.com/covers/miracles_cover.webp','https://jtkias.com/seek-miracles/','','',
  '{name}, your place for {title} is saved','Hi {name},\n\nYou are on the waiting list for {title}. When it is ready, you will hear from me first.\n\nReply and tell me: what miracle are you believing for this year?\n\nJ.T. KIAS',
  '{title} is ready, {name}','Hi {name},\n\nYou asked me to tell you. {title} is ready:\n{link}\n\nJ.T. KIAS','yes']);}
}
const find=id=>rows('Books').find(b=>b.id===id&&String(b.active).toLowerCase()==='yes');
const json=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const fill=(t,u,b)=>String(t).replace(/\{name\}/g,u.name).replace(/\{title\}/g,b.title).replace(/\{link\}/g,b.link);
const esc=s=>String(s).replace(/[&<>"]/g,c=>'&#'+c.charCodeAt(0)+';');
function send(u,b,subject,body){
  const stop=WEB_URL+'?u='+u.token, text=fill(body,u,b);
  MailApp.sendEmail(u.email,fill(subject,u,b),text+'\n\nStop these emails: '+stop,{name:SENDER,htmlBody:
  '<div style="background:#f0e3c6;color:#17110a;padding:28px;border-top:6px solid #a3702e;font:16px/1.6 Georgia,serif;max-width:520px">'+esc(text).replace(/\n/g,'<br>')+'<p style="font-size:12px"><a href="'+stop+'">Stop these emails</a></p></div>'});
}
function doGet(e){
  const p=e.parameter;
  if(p.u){const u=rows('Waitlist').find(x=>x.token===p.u);
    if(u&&p.ok){rows('Waitlist').filter(x=>x.email===u.email).forEach(x=>sh('Waitlist').getRange(x.row,7).setValue('unsubscribed'));return HtmlService.createHtmlOutput('You are off the list.');}
    return HtmlService.createHtmlOutput(u?'<a target="_top" href="'+WEB_URL+'?u='+u.token+'&ok=1">Yes, stop these emails</a>':'Link not found.');}
  const b=find(p.book);return json(b?{title:b.title,blurb:b.blurb,cover:b.cover,channel:b.channel,thanks:b.thanks}:{});
}
function addReadingList(){
  const b=sh('Books'),head=b.getRange(1,1,1,b.getLastColumn()).getValues()[0];let c=head.indexOf('chapter')+1;
  if(!c){c=head.length+1;b.getRange(1,c).setValue('chapter');}
  rows('Books').forEach(x=>{if(x.id==='seek-miracles'&&!x.chapter)b.getRange(x.row,c).setValue('https://jtkias.com/seek-miracles/?src=readinglist');});
  if(!rows('Books').some(x=>x.id==='mafia-princess')){const o={id:'mafia-princess',title:'Confessions of an African Mafia Princess',blurb:'Her confession starts here.',active:'yes',
    subject:'{name}, your place for {title} is saved',message:'Hi {name},\n\nYou are on the list for {title}.\n\nJ.T. KIAS',launch_subject:'{title} is ready, {name}',launch_message:'Hi {name},\n\n{title} is ready:\n{link}\n\nJ.T. KIAS'};
    b.appendRow(b.getRange(1,1,1,c).getValues()[0].map(k=>o[k]||''));}
  const t=sh('ReadingList');if(!t.getLastRow()){t.appendRow(['subject','{name}, your free chapters are here']);t.appendRow(['message','Hi {name},\n\nThank you for joining my reading list. Here is what you asked for:\n\n{chapters}\n\nJ.T. KIAS']);}
}
function readingList(q,email,name,wa,src){
  const books=q.books.map(find).filter(Boolean);if(!books.length)return json({error:'Tick at least one book.'});
  const w=sh('Waitlist');let token='',fresh=false;
  books.forEach(b=>{const x=rows('Waitlist').find(v=>v.email===email&&v.book===b.id);
    if(x){if(String(x.tags).includes('reading-list')||x.status==='unsubscribed')return;w.getRange(x.row,8).setValue(x.tags+', reading-list');token=x.token;}
    else{token=Utilities.getUuid();w.appendRow([new Date(),b.id,name,email,wa,src,'waiting',['book:'+b.id,'src:'+src,wa?'whatsapp':'email-only','reading-list'].join(', '),token,'']);}
    fresh=true;});
  const chapters=books.map(b=>({title:b.title,url:String(b.chapter||'')}));
  if(fresh){const t={};sh('ReadingList').getDataRange().getValues().forEach(v=>t[v[0]]=String(v[1]));
    const list=chapters.map(c=>c.title+':\n'+(c.url||'Your chapter will follow by email.')).join('\n\n');
    try{send({name,email,token},{},t.subject,t.message.replace('{chapters}',()=>list));}catch(x){}}
  return json({ok:true,chapters});
}
function doPost(e){
  const lock=LockService.getScriptLock();
  try{lock.waitLock(20000);const q=JSON.parse(e.postData.contents);
    if(q.hp)return json({ok:true});
    const b=q.books?true:find(q.book),email=String(q.email||'').trim().toLowerCase(),name=String(q.name||'').replace(/^[=+\-@\s]+/,'').slice(0,30);
    if(!b||!name||!/^[^\s@=+\-][^\s@]*@[^\s@]+\.[^\s@]+$/.test(email))return json({error:'Check your name and email.'});
    if(q.books)return readingList(q,email,name,String(q.wa||'').replace(/\D/g,'').slice(0,15),String(q.src||'direct').replace(/\W/g,'').slice(0,20));
    if(rows('Waitlist').some(x=>x.email===email&&x.book===b.id))return json({ok:true});
    const wa=String(q.wa||'').replace(/\D/g,'').slice(0,15),src=String(q.src||'direct').replace(/\W/g,'').slice(0,20)||'direct';
    const u={name,email,token:Utilities.getUuid()};
    sh('Waitlist').appendRow([new Date(),b.id,name,email,wa,src,'waiting',['book:'+b.id,'src:'+src,wa?'whatsapp':'email-only'].join(', '),u.token,'']);
    try{send(u,b,b.subject,b.message);}catch(x){sh('Waitlist').getRange(sh('Waitlist').getLastRow(),7).setValue('email-failed');}
    return json({ok:true});
  }catch(x){return json({error:'Something went wrong. Try again.'});}finally{lock.releaseLock();}
}
function onOpen(){SpreadsheetApp.getUi().createMenu('Waiting list').addItem('Send me a test launch email','testLaunch').addItem('Send launch email','launch').addToUi();}
function ask(){const ui=SpreadsheetApp.getUi(),r=ui.prompt('Book id (for example seek-miracles)');const b=r.getSelectedButton()===ui.Button.OK&&find(r.getResponseText().trim());if(!b)ui.alert('No active book with that id.');return b;}
function testLaunch(){const b=ask();if(b)send({name:'Test',email:Session.getEffectiveUser().getEmail(),token:'test'},b,b.launch_subject,b.launch_message);}
function launch(){
  const ui=SpreadsheetApp.getUi(),b=ask();if(!b)return;
  const list=rows('Waitlist').filter(x=>x.book===b.id&&x.status!=='unsubscribed'&&!x.notified);
  const n=Math.min(list.length,Math.max(0,MailApp.getRemainingDailyQuota()-10));
  if(ui.alert('Send to '+n+' of '+list.length+' people?',ui.ButtonSet.YES_NO)!==ui.Button.YES)return;
  list.slice(0,n).forEach(u=>{send(u,b,b.launch_subject,b.launch_message);sh('Waitlist').getRange(u.row,10).setValue(new Date());SpreadsheetApp.flush();});
  ui.alert('Sent '+n+'. Left for another day: '+(list.length-n));
}
