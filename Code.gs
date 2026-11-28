function seqBody_(name){return {name:name,open:true, members:[],posts:[]};}
function seqStr_(v,n,title){if(typeof v!=='string'||!v.trim()||v.trim().length>n)throw Error(title+'을(를) 1~'+n+'자로 입력해 주세요.');return v.trim();}
function seqFail_(m){throw new Error(m);}
function seqEdit_(b,role,id,op,p,uuid){
  var teacher=role==='teacher', post=b.posts.find(x=>x.id===p.id);
  if(op==='join'){if(!b.open)seqFail_('신규 입장이 마감됐습니다.');if(b.members.length>=80)seqFail_('학급 정원은 80명입니다.');b.members.push(id);return;}
  if(op==='toggle'||op==='hide'){if(!teacher)seqFail_('교사만 할 수 있습니다.');if(op==='toggle'){b.open=!!p.open;return;}if(!post)seqFail_('게시물을 찾을 수 없습니다.');post.hidden=!!p.hidden;return;}
  if(role!=='student'||b.members.indexOf(id)<0)seqFail_('학생으로 입장해 주세요.');
  if(!b.open)seqFail_('학급 활동이 마감되었습니다.');
  if(op==='post'){
    if(['질문','탐구 결과','성찰'].indexOf(p.kind)<0)seqFail_('자료 종류를 선택해 주세요.');
    var body=seqStr_(p.body,600,'공유할 글'), existing=b.posts.find(x=>x.author===id&&x.kind===p.kind);
    if(existing){if(existing.hidden)seqFail_('교사가 숨긴 글입니다.');existing.body=body;return;}
    b.posts.push({id:uuid(),kind:p.kind,body:body,author:id,hidden:false,votes:[],replies:[]});return;
  }
  if(!post||post.hidden)seqFail_('공개된 글을 선택해 주세요.');
  if(op==='vote'){
    if(post.kind!=='질문')seqFail_('질문에서 공감을 선택하세요.');if(post.author===id)seqFail_('친구의 질문에 공감해 주세요.');
    var i=post.votes.indexOf(id);
    if(i>=0){post.votes.splice(i,1);return;}
    if(b.posts.filter(x=>!x.hidden&&x.votes.indexOf(id)>=0).length>=3)seqFail_('공감은 세 질문까지 가능합니다. 기존 공감을 해제해 주세요.');
    post.votes.push(id);return;
  }
  if(op==='reply'){
    var t=seqStr_(p.body,220,'답글');if(post.replies.length>=60)seqFail_('이 글의 답글 수가 가득 찼습니다.');
    if(post.replies.filter(x=>x.author===id).length>=3)seqFail_('한 글에 답글을 세 번까지 남길 수 있습니다.');
    post.replies.push({body:t,author:id});return;
  } seqFail_('처리할 수 없는 요청입니다.');
}
function seqView_(b,role,id){
  var teacher=role==='teacher';return {name:b.name,role:role,open:b.open,members:b.members.length,
    votes:b.posts.filter(x=>!x.hidden&&x.votes.indexOf(id)>=0).length,
    posts:b.posts.filter(x=>teacher||!x.hidden).map(x=>({id:x.id,kind:x.kind,body:x.body,mine:x.author===id,hidden:x.hidden,votes:x.votes.length,liked:x.votes.indexOf(id)>=0,
      replies:x.replies.map(y=>({body:y.body,mine:y.author===id}))}))};
}
/** 배포자가 직접 설정하는 속성 SEQ_TEACHER_KEY(12자 이상). */
function doGet(){
 return HtmlService.createHtmlOutputFromFile('index').setTitle('질문으로 여는 수열').addMetaTag('viewport','width=device-width,initial-scale=1');
}
function seqMediaConfig(){
 var p=PropertiesService.getScriptProperties(), result={};
 ['history','concept','hint','solution','career'].forEach(function(k){var s=p.getProperty('SEQ_VIDEO_'+k.toUpperCase())||'';if(/^https:\/\/[^\s]+$/i.test(s))result[k]=s;});return result;
}
function seqUUID_(){return Utilities.getUuid().replace(/-/g,'');}
function seqMAC_(key,msg){return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(msg,key)).replace(/=+$/,'');}
function seqSame_(a,b){if(typeof a!=='string'||typeof b!=='string'||a.length!==b.length)return false;var d=0;for(var i=0;i<a.length;i++)d|=a.charCodeAt(i)^b.charCodeAt(i);return d===0;}
function seqAdmin_(p){
 var configured=PropertiesService.getScriptProperties().getProperty('SEQ_TEACHER_KEY');if(!configured||configured.length<12)seqFail_('먼저 학교 배포자가 12자 이상 교사 키를 설정해 주세요.');
 if(!seqSame_(configured,p.key))seqFail_('교사 키를 확인하세요.');
}
function seqBook_(create){
 var props=PropertiesService.getScriptProperties(),bookid=props.getProperty('SEQ_BOOK_ID');
 if(bookid)return SpreadsheetApp.openById(bookid);
 if(!create)seqFail_('수업 코드를 확인하세요.');
 var book=SpreadsheetApp.create('질문으로 여는 수열 · 학급 기록');props.setProperty('SEQ_BOOK_ID',book.getId());return book;
}
function seqToken_(key,room,role,id){var msg=[room,role,id,Date.now()+1000*60*60*24*7].join('.');return msg+'.'+seqMAC_(key,msg);}
function seqAuth_(key,room,token){var a=String(token||'').split('.');if(a.length!==5||a[0]!==room||!/^teacher$|^student$/.test(a[1])||!/^[a-f0-9]{32}$/.test(a[2])||!Number.isFinite(Number(a[3]))||Number(a[3])<Date.now()||!seqSame_(a[4],seqMAC_(key,a.slice(0,4).join('.'))))seqFail_('입장권을 확인하거나 다시 입장해 주세요.');return {role:a[1],id:a[2]};}
function seqSave_(sheet,b,rev){
 var parts=JSON.stringify(b).match(/[\s\S]{1,27000}/g)||['{}'];
 if(parts.length>96)seqFail_('학급 저장 용량이 가득 찼습니다.');
 var bank=rev%2, col=3+bank;sheet.getRange(2,col,parts.length,1).setNumberFormat('@').setValues(parts.map(x=>['~'+x]));
 SpreadsheetApp.flush();sheet.getRange(1,1,1,2).setValues([[rev,parts.length]]);SpreadsheetApp.flush();
}
function seqRead_(sheet){var h=sheet.getRange(1,1,1,2).getValues()[0],rev=Number(h[0]);return {rev:rev,b:JSON.parse(sheet.getRange(2,3+rev%2,Number(h[1]),1).getValues().map(x=>String(x[0]).slice(1)).join(''))};}
function seqClassRpc(req){
 var lock;
 try{
  if(!req||typeof req!=='object'||JSON.stringify(req).length>4200)seqFail_('요청 형식을 확인하세요.');
  var op=req.op,p=req.p||{},room=String(req.room||'').toUpperCase(), role,id,token;
  lock=LockService.getScriptLock(); if(!lock.tryLock(16000)){lock=null;seqFail_('제출 요청이 겹쳤습니다. 잠시 후 다시 시도하세요.');}
  if(op==='create'||op==='teacher')seqAdmin_(p);
  var book=seqBook_(op==='create'),sheet;
  if(op==='create'){var name=seqStr_(p.name,60,'학급 이름');do{room=seqUUID_().slice(0,6).toUpperCase();}while(book.getSheetByName('R'+room));
    sheet=book.insertSheet('R'+room);sheet.getRange('E1').setValue(seqUUID_()+seqUUID_());seqSave_(sheet,seqBody_(name),1);}
  else {if(!/^[A-F0-9]{6}$/.test(room))seqFail_('여섯 자리 수업 코드를 확인하세요.');sheet=book.getSheetByName('R'+room);if(!sheet)seqFail_('수업 코드를 확인하세요.');}
  var key=String(sheet.getRange('E1').getValue()),saved=seqRead_(sheet),b=saved.b;
  if(op==='create'||op==='teacher'||op==='join'){role=op==='join'?'student':'teacher';id=seqUUID_();
    if(op==='join'){seqEdit_(b,role,id,'join',{},seqUUID_);seqSave_(sheet,b,saved.rev+1);}
    token=seqToken_(key,room,role,id);}
  else{var auth=seqAuth_(key,room,req.token);role=auth.role;id=auth.id;
    if(role==='student'&&b.members.indexOf(id)<0)seqFail_('학급 입장을 확인하세요.');
    if(op!=='state'){seqEdit_(b,role,id,op,p,seqUUID_);seqSave_(sheet,b,saved.rev+1);}}
  return {ok:true,room:room,token:token||'',view:seqView_(b,role,id)};
 }catch(e){var err=String(e.message||'');return {ok:false,error:/[가-힣]/.test(err)&&err.length<130?err:'학급을 열 수 없습니다. 배포와 저장 권한을 확인하세요.'};}
 finally{if(lock)lock.releaseLock();}
}
