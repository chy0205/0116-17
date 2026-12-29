// 17 LINE chatbot identity pilot — read only; no session token issuance.
// Add inside v2Post(e), immediately after action is parsed and before v2Session:
// if(action==='lineBotIdentity') return JSONResponse(lineBotIdentity_(p));
// Set LINE_BOT_BRIDGE_SECRET (64 lowercase hex chars, independent random secret)
// and LINE_BOT_TEST_USER_ID in Script Properties; same values in Worker secrets.
function lineBotIdentity_(p) {
  const props=PropertiesService.getScriptProperties();
  const secret=props.getProperty('LINE_BOT_BRIDGE_SECRET')||'';
  const allowed=props.getProperty('LINE_BOT_TEST_USER_ID')||'';
  const uid=p.userId, ts=p.timestamp, sig=p.signature;
  const denied={success:false,error:'LINE 身分驗證未通過'};
  if(!/^[a-f0-9]{64}$/.test(secret)||!/^U[0-9a-f]{32}$/.test(allowed)||
     typeof uid!=='string'||uid!==allowed||!Number.isSafeInteger(ts)||
     Math.abs(Date.now()-ts)>60000||typeof sig!=='string'||!/^[a-f0-9]{64}$/.test(sig))return denied;
  const canonical='17|lineBotIdentity|'+ts+'|'+uid;
  const expected=Utilities.computeHmacSha256Signature(canonical,secret,Utilities.Charset.UTF_8)
    .map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
  let diff=0;for(let i=0;i<64;i++)diff|=expected.charCodeAt(i)^sig.charCodeAt(i);
  if(diff!==0)return denied;
  // Same LINE Provider was checked during setup; binding key uses existing Login channel ID.
  const channel=props.getProperty('LINE_CHANNEL_ID');
  if(!channel)return {success:false,error:'LINE Login 尚未設定'};
  const key=LINE_BIND_PREFIX_+lineHash_(channel+':'+uid);
  const raw=props.getProperty(key);
  if(!raw)return {success:true,bound:false};
  const binding=JSON.parse(raw);
  if(!binding||!binding.id||typeof binding.group!=='string'||typeof binding.name!=='string')return denied;
  const user=v2Find(binding.group,binding.name);
  if(!user||!user.data[2])return {success:true,bound:false};
  const role=String(user.data[3]||'學員');
  return {success:true,bound:true,group:String(user.data[0]),name:String(user.data[1]),role,roles:v2Roles(role)};
}

// ===== 17 聊天室正式資料介接（第二版，預設指定測試者、寫入關閉） =====
// GS 只信任簽章通過的 Worker；權限、群組及最新狀態全部重新從原系統取得。
const LB2_ROLES_={admin:'管理員',teacher:'老師',leader:'組長',student:'組員'};
const LB2_STATUS_=['正常出席','晚到','公假','事假','病假'];
const LB2_EXAM_=['隨堂','論語','性理','道德經','六祖'];
const LB2_RECEIPTS_='LINE操作紀錄';
function lb2Fail_(message,url=''){const e=new Error(message);e.lb2Safe=true;e.lb2Url=url;throw e;}
function lb2Result_(message,buttons=[],url=''){return {success:true,message,buttons,url};}
function lb2Button_(label,text){return {label,text};}
function lb2Date_(){return Utilities.formatDate(new Date(),'Asia/Taipei','yyyy/MM/dd');}
function lb2SS_(){return SpreadsheetApp.openById(SPREADSHEET_ID);}
function lb2Allowed_(props,uid){
  const tester=props.getProperty('LINE_BOT_TEST_USER_ID')||'';
  return typeof uid==='string'&&/^U[0-9a-f]{32}$/.test(uid)&&/^U[0-9a-f]{32}$/.test(tester)&&(uid===tester||props.getProperty('LINE_BOT_PUBLIC_ENABLED')==='true');
}
function lb2Actor_(uid){
  const props=PropertiesService.getScriptProperties();
  if(!lb2Allowed_(props,uid))lb2Fail_('目前尚未開放此 LINE 帳號使用。');
  const channel=props.getProperty('LINE_CHANNEL_ID');
  if(!channel)lb2Fail_('LINE 登入尚未設定。');
  const key=LINE_BIND_PREFIX_+lineHash_(channel+':'+uid);
  const raw=props.getProperty(key);
  if(!raw)lb2Fail_('尚未綁定 17 正式帳號。請開啟原網站，使用既有帳號完成 LINE 綁定，再回到聊天室輸入「選單」。','https://chy0205.github.io/0116-17/');
  const binding=JSON.parse(raw);
  if(!binding||!binding.id||typeof binding.group!=='string'||typeof binding.name!=='string')lb2Fail_('LINE 綁定已失效。');
  const found=v2Find(binding.group,binding.name);
  if(!found||!found.data[2])lb2Fail_('帳號不存在或尚未註冊。');
  const role=String(found.data[3]||'學員');
  const roles=v2Roles(role).filter(r=>Object.prototype.hasOwnProperty.call(LB2_ROLES_,r));
  if(!roles.length)lb2Fail_('此帳號沒有聊天室使用權限。');
  const level=['admin','teacher','leader','student'].find(r=>roles.includes(r));
  return {group:String(found.data[0]).trim(),name:String(found.data[1]).trim(),role,roles,level,bindingId:binding.id};
}
function lb2Require_(user,allowed){if(!user.roles.some(r=>allowed.includes(r)))lb2Fail_('權限不足，無法執行此操作。');}
function lb2IsStaff_(u){return u.roles.some(r=>['admin','teacher','leader'].includes(r));}
function lb2Group_(u,g){
  g=String(g||u.group).trim();
  if(!g||g.length>80)lb2Fail_('組別格式錯誤。');
  if(g!==u.group&&!u.roles.some(r=>['admin','teacher'].includes(r)))lb2Fail_('只能操作自己組別的組員。');
  return g;
}
function lb2Target_(u,g,n){
  g=lb2Group_(u,g); n=String(n||'').trim();
  if(!n||n.length>80)lb2Fail_('請填寫正確姓名。');
  let found=v2Find(g,n);
  if(!found){
    const key=lb2NameKey_(n);
    const matches=lb2Users_().filter(r=>String(r[0]).trim()===g&&lb2NameKey_(String(r[1]).trim())===key);
    if(matches.length>1)lb2Fail_('本組有多個忽略空格後相同的姓名，請使用正式名單的完整姓名。');
    if(matches.length===1)found=v2Find(g,String(matches[0][1]).trim());
  }
  if(!found)lb2Fail_('找不到該組別及姓名，請先查詢組員名單。');
  return {group:String(found.data[0]).trim(),name:String(found.data[1]).trim()};
}
function lb2Attendance_(g,n){
  const sheet=lb2SS_().getSheetByName('簽到'+lb2Date_());
  const row=attendanceLatestRow_(sheet,g,n);
  return row?{row:row.row,time:attendanceTime_(row.data[0]),status:String(row.data[3]||''),reason:String(row.data[4]||'')}:null;
}
function lb2AttendanceText_(r){return r?'狀態：'+r.status+'\n時間：'+(r.time||'無')+(r.reason?'\n備註：'+r.reason:''):'今日尚無出席紀錄。';}
function lb2Config_(){
  const sh=lb2SS_().getSheetByName('Config'),cfg={};
  if(!sh||sh.getLastRow()<2)return cfg;
  sh.getRange(2,1,sh.getLastRow()-1,3).getValues().forEach(r=>{
    const fmt=v=>v instanceof Date?Utilities.formatDate(v,'Asia/Taipei','yyyy-MM-dd HH:mm'):String(v||'');
    if(r[0])cfg[String(r[0]).trim()]={start:fmt(r[1]),end:fmt(r[2])};
  });
  return cfg;
}
function lb2QuizDate_(value){
  const m=String(value).match(/^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/);
  if(!m)lb2Fail_('時間格式：YYYY-MM-DD HH:mm（台灣時間）。');
  const d=new Date(Date.UTC(+m[1],+m[2]-1,+m[3],+m[4]-8,+m[5]));
  if(Utilities.formatDate(d,'Asia/Taipei','yyyy-MM-dd HH:mm')!==value)lb2Fail_('日期或時間無效。');
  return d.getTime();
}
function lb2Users_(){
  const ss=lb2SS_();
  const rows=v3UsersEnabled()?v3AllUsers():v2UsersSheet(ss).getDataRange().getValues().slice(1);
  // Script Properties enumeration has no guaranteed order. Deduplicate by existing account identity, then sort before pagination.
  const unique=new Map();
  for(const r of rows){
    if(!Array.isArray(r))continue;
    const group=String(r[0]||'').trim(),name=String(r[1]||'').trim();
    if(!group||!name||group==='組別')continue;
    const key=JSON.stringify([group,name]);
    if(!unique.has(key))unique.set(key,r);
  }
  const cmp=(a,b)=>a<b?-1:a>b?1:0;
  return Array.from(unique.values()).sort((a,b)=>
    cmp(String(a[0]).trim(),String(b[0]).trim())||
    cmp(String(a[1]).trim(),String(b[1]).trim()));
}
function lb2Menu_(u){
  const labels=['我的帳號','出席狀態','簽到','最新公告'];
  if(u.roles.some(r=>['admin','teacher'].includes(r)))labels.push('考試狀態');
  if(lb2IsStaff_(u))labels.push('組員名單','請假','修改出席','加分','批次加分');
  if(u.roles.some(r=>['admin','teacher'].includes(r)))labels.push('發布公告','設定考試');
  return lb2Result_('崇華整合管理系統｜十七期\n'+u.group+' '+u.name+'｜'+u.roles.map(r=>LB2_ROLES_[r]).join('、')+'\n請選擇功能。',labels.map(s=>lb2Button_(s,s)));
}
function lb2Help_(u,cmd){
  const own='（本組可省略組別）';
  if(cmd==='請假')return lb2Result_('請假格式：\n請假｜姓名｜事假｜原因\n跨組：請假｜組別｜姓名｜事假｜原因\n假別：公假、事假、病假。'+own,[lb2Button_('組員名單','組員名單')]);
  if(cmd==='修改出席')return lb2Result_('修改出席格式：\n修改出席｜姓名｜正常出席｜原因\n跨組：修改出席｜組別｜姓名｜狀態｜原因\n狀態：'+LB2_STATUS_.join('、')+'。備註輸入「保留」維持原備註。',[lb2Button_('組員名單','組員名單')]);
  if(cmd==='加分')return lb2Result_('加分格式：\n加分｜姓名｜5｜原因\n跨組：加分｜組別｜姓名｜5｜原因\n空格格式：加分 組別 姓名 分數 原因\n分數為正整數，可直接輸入分數。\n亦可貼上多行格式：\n【加分回報】\n組別：\n姓名：\n分數：\n原因：\n備註：'+own,[lb2Button_('組員名單','組員名單')]);
  if(cmd==='發布公告')return lb2Result_('發布公告｜標題｜內容\n將新增至網站公告，LINE 不會自動群發。');
  return lb2Result_('立即開考｜60\n（開放 60 分鐘；1–240 分鐘）\n考試時間｜2026-12-29 10:00｜2026-12-29 11:00\n指定類型：考試時間｜論語｜開始｜結束\n關閉考試（隨堂）\n關閉考試｜類型\n以上皆為台灣時間。',[lb2Button_('考試狀態','考試狀態')]);
}
function lb2OwnText_(s,max,label){
  if(typeof s!=='string'||s.length>max)lb2Fail_(label+'長度不符。');
  return s;
}
function lb2BonusSheet_(){
  return lb2SS_().getSheets().map(sh=>sh.getName()).filter(s=>s.indexOf('加分_')===0).sort((a,b)=>b.localeCompare(a))[0]||'';
}
function lb2Plan_(u,parts){
  const [cmd,...args]=parts;
  let plan={kind:cmd,date:lb2Date_()};
  if(cmd==='批次加分'){
    lb2Require_(u,['admin','teacher','leader']);
    if(args.length!==1||!Array.isArray(args[0])||!args[0].length||args[0].length>10)lb2Fail_('批次加分每次限 1–10 筆。');
    const seen=new Set(),items=[];
    for(const [i,part] of args[0].entries()){
      let item;
      try{
        const [g,n,points,reason]=part,t=lb2Target_(u,g,n);
        if(!/^\d+$/.test(points)||!Number.isSafeInteger(+points)||+points<1)lb2Fail_('加分須為有效的正整數。');
        if(!reason)lb2Fail_('請填寫加分原因。');
        item={...t,points:+points,reason:lb2OwnText_(reason,300,'加分原因')};
      }
      catch(e){if(e&&e.lb2Safe)lb2Fail_('第 '+(i+1)+' 筆：'+e.message);throw e;}
      const key=JSON.stringify([item.group,item.name,item.points,item.reason]);
      if(seen.has(key))lb2Fail_('第 '+(i+1)+' 筆與前面資料完全相同，請核對後重送，避免重複加分。');
      seen.add(key);
      items.push({group:item.group,name:item.name,points:item.points,reason:item.reason});
    }
    plan.items=items;plan.bonusSheet=lb2BonusSheet_();
    const total=items.reduce((sum,x)=>sum+x.points,0);
    if(!Number.isSafeInteger(total))lb2Fail_('加分合計超出有效範圍。');
    plan.summary='批次加分：共 '+items.length+' 筆，合計 +'+total+' 分\n'+items.map((x,i)=>(i+1)+'. '+x.group+' '+x.name+'：+'+x.points+' 分\n原因：'+x.reason).join('\n────────\n')+'\n加分頁：'+(plan.bonusSheet||'尚無加分頁，將依原系統建立');
    if(plan.summary.length>4400)lb2Fail_('本次回報內容過長，請分成較小批次，以便完整核對。');
    return plan;
  }
  if(['請假','修改出席','加分'].includes(cmd)){
    lb2Require_(u,['admin','teacher','leader']);
    if(args.length!==3&&args.length!==4)lb2Fail_('輸入格式有誤，請重新點選功能。');
    const a=args.length===3?[u.group,...args]:args;
    const t=lb2Target_(u,a[0],a[1]);
    plan={...plan,...t};
    if(cmd==='加分'){
      if(!/^\d+$/.test(a[2])||!Number.isSafeInteger(+a[2])||+a[2]<1)lb2Fail_('加分須為有效的正整數。');
      plan.points=+a[2];plan.reason=lb2OwnText_(a[3],300,'加分原因');
      if(!plan.reason)lb2Fail_('請填寫加分原因。');
      plan.bonusSheet=lb2BonusSheet_();
      plan.summary='加分：'+t.group+' '+t.name+'\n分數：+'+plan.points+'\n原因：'+plan.reason+'\n加分頁：'+(plan.bonusSheet||'尚無加分頁，將依原系統建立');
    }else{
      if(!(cmd==='請假'?LB2_STATUS_.slice(2):LB2_STATUS_).includes(a[2]))lb2Fail_('狀態不正確。');
      plan.status=a[2];plan.old=lb2Attendance_(t.group,t.name);
      if(a[3]==='保留'&&cmd==='修改出席'){plan.keepReason=true;}else{plan.reason=lb2OwnText_(a[3],300,'原因');}
      plan.summary=t.group+' '+t.name+'\n日期：'+plan.date+'\n原狀態：'+(plan.old?plan.old.status:'尚無紀錄')+'\n新狀態：'+plan.status+'\n備註：'+(plan.keepReason?'保留原備註':(plan.reason||'無'));
    }
  }else if(cmd==='發布公告'){
    // 17 正式權限允許 admin/teacher 發布；不將額外舊角色引入四角色聊天室。
    lb2Require_(u,['admin','teacher']);
    if(args.length!==2||!args.every(Boolean))lb2Fail_('請輸入公告標題及內容。');
    if(!lb2SS_().getSheetByName('Bulletin')||lb2SS_().getSheetByName('Bulletin').getLastRow()<1)lb2Fail_('公告工作表未初始化，請先確認網站。');
    plan.title=lb2OwnText_(args[0],100,'標題');plan.content=lb2OwnText_(args[1],1000,'內容');
    plan.summary='發布網站公告（不推播）：\n'+plan.title+'\n'+plan.content;
  }else if(['立即開考','考試時間','關閉考試'].includes(cmd)){
    lb2Require_(u,['admin','teacher']);
    let type='隨堂',start='',end='';
    if(cmd==='立即開考'){
      if(args.length!==1||!/^\d{1,3}$/.test(args[0])||+args[0]<1||+args[0]>240)lb2Fail_('請輸入 1–240 分鐘。');
      plan.minutes=+args[0];
      start='立即';end=plan.minutes+' 分鐘後';
    }else if(cmd==='考試時間'){
      if(args.length===3)type=args[0];
      if(args.length!==2&&args.length!==3)lb2Fail_('請輸入開始與結束時間。');
      [start,end]=args.slice(-2);
      if(lb2QuizDate_(end)<=lb2QuizDate_(start)||lb2QuizDate_(end)<=Date.now())lb2Fail_('結束須晚於開始，且不能已過期。');
    }else{
      if(args.length>1)lb2Fail_('請輸入正確的考試類型。');
      type=args[0]||'隨堂';
    }
    if(!LB2_EXAM_.includes(type))lb2Fail_('不支援的考試類型。');
    plan.exam=type;plan.start=start;plan.end=end;plan.oldConfig=lb2Config_()[type]||null;
    plan.summary='考試：'+type+'\n原時段：'+(plan.oldConfig?plan.oldConfig.start+' ～ '+plan.oldConfig.end:'尚無設定')+'\n新時段：'+(cmd==='關閉考試'?'關閉':start+' ～ '+end);
  }else lb2Fail_('不支援的功能。');
  return plan;
}
function lb2PendingKey_(uid){return 'LB2_PENDING_'+lineHash_(uid);}
function lb2Writes_(uid){
  const props=PropertiesService.getScriptProperties();
  if(!lb2Allowed_(props,uid))return false;
  return uid===props.getProperty('LINE_BOT_TEST_USER_ID')?props.getProperty('LINE_BOT_WRITE_ENABLED')==='true':props.getProperty('LINE_BOT_PUBLIC_ENABLED')==='true'&&props.getProperty('LINE_BOT_PUBLIC_WRITE_ENABLED')==='true';
}
function lb2Preview_(u,uid,parts){
  const plan=lb2Plan_(u,parts),token=Utilities.getUuid().replace(/-/g,'');
  CacheService.getScriptCache().remove(lb2GuideKey_(uid));
  CacheService.getScriptCache().put(lb2PendingKey_(uid),JSON.stringify({plan,token,at:Date.now(),binding:u.bindingId,actor:[u.group,u.name],parts,writeEnabled:lb2Writes_(uid)}),180);
  return lb2Result_((lb2Writes_(uid)?'請確認送出（將寫入正式資料）':'預覽測試（目前不會寫入正式資料）')+'\n'+plan.summary+(plan.kind==='批次加分'?'\n可輸入「第2筆 50」修正指定分數，或重貼完整批次。':plan.kind==='加分'?'\n可直接輸入新分數修正。':(['請假','修改出席'].includes(plan.kind)?'\n可直接輸入新狀態修正。':''))+'\n3 分鐘內確認或取消。',[lb2Button_('確認送出','確認 '+token),lb2Button_('取消','取消 '+token)]);
}
function lb2ReceiptSheet_(){
  const ss=lb2SS_(),heads=['操作編號','時間','操作人組別','操作人','功能','摘要','結果'];
  let sh=ss.getSheetByName(LB2_RECEIPTS_);
  if(!sh){sh=ss.insertSheet(LB2_RECEIPTS_);sh.appendRow(heads);}
  if(sh.getLastRow()<1||JSON.stringify(sh.getRange(1,1,1,7).getValues()[0])!==JSON.stringify(heads))lb2Fail_('LINE 操作紀錄表格式不符，請管理員確認。');
  return sh;
}
function lb2Apply_(u,plan){
  if(['請假','修改出席'].includes(plan.kind)){
    const p={group:plan.group,name:plan.name,leaveType:plan.status};
    if(!plan.keepReason)p.reason=plan.reason;
    return v2SignInLocked_(p,u);
  }
  if(plan.kind==='批次加分')return lb2ApplyBatchBonus_(u,plan);
  if(plan.kind==='加分')return handleAddBonusPoints({group:plan.group,name:plan.name,points:plan.points,reason:attendanceText_(plan.reason),admin:u.name});
  if(plan.kind==='發布公告')return updateAnnouncement({title:attendanceText_(plan.title),content:attendanceText_(plan.content),link:'[]',visible:'Y'});
  if(['立即開考','考試時間','關閉考試'].includes(plan.kind)){
    let start=plan.start,end=plan.end;
    if(plan.kind==='立即開考'){
      const now=Date.now();
      start=Utilities.formatDate(new Date(now),'Asia/Taipei','yyyy-MM-dd HH:mm');
      end=Utilities.formatDate(new Date(now+plan.minutes*60000),'Asia/Taipei','yyyy-MM-dd HH:mm');
    }
    return handleUpdateConfig(JSON.stringify({[plan.exam]:{start,end}}));
  }
  lb2Fail_('不支援的功能。');
}
function lb2Confirm_(u,uid,token,cancel){
  const cache=CacheService.getScriptCache(),key=lb2PendingKey_(uid);
  const raw=cache.get(key);
  if(!raw)lb2Fail_('確認已使用、取消或逾時。請勿重送；如不確定是否成功，先查詢正式資料。');
  const take=JSON.parse(raw);
  if(take.token!==token||take.binding!==u.bindingId||JSON.stringify(take.actor)!==JSON.stringify([u.group,u.name])||Date.now()-take.at>180000)lb2Fail_('確認已失效，請重新操作。');
  if(cancel){cache.remove(key);return lb2Result_('已取消，本次未送出。');}
  if(take.writeEnabled!==lb2Writes_(uid)){cache.remove(key);lb2Fail_('寫入模式已變更，請重新操作，未送出。');}
  if(!lb2Writes_(uid)){cache.remove(key);return lb2Result_('預覽確認成功；正式寫入仍關閉，未修改資料。');}
  // 鎖內重做權限與資料驗證，避免網站或其他管理員已修改預覽內容。
  const fresh=lb2Plan_(u,take.parts);
  if(JSON.stringify(fresh)!==JSON.stringify(take.plan)){cache.remove(key);lb2Fail_('資料或日期已變動，請重新查詢及確認，未送出。');}
  const sh=lb2ReceiptSheet_();
  if(sh.getLastRow()>1&&sh.getRange(2,1,sh.getLastRow()-1,1).createTextFinder(token).matchEntireCell(true).findNext()){
    cache.remove(key);lb2Fail_('此操作已受理，請查詢結果，勿重複送出。');
  }
  // 先持久化 RECEIVED，再執行不可重複的附加寫入。發生不明錯誤時不自動重試。
  sh.appendRow([token,new Date(),u.group,u.name,fresh.kind,attendanceText_(fresh.summary),'處理中']);
  const row=sh.getLastRow();
  SpreadsheetApp.flush();
  cache.remove(key);
  try{
    const r=lb2Apply_(u,fresh);
    if(!r||r.success!==true)throw Error('write not confirmed');
    SpreadsheetApp.flush();
    sh.getRange(row,7).setValue('成功');
    SpreadsheetApp.flush();
    return lb2Result_('已同步正式系統。\n'+fresh.summary+(r.unchanged?'\n出席狀態與備註未變更。':'')+(r.logWarning?'\n加分已寫入，但個別 Log 紀錄未確認；請以 LINE操作紀錄核對。':''));
  }catch(e){
    try{sh.getRange(row,7).setValue('待人工核對');SpreadsheetApp.flush();}catch(_){}
    return lb2Result_('操作結果尚未確認，請先從正式網站或 LINE操作紀錄 查核，勿重複送出。');
  }
}

function lb2GuideKey_(uid){return 'LB2_GUIDE_'+lineHash_(uid);}
function lb2Page_(arr,page){
  if(!/^\d{1,3}$/.test(String(page||'0')))lb2Fail_('頁碼錯誤。');
  const index=Number(page||0),start=index*8;
  if(index>0&&start>=arr.length)lb2Fail_('沒有更多資料。');
  return {index,start,items:arr.slice(start,start+8),prev:index>0,next:start+8<arr.length};
}
function lb2Guide_(u,uid,parts){
  const [cmd,...a]=parts, kind=a[0];
  if(cmd==='原因'){
    lb2Require_(u,['admin','teacher','leader']);
    if(a.length!==1)lb2Fail_('請輸入：原因｜文字（不可再使用分隔符號）。');
    const cache=CacheService.getScriptCache(),key=lb2GuideKey_(uid),raw=cache.get(key);
    if(!raw)lb2Fail_('操作已逾時，請重新選擇功能。');
    const guide=JSON.parse(raw);
    if(guide.binding!==u.bindingId||guide.stage!=='reason'||Date.now()-guide.at>180000)lb2Fail_('操作已失效。');
    const planParts=[guide.kind,guide.group,guide.name,guide.value,a[0]];
    const result=lb2Preview_(u,uid,planParts);
    cache.remove(key);return result;
  }
  if(!['選組','選人','選狀態','選備註'].includes(cmd))return null;
  lb2Require_(u,['admin','teacher','leader']);
  if(!['請假','修改出席','加分'].includes(kind))lb2Fail_('不支援的操作。');
  if(cmd==='選組'||cmd==='選人'||cmd==='選狀態'){
    const c=CacheService.getScriptCache();c.remove(lb2GuideKey_(uid));c.remove(lb2PendingKey_(uid));
  }
  if(cmd==='選組'){
    lb2Require_(u,['admin','teacher']);
    if(a.length>2)lb2Fail_('格式錯誤。');
    const groups=[...new Set(lb2Users_().map(r=>String(r[0]||'').trim()).filter(v=>v&&!/[|｜]/.test(v)))];
    const page=lb2Page_(groups,a[1]);
    const buttons=page.items.filter(v=>v.length<=120).map(v=>lb2Button_(v.slice(0,20),'選人｜'+kind+'｜'+v+'｜0'));
    if(page.prev)buttons.push(lb2Button_('上一頁','選組｜'+kind+'｜'+(page.index-1)));
    if(page.next)buttons.push(lb2Button_('下一頁','選組｜'+kind+'｜'+(page.index+1)));
    return lb2Result_('請選擇'+kind+'的組別。',buttons);
  }
  if(cmd==='選人'){
    if(a.length!==3)lb2Fail_('格式錯誤。');
    const group=lb2Group_(u,a[1]);
    const names=lb2Users_().filter(r=>String(r[0]||'').trim()===group).map(r=>String(r[1]||'').trim()).filter(v=>v&&!/[|｜]/.test(v));
    const page=lb2Page_(names,a[2]),make=i=>'選人｜'+kind+'｜'+group+'｜'+i;
    const buttons=page.items.map(n=>lb2Button_(n.slice(0,20),'選狀態｜'+kind+'｜'+group+'｜'+n));
    if(page.prev)buttons.push(lb2Button_('上一頁',make(page.index-1)));
    if(page.next)buttons.push(lb2Button_('下一頁',make(page.index+1)));
    if(u.roles.some(r=>['admin','teacher'].includes(r)))buttons.push(lb2Button_('其他組別','選組｜'+kind+'｜0'));
    return lb2Result_(group+'｜'+kind+'\n請選擇組員（共 '+names.length+' 人）。\n亦可直接輸入：'+kind+'｜姓名｜'+(kind==='加分'?'分數':'狀態')+'｜原因'+(kind==='加分'?'\n也可直接貼上「【加分回報】」多行表格。':''),buttons);
  }
  if(a.length<3)lb2Fail_('格式錯誤。');
  const target=lb2Target_(u,a[1],a[2]),values=kind==='請假'?LB2_STATUS_.slice(2):kind==='修改出席'?LB2_STATUS_:['5','10','20'];
  if(cmd==='選狀態'){
    if(a.length!==3)lb2Fail_('格式錯誤。');
    lb2SaveGuide_(u,uid,kind,target,'','value');
    const buttons=values.map(v=>lb2Button_(kind==='加分'?'+'+v+' 分':v,'選備註｜'+kind+'｜'+target.group+'｜'+target.name+'｜'+v));
    return lb2Result_(target.group+' '+target.name+'\n'+(kind==='加分'?'請選擇加分分數，或直接輸入數字。':'請選擇出席狀態，或直接輸入狀態名稱。'),buttons);
  }
  if(a.length!==4||!(kind==='加分'?/^\d+$/.test(a[3])&&Number.isSafeInteger(+a[3])&&+a[3]>0:values.includes(a[3])))lb2Fail_('選項不正確。');
  const value=a[3];
  lb2SaveGuide_(u,uid,kind,target,value,'reason');
  const buttons=[];
  if(kind==='修改出席')buttons.push(lb2Button_('保留原備註','原因｜保留'));
  if(kind!=='加分')buttons.push(lb2Button_('無備註','原因｜'));
  if(kind==='加分')buttons.push(lb2Button_('課堂回答','原因｜課堂回答'),lb2Button_('主動協助','原因｜主動協助'));
  return lb2Result_(target.group+' '+target.name+'｜'+value+'\n請直接輸入原因（可換行），或使用下方選項。',buttons);
}

function lb2SaveGuide_(u,uid,kind,target,value,stage){
  const c=CacheService.getScriptCache();
  c.remove(lb2PendingKey_(uid));
  c.put(lb2GuideKey_(uid),JSON.stringify({kind,group:target.group,name:target.name,value,stage,binding:u.bindingId,at:Date.now()}),180);
}
// Natural commands use exact roster prefixes, never fuzzy name matching.
// Recognize an operation-shaped message, but never act without an exact roster prefix.
function lb2NaturalCandidate_(text){
  return /(正常出席|晚到|公假|事假|病假|加分|[^\s0-9０-９][ \t\u3000]*[+＋]?[0-9０-９]+)/.test(text.split(/\r\n|\n|\r/)[0]);
}
function lb2NaturalParse_(tail){
  tail=tail.trim();
  const m=/^(正常出席|晚到|公假|事假|病假)\s*[:：]?\s*([\s\S]*)$/.exec(tail);
  if(m)return {kind:'修改出席',value:m[1],reason:m[2].trim()||'保留'};
  const lines=tail.split(/\r?\n/),first=lines.shift().trim(),extra=lines.join('\n').trim();
  const digits=x=>x.replace(/[０-９]/g,c=>String(c.charCodeAt(0)-65296));
  // Both "廖琴20主動積極" and "廖琴讀經打卡 125" retain the exact matched account.
  // Disallow a decimal/date/time immediately after the score rather than silently truncating it.
  const head=/^(?:加分\s*)?[+＋]?([0-9０-９]+)([\s\S]*)$/.exec(first);
  if(head&&/^[.．/／:：,，\-－～~][0-9０-９]/.test(head[2]))return null;
  // Reason-first with a score followed by a space and a note/date on the same line.
  // The reason prefix excludes digits, so dates and decimal values are not mined for points.
  const middle=!head&&/^([^0-9０-９+＋]+?)[ \t\u3000]*[+＋]?([0-9０-９]+)(?:[ \t\u3000]*分)?[ \t\u3000]+(\S[\s\S]*)$/.exec(first);
  if(middle&&/^[.．/／:：,，\-－～~][ \t\u3000]*[0-9０-９]/.test(middle[3]))return null;
  const end=!head&&!middle&&(/^(.+?)\s+([0-9０-９]+)\s*分?$/.exec(first)||/^([^\d０-９]+?)([0-9０-９]+)\s*分?$/.exec(first));
  if(!head&&!middle&&!end)return null;
  const value=digits(head?head[1]:middle?middle[2]:end[2]);
  const reason=[(head?head[2].replace(/^分(?!享|析|類|工|配|組|發|辨|擔|別|鐘|秒|數)/,'').replace(/^\s*[:：]?\s*/,''):middle?middle[1]:end[1]).trim(),middle?'備註：'+middle[3].trim():'',extra].filter(Boolean).join('\n');
  return {kind:'加分',value,reason};
}
// Spaces inside registered Chinese names are display formatting, not a different spelling.
function lb2NameKey_(value){return String(value||'').replace(/[ \t\u3000\u00a0]/g,'');}
function lb2NaturalPrefix_(text){
  let key='';const ends=[];
  for(let i=0;i<text.length;i++){
    const ch=text.charAt(i);
    if(/[ \t\u3000\u00a0]/.test(ch))continue;
    key+=ch;ends.push(i+1);
  }
  return {key,ends};
}
function lb2Natural_(u,uid,text,inspect=false,explicitBonus=false){
  if(!lb2IsStaff_(u))return null;
  // Avoid roster reads for ordinary text without a recognizable operation shape.
  if(!lb2NaturalCandidate_(text))return null;
  const cross=u.roles.some(r=>['admin','teacher'].includes(r)),hits=[],input=lb2NaturalPrefix_(text);
  for(const row of lb2Users_()){
    const group=String(row[0]).trim(),name=String(row[1]).trim();
    if(!cross&&group!==u.group)continue;
    const prefixes=[lb2NameKey_(group)+lb2NameKey_(name)];
    if(!explicitBonus||group===u.group)prefixes.push(lb2NameKey_(name));
    for(const prefix of prefixes){
      if(!prefix||!input.key.startsWith(prefix))continue;
      const parsed=lb2NaturalParse_(text.slice(input.ends[prefix.length-1]));
      if(parsed&&(!explicitBonus||parsed.kind==='加分'))hits.push({group,name,prefix, ...parsed});
    }
  }
  if(!hits.length)return null;
  const longest=Math.max(...hits.map(x=>x.prefix.length));
  const candidates=hits.filter(x=>x.prefix.length===longest);
  const unique=Array.from(new Map(candidates.map(x=>[JSON.stringify([x.group,x.name]),x])).values());
  if(unique.length!==1){
    if(inspect)return lb2Result_('找到同名帳號：'+unique.map(x=>x.group+' '+x.name).slice(0,10).join('、')+'。請指定組別。');
    const c=CacheService.getScriptCache();c.remove(lb2GuideKey_(uid));c.remove(lb2PendingKey_(uid));
    const buttons=unique.slice(0,10).map(x=>{
      const command=[x.kind,x.group,x.name,x.value,x.reason].join('｜');
      return command.length<=300&&!/[|｜]/.test(x.reason)&&x.reason?lb2Button_((x.group+' '+x.name).slice(0,20),command):null;
    }).filter(Boolean);
    return lb2Result_('找到同名帳號，請選擇正確組別，或重新輸入「組別 姓名＋操作內容」。'+(unique.length>10?'\n尚有其他同名帳號，請直接指定組別。':''),buttons);
  }
  const x=unique[0];
  if(inspect)return lb2Result_('已辨識：'+x.group+' '+x.name+'\n類型：'+x.kind+'\n分數／狀態：'+x.value+'\n原因：'+(x.reason||'尚未填寫')+'\n本次僅檢查，未建立或送出資料。');
  if(x.kind==='加分'&&(!/^\d+$/.test(x.value)||!Number.isSafeInteger(+x.value)||+x.value<1))lb2Fail_('加分須為有效的正整數。');
  if(x.kind==='加分'&&!x.reason)return lb2Guide_(u,uid,['選備註',x.kind,x.group,x.name,x.value]);
  return lb2Preview_(u,uid,[x.kind,x.group,x.name,x.value,x.reason]);
}
// Explicit multiline report forms take priority over an unfinished guided operation.
// Keep the existing bonus reason column; optional notes are appended on a new line.
// Reuse the original six-column bonus layout. All rows are validated before this single range write.
function lb2AppendRows_(sheet,rows){
  const first=sheet.getLastRow()+1,end=first+rows.length-1;
  if(end>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),end-sheet.getMaxRows());
  sheet.getRange(first,1,rows.length,rows[0].length).setValues(rows);
}
function lb2ApplyBatchBonus_(u,plan){
  const ss=lb2SS_();
  let name=lb2BonusSheet_();
  if(name!==plan.bonusSheet)lb2Fail_('加分頁已變更，請重新預覽。');
  if(!name){
    const created=handleCreateBonusSheet(u.name);
    if(!created||!created.success)throw Error('bonus sheet creation failed');
    name=created.sheetName;
  }
  const sheet=ss.getSheetByName(name),heads=['時間','組別','姓名','加分分值','原因','操作人'];
  if(!sheet||sheet.getLastRow()<1||JSON.stringify(sheet.getRange(1,1,1,6).getValues()[0])!==JSON.stringify(heads))throw Error('bonus headers mismatch');
  const now=new Date(),safe=attendanceText_;
  lb2AppendRows_(sheet,plan.items.map(x=>[now,safe(x.group),safe(x.name),x.points,safe(x.reason),safe(u.name)]));
  SpreadsheetApp.flush();
  // Bonus rows and audit journal are separate Sheets operations. Never retry a possibly committed batch.
  let logWarning=false;
  try{
    const log=ss.getSheetByName('Log')||ss.insertSheet('Log');
    if(log.getLastRow()===0){
      log.appendRow(['時間','操作人員 (Operator)','目標使用者','組別','操作項目','詳細內容']);
      log.getRange(1,1,1,6).setBackground('#f1f5f9').setFontWeight('bold');
    }
    lb2AppendRows_(log,plan.items.map(x=>[now,safe(u.name),safe(x.name),safe(x.group),'加分','分數: '+x.points+', 原因: '+x.reason]));
    SpreadsheetApp.flush();
  }catch(e){logWarning=true;}
  return {success:true,logWarning};
}
// Explicit space-separated bonus commands bypass an unfinished guide, just like pipe commands.
function lb2SpaceBonus_(u,uid,text){
  lb2Require_(u,['admin','teacher','leader']);
  const body=text.replace(/^加分[ \t\u3000]+/,'').trim();
  const tokens=body.split(/[ \t\u3000\r\n]+/);
  const scoreToken=/^[+＋]?[0-9０-９]+分?$/;
  let match,group,name,points,reason;
  // Own-group shorthand: name then score. The numeric token determines which shape is used.
  if(tokens.length>=2&&scoreToken.test(tokens[1])){
    match=/^(\S+?)\s+([+＋]?[0-9０-９]+分?)(?:\s+([\s\S]*))?$/.exec(body);
    if(match){group=u.group;name=match[1];points=match[2];reason=match[3]||'';}
  }else{
    match=/^(\S+?)\s+(\S+?)\s+([+＋]?[0-9０-９]+分?)(?:\s+([\s\S]*))?$/.exec(body);
    if(match){group=match[1];name=match[2];points=match[3];reason=match[4]||'';}
  }
  if(!match){const natural=lb2Natural_(u,uid,body,false,true);if(natural)return natural;}
  if(!match)lb2Fail_('加分格式：加分 組別 姓名 分數 原因\n本組可省略組別；組別或姓名包含空格時，請使用「｜」分隔或多行加分回報。');
  points=lb2BonusPointsText_(points);reason=reason.trim();
  if(!/^\d+$/.test(points)||!Number.isSafeInteger(+points)||+points<1)lb2Fail_('加分須為有效的正整數。');
  if(!reason)return lb2Guide_(u,uid,['選備註','加分',group,name,points]);
  return lb2Preview_(u,uid,['加分',group,name,points,reason]);
}
function lb2BonusPointsText_(text){
  return String(text).trim().replace(/[０-９]/g,c=>String(c.charCodeAt(0)-65296)).replace(/\s*分$/,'').replace(/^[+＋]\s*/,'');
}
function lb2BatchHelp_(){
  return lb2Result_('一次最多 10 筆，貼上以下格式（每行一筆）：\n【批次加分】\n第五組｜廖琴｜125｜讀經打卡｜11/23～12/17\n第五組｜第五組｜50｜團體表現優良\n\n也可以先指定共同組別：\n【批次加分】\n組別：第五組\n廖琴｜125｜讀經打卡\n第五組｜50｜團體表現優良\n\n備註可省略；確認前可輸入「第2筆 50」修改指定分數。');
}
function lb2BatchReport_(u,uid,text){
  lb2Require_(u,['admin','teacher','leader']);
  const lines=text.split(/\r\n|\n|\r/);lines.shift();
  const remaining=lines.join('\n').trim();
  if(/^(?:【\s*加分回報\s*】|加分回報)[ \t]*(?:\n|$)/.test(remaining))return lb2BonusReport_(u,uid,remaining);
  const items=[];
  let group='';
  for(const raw of lines){
    const line=raw.trim();
    if(!line)continue;
    const m=/^組別\s*[:：]\s*(.+)$/.exec(line);
    if(m&&!items.length&&!group){group=m[1].trim();continue;}
    const fields=line.split(/[|｜]/).map(x=>x.trim());
    if(fields.length<(group?3:4)||fields.length>(group?4:5))lb2Fail_('第 '+(items.length+1)+' 筆格式不符。請用「組別｜姓名｜分數｜原因｜備註」，備註可省略。');
    const [g,n,p,r,note]=group?[group,...fields]:fields;
    if(!g||!n||!p||!r)lb2Fail_('第 '+(items.length+1)+' 筆缺少組別、姓名、分數或原因。');
    items.push([g,n,lb2BonusPointsText_(p),r+(note?'\n備註：'+note:'')]);
    if(items.length>10)lb2Fail_('每次最多 10 筆，請拆成不同批次。');
  }
  if(!items.length){const c=CacheService.getScriptCache();c.remove(lb2GuideKey_(uid));c.remove(lb2PendingKey_(uid));return lb2BatchHelp_();}
  return lb2Preview_(u,uid,['批次加分',items]);
}
function lb2BonusReportParts_(text){
  const lines=text.split(/\r\n|\n|\r/);
  lines.shift();
  const fields=Object.create(null);
  let key='';
  for(const raw of lines){
    const line=raw.trim();
    if(!line){if(key==='原因'||key==='備註')fields[key]+='\n';continue;}
    const m=/^(組別|姓名|分數|原因|備註)\s*[:：]\s*(.*)$/.exec(line);
    if(m){
      key=m[1];
      if(Object.prototype.hasOwnProperty.call(fields,key))lb2Fail_('「'+key+'」重複填寫，請修正後重新送出。');
      fields[key]=m[2];
    }else if(key==='原因'||key==='備註'){
      fields[key]+='\n'+raw;
    }else{
      lb2Fail_('無法辨識加分回報欄位，請使用「組別：」「姓名：」「分數：」「原因：」「備註：」。');
    }
  }
  for(const k of ['組別','姓名','分數','原因']){
    if(!fields[k]||!fields[k].trim())lb2Fail_('加分回報缺少「'+k+'」，請補齊後重新送出。');
  }
  const points=fields['分數'].trim().replace(/[０-９]/g,c=>String(c.charCodeAt(0)-65296)).replace(/\s*分$/,'').replace(/^[+＋]\s*/,'');
  const reason=fields['原因'].trim()+(fields['備註']&&fields['備註'].trim()?'\n備註：'+fields['備註'].trim():'');
  return [fields['組別'].trim(),fields['姓名'].trim(),points,reason];
}
function lb2BonusReport_(u,uid,text){
  lb2Require_(u,['admin','teacher','leader']);
  const lines=text.split(/\r\n|\n|\r/),blocks=[];
  for(const line of lines){
    if(/^(?:【\s*加分回報\s*】|加分回報)$/.test(line.trim()))blocks.push([]);
    if(!blocks.length)lb2Fail_('請以【加分回報】開頭。');
    blocks[blocks.length-1].push(line);
  }
  if(blocks.length>10)lb2Fail_('每次最多 10 筆，請拆成不同批次。');
  const parts=blocks.map((b,i)=>{
    try{return lb2BonusReportParts_(b.join('\n'));}
    catch(e){if(e&&e.lb2Safe&&blocks.length>1)lb2Fail_('第 '+(i+1)+' 筆：'+e.message);throw e;}
  });
  return lb2Preview_(u,uid,parts.length===1?['加分',...parts[0]]:['批次加分',parts]);
}
function lb2FreeText_(uid,text){
  const c=CacheService.getScriptCache(),raw=c.get(lb2GuideKey_(uid)),pending=c.get(lb2PendingKey_(uid));
  // A complete roster-matched command can start a new preview even if an older guide is active.
  // A bare score (or "第2筆 50") falls through to the existing pending edit path.
  let u;
  if(lb2NaturalCandidate_(text)){
    u=lb2Actor_(uid);
    const natural=lb2Natural_(u,uid,text);
    if(natural)return natural;
  }
  if(!raw&&!pending){
    // In the dedicated bot, plausible Chinese name/score reports should not disappear silently.
    // Do not disclose whether a record exists outside the current actor's permitted groups.
    const first=text.split(/\r\n|\n|\r/)[0];
    if(u&&/(加分|讀經|打卡|主動積極)/.test(first)&&/^[\u3400-\u9fff]{2,30}(?:[ \t\u3000]*[\u3400-\u9fff]{1,30})?[ \t\u3000]*[+＋]?[0-9０-９]+/.test(first)){
      if(!lb2IsStaff_(u))return lb2Result_('目前帳號沒有加分權限，請聯絡組長以上人員。');
      return lb2Result_('未能辨識可操作的姓名或分數，未寫入資料。\n請確認姓名及組別與正式名單一致，或改用「加分｜組別｜姓名｜分數｜原因」。',[lb2Button_('組員名單','組員名單')]);
    }
    return {success:true,silent:true};
  }
  u=u||lb2Actor_(uid);
  lb2Require_(u,['admin','teacher','leader']);
  const normalized=text.replace(/[０-９]/g,x=>String(x.charCodeAt(0)-65296));
  const number=/^\d+$/.test(normalized);
  const valid=(kind,v)=>kind==='加分'?/^\d+$/.test(v)&&Number.isSafeInteger(+v)&&+v>0:(kind==='請假'?LB2_STATUS_.slice(2):LB2_STATUS_).includes(v);
  if(raw){
    const g=JSON.parse(raw);
    if(g.binding!==u.bindingId||Date.now()-g.at>180000){c.remove(lb2GuideKey_(uid));lb2Fail_('操作已逾時，請重新選擇功能。');}
    if(g.stage==='value'||(g.stage==='reason'&&(g.kind==='加分'?number:LB2_STATUS_.includes(text)))){
      if(!valid(g.kind,normalized))lb2Fail_(g.kind==='加分'?'請輸入有效的正整數分數。':'請輸入可用的出席狀態。');
      return lb2Guide_(u,uid,['選備註',g.kind,g.group,g.name,normalized]);
    }
    if(g.stage==='reason')return lb2Guide_(u,uid,['原因',text]);
    return {success:true,silent:true};
  }
  const p=JSON.parse(pending);
  if(p.binding!==u.bindingId||JSON.stringify(p.actor)!==JSON.stringify([u.group,u.name])||Date.now()-p.at>180000)lb2Fail_('確認已失效，請重新操作。');
  if(p.plan.kind==='批次加分'){
    if(p.writeEnabled!==lb2Writes_(uid)){c.remove(lb2PendingKey_(uid));lb2Fail_('寫入模式已變更，請重新操作。');}
    const m=/^第\s*(\d+)\s*筆\s*[:：]?\s*([+＋]?\s*\d+\s*分?)$/.exec(normalized);
    if(!m)return lb2Result_('批次尚未送出。請用「第2筆 50」修正指定分數，或重貼整批資料。', [lb2Button_('確認送出','確認 '+p.token),lb2Button_('取消','取消 '+p.token)]);
    const i=+m[1]-1,items=p.parts[1].map(x=>x.slice());
    if(!items[i])lb2Fail_('找不到指定筆數，請核對編號。');
    items[i][2]=lb2BonusPointsText_(m[2]);
    return lb2Preview_(u,uid,['批次加分',items]);
  }
  if(!['加分','請假','修改出席'].includes(p.plan.kind))return {success:true,silent:true};
  if(p.writeEnabled!==lb2Writes_(uid)){c.remove(lb2PendingKey_(uid));lb2Fail_('寫入模式已變更，請重新操作。');}
  if(!valid(p.plan.kind,normalized))return lb2Result_('尚未送出。請使用原確認按鈕，或輸入新的'+(p.plan.kind==='加分'?'分數':'出席狀態')+'。');
  const parts=[...p.parts];parts[parts.length-2]=normalized;
  return lb2Preview_(u,uid,parts);
}
function lb2Read_(u,parts){
  const [cmd,...a]=parts;
  if(['選單','測試','測試選單','功能','我的帳號'].includes(cmd)&&a.length===0)return lb2Menu_(u);
  if(['出席狀態','簽到'].includes(cmd)){
    if(cmd==='簽到'&&a.length)lb2Fail_('組員簽到只能本人進行。');
    let t={group:u.group,name:u.name};
    if(a.length){lb2Require_(u,['admin','teacher','leader']);if(a.length>2)lb2Fail_('格式：出席狀態｜姓名，或出席狀態｜組別｜姓名。');t=lb2Target_(u,a.length===2?a[0]:u.group,a[a.length-1]);}
    const rec=lb2Attendance_(t.group,t.name);
    const message=t.group+' '+t.name+'\n今天 '+lb2Date_()+'\n'+lb2AttendanceText_(rec);
    if(cmd==='簽到')return rec?lb2Result_(message+'\n已有出席紀錄，不能再次自行簽到；請聯絡組長以上人員。'):lb2Result_(message+'\n請開啟正式網站，使用原有 GPS 簽到。',[],'https://chy0205.github.io/0116-17/');
    return lb2Result_(message);
  }
  if(cmd==='組員名單'||cmd==='組別清單'){
    lb2Require_(u,['admin','teacher','leader']);
    const rows=lb2Users_();
    if(cmd==='組別清單'){
      lb2Require_(u,['admin','teacher']);
      const groups=[...new Set(rows.map(r=>String(r[0]||'').trim()).filter(Boolean))];
      return lb2Result_('組別清單：\n'+groups.slice(0,100).join('、')+'\n輸入：組員名單｜組別'+(groups.length>100?'\n更多組別請至網站查看。':''));
    }
    if(a.length>1)lb2Fail_('格式：組員名單｜組別。');
    const group=lb2Group_(u,a[0]);
    const names=rows.filter(r=>String(r[0]||'').trim()===group).map(r=>String(r[1]||'').trim()).filter(Boolean);
    const message=group+'（'+names.length+' 人）\n'+names.slice(0,100).join('、')+(names.length>100?'\n完整名單請至網站查看。':'')+'\n可輸入：出席狀態｜姓名';
    return lb2Result_(message,u.roles.some(r=>['admin','teacher'].includes(r))?[lb2Button_('組別清單','組別清單')]:[]);
  }
  if(cmd==='最新公告'&&a.length===0){
    const sh=lb2SS_().getSheetByName('Bulletin');
    const rows=sh&&sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,5).getValues():[];
    const out=rows.reverse().filter(r=>String(r[4]||'Y').toUpperCase()!=='N').slice(0,3).map(r=>String(r[1]||'')+'\n'+String(r[2]||'').slice(0,1000));
    return lb2Result_(out.length?out.join('\n\n────────\n\n'):'目前沒有公告。',[],'https://chy0205.github.io/0116-17/');
  }
  if(cmd==='考試狀態'&&a.length===0){
    const c=lb2Config_(),open=v4QuizWindow(c);
    return lb2Result_('隨堂測驗：'+(open?'開放中':'未開放')+'\n'+LB2_EXAM_.filter(k=>c[k]).map(k=>k+'：'+(c[k].start||'未設定')+' ～ '+(c[k].end||'未設定')).join('\n'),[],open?'https://chy0205.github.io/0116-17/':'');
  }
  return null;
}
function lineBotCommand_(p){
  try{
    const props=PropertiesService.getScriptProperties(),secret=props.getProperty('LINE_BOT_BRIDGE_SECRET')||'',allowed=props.getProperty('LINE_BOT_TEST_USER_ID')||'';
    const uid=p.userId,ts=p.timestamp,sig=p.signature,raw=p.payload;
    const denied={success:false,error:'LINE 身分驗證未通過'};
    if(!/^[a-f0-9]{64}$/.test(secret)||!lb2Allowed_(props,uid)||
      !Number.isSafeInteger(ts)||Math.abs(Date.now()-ts)>60000||typeof sig!=='string'||!/^[a-f0-9]{64}$/.test(sig)||typeof raw!=='string'||raw.length>8000)return denied;
    const expected=Utilities.computeHmacSha256Signature('17|lineBotCommand|'+ts+'|'+uid+'|'+raw,secret,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
    let diff=0;for(let i=0;i<64;i++)diff|=expected.charCodeAt(i)^sig.charCodeAt(i);
    if(diff!==0)return denied;
    const payload=JSON.parse(raw);
    if(!payload||typeof payload.text!=='string'||payload.text.length>3000||!Number.isSafeInteger(payload.eventTime)||Math.abs(Date.now()-payload.eventTime)>600000)return denied;
    const text=payload.text.trim();
    if(/^解析測試[ \t\u3000]+/.test(text)){
      const u=lb2Actor_(uid),content=text.replace(/^解析測試[ \t\u3000]+/,'');
      lb2Require_(u,['admin','teacher','leader']);
      const r=lb2Natural_(u,uid,content,true);
      return lb2Result_('17 LINE 聊天後端版本：17-public-r3\n'+(r?r.message:'未找到可操作的姓名或格式。請核對正式名單與組別。')+'\n此功能不會寫入資料。');
    }
    if(['LINE版本','系統版本','LINE 版本'].includes(text)){
      const u=lb2Actor_(uid);
      return lb2Result_('17 LINE 聊天後端版本：17-public-r3\n目前帳號：'+u.group+' '+u.name+'\n權限：'+u.roles.map(r=>LB2_ROLES_[r]).join('、')+'\n正式寫入：'+(lb2Writes_(uid)?'已開啟':'未開啟'));
    }
    const match=/^(確認|取消) ([a-f0-9]{32})$/.exec(text);
    if(match)return v2WithLock(()=>lb2Confirm_(lb2Actor_(uid),uid,match[2],match[1]==='取消'));
    if(/^(?:【\s*批次加分\s*】|批次加分)[ \t]*(?:\r\n|\n|\r|$)/.test(text))
      return v2WithLock(()=>lb2BatchReport_(lb2Actor_(uid),uid,text));
    if(/^(?:【\s*加分回報\s*】|加分回報)[ \t]*(?:\r\n|\n|\r|$)/.test(text))
      return v2WithLock(()=>lb2BonusReport_(lb2Actor_(uid),uid,text));
    if(/^加分[ \t\u3000]+/.test(text)&&!/^加分[ \t\u3000]+[|｜]/.test(text))
      return v2WithLock(()=>lb2SpaceBonus_(lb2Actor_(uid),uid,text));
    const parts=text.split(/[|｜]/).map(v=>v.trim()),cmd=parts[0];
    const writeKinds=['請假','修改出席','加分','發布公告','立即開考','考試時間','關閉考試'];
    if(writeKinds.includes(cmd)&&!(parts.length===1&&['請假','修改出席','加分','發布公告','考試時間'].includes(cmd))){
      return v2WithLock(()=>lb2Preview_(lb2Actor_(uid),uid,parts));
    }
    if(['選組','選人','選狀態','選備註','原因'].includes(cmd))return v2WithLock(()=>lb2Guide_(lb2Actor_(uid),uid,parts));
    const known=['選單','測試','測試選單','功能','我的帳號','出席狀態','簽到','組員名單','組別清單','最新公告','考試狀態','請假','修改出席','加分','發布公告','設定考試','立即開考','考試時間','關閉考試'];
    if(!known.includes(cmd))return v2WithLock(()=>lb2FreeText_(uid,text));
    const user=lb2Actor_(uid);
    if(parts.length===1&&['選單','測試','測試選單','功能','我的帳號','請假','修改出席','加分','發布公告','設定考試','考試時間'].includes(cmd)){
      const c=CacheService.getScriptCache();c.remove(lb2GuideKey_(uid));c.remove(lb2PendingKey_(uid));
    }
    if(parts.length===1&&['請假','修改出席','加分','發布公告','設定考試','考試時間'].includes(cmd)){
      lb2Require_(user,['發布公告','設定考試','考試時間'].includes(cmd)?['admin','teacher']:['admin','teacher','leader']);
      if(['請假','修改出席','加分'].includes(cmd)){
        return lb2Guide_(user,uid,['選人',cmd,user.group,'0']);
      }
      return lb2Help_(user,cmd);
    }
    return lb2Read_(user,parts)||lb2Result_('請輸入「選單」查看可用功能。');
  }catch(e){return e&&e.lb2Safe?lb2Result_(e.message,[],e.lb2Url||''):{success:false,error:'暫時無法完成操作，請稍後查詢正式資料。'};}
}
// 請在指定測試者完成唯讀/預覽測試後才由 Apps Script 擁有者手動執行。
function enableLineBotPilotWrites(){PropertiesService.getScriptProperties().setProperty('LINE_BOT_WRITE_ENABLED','true');}
function disableLineBotPilotWrites(){PropertiesService.getScriptProperties().deleteProperty('LINE_BOT_WRITE_ENABLED');}

// 十七期多人模式：讀取與寫入分開設定，原試點開關不受影響。
function enableLineBotPublicRead(){
  v2WithLock(()=>{
    const props=PropertiesService.getScriptProperties();
    if(props.getProperty('LINE_BOT_PUBLIC_ENABLED')!=='true'){
      props.deleteProperty('LINE_BOT_PUBLIC_WRITE_ENABLED');
      props.setProperty('LINE_BOT_PUBLIC_ENABLED','true');
    }
  });
}
function enableLineBotPublicWrites(){
  v2WithLock(()=>{
    const props=PropertiesService.getScriptProperties();
    if(props.getProperty('LINE_BOT_PUBLIC_ENABLED')!=='true')throw Error('請先執行 enableLineBotPublicRead');
    props.setProperty('LINE_BOT_PUBLIC_WRITE_ENABLED','true');
  });
}
function disableLineBotPublicWrites(){
  v2WithLock(()=>PropertiesService.getScriptProperties().deleteProperty('LINE_BOT_PUBLIC_WRITE_ENABLED'));
}
function disableLineBotPublic(){
  v2WithLock(()=>{
    const props=PropertiesService.getScriptProperties();
    props.deleteProperty('LINE_BOT_PUBLIC_WRITE_ENABLED');
    props.deleteProperty('LINE_BOT_PUBLIC_ENABLED');
  });
}
