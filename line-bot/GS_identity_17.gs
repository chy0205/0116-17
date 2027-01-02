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
     !lb2Allowed_(props,uid)||!Number.isSafeInteger(ts)||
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
function lb2Menu_(u,uid){
  const labels=['我的帳號','出席狀態','簽到','最新公告','統計圖表'];
  if(uid&&lbhwEnabled_(uid))labels.push('交作業');
  if(uid&&lbhwaManageEnabled_(uid))labels.push(lbhwaAdmin_(u)?'設定作業':'作業紀錄');
  if(u.roles.some(r=>['admin','teacher'].includes(r)))labels.push('考試狀態');
  if(lb2IsStaff_(u))labels.push('代為簽到','組員名單','請假','修改出席','加分','批次加分');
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

 // Indonesian attendance report: only explicit hadir is actionable.
function lb2AttendanceReportCandidate_(text){
  return /(?:^|\n)\s*Nama[ \t]+lapor[ \t]*(?:\r?\n|$)/i.test(text);
}
function lb2AttendanceReportParse_(text){
  const lines=text.replace(/\r\n?/g,'\n').split('\n');
  const header=lines.findIndex(l=>/^\s*Nama[ \t]+lapor\s*$/i.test(l));
  if(header<0)lb2Fail_('找不到出席名單表頭 Nama lapor。');
  const top=lines.slice(0,header).join('\n');
  const dates=[...top.matchAll(/\b(\d{1,2})\/(\d{1,2})\/(\d{4})\b/g)];
  if(dates.length!==1)lb2Fail_('請在表頭保留唯一回報日期（日/月/年）。');
  const [,d,m,y]=dates[0], dt=new Date(Date.UTC(+y,+m-1,+d));
  if(dt.getUTCFullYear()!==+y||dt.getUTCMonth()!==+m-1||dt.getUTCDate()!==+d)lb2Fail_('回報日期無效。');
  const date=y+'/'+m.padStart(2,'0')+'/'+d.padStart(2,'0');
  const weekdays=['Minggu','Senin','Selasa','Rabu','Kamis','Jumat','Sabtu'];
  const day=top.match(/\b(Minggu|Senin|Selasa|Rabu|Kamis|Jumat|Sabtu)\b/i);
  const warning=day&&day[0].toLowerCase()!==weekdays[dt.getUTCDay()].toLowerCase()?'原文星期與日期不符；依數字日期預覽，請核對後才確認。':'';
  const names=[],blank=[],seen=new Set();
  for(const raw of lines.slice(header+1)){
    const line=raw.trim();if(!line)continue;
    const match=/^(?:\d{1,5}[ \t.、]*)?([\p{Script=Han}]+(?:[ \t\u3000]+[\p{Script=Han}]+)*?)(?:[ \t\u3000]+(hadir|正常出席))?$/iu.exec(line);
    if(!match)lb2Fail_('無法辨識名單列：'+line.slice(0,80)+'。請修正後重貼，未寫入。');
    const name=match[1].trim(),key=lb2NameKey_(name);
    if(seen.has(key))lb2Fail_('名單有重複姓名：'+name+'，請核對後重貼。');
    seen.add(key);(match[2]?names:blank).push(name);
  }
  if(!names.length)lb2Fail_('沒有標記 hadir 或正常出席的人員；未異動任何資料。');
  if(names.length>40)lb2Fail_('每批最多40位正常出席人員，請分批。');
  return {date,names,blank:blank.length,warning};
}
function lb2AttendanceReportPlan_(u,text){
  lb2Require_(u,['admin','teacher','leader']);
  const parsed=lb2AttendanceReportParse_(text),today=lb2Date_();
  const header=text.split(/\r?\n/).slice(0,text.split(/\r?\n/).findIndex(l=>/^\s*Nama[ \t]+lapor\s*$/i.test(l))).join('\n');
  const terms=[...header.matchAll(/\bCHB[ \t]*(\d{1,2})\b/gi)].map(m=>m[1].padStart(2,'0'));
  if(terms.some(t=>t!=='17'))lb2Fail_('回報班期與目前平台 17 不符，未送出。請先切換至正確班期。');
  if(parsed.date>today)lb2Fail_('不能預先登記未來日期的出席。');
  const sheet=lb2SS_().getSheetByName('簽到'+parsed.date);
  if(parsed.date!==today&&!sheet)lb2Fail_('找不到指定日期的正式簽到工作表：'+parsed.date+'；未寫入，請核對日期。');
  if(sheet&&sheet.getLastRow()>0&&JSON.stringify(sheet.getRange(1,1,1,5).getValues()[0])!==JSON.stringify(['時間','組別','姓名','狀態','備註']))lb2Fail_('簽到工作表欄位不符，未寫入。');
  const cross=u.roles.some(r=>['admin','teacher'].includes(r)),roster=lb2Users_(),items=[],errors=[];
  for(const name of parsed.names){
    const matches=roster.filter(r=>(cross||String(r[0]).trim()===u.group)&&String(r[0]).trim()!==String(r[1]).trim()&&lb2NameKey_(r[1])===lb2NameKey_(name));
    if(matches.length!==1){errors.push(name+'（'+(matches.length?'同名':'找不到可操作帳號')+'）');continue;}
    const t=lb2Target_(u,String(matches[0][0]).trim(),String(matches[0][1]).trim());
    const old=attendanceLatestRow_(sheet,t.group,t.name);
    items.push({...t,old:old?{row:old.row,time:attendanceTime_(old.data[0]),status:String(old.data[3]||''),reason:String(old.data[4]||'')}:null});
  }
  if(errors.length)lb2Fail_('請先核對以下姓名，整批尚未送出：\n'+errors.join('\n'));
  const summary='批次正常出席｜'+parsed.date+'\n正常出席：'+items.length+' 人；空白略過：'+parsed.blank+' 人\n'+(parsed.warning?parsed.warning+'\n':'')+items.map((x,i)=>(i+1)+'. '+x.group+' '+x.name+'：'+(x.old?x.old.status:'尚無紀錄')+' → 正常出席').join('\n')+'\n保留原備註；空白人員不異動。';
  return {kind:'批次出席',date:parsed.date,items,summary};
}
function lb2ApplyAttendanceReport_(u,plan){
  if(plan.date===lb2Date_()){
    for(const x of plan.items){
      const r=v2SignInLocked_({group:x.group,name:x.name,leaveType:'正常出席'},u);
      if(!r||r.success!==true)throw Error('attendance write not confirmed');
    }
    return {success:true};
  }
  // Historical corrections only on an existing, validated attendance sheet.
  // New rows use the actual entry timestamp, never an invented GPS or arrival time.
  const sh=lb2SS_().getSheetByName('簽到'+plan.date);
  if(!sh)throw Error('attendance sheet missing');
  for(const x of plan.items){
    if(x.old&&x.old.status==='正常出席')continue;
    if(x.old)sh.getRange(x.old.row,4).setValue('正常出席');
    else sh.appendRow([new Date(),attendanceText_(x.group),attendanceText_(x.name),'正常出席','']);
    SpreadsheetApp.flush();
    logAction(x.name,x.group,'批次補登出席','日期：'+plan.date+'；原狀態：'+(x.old?x.old.status:'尚無紀錄')+'；新狀態：正常出席；LINE人工代登',u.name);
  }
  return {success:true};
}

function lb2Plan_(u,parts){
  const [cmd,...args]=parts;
  if(cmd==='批次出席')return lb2AttendanceReportPlan_(u,args[0]);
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
      if(t.group===t.name)lb2Fail_('組別加分帳號不能修改出席。');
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
// Scoped to a single signed execution; private cache keys remain byte-for-byte unchanged.
let lb2GroupContext_='';
function lb2ChatHash_(uid){return lineHash_(lb2GroupContext_?uid+'|'+lb2GroupContext_:uid);}
function lb2PendingKey_(uid){return 'LB2_PENDING_'+lb2ChatHash_(uid);}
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
  if(plan.kind==='批次出席')return lb2ApplyAttendanceReport_(u,plan);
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

function lb2GuideKey_(uid){return 'LB2_GUIDE_'+lb2ChatHash_(uid);}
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
  if(!['請假','修改出席','加分','代為簽到'].includes(kind))lb2Fail_('不支援的操作。');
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
    const names=lb2Users_().filter(r=>String(r[0]||'').trim()===group).map(r=>String(r[1]||'').trim()).filter(v=>v&&!/[|｜]/.test(v)&&(kind!=='代為簽到'||v!==group));
    const page=lb2Page_(names,a[2]),make=i=>'選人｜'+kind+'｜'+group+'｜'+i;
    const buttons=page.items.map(n=>lb2Button_(n.slice(0,20),'選狀態｜'+kind+'｜'+group+'｜'+n));
    if(page.prev)buttons.push(lb2Button_('上一頁',make(page.index-1)));
    if(page.next)buttons.push(lb2Button_('下一頁',make(page.index+1)));
    if(u.roles.some(r=>['admin','teacher'].includes(r)))buttons.push(lb2Button_('其他組別','選組｜'+kind+'｜0'));
    if(kind==='代為簽到')return lb2Result_(group+'｜代為簽到\n請選擇組員，或輸入「姓名 正常出席」。',buttons);
    return lb2Result_(group+'｜'+kind+'\n請選擇組員（共 '+names.length+' 人）。\n亦可直接輸入：'+kind+'｜姓名｜'+(kind==='加分'?'分數':'狀態')+'｜原因'+(kind==='加分'?'\n也可直接貼上「【加分回報】」多行表格。':''),buttons);
  }
  if(a.length<3)lb2Fail_('格式錯誤。');
  if(kind==='代為簽到'){
    if(cmd!=='選狀態'||a.length!==3)lb2Fail_('格式錯誤。');
    const t=lb2Target_(u,a[1],a[2]);
    if(t.group===t.name)lb2Fail_('組別加分帳號不能簽到。');
    return lb2Preview_(u,uid,['修改出席',t.group,t.name,'正常出席','保留']);
  }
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
function lb2Read_(u,parts,uid){
  const [cmd,...a]=parts;
  if(['選單','測試','測試選單','功能','我的帳號'].includes(cmd)&&a.length===0)return lb2Menu_(u,uid);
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
  if(cmd==='最新公告')return lb2AnnRead_(a,'https://chy0205.github.io/0116-17/');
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
      !Number.isSafeInteger(ts)||Math.abs(Date.now()-ts)>60000||typeof sig!=='string'||!/^[a-f0-9]{64}$/.test(sig)||typeof raw!=='string'||raw.length>7100000)return denied;
    const payload=JSON.parse(raw);
    const groupMode=!!payload&&Object.prototype.hasOwnProperty.call(payload,'groupId');
    if(groupMode&&(typeof payload.groupId!=='string'||!/^C[0-9a-f]{32}$/.test(payload.groupId)||payload.media))return denied;
    const expected=Utilities.computeHmacSha256Signature('17|'+(groupMode?'lineBotGroupCommand':'lineBotCommand')+'|'+ts+'|'+uid+'|'+raw,secret,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
    let diff=0;for(let i=0;i<64;i++)diff|=expected.charCodeAt(i)^sig.charCodeAt(i);
    if(diff!==0)return denied;
    if(!payload||typeof payload.text!=='string'||payload.text.length>3000||!Number.isSafeInteger(payload.eventTime)||Math.abs(Date.now()-payload.eventTime)>600000)return denied;
    const text=payload.text.trim();
    if(groupMode)return lb2GroupCommand_(uid,payload);
    if((raw.length>8000||payload.media)&&text!=='__HW_MEDIA__')return denied;
    if(lb2AttendanceReportCandidate_(text))return v2WithLock(()=>lb2Preview_(lb2Actor_(uid),uid,['批次出席',text]));
    return lb2DispatchCommand_(uid,payload,text);
  }catch(e){return e&&e.lb2Safe?lb2Result_(e.message,[],e.lb2Url||''):{success:false,error:'暫時無法完成操作，請稍後查詢正式資料。'};}
}
function lb2DispatchCommand_(uid,payload,text){
    if(lbhwaSpecial_(text))return v2WithLock(()=>lbhwaRoute_(uid,text));
    if(lbhwSpecial_(text)||CacheService.getScriptCache().get(lbhwKey_(uid))){
      const homework=v2WithLock(()=>lbhwRoute_(uid,payload));
      if(homework)return homework;
    }
    if(/^解析測試[ \t\u3000]+/.test(text)){
      const u=lb2Actor_(uid),content=text.replace(/^解析測試[ \t\u3000]+/,'');
      lb2Require_(u,['admin','teacher','leader']);
      const r=lb2Natural_(u,uid,content,true);
      return lb2Result_('17 LINE 聊天後端版本：17-group-r1\n'+(r?r.message:'未找到可操作的姓名或格式。請核對正式名單與組別。')+'\n此功能不會寫入資料。');
    }
    if(['LINE版本','系統版本','LINE 版本'].includes(text)){
      const u=lb2Actor_(uid);
      return lb2Result_('17 LINE 聊天後端版本：17-group-r1\n目前帳號：'+u.group+' '+u.name+'\n權限：'+u.roles.map(r=>LB2_ROLES_[r]).join('、')+'\n正式寫入：'+(lb2Writes_(uid)?'已開啟':'未開啟'));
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
    if(['統計圖表','出席圖表','作業圖表','加分圖表','成績圖表'].includes(cmd)){
      const u=lb2Actor_(uid);const c=CacheService.getScriptCache();c.remove(lb2GuideKey_(uid));c.remove(lb2PendingKey_(uid));return lbstRoute_(u,parts);
    }
    if(cmd==='代為簽到'){
      if(parts.length!==1)lb2Fail_('請輸入「姓名 正常出席」或點選代為簽到。');
      return v2WithLock(()=>{const u=lb2Actor_(uid);lb2Require_(u,['admin','teacher','leader']);return lb2Guide_(u,uid,['選人',cmd,u.group,'0']);});
    }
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
    return lb2Read_(user,parts,uid)||lb2Result_('請輸入「選單」查看可用功能。');
}
function lb2GroupCommand_(uid,payload){
  const previous=lb2GroupContext_;
  lb2GroupContext_=payload.groupId;
  const done=r=>({...r,groupMode:true});
  try{
    const u=lb2Actor_(uid);
    lb2Require_(u,['admin','teacher','leader']);
    const text=payload.text.trim(),parts=text.split(/[｜|]/).map(v=>v.trim()),cmd=parts[0];
    if(['選單','功能','測試','測試選單'].includes(cmd)){
      const labels=['代為簽到','請假','修改出席','加分','批次加分','最新公告','統計圖表','未交名單'];
      if(u.roles.some(r=>['admin','teacher'].includes(r)))labels.push('發布公告','設定考試','考試狀態');
      return done(lb2Result_('群組管理指令（每次請加班期）\n例如：17 姓名 正常出席\n17 加分圖表\n私人資料與附件請至一對一聊天室。',labels.map(s=>lb2Button_(s,s))));
    }
    if(/^(__HW_|交作業|作業(?:選主題|頁|選項|下一題|略過|上一題|心得完成|清除心得|附件完成|移除附件|修改|預覽頁|暫停|放棄|重新開始|內容)|確認作業|取消作業|個人作業紀錄|作業紀錄|繳交紀錄|出席狀態|簽到|我的帳號|LINE ?版本|系統版本|解析測試)/.test(text)||
       (['統計圖表','出席圖表','作業圖表','加分圖表','成績圖表'].includes(cmd)&&parts[1]==='本人')){
      return done(lb2Result_('此功能請在私人聊天室使用，避免在群組公開個人資料。'));
    }
    if(payload.text.length>3000)return done(lb2Result_('訊息太長。'));
    // Staff permissions, validation, locks and receipt tokens are still enforced by the original dispatcher.
    return done(lb2DispatchCommand_(uid,payload,text));
  }catch(e){return done(e&&e.lb2Safe?lb2Result_(e.message,[],e.lb2Url||''):{success:false,error:'群組操作未完成'});}
  finally{lb2GroupContext_=previous;}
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


// LINE homework pilot. Uses the existing HomeworkSettings, original Drive folder and homework writer.
const LBHW_TTL_=1800,LBHW_FILE_BYTES_=5*1024*1024;
function lbhwKey_(uid){return 'LBHW_'+lb2ChatHash_(uid);}
function lbhwEnabled_(uid){
  const p=PropertiesService.getScriptProperties();
  return lb2Allowed_(p,uid)&&p.getProperty('LINE_HOMEWORK_ENABLED')==='true'&&
    (uid===p.getProperty('LINE_BOT_TEST_USER_ID')||p.getProperty('LINE_HOMEWORK_PUBLIC_ENABLED')==='true');
}
function enableLineHomeworkPilot(){PropertiesService.getScriptProperties().setProperty('LINE_HOMEWORK_ENABLED','true');}
function enableLineHomeworkPublic(){v2WithLock(()=>{
  const p=PropertiesService.getScriptProperties();
  if(p.getProperty('LINE_HOMEWORK_ENABLED')!=='true')throw Error('請先開啟作業試點');
  p.setProperty('LINE_HOMEWORK_PUBLIC_ENABLED','true');
});}
function disableLineHomeworkPublic(){PropertiesService.getScriptProperties().deleteProperty('LINE_HOMEWORK_PUBLIC_ENABLED');}
function disableLineHomework(){v2WithLock(()=>{
  const p=PropertiesService.getScriptProperties();p.deleteProperty('LINE_HOMEWORK_ENABLED');p.deleteProperty('LINE_HOMEWORK_PUBLIC_ENABLED');
});}
function lbhwConfig_(){
  const sh=lb2SS_().getSheetByName('HomeworkSettings');
  if(!sh||sh.getLastRow()<2)return [];
  const rows=sh.getRange(2,1,sh.getLastRow()-1,Math.min(5,sh.getLastColumn())).getValues(),topics=[];
  for(const r of rows){
    const topic=String(r[0]||'').trim();if(!topic)continue;
    let arr;
    try{arr=r[2]?JSON.parse(String(r[2])):[];}catch(e){lb2Fail_('作業設定格式異常，請老師確認。');}
    if(!Array.isArray(arr))lb2Fail_('作業題目設定異常，請老師確認。');
    const questions=arr.map(q=>({q:String(q.q||'').trim(),type:q.type==='text'?'text':q.type==='radio'?'radio':'checkbox',required:!!q.required,opts:Array.isArray(q.opts)?q.opts.map(String):[],img:String(q.img||'')}));
    // Original writer identifies question columns by header: reject collisions or formulas rather than corrupt core columns.
    const headers=['時間戳記','組別','姓名','作業主題','心得內容','參考網址'],seen=new Set(headers);
    for(const q of questions){
      if(!q.q||seen.has(q.q)||q.q.startsWith('=')||q.q.length>1500||q.opts.some(x=>!x||x.length>500)||new Set(q.opts).size!==q.opts.length||q.opts.length>100||q.type!=='text'&&!q.opts.length)
        lb2Fail_('作業「'+topic+'」的題目設定有重複或無效欄位，請老師確認。');
      seen.add(q.q);
    }
    const minChars=Math.max(0,parseInt(r[1],10)||0),maxFiles=r[4]===''||r[4]===undefined?1:Math.max(0,parseInt(r[4],10)||0);
    if(topics.some(c=>c.topic===topic))lb2Fail_('有重複作業主題，請老師確認。');
    if(topic.length>80||questions.length>80||maxFiles>50)lb2Fail_('作業設定超出 LINE 試點支援範圍，請老師確認。');
    topics.push({topic,minChars,showReflection:r[3]!=='N',questions,maxFiles});
  }
  return topics;
}
function lbhwSave_(uid,d){
  d.at=Date.now();const raw=JSON.stringify(d);
  if(Utilities.newBlob(raw).getBytes().length>85000)lb2Fail_('作業內容過長，請精簡後再試。');
  CacheService.getScriptCache().put(lbhwKey_(uid),raw,LBHW_TTL_);
}
function lbhwLoad_(uid,u){
  const raw=CacheService.getScriptCache().get(lbhwKey_(uid));if(!raw)return null;
  const d=JSON.parse(raw);
  if(d.binding!==u.bindingId||JSON.stringify(d.actor)!==JSON.stringify([u.group,u.name])||Date.now()-d.at>LBHW_TTL_*1000)return null;
  return d;
}
function lbhwClear_(uid){CacheService.getScriptCache().remove(lbhwKey_(uid));}
function lbhwButton_(label,cmd,d,...args){return lb2Button_(label,[cmd,d.id,...args].join('｜'));}
function lbhwNew_(u,uid){
  const topics=lbhwConfig_().filter(c=>lbhwaOpen_(c.topic)).map(c=>c.topic);
  if(!topics.length)return lb2Result_('目前沒有設定作業主題。');
  const d={id:Utilities.getUuid().replace(/-/g,''),actor:[u.group,u.name],binding:u.bindingId,stage:'topics',topics,page:0,paused:false};
  lbhwSave_(uid,d);return lbhwShow_(d);
}
function lbhwShow_(d){
  const b=(label,cmd,...a)=>lbhwButton_(label,cmd,d,...a);
  const buttons=[];
  if(d.stage==='topics'){
    const start=d.page*8,items=d.topics.slice(start,start+8);
    items.forEach((t,i)=>buttons.push(b(t.slice(0,20),'作業選主題',start+i)));
    if(start>0)buttons.push(b('上一頁','作業頁',d.page-1));
    if(start+8<d.topics.length)buttons.push(b('下一頁','作業頁',d.page+1));
    buttons.push(b('取消作業','作業放棄'));
    return lb2Result_('請選擇作業主題：\n'+items.map((t,i)=>(start+i+1)+'. '+t).join('\n'),buttons);
  }
  const title='作業：'+d.cfg.topic;
  if(d.stage==='question'){
    const q=d.cfg.questions[d.index],a=d.answers[d.index],selected=Array.isArray(a)?a:[];
    let msg=title+'\n第 '+(d.index+1)+' / '+d.cfg.questions.length+' 題'+(q.required?'（必填）':'（選填）')+'\n'+q.q;
    if(q.img&&/^https?:\/\//i.test(q.img))msg+='\n題目圖片：'+q.img;
    if(q.type==='text'){
      msg+='\n請直接輸入答案。'+(typeof a==='string'&&a?'\n目前答案：'+a:'');
      if(typeof a==='string'&&a)buttons.push(b('保留答案','作業下一題',d.index));
    }else{
      msg+='\n'+q.opts.map((o,i)=>(i+1)+'. '+(selected.includes(i)?'✓ ':'')+o).join('\n');
      if(q.type==='radio')msg+='\n請按選項或輸入選項編號。';
      else msg+='\n可輸入多個編號，例如 1 3；也可逐一點選，完成後按下一題。';
      // Long option lists can always be answered by number, without hidden choices.
      if(q.opts.length<=8)q.opts.forEach((o,i)=>buttons.push(b((selected.includes(i)?'✓ ':'')+(i+1)+'. '+o.slice(0,15),'作業選項',d.index,i)));
      if(q.type==='checkbox')buttons.push(b('下一題','作業下一題',d.index));
    }
    if(!q.required)buttons.push(b('略過','作業略過',d.index));
    if(d.index>0)buttons.push(b('上一題','作業上一題'));
    buttons.push(b('取消作業','作業放棄'));
    if(msg.length>4400)lb2Fail_('題目文字過長，請由原網站查看。');
    return lb2Result_(msg,buttons);
  }
  if(d.stage==='reflection'){
    const n=d.reflection.length;
    buttons.push(b('完成心得','作業心得完成'),b('清除心得','作業清除心得'));
    if(d.cfg.questions.length)buttons.push(b('上一題','作業上一題'));
    buttons.push(b('取消作業','作業放棄'));
    return lb2Result_(title+'\n請直接輸入心得，可分多則接續。\n至少 '+d.cfg.minChars+' 字，目前 '+n+' 字。'+(n?'\n'+d.reflection.slice(-1000):'')+'\n完成後請按「完成心得」。',buttons);
  }
  if(d.stage==='files'){
    if(d.cfg.maxFiles>0)buttons.push(b('完成附件','作業附件完成'));
    if(d.files.length)buttons.push(b('移除最後一個','作業移除附件'));
    if(d.cfg.showReflection||d.cfg.questions.length)buttons.push(b('上一步','作業上一題'));
    buttons.push(b('取消作業','作業放棄'));
    return lb2Result_(title+'\n附件 '+d.files.length+' / '+d.cfg.maxFiles+' 個（選填）。\n可直接傳送照片、檔案或貼上連結，每個檔案上限 5 MB。\n上傳到原作業 Drive 資料夾，完成後按「完成附件」。'+(d.files.length?'\n'+d.files.map((f,i)=>(i+1)+'. '+f.name).join('\n'):'')+'\n注意：取消草稿不會自動刪除已上傳至 Drive 的檔案。',buttons);
  }
  if(d.stage==='review'){
    const review=title+'\n繳交人：'+d.actor.join(' ')+'\n'+(d.cfg.showReflection?'心得：\n'+d.reflection+'\n':'')+d.cfg.questions.map((q,i)=>q.q+'：'+lbhwAnswer_(q,d.answers[i])).join('\n')+'\n附件：'+(d.files.length?d.files.map((f,i)=>(i+1)+'. '+f.name).join('\n'):'無')+'\n'+(d.writeEnabled?'確認後將寫入原試算表。':'目前為預覽模式，不會寫入作業。');
    // Long reviews are not truncated; the draft can be reviewed in separate numbered pages.
    const chunks=lbhwReviewChunks_(review),page=Math.min(d.reviewPage||0,chunks.length-1);
    buttons.push(lb2Button_('確認繳交','確認作業 '+d.token),b('修改內容','作業修改'));
    if(page>0)buttons.push(b('上一頁','作業預覽頁',page-1));
    if(page+1<chunks.length)buttons.push(b('下一頁','作業預覽頁',page+1));
    buttons.push(b('暫停作業','作業暫停'),b('取消作業','作業放棄'));
    return lb2Result_('繳交確認（'+(page+1)+'/'+chunks.length+'）\n'+chunks[page],buttons);
  }
  lb2Fail_('作業草稿已失效，請重新操作。');
}
function lbhwReviewChunks_(s){
  const chunks=[];for(let i=0;i<s.length;i+=3300)chunks.push(s.slice(i,i+3300));
  return chunks.length?chunks:[''];
}
function lbhwAnswer_(q,a){
  if(q.type==='text')return typeof a==='string'&&a?a:'未作答';
  return Array.isArray(a)&&a.length?a.map(i=>q.opts[i]).join(', '):'未作答';
}
function lbhwValidate_(d){
  if(!d.cfg||!d.answers||!d.files||!Array.isArray(d.answers)||!Array.isArray(d.files))lb2Fail_('作業草稿不完整。');
  if(d.cfg.showReflection&&d.reflection.trim().length<d.cfg.minChars)lb2Fail_('心得字數不足 '+d.cfg.minChars+' 字。');
  d.cfg.questions.forEach((q,i)=>{
    const a=d.answers[i];
    if(q.type==='text'){
      if(typeof a!=='string'||a.length>3000||q.required&&!a.trim())lb2Fail_('第 '+(i+1)+' 題尚未完成。');
    }else if(!Array.isArray(a)||a.some(n=>!Number.isInteger(n)||n<0||n>=q.opts.length)||new Set(a).size!==a.length||q.type==='radio'&&a.length>1||q.required&&!a.length)lb2Fail_('第 '+(i+1)+' 題尚未完成。');
  });
  if(d.files.length>d.cfg.maxFiles||d.files.some(f=>!f||!/^https?:\/\//i.test(f.url)||f.url.length>1200))lb2Fail_('附件數量或網址有誤。');
}
function lbhwFresh_(d){
  lbhwaAssertOpen_(d.cfg.topic);
  const cfg=lbhwConfig_().find(c=>c.topic===d.cfg.topic);
  if(!cfg||JSON.stringify(cfg)!==JSON.stringify(d.cfg))lb2Fail_('作業設定已變更，請回到交作業重新選擇主題。');
}
function lbhwNext_(uid,d){
  if(d.stage==='question'&&d.index+1<d.cfg.questions.length){d.index++;}
  else if(d.stage==='question'){
    d.stage=d.cfg.showReflection?'reflection':d.cfg.maxFiles?'files':'review';
  }else if(d.stage==='reflection'){d.stage=d.cfg.maxFiles?'files':'review';}
  else if(d.stage==='files')d.stage='review';
  if(d.stage==='review'){lbhwValidate_(d);d.token=Utilities.getUuid().replace(/-/g,'');d.reviewPage=0;d.writeEnabled=lb2Writes_(uid);}
  lbhwSave_(uid,d);return lbhwShow_(d);
}
function lbhwBack_(d){
  if(d.stage==='question'){if(d.index>0)d.index--;return;}
  if(d.stage==='files'&&d.cfg.showReflection){d.stage='reflection';return;}
  if(d.cfg.questions.length){d.stage='question';d.index=d.cfg.questions.length-1;}
}
function lbhwSubmit_(u,uid,d,token){
  if(!d||d.paused||d.stage!=='review'||d.token!==token)lb2Fail_('作業確認已失效，請重新預覽。');
  lbhwFresh_(d);lbhwValidate_(d);
  if(d.uploading)lb2Fail_('附件仍在處理，請稍後再試。');
  if(d.writeEnabled!==lb2Writes_(uid))lb2Fail_('寫入模式已變更，請重新預覽。');
  if(!lb2Writes_(uid)){lbhwClear_(uid);return lb2Result_('作業預覽測試成功；正式寫入未開放，未新增作業資料。');}
  const sh=lb2ReceiptSheet_();
  if(sh.getLastRow()>1&&sh.getRange(2,1,sh.getLastRow()-1,1).createTextFinder(token).matchEntireCell(true).findNext())lb2Fail_('本次繳交已受理，請查詢正式資料，勿重複送出。');
  const summary='繳交作業：'+d.cfg.topic+'；附件 '+d.files.length+' 個';
  const args=d.cfg.questions.map((q,i)=>({question:q.q,answer:attendanceText_(lbhwAnswer_(q,d.answers[i]))}));
  const answerNotes=d.cfg.questions.map((q,i)=>{const value=lbhwAnswer_(q,d.answers[i]);return value==='未作答'?'':'\n['+q.q+'] '+value;}).filter(Boolean).join('');
  sh.appendRow([token,new Date(),u.group,u.name,'繳交作業',attendanceText_(summary),'處理中']);const row=sh.getLastRow();SpreadsheetApp.flush();lbhwClear_(uid);
  try{
    const r=handleSubmitHomework({group:u.group,name:u.name,topic:d.cfg.topic,reflection:attendanceText_((d.cfg.showReflection?d.reflection:'')+(answerNotes?'\n\n--- 勾選題回報 ---'+answerNotes:'')),url:d.files.map(f=>f.url).join(', '),answersJson:JSON.stringify(args)});
    if(!r||!r.success)throw Error('homework result uncertain');
    SpreadsheetApp.flush();sh.getRange(row,7).setValue('成功');SpreadsheetApp.flush();
    return lb2Result_('作業繳交成功！\n'+d.cfg.topic+'\n時間：'+(r.time||lb2Date_())+'\n附件 '+d.files.length+' 個。');
  }catch(e){try{sh.getRange(row,7).setValue('待人工核對');SpreadsheetApp.flush();}catch(_){}return lb2Result_('繳交結果尚未確認，請先查詢網站作業紀錄或聯絡老師，勿重複送出。');}
}
function lbhwMedia_(u,uid,d,media){
  if(!d||d.paused||d.stage!=='files'||d.id!==media.draftId)lb2Fail_('附件上傳已逾時，請重新開啟交作業。');
  lbhwFresh_(d);
  if(d.files.some(f=>f.messageId===media.messageId))return lbhwShow_(d);
  if((d.failedMedia||[]).includes(media.messageId))lb2Fail_('這個附件先前處理結果不明，請聯絡老師。');
  if(d.uploading)lb2Fail_('已有附件處理中，請稍後確認。');
  if(d.files.length>=d.cfg.maxFiles)lb2Fail_('附件已達作業設定上限。');
  if(!lb2Writes_(uid))lb2Fail_('目前是作業預覽模式，正式附件上傳未開放。');
  if(typeof media.messageId!=='string'||!/^\d{1,40}$/.test(media.messageId)||typeof media.data!=='string'||media.data.length>Math.ceil(LBHW_FILE_BYTES_/3)*4||media.data.length%4!==0||!/^[A-Za-z0-9+/]*={0,2}$/.test(media.data))lb2Fail_('檔案格式或大小不符。');
  const bytes=(media.data.length/4)*3-(media.data.endsWith('==')?2:media.data.endsWith('=')?1:0);
  if(!bytes||bytes>LBHW_FILE_BYTES_)lb2Fail_('單一檔案不得超過 5 MB。');
  const name=String(media.name||'LINE_'+media.messageId).replace(/[\x00-\x1f\x7f/\\]/g,'_').slice(0,180);
  const mime=/^[a-zA-Z0-9][a-zA-Z0-9.+-]*\/[a-zA-Z0-9][a-zA-Z0-9.+-]*$/.test(media.mime||'')?media.mime:'application/octet-stream';
  // Persist a marker first; never auto-retry an ambiguous Drive create.
  d.uploading=media.messageId;lbhwSave_(uid,d);
  let r;
  try{r=handleFileUpload({fileName:name,mimeType:mime,base64Data:media.data});}catch(e){}
  if(!r||!r.success||!/^https?:\/\//i.test(r.url||'')){
    d.failedMedia=[...(d.failedMedia||[]),media.messageId];d.uploading='';lbhwSave_(uid,d);
    return lb2Result_('檔案未成功加入作業，請確認 Drive 資料夾權限。已上傳內容可能仍留在 Drive，請勿重複傳送相同檔案，若有疑問請聯絡老師。',[lb2Button_('回到作業','交作業')]);
  }
  d.files.push({name,url:r.url,messageId:media.messageId});d.uploading='';lbhwSave_(uid,d);return lbhwShow_(d);
}
function lbhwSpecial_(text){return /^(交作業$|作業(?:選主題|頁|選項|下一題|略過|上一題|心得完成|清除心得|附件完成|移除附件|修改|預覽頁|暫停|放棄|重新開始|內容)(?:｜|$)|確認作業 |__HW_MEDIA)/.test(text)||text==='取消作業';}
function lbhwRoute_(uid,payload){
  const text=payload.text.trim(),special=lbhwSpecial_(text);
  const raw=CacheService.getScriptCache().get(lbhwKey_(uid));
  if(!special&&!raw)return null;
  if(!lbhwEnabled_(uid)){
    if(text==='__HW_MEDIA_CHECK__')return {success:true,silent:true};
    if(special)return lb2Result_('LINE 交作業目前尚未開放。');
    return null;
  }
  const u=lb2Actor_(uid);let d=lbhwLoad_(uid,u);
  if(text==='交作業'){
    const c=CacheService.getScriptCache();c.remove(lb2GuideKey_(uid));c.remove(lb2PendingKey_(uid));
    if(!d)return lbhwNew_(u,uid);
    d.paused=false;lbhwSave_(uid,d);return lbhwShow_(d);
  }
  if(text==='__HW_MEDIA_CHECK__'){
    if(!d||d.paused||d.stage!=='files')return lb2Result_('請先選擇交作業，進入附件步驟後再傳送照片或檔案。');
    if(!lb2Writes_(uid))return lb2Result_('目前為預覽模式，附件正式上傳未開放。');
    lbhwFresh_(d);
    if(d.uploading)return lb2Result_('有附件尚在處理，請稍後再試。');
    if(d.files.length>=d.cfg.maxFiles)return lb2Result_('附件數量已達上限。');
    return {...lb2Result_('可以上傳附件。'),uploadAllowed:true,draftId:d.id};
  }
  if(text==='__HW_MEDIA__')return lbhwMedia_(u,uid,d,payload.media||{});
  if(text==='取消作業'&&d){lbhwClear_(uid);return lb2Result_('作業草稿已取消，未繳交；已上傳到 Drive 的檔案不會自動刪除。');}
  if(!d||d.paused){if(special)lb2Fail_('沒有進行中的作業，請先輸入「交作業」。');return null;}
  const confirm=/^確認作業 ([a-f0-9]{32})$/.exec(text);
  if(confirm)return lbhwSubmit_(u,uid,d,confirm[1]);
  // A normal menu command explicitly pauses homework; resuming never loses the existing draft.
  if(!special&&/^(?:選單|測試|測試選單|功能|我的帳號|簽到|出席狀態|最新公告|組員名單|組別清單|考試狀態|統計圖表|出席圖表|作業圖表|加分圖表|成績圖表|代為簽到|加分|批次加分|請假|修改出席|發布公告|設定考試|考試時間|關閉考試|立即開考|LINE版本|LINE 版本|系統版本)(?:$|[|｜ 　])|^【(?:加分回報|批次加分)】|^(確認|取消) [a-f0-9]{32}$/.test(text)){
    d.paused=true;lbhwSave_(uid,d);return null;
  }
  if(text==='取消作業'){lbhwClear_(uid);return lb2Result_('作業草稿已取消，未繳交；已上傳到 Drive 的檔案不會自動刪除。');}
  const [cmd,id,...a]=text.split('｜');
  if(special&&id!==d.id&&cmd!=='作業內容')lb2Fail_('作業按鈕已失效，請輸入「交作業」重新開啟。');
  if(cmd==='作業暫停'){d.paused=true;lbhwSave_(uid,d);return lb2Result_('草稿已暫停，30 分鐘內輸入「交作業」可繼續。');}
  if(cmd==='作業放棄'){lbhwClear_(uid);return lb2Result_('作業草稿已取消，未繳交；已上傳到 Drive 的檔案不會自動刪除。');}
  if(cmd==='作業重新開始'){lbhwClear_(uid);return lbhwNew_(u,uid);}
  if(d.stage==='topics'){
    if(/^\d+$/.test(text)&&!special){const i=Number(text)-1;return lbhwRoute_(uid,{text:'作業選主題｜'+d.id+'｜'+i});}
    if(cmd==='作業頁'){const page=Number(a[0]);if(!Number.isInteger(page)||page<0||page*8>=d.topics.length)lb2Fail_('頁碼無效。');d.page=page;lbhwSave_(uid,d);return lbhwShow_(d);}
    if(cmd!=='作業選主題')return lbhwShow_(d);
    const i=Number(a[0]),cfg=lbhwConfig_().find(c=>c.topic===d.topics[i]);
    if(!Number.isInteger(i)||!cfg)lb2Fail_('作業主題已變更，請重新選擇。');
    lbhwaAssertOpen_(cfg.topic);
    d.cfg=cfg;d.answers=cfg.questions.map(q=>q.type==='text'?'':[]);d.index=0;d.reflection='';d.files=[];d.topics=[];
    d.stage=cfg.questions.length?'question':cfg.showReflection?'reflection':cfg.maxFiles?'files':'review';
    if(d.stage==='review'){d.token=Utilities.getUuid().replace(/-/g,'');d.writeEnabled=lb2Writes_(uid);d.reviewPage=0;}
    lbhwSave_(uid,d);return lbhwShow_(d);
  }
  lbhwFresh_(d);
  if(cmd==='作業上一題'){lbhwBack_(d);lbhwSave_(uid,d);return lbhwShow_(d);}
  if(d.stage==='question'){
    const q=d.cfg.questions[d.index],prior=d.answers[d.index];
    if(['作業選項','作業下一題','作業略過'].includes(cmd)&&Number(a[0])!==d.index)lb2Fail_('這是上一題的按鈕，請重新開啟作業。');
    if(cmd==='作業略過'){if(q.required)lb2Fail_('此題必填。');d.answers[d.index]=q.type==='text'?'':[];return lbhwNext_(uid,d);}
    if(cmd==='作業下一題'){
      if(q.required&&(!prior||!prior.length))lb2Fail_('此題必填。');
      return lbhwNext_(uid,d);
    }
    if(cmd==='作業選項'){
      const i=Number(a[1]);if(q.type==='text'||!Number.isInteger(i)||i<0||i>=q.opts.length)lb2Fail_('選項無效。');
      if(q.type==='radio'){d.answers[d.index]=[i];return lbhwNext_(uid,d);}
      d.answers[d.index]=prior.includes(i)?prior.filter(n=>n!==i):[...prior,i].sort((x,y)=>x-y);
      lbhwSave_(uid,d);return lbhwShow_(d);
    }
    if(special&&cmd!=='作業內容')lb2Fail_('請回答目前的題目。');
    const answer=cmd==='作業內容'?text.slice('作業內容｜'.length):text;
    if(q.type==='text'){if(!answer.trim())lb2Fail_('請輸入答案。');d.answers[d.index]=answer.trim();return lbhwNext_(uid,d);}
    const normalized=answer.replace(/[０-９]/g,c=>String(c.charCodeAt(0)-65296));
    if(!/^\d+(?:[\s,，、]+\d+)*$/.test(normalized))lb2Fail_('請輸入選項編號，例如 1 或 1 3。');
    const values=[...new Set(normalized.split(/[\s,，、]+/).map(n=>+n-1))];
    if(values.some(i=>i<0||i>=q.opts.length)||q.type==='radio'&&values.length!==1)lb2Fail_('選項不正確。');
    d.answers[d.index]=values;return lbhwNext_(uid,d);
  }
  if(d.stage==='reflection'){
    if(cmd==='作業心得完成'){if(d.reflection.trim().length<d.cfg.minChars)lb2Fail_('心得字數不足 '+d.cfg.minChars+' 字。');return lbhwNext_(uid,d);}
    if(cmd==='作業清除心得'){d.reflection='';lbhwSave_(uid,d);return lbhwShow_(d);}
    if(special&&cmd!=='作業內容')lb2Fail_('請先完成心得。');
    const content=cmd==='作業內容'?text.slice('作業內容｜'.length):text;
    d.reflection+=(d.reflection?'\n':'')+content;lbhwSave_(uid,d);return lbhwShow_(d);
  }
  if(d.stage==='files'){
    if(d.uploading)lb2Fail_('附件尚在處理，請稍後再操作。');
    if(cmd==='作業附件完成')return lbhwNext_(uid,d);
    if(cmd==='作業移除附件'){d.files.pop();lbhwSave_(uid,d);return lbhwShow_(d);}
    if(!/^https?:\/\/[^\s,]+$/i.test(text)||text.length>1200)lb2Fail_('請傳送照片、檔案、完整網址，或按「完成附件」。');
    if(d.files.length>=d.cfg.maxFiles)lb2Fail_('附件已達作業設定上限。');
    d.files.push({name:text.slice(0,80),url:text});lbhwSave_(uid,d);return lbhwShow_(d);
  }
  if(d.stage==='review'){
    if(cmd==='作業預覽頁'){d.reviewPage=Number(a[0])||0;if(d.reviewPage<0)d.reviewPage=0;lbhwSave_(uid,d);return lbhwShow_(d);}
    if(cmd==='作業修改'){
      d.token='';d.index=0;d.stage=d.cfg.questions.length?'question':d.cfg.showReflection?'reflection':d.cfg.maxFiles?'files':'review';
      if(d.stage==='review'){d.token=Utilities.getUuid().replace(/-/g,'');d.writeEnabled=lb2Writes_(uid);}
      lbhwSave_(uid,d);return lbhwShow_(d);
    }
    return lbhwShow_(d);
  }
  return null;
}

// LINE homework management pilot; existing sheet writer and website hooks remain authoritative.
function lbhwaProps_(){return PropertiesService.getScriptProperties();}
function lbhwaPolicyKey_(topic){return 'LINE_HW_POLICY_'+lineHash_(topic);}
function lbhwaPolicy_(topic){
  const raw=lbhwaProps_().getProperty(lbhwaPolicyKey_(topic));
  if(!raw)return {closed:false,deadline:''};
  const p=JSON.parse(raw);
  if(p.topic!==topic||typeof p.closed!=='boolean'||typeof p.deadline!=='string')throw Error('作業開放設定異常，請管理員確認。');
  return {closed:p.closed,deadline:p.deadline};
}
function lbhwaDeadline_(value){
  const s=String(value||'').trim().replace(/\//g,'-');
  if(!s||['無','不限','取消'].includes(s))return '';
  const m=/^(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})$/.exec(s);
  if(!m)lb2Fail_('截止時間格式：YYYY-MM-DD HH:mm（台灣時間），或輸入「無」。');
  const d=new Date(Date.UTC(+m[1],+m[2]-1,+m[3],+m[4]-8,+m[5]));
  const iso=new Date(d.getTime()+8*3600000).toISOString().slice(0,16).replace('T',' ');
  if(iso!==m.slice(1,4).join('-')+' '+m.slice(4,6).join(':'))lb2Fail_('截止時間不正確。');
  return iso;
}
function lbhwaOpen_(topic){
  const p=lbhwaPolicy_(topic);
  return !p.closed&&(!p.deadline||Date.now()<=Date.parse(p.deadline.replace(' ','T')+':59+08:00'));
}
function lbhwaStatus_(topic){const p=lbhwaPolicy_(topic);return (lbhwaOpen_(topic)?'開放繳交':'停止繳交')+(p.deadline?'｜截止 '+p.deadline:'｜無期限');}
function lbhwaAssertOpen_(topic){
  if(!lbhwaOpen_(topic))lb2Fail_('「'+topic+'」目前已停止繳交或超過截止時間。');
}
// Add the documented hooks to the existing GS_V2; these also apply to the website.
function lbhwaWebConfig_(configs){
  return configs.map(c=>{const p=lbhwaPolicy_(String(c.topic));return {...c,closed:p.closed,deadline:p.deadline,accepting:lbhwaOpen_(String(c.topic))};});
}
function lbhwaCheckSubmission_(data){
  const topic=String(data.topic||'').trim();
  if(!topic)throw Error('請選擇作業主題。');
  const sh=lb2SS_().getSheetByName('HomeworkSettings');
  if(!sh||sh.getLastRow()<2||!sh.getRange(2,1,sh.getLastRow()-1,1).getValues().some(r=>String(r[0]||'').trim()===topic))throw Error('作業主題不存在，請重新載入。');
  lbhwaAssertOpen_(topic);
}
function lbhwaManageEnabled_(uid){return lbhwEnabled_(uid)&&lbhwaProps_().getProperty('LINE_HOMEWORK_MANAGE_ENABLED')==='true'&&typeof homeworkAvailabilityHookVersion_==='function'&&homeworkAvailabilityHookVersion_()===1;}
function enableLineHomeworkManagementPilot(){
  if(typeof homeworkAvailabilityHookVersion_!=='function'||homeworkAvailabilityHookVersion_()!==1)throw Error('請先完成 GS_V2 網站同步掛鉤。');
  if(lbhwaProps_().getProperty('LINE_HOMEWORK_ENABLED')!=='true')throw Error('請先開啟 LINE 作業試點。');
  lbhwaProps_().setProperty('LINE_HOMEWORK_MANAGE_ENABLED','true');
}
function disableLineHomeworkManagement(){lbhwaProps_().deleteProperty('LINE_HOMEWORK_MANAGE_ENABLED');}
function lbhwaAdmin_(u){return u.roles.some(r=>['admin','teacher'].includes(r));}
function lbhwaKey_(uid){return 'LINE_HWA_'+lb2ChatHash_(uid);}
function lbhwaSpecial_(s){return lbhweSpecial_(s)||/^(?:設定作業|作業管理|作業紀錄|個人作業紀錄|新增作業|修改作業|複製作業|新增題目|停止繳交|重新開放|繳交紀錄|未交名單|取消設定作業)(?:$|[｜|\s])|^【(?:新增作業|修改作業|複製作業)】|^確認設定作業 [a-f0-9]{32}$/.test(s);}
function lbhwaMenu_(u){
  const labels=lbhwaAdmin_(u)?['新增作業','修改作業','複製作業','新增題目','停止繳交','重新開放','繳交紀錄','未交名單','個人作業紀錄','免催繳管理']:lb2IsStaff_(u)?['繳交紀錄','未交名單','個人作業紀錄','免催繳管理']:['個人作業紀錄'];
  return lb2Result_('作業管理\n'+u.group+' '+u.name+'\n請選擇功能。',labels.map(s=>lb2Button_(s,s)));
}
function lbhwaTopic_(s){
  s=String(s||'').trim();
  if(!s||s.length>80||/[\[\]:*?\/\\<> "&\x00-\x1f]/.test(s.replace(/ /g,''))||s.startsWith('=')||/[｜|]/.test(s))lb2Fail_('作業名稱須為 1–80 字，不可含試算表保留符號或 HTML 標記。');
  return s;
}
function lbhwaText_(s,max){
  s=String(s||'').trim();
  if(!s||s.length>max||/[<>"&\x00-\x1f]/.test(s)||s.startsWith('='))lb2Fail_('題目或選項格式不符，請勿使用 HTML 標記或公式。');
  return s;
}
function lbhwaNum_(s,max){
  if(!/^\d+$/.test(String(s))||Number(s)>max)lb2Fail_('請輸入 0–'+max+' 的整數。');
  return Number(s);
}
function lbhwaYes_(s){if(['是','需要','必填','Y','true'].includes(s))return true;if(['否','不需要','選填','N','false'].includes(s))return false;lb2Fail_('請使用「是／否」、「需要／不需要」或「必填／選填」。');}
function lbhwaQuestion_(s){
  const [type,required,title,...choices]=s.split(/[｜|]/).map(x=>x.trim());
  const types={'填答':'text','填充':'text','單選':'radio','複選':'checkbox'};
  if(!types[type])lb2Fail_('題型須為填答、單選或複選。');
  const opts=choices.map(x=>lbhwaText_(x,500));
  if(types[type]==='text'&&opts.length||types[type]!=='text'&&(opts.length<2||opts.length>30)||new Set(opts).size!==opts.length)lb2Fail_('選擇題須有 2–30 個不重複選項；填答題不需選項。');
  return {q:lbhwaText_(title,500),type:types[type],required:lbhwaYes_(required),opts,img:''};
}
function lbhwaValidateQuestions_(qs){
  if(qs.length>80)lb2Fail_('每份作業最多 80 題。');
  const seen=new Set(['時間戳記','組別','姓名','作業主題','心得內容','參考網址']);
  for(const q of qs){if(!q.q||seen.has(q.q)||q.q.startsWith('='))lb2Fail_('題目名稱不可重複或與試算表既有欄位相同。');seen.add(q.q);}
}
function lbhwaRow_(topic){
  const sh=lb2SS_().getSheetByName('HomeworkSettings');
  if(!sh||sh.getLastRow()<2)return null;
  const rows=sh.getRange(2,1,sh.getLastRow()-1,Math.min(5,sh.getLastColumn())).getValues();
  const matches=[];rows.forEach((r,i)=>{if(String(r[0]||'').trim()===topic)matches.push({row:i+2,raw:r});});
  if(matches.length>1)lb2Fail_('作業主題重複，請管理員先核對。');
  return matches[0]||null;
}
function lbhwaSnapshot_(topic){const r=lbhwaRow_(topic);return JSON.stringify([r?r.raw:null,lbhwaPolicy_(topic)]);}
function lbhwaFind_(topic){const c=lbhwConfig_().find(c=>c.topic===topic);if(!c)lb2Fail_('找不到作業「'+topic+'」。');return c;}
function lbhwaTemplate_(kind){
  const copy=kind==='複製作業',edit=kind==='修改作業';
  return lb2Result_('請複製以下格式後填寫。'+(edit?'\n只填想修改的欄位；題目欄若有填寫，會取代原題目。':'')+'\n\n【'+kind+'】\n'+(copy?'來源：原作業名稱\n':'')+'名稱：'+(edit?'既有作業名稱':'12月份課程心得')+'\n'+(copy||edit?'':'心得：需要\n最低字數：50\n附件數量：3\n')+'截止時間：無\n'+(copy||edit?'':'題目：填答｜必填｜今天的收穫？\n題目：單選｜選填｜學習狀態｜很好｜普通\n題目：複選｜選填｜學習項目｜讀經｜分享')+'\n\n可使用「清除題目：是」移除全部題目。複製不會複製任何繳交資料。');
}
function lbhwaParse_(text,kind){
  const vals={},qs=[];
  const lines=text.split(/\r?\n/).slice(1);
  for(const line of lines){if(!line.trim())continue;const m=/^\s*([^：:]+)\s*[：:]\s*(.*?)\s*$/.exec(line);if(!m)lb2Fail_('請使用欄位：內容，每行一個欄位。');const k=m[1].trim(),v=m[2];
    if(k==='題目'){qs.push(lbhwaQuestion_(v));continue;}
    if(!['名稱','來源','心得','最低字數','附件數量','截止時間','清除題目'].includes(k)||Object.prototype.hasOwnProperty.call(vals,k))lb2Fail_('欄位無效或重複：'+k);
    vals[k]=v;
  }
  const topic=lbhwaTopic_(vals['名稱']),old=lbhwaRow_(topic);
  const edit=kind==='修改作業',copy=kind==='複製作業';
  if(edit&&!old)lb2Fail_('找不到要修改的作業。');
  if(!edit&&old)lb2Fail_('作業名稱已存在，請使用修改作業。');
  if(!copy&&'來源'in vals)lb2Fail_('只有複製作業需要來源。');
  const source=copy?String(vals['來源']||'').trim():topic;
  const base=edit||copy?lbhwaFind_(source):{topic,minChars:0,showReflection:true,questions:[],maxFiles:1};
  let questions=base.questions;
  if('清除題目'in vals&&lbhwaYes_(vals['清除題目']))questions=[];
  if(qs.length)questions=qs;
  const cfg={topic,minChars:'最低字數'in vals?lbhwaNum_(vals['最低字數'],20000):base.minChars,showReflection:'心得'in vals?lbhwaYes_(vals['心得']):base.showReflection,questions,maxFiles:'附件數量'in vals?lbhwaNum_(vals['附件數量'],50):base.maxFiles};
  lbhwaValidateQuestions_(cfg.questions);
  const prev=edit?lbhwaPolicy_(topic):{closed:false,deadline:''};
  const p={closed:prev.closed,deadline:'截止時間'in vals?lbhwaDeadline_(vals['截止時間']):prev.deadline};
  return {kind,topic,cfg,p,source:copy?source:'',snapshot:lbhwaSnapshot_(topic),sourceSnapshot:copy?lbhwaSnapshot_(source):''};
}
function lbhwaPreview_(u,uid,plan){
  const token=Utilities.getUuid().replace(/-/g,''),d={token,plan,actor:[u.group,u.name,u.bindingId],write:lb2Writes_(uid)};
  const raw=JSON.stringify(d);if(Utilities.newBlob(raw).getBytes().length>85000)lb2Fail_('作業設定內容過長，請精簡。');
  CacheService.getScriptCache().put(lbhwaKey_(uid),raw,180);
  const c=plan.cfg,p=plan.p;
  const q=c?c.questions.map((x,i)=>(i+1)+'. '+x.q+'（'+({text:'填答',radio:'單選',checkbox:'複選'}[x.type])+ (x.required?'，必填':'，選填')+'）'+(x.opts.length?' '+x.opts.join('／'):'')).join('\n'):'';
  let msg=plan.kind+'：'+plan.topic+'\n'+(p.closed?'停止繳交':'開放繳交')+'\n截止：'+(p.deadline||'無');
  if(c)msg+='\n心得：'+(c.showReflection?'需要，最低 '+c.minChars+' 字':'不需要')+'\n附件上限：'+c.maxFiles+'\n題目 '+c.questions.length+' 題\n'+q;
  if(msg.length>4300){CacheService.getScriptCache().remove(lbhwaKey_(uid));lb2Fail_('設定預覽過長，請用網站修改此份作業。');}
  return lb2Result_('請確認設定（'+(d.write?'將寫入正式資料':'唯讀預覽')+'）\n'+msg+'\n3 分鐘內確認。',[lb2Button_('確認設定','確認設定作業 '+token),lb2Button_('取消設定','取消設定作業')]);
}
function lbhwaConfirm_(u,uid,token){
  const cache=CacheService.getScriptCache(),raw=cache.get(lbhwaKey_(uid));
  if(!raw)lb2Fail_('設定確認已失效，請重新操作。');
  const d=JSON.parse(raw),plan=d.plan;
  if(token!==d.token||JSON.stringify(d.actor)!==JSON.stringify([u.group,u.name,u.bindingId]))lb2Fail_('設定確認已失效。');
  if(d.write!==lb2Writes_(uid))lb2Fail_('正式寫入模式已變更，請重新預覽。');
  if(lbhwaSnapshot_(plan.topic)!==plan.snapshot||plan.source&&lbhwaSnapshot_(plan.source)!==plan.sourceSnapshot)lb2Fail_('作業設定已由其他人修改，請重新操作。');
  if(!d.write){cache.remove(lbhwaKey_(uid));return lb2Result_('作業設定預覽成功，未寫入正式資料。');}
  // The same script lock protects web edits and LINE writes. Work on a single row; never clear the entire settings sheet.
  const ss=lb2SS_(),existing=lbhwaRow_(plan.topic);
  let sh=ss.getSheetByName('HomeworkSettings');
  if(!sh)sh=ss.insertSheet('HomeworkSettings');
  if(!sh.getLastRow())sh.appendRow(['作業主題','最低字數','題目資料JSON','是否顯示心得','允許上傳檔案數']);
  const receipt=lb2ReceiptSheet_();
  if(receipt.getLastRow()>1&&receipt.getRange(2,1,receipt.getLastRow()-1,1).createTextFinder(token).matchEntireCell(true).findNext())lb2Fail_('本次設定已受理，請先查詢正式資料。');
  receipt.appendRow([token,new Date(),u.group,u.name,plan.kind,attendanceText_(plan.topic),'處理中']);
  const rr=receipt.getLastRow();SpreadsheetApp.flush();cache.remove(lbhwaKey_(uid));
  try{
    if(plan.cfg){const c=plan.cfg;sh.getRange(existing?existing.row:sh.getLastRow()+1,1,1,5).setValues([[c.topic,c.minChars,JSON.stringify(c.questions),c.showReflection?'Y':'N',c.maxFiles]]);}
    lbhwaProps_().setProperty(lbhwaPolicyKey_(plan.topic),JSON.stringify({topic:plan.topic,...plan.p}));
    removeFromCache('hw_config');
    SpreadsheetApp.flush();receipt.getRange(rr,7).setValue('成功');SpreadsheetApp.flush();
    return lb2Result_(plan.kind+'成功！\n'+plan.topic+'\n'+lbhwaStatus_(plan.topic),[lb2Button_('作業管理','設定作業')]);
  }catch(e){try{receipt.getRange(rr,7).setValue('待人工核對');SpreadsheetApp.flush();}catch(_){}return lb2Result_('作業設定結果尚未確認，請先查看網站或試算表，不要重複送出。');}
}
function lbhwaTopics_(cmd,page=0){
  const all=lbhwConfig_().map(c=>c.topic),start=page*8,topics=all.slice(start,start+8);
  if(!all.length)return lb2Result_('目前沒有設定作業。');
  if(!topics.length)lb2Fail_('頁碼無效。');
  const b=topics.map(t=>lb2Button_(t.slice(0,20),cmd+'｜'+t));
  if(page>0)b.push(lb2Button_('上一頁',cmd+'｜#頁｜'+(page-1)));
  if(start+8<all.length)b.push(lb2Button_('下一頁',cmd+'｜#頁｜'+(page+1)));
  return lb2Result_(cmd+'：請選擇作業\n'+topics.map(t=>t+'：'+lbhwaStatus_(t)).join('\n'),b);
}
function lbhwaReport_(u,cmd,topic,page=0){
  lbhwaFind_(topic);
  const admin=lbhwaAdmin_(u),own=cmd==='個人作業紀錄';
  if(!own&&!lb2IsStaff_(u))lb2Fail_('權限不足。');
  const sh=lb2SS_().getSheetByName('作業_'+topic),r=sh&&sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,3).getValues():[];
  const key=(g,n)=>JSON.stringify([String(g||'').trim(),String(n||'').trim()]);
  const seen=new Set(),items=[];
  for(let i=r.length-1;i>=0;i--){const [time,g,n]=r[i],id=key(g,n);if(!g||!n||seen.has(id))continue;seen.add(id);
    if(own&&(String(g).trim()!==u.group||String(n).trim()!==u.name)||!own&&!admin&&String(g).trim()!==u.group)continue;
    items.push(String(g)+' '+String(n)+'｜'+(time instanceof Date?Utilities.formatDate(time,'Asia/Taipei','MM/dd HH:mm'):String(time||'')));
  }
  let list=items;
  let stat='';
  if(cmd==='未交名單'||cmd==='完整未交名單'){
    const missing=lb2Users_().filter(x=>(admin||String(x[0]).trim()===u.group)&&String(x[0]).trim()!==String(x[1]).trim()&&!seen.has(key(x[0],x[1])));
    const exemptMap=lbhweState_(),exempt=missing.filter(x=>lbhweActive_(exemptMap,topic,x[0],x[1]));
    const excluded=new Set(exempt.map(x=>key(x[0],x[1])));
    list=(cmd==='未交名單'?missing.filter(x=>!excluded.has(key(x[0],x[1]))):missing).map(x=>String(x[0])+' '+String(x[1])+(cmd==='完整未交名單'&&excluded.has(key(x[0],x[1]))?'（免催繳）':''));
    stat='\n實際未交 '+missing.length+' 人｜免催繳 '+exempt.length+' 人｜待催繳 '+(missing.length-exempt.length)+' 人';
  }
  const size=25,start=page*size;
  if(!Number.isInteger(page)||page<0||page>0&&start>=list.length)lb2Fail_('頁碼無效。');
  const b=[];if(page>0)b.push(lb2Button_('上一頁',cmd+'｜'+topic+'｜'+(page-1)));if(start+size<list.length)b.push(lb2Button_('下一頁',cmd+'｜'+topic+'｜'+(page+1)));
  if(cmd==='未交名單'||cmd==='完整未交名單')b.push(lb2Button_('免催繳管理','免催繳管理'));
  return lb2Result_(cmd+'｜'+topic+'\n共 '+list.length+' 人（'+(own?'本人':admin?'全班':'本組')+'）'+stat+(list.length>size?'\n第 '+(page+1)+' / '+Math.ceil(list.length/size)+' 頁':'')+'\n'+(list.slice(start,start+size).join('\n')||'沒有紀錄'),b);
}
function lbhwaRoute_(uid,text){
  if(!lbhwaSpecial_(text))return null;
  if(!lbhwaManageEnabled_(uid))return lb2Result_('LINE 作業管理目前尚未開放。');
  const u=lb2Actor_(uid);
  const d=lbhwLoad_(uid,u);if(d&&!d.paused){d.paused=true;lbhwSave_(uid,d);}
  if(lbhweSpecial_(text))return lbhweRoute_(u,uid,text);
  const exConfirm=/^確認設定作業 ([a-f0-9]{32})$/.exec(text);
  if(exConfirm&&lbhwePending_(uid)?.token===exConfirm[1])return lbhweConfirm_(u,uid,exConfirm[1]);
  if(['設定作業','作業管理','作業紀錄'].includes(text))return lbhwaMenu_(u);
  const [cmd,...a]=text.split(/[｜|]/).map(s=>s.trim());
  if(['繳交紀錄','未交名單','個人作業紀錄'].includes(cmd)){
    if(cmd!=='個人作業紀錄'&&!lb2IsStaff_(u))lb2Fail_('權限不足。');
    if(!a.length)return lbhwaTopics_(cmd);
    if(a[0]==='#頁')return lbhwaTopics_(cmd,lbhwaNum_(a[1],1000));
    return lbhwaReport_(u,cmd,a[0],a.length>1?lbhwaNum_(a[1],10000):0);
  }
  if(!lbhwaAdmin_(u))lb2Fail_('只有管理員及老師可以設定作業。');
  if(text==='取消設定作業'){CacheService.getScriptCache().remove(lbhwaKey_(uid));return lb2Result_('已取消作業設定。');}
  const confirm=/^確認設定作業 ([a-f0-9]{32})$/.exec(text);
  if(confirm)return lbhwaConfirm_(u,uid,confirm[1]);
  const form=/^【(新增作業|修改作業|複製作業)】(?:\r?\n|$)/.exec(text);
  if(form)return lbhwaPreview_(u,uid,lbhwaParse_(text,form[1]));
  if(['新增作業','修改作業','複製作業'].includes(text))return lbhwaTemplate_(text);
  if(cmd==='新增題目'){
    if(!a.length)return lb2Result_('新增題目｜作業名稱｜單選｜必填｜題目｜選項一｜選項二\n也支援填答和複選。');
    const topic=a.shift(),cfg=lbhwaFind_(topic);cfg.questions.push(lbhwaQuestion_(a.join('｜')));lbhwaValidateQuestions_(cfg.questions);
    return lbhwaPreview_(u,uid,{kind:cmd,topic,cfg,p:lbhwaPolicy_(topic),snapshot:lbhwaSnapshot_(topic)});
  }
  if(['停止繳交','重新開放'].includes(cmd)){
    if(!a.length)return lbhwaTopics_(cmd);
    if(a[0]==='#頁')return lbhwaTopics_(cmd,lbhwaNum_(a[1],1000));
    const topic=a[0];lbhwaFind_(topic);const p=lbhwaPolicy_(topic);p.closed=cmd==='停止繳交';
    if(cmd==='重新開放'&&p.deadline&&!lbhwaOpen_(topic)&&Date.now()>Date.parse(p.deadline.replace(' ','T')+':59+08:00'))lb2Fail_('原截止時間已過，請先使用「修改作業」延長或取消截止時間。');
    return lbhwaPreview_(u,uid,{kind:cmd,topic,p,snapshot:lbhwaSnapshot_(topic)});
  }
  return lbhwaMenu_(u);
}

// Compare the exact editor snapshot before allowing a website settings save.
function lbhwaRevision_(configs){
  return lineHash_(JSON.stringify(configs.map(c=>[String(c.topic||'').trim(),Number(c.minChars)||0,c.questions||[],c.showReflection!==false,c.maxFiles===undefined?1:Number(c.maxFiles)])));
}
function lbhwaWebResponse_(configs){return {success:true,data:lbhwaWebConfig_(configs),homeworkRevision:lbhwaRevision_(configs)};}
function lbhwaWebSettingsGuard_(configs,revision){
  if(lbhwaProps_().getProperty('LINE_HOMEWORK_MANAGE_ENABLED')!=='true')return;
  const sh=lb2SS_().getSheetByName('HomeworkSettings');
  const rows=sh&&sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,Math.min(5,sh.getLastColumn())).getValues():[];
  const current=rows.filter(r=>String(r[0]||'').trim()).map(r=>({topic:String(r[0]).trim(),minChars:parseInt(r[1],10)||0,questions:r[2]?JSON.parse(String(r[2])):[],showReflection:r[3]!=='N',maxFiles:r[4]===undefined||r[4]===''?1:parseInt(r[4],10)}));
  // The existing HTML does not send a revision. Accept its original save flow, but never allow a missing managed topic to be deleted.
  if(revision&&revision!==lbhwaRevision_(current))throw Error('作業設定已變更，請重新載入作業設定後再儲存。');
  const names=new Set();
  for(const c of configs){const t=String(c.topic||'').trim();if(!t||names.has(t))throw Error('作業名稱空白或重複。');names.add(t);}
  for(const c of current)if(!names.has(c.topic)&&lbhwaProps_().getProperty(lbhwaPolicyKey_(c.topic)))throw Error('「'+c.topic+'」由 LINE 管理，請使用停止繳交，避免刪除或更名後遺留資料。');
}


// === 作業免催繳：不變更原始作業或出席紀錄；以目前正式名單及組別權限為準 ===
const LBHWE_SHEET_='LINE作業免催繳';
const LBHWE_HEADERS_=['操作編號','時間','範圍','作業','組別','姓名','狀態','原因','操作者組別','操作者'];
function lbhweKey_(scope,topic,g,n){return JSON.stringify([scope,topic,String(g||'').trim(),String(n||'').trim()]);}
function lbhweState_(){
  const sh=lb2SS_().getSheetByName(LBHWE_SHEET_),map=new Map();
  if(!sh||!sh.getLastRow())return map;
  const header=sh.getRange(1,1,1,LBHWE_HEADERS_.length).getValues()[0];
  if(JSON.stringify(header)!==JSON.stringify(LBHWE_HEADERS_))lb2Fail_('免催繳工作表格式異常，請管理員核對。');
  if(sh.getLastRow()<2)return map;
  for(const r of sh.getRange(2,1,sh.getLastRow()-1,LBHWE_HEADERS_.length).getValues()){
    const scope=String(r[2]),topic=String(r[3]||''),group=String(r[4]||'').trim(),name=String(r[5]||'').trim(),status=String(r[6]);
    if(!r[0]||!group||!name||!['單次','長期'].includes(scope)||!['免催繳','恢復催繳'].includes(status)||(scope==='單次'&&!topic)||(scope==='長期'&&topic))lb2Fail_('免催繳工作表有異常紀錄，請管理員核對。');
    map.set(lbhweKey_(scope,topic,group,name),{token:String(r[0]),scope,topic,group,name,active:status==='免催繳',reason:String(r[7]||'')});
  }
  return map;
}
function lbhweActive_(map,topic,g,n){
  const long=map.get(lbhweKey_('長期','',g,n)),single=map.get(lbhweKey_('單次',topic,g,n));
  return long&&long.active?long:single&&single.active?single:null;
}
function lbhweCacheKey_(uid){return 'LINE_HWE_'+lb2ChatHash_(uid);}
function lbhwePending_(uid){const raw=CacheService.getScriptCache().get(lbhweCacheKey_(uid));return raw?JSON.parse(raw):null;}
function lbhweSpecial_(s){return /^(?:免催繳管理|單次免催繳|長期免催繳|免催繳名單|長期免催繳名單|取消單次免催繳|取消長期免催繳|取消免催繳設定|完整未交名單)(?:$|[｜|\s])/.test(s);}
function lbhweRequire_(u){if(!lb2IsStaff_(u))lb2Fail_('只有管理員、老師及組長可以管理免催繳。');}
function lbhweMenu_(){
  return lb2Result_('免催繳管理\n只會排除待催繳名單，不會改成已繳交。\n單次：指定作業；長期：適用全部作業。',[
    ...['單次免催繳','長期免催繳','取消單次免催繳','取消長期免催繳','免催繳名單','長期免催繳名單','完整未交名單'].map(s=>lb2Button_(s,s))
  ]);
}
function lbhwePage_(u,list,cmd,topic,page,title){
  const size=25,start=page*size;
  if(!Number.isInteger(page)||page<0||page>0&&start>=list.length)lb2Fail_('頁碼無效。');
  const prefix=cmd+(topic?'｜'+topic:'');
  const b=[];if(page>0)b.push(lb2Button_('上一頁',prefix+'｜'+(page-1)));if(start+size<list.length)b.push(lb2Button_('下一頁',prefix+'｜'+(page+1)));
  b.push(lb2Button_('免催繳管理','免催繳管理'));
  return lb2Result_(title+'\n共 '+list.length+' 人（'+(lbhwaAdmin_(u)?'全班':'本組')+'）'+(list.length>size?'\n第 '+(page+1)+' / '+Math.ceil(list.length/size)+' 頁':'')+'\n'+(list.slice(start,start+size).join('\n')||'沒有紀錄'),b);
}
function lbhweList_(u,topic,page,longOnly){
  if(!longOnly)lbhwaFind_(topic);
  const map=lbhweState_(),list=[];
  for(const r of lb2Users_()){
    const g=String(r[0]).trim(),n=String(r[1]).trim();
    if(g===n||!lbhwaAdmin_(u)&&g!==u.group)continue;
    const e=longOnly?map.get(lbhweKey_('長期','',g,n)):lbhweActive_(map,topic,g,n);
    if(e&&e.active)list.push(g+' '+n+'（'+e.scope+'）'+(e.reason?'｜'+e.reason.slice(0,60):''));
  }
  return lbhwePage_(u,list,longOnly?'長期免催繳名單':'免催繳名單',longOnly?'':topic,page,longOnly?'長期免催繳名單':'免催繳名單｜'+topic);
}
function lbhwePlan_(u,cmd,a){
  lbhweRequire_(u);
  const long=cmd.includes('長期'),cancel=cmd.startsWith('取消'),scope=long?'長期':'單次';
  const topic=long?'':a.shift();
  if(!long)lbhwaFind_(topic);
  if(a.length<2||a.length>(cancel?2:3))lb2Fail_('請依格式填寫組別、姓名'+(cancel?'。':'及原因（可省略）。'));
  const t=lb2Target_(u,a[0],a[1]);
  if(t.group===t.name)lb2Fail_('組別加分帳號不能設定免催繳。');
  const reason=cancel?'':String(a[2]||'').trim();
  if(reason.length>150)lb2Fail_('原因最多 150 字。');
  const map=lbhweState_(),key=lbhweKey_(scope,topic,t.group,t.name),old=map.get(key);
  return {cmd,scope,topic,...t,active:!cancel,reason,oldToken:old?old.token:'',oldActive:!!(old&&old.active)};
}
function lbhwePreview_(u,uid,cmd,a){
  const p=lbhwePlan_(u,cmd,a);
  if(p.oldActive===p.active)return lb2Result_(p.group+' '+p.name+(p.active?' 已設定此範圍的免催繳。':' 此範圍沒有免催繳設定。'),[lb2Button_('免催繳管理','免催繳管理')]);
  const token=Utilities.getUuid().replace(/-/g,''),write=lb2Writes_(uid);
  CacheService.getScriptCache().put(lbhweCacheKey_(uid),JSON.stringify({token,actor:[u.group,u.name,u.bindingId],at:Date.now(),write,plan:p}),180);
  return lb2Result_((write?'請確認送出（將寫入正式資料）':'預覽測試（不會寫入正式資料）')+'\n'+p.cmd+'：'+p.group+' '+p.name+'\n範圍：'+(p.topic||'所有作業')+(p.reason?'\n原因：'+p.reason:'')+'\n不會更改原始繳交紀錄。'+(!p.active&&p.scope==='單次'?'\n若另有長期免催繳，仍不列入待催繳。':'')+'\n3 分鐘內確認或取消。',[
    lb2Button_('確認送出','確認設定作業 '+token),lb2Button_('取消','取消免催繳設定')
  ]);
}
function lbhweConfirm_(u,uid,token){
  lbhweRequire_(u);
  const cache=CacheService.getScriptCache(),d=lbhwePending_(uid);
  if(!d||d.token!==token||Date.now()-d.at>180000||JSON.stringify(d.actor)!==JSON.stringify([u.group,u.name,u.bindingId]))lb2Fail_('免催繳確認已失效，請重新設定。');
  const p=d.plan,args=[...(p.topic?[p.topic]:[]),p.group,p.name,...(p.active&&p.reason?[p.reason]:[])];
  const fresh=lbhwePlan_(u,p.cmd,args);
  if(JSON.stringify(fresh)!==JSON.stringify(p)||d.write!==lb2Writes_(uid)){cache.remove(lbhweCacheKey_(uid));lb2Fail_('資料或寫入模式已變更，請重新預覽。');}
  cache.remove(lbhweCacheKey_(uid));
  if(!d.write)return lb2Result_('免催繳預覽確認成功，未寫入正式資料。');
  try{
    const ss=lb2SS_(),sh=ss.getSheetByName(LBHWE_SHEET_)||ss.insertSheet(LBHWE_SHEET_);
    if(!sh.getLastRow())sh.appendRow(LBHWE_HEADERS_);
    const old=lbhweState_().get(lbhweKey_(p.scope,p.topic,p.group,p.name));
    if(old&&old.token===token)return lb2Result_('本次設定已受理，請查詢免催繳名單。');
    sh.appendRow([token,new Date(),p.scope,attendanceText_(p.topic),attendanceText_(p.group),attendanceText_(p.name),p.active?'免催繳':'恢復催繳',attendanceText_(p.reason),attendanceText_(u.group),attendanceText_(u.name)]);
    SpreadsheetApp.flush();
    return lb2Result_('已更新免催繳設定。\n'+p.group+' '+p.name+'\n'+(p.topic||'所有作業')+'：'+(p.active?'免催繳':'恢復催繳')+'\n原始作業繳交狀態未變更。',[lb2Button_('免催繳管理','免催繳管理')]);
  }catch(e){return lb2Result_('免催繳設定結果尚未確認，請先查詢名單，勿重複送出。');}
}
function lbhweRoute_(u,uid,text){
  lbhweRequire_(u);
  const [cmd,...a]=text.split(/[｜|]/).map(x=>x.trim());
  if(cmd==='免催繳管理')return lbhweMenu_();
  if(cmd==='取消免催繳設定'){CacheService.getScriptCache().remove(lbhweCacheKey_(uid));return lb2Result_('已取消免催繳設定。');}
  if(cmd==='長期免催繳名單')return lbhweList_(u,'',a.length?lbhwaNum_(a[0],10000):0,true);
  if(cmd==='免催繳名單'||cmd==='完整未交名單'){
    if(!a.length)return lbhwaTopics_(cmd);
    if(a[0]==='#頁')return lbhwaTopics_(cmd,lbhwaNum_(a[1],1000));
    const page=a.length>1?lbhwaNum_(a[1],10000):0;
    return cmd==='免催繳名單'?lbhweList_(u,a[0],page,false):lbhwaReport_(u,cmd,a[0],page);
  }
  const long=cmd.includes('長期'),cancel=cmd.startsWith('取消');
  if(!long&&!a.length)return lbhwaTopics_(cmd);
  if(!long&&a[0]==='#頁')return lbhwaTopics_(cmd,lbhwaNum_(a[1],1000));
  if(long&&!a.length||!long&&a.length===1){
    if(!long)lbhwaFind_(a[0]);
    return lb2Result_('請輸入：\n'+cmd+'｜'+(long?'':a[0]+'｜')+'組別｜姓名'+(cancel?'':'｜原因（可省略）')+'\n例如：\n'+cmd+'｜'+(long?'':a[0]+'｜')+'第一組｜王小明'+(cancel?'':'｜暫不催繳'),[lb2Button_('免催繳管理','免催繳管理')]);
  }
  return lbhwePreview_(u,uid,cmd,a.slice());
}

// LINE read-only charts. All queries remain scoped to the authenticated formal account.
function lbstKey_(g,n){return JSON.stringify([String(g||'').trim(),String(n||'').trim()]);}
function lbstScope_(u,scope){
  if(scope==='本人')return '本人';
  if(scope!=='班級'||!lb2IsStaff_(u))lb2Fail_('權限不足。');
  return lbhwaAdmin_(u)?'全班':'本組';
}
function lbstRoster_(u,scope){
  const own=lbstScope_(u,scope);
  return lb2Users_().map(r=>({g:String(r[0]).trim(),n:String(r[1]).trim()}))
    .filter(r=>r.g!==r.n&&(own==='全班'||r.g===u.group)&&(own!=='本人'||r.n===u.name));
}
function lbstRows_(sh,cols){
  if(!sh||sh.getLastRow()<2)return [];
  if(sh.getLastColumn()<cols)lb2Fail_('統計工作表欄位不足，請管理員核對。');
  return sh.getRange(2,1,sh.getLastRow()-1,cols).getValues();
}
function lbstPage_(list,p,size=6){
  if(!/^\d{1,4}$/.test(String(p||'0')))lb2Fail_('頁碼錯誤。');
  const index=Number(p||0),start=index*size;
  if(index&&start>=list.length)lb2Fail_('沒有更多資料。');
  return {items:list.slice(start,start+size),index,total:list.length,pages:Math.max(1,Math.ceil(list.length/size))};
}
function lbstNav_(page,prefix,scope){
  const b=[];
  if(page.index>0)b.push(lb2Button_('上一頁',prefix+'｜'+(page.index-1)));
  if(page.index+1<page.pages)b.push(lb2Button_('下一頁',prefix+'｜'+(page.index+1)));
  b.push(lb2Button_('返回統計','統計圖表｜'+scope));
  return b;
}
function lbstChart_(title,rows,buttons){
  const chart=rows.map(r=>({label:String(r.label).slice(0,100),detail:String(r.detail).slice(0,180),segments:r.segments.map(s=>({value:s[0],color:s[1]}))}));
  return {...lb2Result_(title+'\n'+(chart.map(r=>r.label+'：'+r.detail).join('\n')||'沒有紀錄。'),buttons),chart,chartTitle:title};
}
function lbstPick_(title,list,cmd,scope,page){
  const p=lbstPage_(list,page,8),prefix=cmd+'｜'+scope;
  return lb2Result_(title+'\n'+(p.total?'第 '+(p.index+1)+' / '+p.pages+' 頁':'沒有資料。'),[
    ...p.items.map(s=>lb2Button_(s.slice(0,20),prefix+'｜'+s+'｜0')),
    ...(p.index?[lb2Button_('上一頁',prefix+'｜#頁｜'+(p.index-1))]:[]),
    ...(p.index+1<p.pages?[lb2Button_('下一頁',prefix+'｜#頁｜'+(p.index+1))]:[]),
    lb2Button_('返回統計','統計圖表｜'+scope)]);
}
function lbstGroup_(roster,scope){
  const m=new Map();
  for(const r of roster){const k=scope==='本人'?'本人':r.g;if(!m.has(k))m.set(k,[]);m.get(k).push(r);}
  return [...m.entries()];
}
function lbstMain_(u,scope){
  const title=lbstScope_(u,scope);
  const buttons=['出席圖表','作業圖表','加分圖表','成績圖表'].map(s=>lb2Button_(s,s+'｜'+scope));
  if(lb2IsStaff_(u))buttons.push(lb2Button_(scope==='本人'?'班級統計':'個人統計','統計圖表｜'+(scope==='本人'?'班級':'本人')));
  return lb2Result_(title+'統計圖表\n請選擇項目。統計僅讀取正式資料。',buttons);
}

function lb2JpegChart_(title,selection,rows){
  if(!rows.length)return null;
  if(rows.length>70)lb2Fail_('顯示組別超過70組，請調整網站顯示設定。');
  const palette=['#3478A7','#C69A35','#398467','#C66D90','#D68142','#8873AE','#809B50','#36A09A','#C65F59','#7C80BE'];
  const data=Charts.newDataTable().addColumn(Charts.ColumnType.STRING,'組別／分數');
  rows.forEach((r,i)=>data.addColumn(Charts.ColumnType.NUMBER,'組別'+(i+1)));
  rows.forEach((r,i)=>data.addRow([r[0]+'　'+r[1].toLocaleString('en-US'),...rows.map((_,j)=>i===j?r[1]:0)]));
  const chart=Charts.newBarChart().setDataTable(data.build()).setDimensions(1100,Math.max(420,190+rows.length*66))
    .setTitle(title+'｜加分統計圖表\n'+selection.replace(/^加分_/,'')+'　統計日期：'+lb2Date_())
    .setColors(rows.map((_,i)=>palette[i%palette.length])).setStacked()
    .setLegendPosition(Charts.Position.NONE).setBackgroundColor('#F8F4E9')
    .setOption('titleTextStyle',{color:'#254C3D',fontSize:27,bold:true})
    .setOption('vAxis',{direction:-1,textStyle:{fontSize:19,color:'#254C3D'}})
    .setOption('hAxis',{textPosition:'none',gridlines:{color:'transparent'},baselineColor:'#C8B77B'})
    .setOption('chartArea',{left:280,top:105,width:760,height:Math.max(250,rows.length*66)})
    .setOption('bar',{groupWidth:'62%'}).build();
  const blob=chart.getAs('image/jpeg'),bytes=blob.getBytes();
  if(bytes.length>1000000||bytes.length<4||(bytes[0]&255)!==255||(bytes[1]&255)!==216)throw Error('JPEG unavailable');
  return {mime:'image/jpeg',data:Utilities.base64Encode(bytes)};
}
function lb2AnnAttachments_(raw){
  let list;try{list=JSON.parse(String(raw||'[]'));}catch(_){return [];}
  if(!Array.isArray(list))return [];
  return list.filter(x=>x&&typeof x.url==='string'&&/^https:\/\/[^\s<>]+$/i.test(x.url)&&x.url.length<=2000)
    .map(x=>({label:String(x.label||'附件').slice(0,160),url:x.url}));
}
function lb2AnnImage_(a){
  const drive=/^https:\/\/drive\.google\.com\/(?:file\/d\/([A-Za-z0-9_-]+)(?:\/|$)|(?:open|uc)\?[^#]*\bid=([A-Za-z0-9_-]+))/i.exec(a.url);
  if(drive){
    try{
      const f=DriveApp.getFileById(drive[1]||drive[2]),mime=f.getMimeType(),access=f.getSharingAccess();
      // Never copy a private or domain-restricted Drive attachment to a public LINE image URL.
      if(![DriveApp.Access.ANYONE,DriveApp.Access.ANYONE_WITH_LINK].includes(access)||!['image/jpeg','image/png'].includes(mime)||f.getSize()>1000000)return null;
      const bytes=f.getBlob().getBytes();
      if(bytes.length>1000000)return null;
      return {mime,data:Utilities.base64Encode(bytes)};
    }catch(_){return null;}
  }
  if(/\.(?:jpe?g|png)(?:[?#]|$)/i.test(a.url))return {url:a.url};
  return null;
}
function lb2AnnRead_(a,site){
  const sh=lb2SS_().getSheetByName('Bulletin');
  const rows=sh&&sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,5).getValues():[];
  const visible=rows.reverse().filter(r=>String(r[4]||'Y').toUpperCase()!=='N');
  if(!visible.length)return lb2Result_('目前沒有公告。',[],site);
  const page=String(a[0]||'0'),part=String(a[1]||'0');
  if(a.length>2||!/^\d{1,5}$/.test(page)||!/^\d{1,5}$/.test(part)||+page>=visible.length)lb2Fail_('公告頁碼無效，請重新查詢。');
  const r=visible[+page],attachments=lb2AnnAttachments_(r[3]),start=+part*2,selected=attachments.slice(start,start+2);
  if(+part&&start>=attachments.length)lb2Fail_('附件頁碼無效。');
  const images=[],links=[];
  for(const item of selected){
    const image=lb2AnnImage_(item);
    if(image)images.push(image);
    links.push(item.label+(!image&&/\.(?:jpe?g|png)$/i.test(item.label)?'（請點連結查看原圖）':'')+'\n'+item.url);
  }
  const buttons=[];
  if(start+2<attachments.length)buttons.push(lb2Button_('更多附件','最新公告｜'+page+'｜'+(+part+1)));
  if(+part)buttons.push(lb2Button_('上一批附件','最新公告｜'+page+'｜'+(+part-1)));
  if(+page+1<visible.length)buttons.push(lb2Button_('下一則公告','最新公告｜'+(+page+1)+'｜0'));
  if(+page)buttons.push(lb2Button_('上一則公告','最新公告｜'+(+page-1)+'｜0'));
  const time=r[0] instanceof Date?Utilities.formatDate(r[0],'Asia/Taipei','yyyy/MM/dd HH:mm'):String(r[0]||'');
  const message=String(r[1]||'')+'\n'+time+'\n\n'+String(r[2]||'')+(attachments.length?'\n\n附件 '+(start+1)+'–'+Math.min(start+2,attachments.length)+'／'+attachments.length+'\n'+links.join('\n\n'):'');
  // Keep full file links as separate text messages; Flex summary may be truncated by LINE.
  return {...lb2Result_(String(r[1]||'')+'\n'+time+'\n\n'+String(r[2]||'').slice(0,3000)+(String(r[2]||'').length>3000?'\n（完整內容請開啟正式網站）':''),buttons,site),announcementText:message.slice(0,4900),announcementLinks:links,announcementImages:images};
}

function lbstRoute_(u,parts){
  const [cmd,requested,selection,page='0']=parts,scope=requested||(lb2IsStaff_(u)?'班級':'本人'),label=lbstScope_(u,scope);
  if(cmd==='統計圖表')return lbstMain_(u,scope);
  if(parts.length>4)lb2Fail_('統計指令格式錯誤。');
  const ss=lb2SS_(),sheets=ss.getSheets().map(s=>s.getName());
  const attend=sheets.filter(n=>/^簽到\d{4}\/\d{2}\/\d{2}$/.test(n)).sort().reverse();
  const bonus=sheets.filter(n=>n.startsWith('加分_')).sort().reverse();
  const exams=sheets.filter(n=>/^結果\d{4}\/\d{2}$/.test(n)).sort().reverse();
  const lists={'出席圖表':[...new Set(attend.map(s=>s.slice(2,9)))],'作業圖表':cmd==='作業圖表'?lbhwConfigTopicsForStats_(ss):[],'加分圖表':bonus,'成績圖表':exams.map(s=>s.slice(2))};
  const list=lists[cmd];
  if(!list)lb2Fail_('不支援的統計項目。');
  if(!selection||selection==='#頁')return lbstPick_(label+cmd+'｜請選擇'+(cmd==='作業圖表'?'作業':cmd==='加分圖表'?'加分頁':'月份'),list,cmd,scope,page);
  if(!list.includes(selection))lb2Fail_('找不到指定統計資料，請重新選擇。');
  const roster=lbstRoster_(u,scope),ids=new Set(roster.map(r=>lbstKey_(r.g,r.n))),prefix=cmd+'｜'+scope+'｜'+selection;
  if(cmd==='出席圖表'){
    const dates=attend.filter(s=>s.slice(2,9)===selection),p=lbstPage_(dates,page),rows=p.items.map(name=>{
      const last=new Map();
      for(const r of lbstRows_(ss.getSheetByName(name),4)){const id=lbstKey_(r[1],r[2]);if(ids.has(id))last.set(id,String(r[3]||'').trim());}
      const states=[0,0,0,0,0];for(const id of ids){const v=last.get(id);states[v==='正常出席'?0:v==='晚到'?1:['公假','事假','病假'].includes(v)?2:v?3:4]++;}
      const [normal,late,leave,other,none]=states,n=ids.size;
      return {label:name.slice(2),detail:(n?Math.round(100*(normal+late)/n):0)+'%｜正常 '+normal+'、晚到 '+late+'、請假 '+leave+'、其他 '+other+'、未記錄 '+none,segments:[[normal,'green'],[late,'amber'],[leave,'blue'],[other,'red'],[none,'gray']]};
    });
    return lbstChart_(label+'出席圖表｜'+selection+'\n出席率＝正常＋晚到／目前正式名單；未記錄不等同缺席。\n第 '+(p.index+1)+' / '+p.pages+' 頁',rows,lbstNav_(p,prefix,scope));
  }
  if(cmd==='作業圖表'){
    const done=new Set(lbstRows_(ss.getSheetByName('作業_'+selection),3).filter(r=>r[0]).map(r=>lbstKey_(r[1],r[2]))),ex=lbhweState_();
    const groups=lbstGroup_(roster,scope),p=lbstPage_(groups,page),rows=p.items.map(([g,rr])=>{
      let yes=0,exempt=0,no=0;
      for(const r of rr){if(done.has(lbstKey_(r.g,r.n)))yes++;else if(lbhweActive_(ex,selection,r.g,r.n))exempt++;else no++;}
      return {label:g,detail:Math.round(100*yes/rr.length)+'%｜已交 '+yes+'、待催 '+no+'、免催 '+exempt,segments:[[yes,'green'],[no,'amber'],[exempt,'gray']]};
    });
    const yes=roster.filter(r=>done.has(lbstKey_(r.g,r.n))).length,exempt=roster.filter(r=>!done.has(lbstKey_(r.g,r.n))&&lbhweActive_(ex,selection,r.g,r.n)).length;
    return lbstChart_(label+'作業圖表｜'+selection+'\n共 '+roster.length+' 人：已交 '+yes+'、待催 '+(roster.length-yes-exempt)+'、免催 '+exempt+'\n繳交率＝已交／目前名單（免催仍算未交）。第 '+(p.index+1)+' / '+p.pages+' 頁',rows,lbstNav_(p,prefix,scope));
  }
  if(cmd==='加分圖表'&&scope==='班級'){
    const stats=getBonusStats(selection,false);
    if(!stats||stats.success!==true||!Array.isArray(stats.labels)||stats.sheetName!==selection)lb2Fail_('網站加分統計設定無法讀取，請核對正式後端。');
    if(typeof bonusGroupSettings_!=='function')lb2Fail_('17期正式後端尚未提供顯示組別設定，請先更新網站後端。');
    const rows=stats.labels.filter(g=>label==='全班'||g===u.group).map(g=>[String(g),Number(stats.latest[g])||0]);
    const message='崇華十七期｜加分統計圖表\n'+selection+'\n'+rows.map(r=>r[0]+'：'+r[1]+' 分').join('\n');
    const out=lb2Result_(message||'沒有資料。',[lb2Button_('返回統計','統計圖表｜'+scope)]);
    if(!rows.length)return lb2Result_('目前設定沒有可顯示的組別。',out.buttons);
    try{return {...out,bonusJpeg:lb2JpegChart_('崇華十七期',selection,rows)};}
    catch(e){return {...out,message:message+'\n圖片暫時無法產生，以上為完整分數。'};}
  }
  if(cmd==='加分圖表'){
    const totals=new Map(),groups=new Set(roster.map(r=>r.g));
    for(const r of lbstRows_(ss.getSheetByName(selection),4)){
      const g=String(r[1]||'').trim(),n=String(r[2]||'').trim(),v=Number(r[3]);
      if(!r[0]||r[3]===''||!Number.isFinite(v)||!(ids.has(lbstKey_(g,n))||scope==='班級'&&g===n&&groups.has(g)))continue;
      const k=scope==='本人'?'本人':g;totals.set(k,(totals.get(k)||0)+v);
    }
    const all=lbstGroup_(roster,scope).map(([g])=>[g,totals.get(g)||0]).sort((a,b)=>b[1]-a[1]);
    const max=Math.max(1,...all.map(r=>Math.abs(r[1]))),p=lbstPage_(all,page);
    return lbstChart_(label+'加分圖表｜'+selection+'\n合計 '+all.reduce((s,r)=>s+r[1],0)+' 分（班級含組別加分）\n第 '+(p.index+1)+' / '+p.pages+' 頁',p.items.map(([g,v])=>({label:g,detail:v+' 分',segments:[[Math.abs(v)/max*100,v<0?'red':'green'],[(1-Math.abs(v)/max)*100,'gray']]})),lbstNav_(p,prefix,scope));
  }
  const sh=ss.getSheetByName('結果'+selection);
  const header=sh&&sh.getLastRow()?sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(String):[];
  const cols=['組別','姓名','科目','分數'].map(k=>header.indexOf(k));
  if(cols.some(c=>c<0))lb2Fail_('成績欄位不符，請管理員核對。');
  const records=lbstRows_(sh,Math.max(...cols)+1),subjects=new Map();
  for(const r of records){const [g,n,subject,raw]=cols.map(i=>r[i]),score=Number(raw);
    if(!ids.has(lbstKey_(g,n))||raw===''||raw==null||!subject||!Number.isFinite(score))continue;
    const t=subjects.get(String(subject))||{sum:0,count:0};t.sum+=score;t.count++;subjects.set(String(subject),t);
  }
  const all=[...subjects].map(([label,t])=>({label,avg:t.sum/t.count,count:t.count})).sort((a,b)=>a.label.localeCompare(b.label));
  const max=Math.max(1,...all.map(t=>Math.abs(t.avg))),p=lbstPage_(all,page);
  return lbstChart_(label+'成績圖表｜'+selection+'\n依正式成績各科平均原始分數（含重考，不是百分比）。\n第 '+(p.index+1)+' / '+p.pages+' 頁',p.items.map(t=>({label:t.label,detail:(Math.round(t.avg*10)/10)+' 分｜'+t.count+' 筆',segments:[[Math.abs(t.avg)/max*100,t.avg<0?'red':'green'],[(1-Math.abs(t.avg)/max)*100,'gray']]})),lbstNav_(p,prefix,scope));
}
// Read only topic names; malformed question definitions must not block attendance/score charts.
function lbhwConfigTopicsForStats_(ss){
  return [...new Set(lbstRows_(ss.getSheetByName('HomeworkSettings'),1).map(r=>String(r[0]||'').trim()).filter(n=>n&&!/[|｜]/.test(n)))];
}
