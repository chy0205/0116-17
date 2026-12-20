/** 最新修正題庫救援補登（ADMIN only）。
 * 17 期須合併到現行已部署的 V2 GS；不得覆蓋現有 doPost 或改用舊版 GS。
 * 在 v2Post(e) 完成 const user=v2Session(p.token); 後加入：
 * if(['adminPreviewRecoveryBank','adminImportRecoveredQuizCurrent'].includes(action)) return JSONResponse(recoveryV3Action_(p,user));
 */
function recoveryV3Action_(p,user) {
  v2Require(user,['admin']);
  if(p.action==='adminPreviewRecoveryBank'){
    if(p.siteSpreadsheetId!==SPREADSHEET_ID)throw Error('期別不符');
    const q=recoveryV3Bank_(String(p.quizType||''));
    return {success:true,spreadsheetId:SPREADSHEET_ID,questions:q,bankFingerprint:recoveryV3Fingerprint_(q)};
  }
  if(p.action==='adminImportRecoveredQuizCurrent')return v2WithLock(()=>recoveryV3Import_(p.record,user));
  throw Error('不支援的救援操作');
}
function recoveryV3Bank_(type) {
  if(!['隨堂','論語','性理','道德經','六祖'].includes(type))throw Error('科目不正確');
  const q=v2QuizQuestions(type);
  if(!Array.isArray(q)||!q.length||q.some(x=>!x||typeof x.question!=='string'||!x.question||!Array.isArray(x.answer)||!Number.isFinite(Number(x.score))||Number(x.score)<0||(!x.isBonus&&!x.answer.length)))throw Error('最新題庫資料不完整');
  return q;
}
function recoveryV3Hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,s,Utilities.Charset.UTF_8).map(b=>('0'+(b&255).toString(16)).slice(-2)).join('');
}
function recoveryV3Fingerprint_(q) {
  return recoveryV3Hash_(JSON.stringify(q.map(x=>[String(x.question),[].concat(x.answer).map(String),Number(x.score),!!x.isBonus,String(x.photo||'')])));
}
function recoveryV3Literal_(s) {
  const value=String(s==null?'':s);
  return /^[\s]*[=+\-@]|^[\t\r\n]/.test(value)?"'"+value:value;
}
function recoveryV3Response_(status,message,extra) {
  return Object.assign({success:true,status,message,spreadsheetId:SPREADSHEET_ID},extra||{});
}
function recoveryV3FindOfficial_(ss,id) {
  for(const sh of ss.getSheets()){
    if(!sh.getName().startsWith('結果')||sh.getLastRow()<2)continue;
    const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0],col=headers.indexOf('提交編號')+1;
    if(col&&sh.getRange(2,col,sh.getLastRow()-1,1).getValues().some(r=>String(r[0])===id))return true;
  }
  return false;
}
function recoveryV3Finish_(ss,sh,row,p) {
  const info=p.recovery,month=String(info.month);
  if(!/^\d{4}\/(0[1-9]|1[0-2])$/.test(month)||info.bankMode!=='current')throw Error('原救援收件歸檔資訊不完整');
  const graded=quizGrade_(p),details=graded.details;
  if(!Number.isFinite(graded.score)||!Array.isArray(details))throw Error('後端評分失敗');
  if(!recoveryV3FindOfficial_(ss,p.submissionId)){
    const target=ss.getSheetByName('結果'+month)||ss.insertSheet('結果'+month);
    const base=['時間戳記','組別','姓名','科目','分數','詳情','測驗梯次編號','提交編號'];
    const needed=base.slice();
    details.forEach((_,i)=>['正確答案','學員作答','是否答對'].forEach(k=>needed.push('[Q'+(i+1)+'] '+k)));
    const hasRows=target.getLastRow()>0;
    const headers=hasRows?target.getRange(1,1,1,target.getLastColumn()).getValues()[0].map(String):[];
    if(hasRows&&(base.slice(0,6).some(h=>!headers.includes(h))||new Set(headers.filter(Boolean)).size!==headers.filter(Boolean).length))throw Error('正式結果表欄位不相容，請管理員核對');
    needed.forEach(h=>{if(!headers.includes(h))headers.push(h);});
    if(target.getMaxColumns()<headers.length)target.insertColumnsAfter(target.getMaxColumns(),headers.length-target.getMaxColumns());
    target.getRange(1,1,1,headers.length).setValues([headers]);
    if(!hasRows)target.setFrozenRows(1);
    const vals=new Array(headers.length).fill(''),put=(k,v)=>{vals[headers.indexOf(k)]=v;};
    const stamp=new Date(info.reviewedAt);
    if(isNaN(stamp.getTime()))throw Error('救援審核時間無效');
    put('時間戳記',stamp);put('組別',recoveryV3Literal_(p.group));put('姓名',recoveryV3Literal_(p.name));put('科目',p.quizType);put('分數',graded.score);
    const json=JSON.stringify(details);
    if(json.length>49000)throw Error('正式成績詳情超過單格容量');
    put('詳情',json);put('測驗梯次編號',p.roundId);put('提交編號',p.submissionId);
    details.forEach((d,i)=>{const k='[Q'+(i+1)+'] ';put(k+'正確答案',recoveryV3Literal_(d.correctAnswer));put(k+'學員作答',recoveryV3Literal_(d.userAnswer));put(k+'是否答對',d.isCorrect?'⭕ 是':'❌ 否');});
    target.appendRow(vals);SpreadsheetApp.flush();
    if(!recoveryV3FindOfficial_(ss,p.submissionId))throw Error('未確認正式成績寫入');
  }
  sh.getRange(row,8).setValue('已完成');
  sh.getRange(row,10).setValue(new Date());sh.getRange(row,11).clearContent();
  SpreadsheetApp.flush();
  return recoveryV3Response_('imported','已寫入正式成績',{score:graded.score,month});
}
function recoveryV3TryFinish_(ss,sh,row,p) {
  try{return recoveryV3Finish_(ss,sh,row,p);}
  catch(err){
    // 與一般「待補寫」區隔，避免舊版定時器依錯誤月份寫入；管理員可重試同編號。
    sh.getRange(row,8).setValue('救援待補寫');
    sh.getRange(row,11).setValue(recoveryV3Literal_(String(err.message||err)));SpreadsheetApp.flush();
    return recoveryV3Response_('pending','已安全收件，正式寫入尚待重試：'+String(err.message||err),{month:p.recovery.month});
  }
}
function recoveryV3Import_(r,user) {
  if(!r||r.bankMode!=='current'||r.siteSpreadsheetId!==SPREADSHEET_ID||!['pending','draft'].includes(r.source))throw Error('救援來源或期別不正確');
  const group=String(r.group||'').trim(),name=String(r.name||'').trim(),roundId=String(r.roundId||''),quizType=String(r.quizType||''),id=String(r.submissionId||''),ref=String(r.referenceSubmissionId||'');
  const validId=x=>/^[A-Za-z0-9_-]{8,128}$/.test(x);
  if(!group||!name||!validId(roundId)||!validId(id)||!validId(ref)||!['隨堂','論語','性理','道德經','六祖'].includes(quizType)||!/^[a-f0-9]{64}$/.test(String(r.bankFingerprint)))throw Error('救援欄位不完整');
  if(!v2Find(group,name))throw Error('本期找不到此組別與姓名');
  if(!Array.isArray(r.details)||!r.details.length||r.details.length>2000||r.details.some(d=>!d||typeof d.question!=='string'||typeof d.userAnswer!=='string'||d.userAnswer.length>10000))throw Error('作答內容不完整');
  const answers=r.details.map(d=>[d.question,d.userAnswer]);
  if(r.source==='pending'&&String(r.originalSubmissionId||'')!==id)throw Error('原提交編號不符');
  if(r.source==='draft'&&(r.originalSubmissionId||id!=='recovery-'+recoveryV3Hash_(JSON.stringify([group,name,roundId,quizType,answers]))))throw Error('草稿救援編號不符');
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID),sh=ss.getSheetByName('考卷收件備份');
  if(!sh||sh.getLastColumn()<11||sh.getLastRow()<2)throw Error('找不到完整原始收件備份');
  const headers=sh.getRange(1,1,1,11).getValues()[0].map(String);
  if(JSON.stringify(headers.slice(0,9))!==JSON.stringify(['收件時間','提交編號','梯次編號','組別','姓名','科目','分數','狀態','完整提交資料'])||headers[10]!=='錯誤訊息')throw Error('收件備份欄位不相容');
  // J1 可能被舊資料覆蓋；不改動第一列，完成時間仍依既有欄位 J 寫入。
  const rows=sh.getRange(2,1,sh.getLastRow()-1,11).getValues(),found=rows.map((x,i)=>({x,row:i+2})).filter(o=>String(o.x[1])===id);
  if(found.length>1)throw Error('相同提交編號已有多筆收件，請人工核對');
  if(found.length){
    const old=found[0],x=old.x;
    if(String(x[2])!==roundId||String(x[3])!==group||String(x[4])!==name||String(x[5])!==quizType)throw Error('提交編號與既有收件衝突');
    if(String(x[7])==='救援待補寫'){
      const p=JSON.parse(String(x[8])),u=JSON.parse(p.userAnswersJson);
      if(!p.recovery||p.recovery.bankMode!=='current'||String(p.recovery.bankFingerprint)!==r.bankFingerprint||JSON.stringify(u.map(d=>[d.question,d.userAnswer]))!==JSON.stringify(answers))throw Error('已核准待補寫的考卷版本不一致，請保留原收件並人工核對');
      return recoveryV3TryFinish_(ss,sh,old.row,p);
    }
    if(String(x[7])==='已完成'&&recoveryV3FindOfficial_(ss,id))return recoveryV3Response_('duplicate','正式成績已有此提交編號，未新增');
    throw Error('已存在原收件，請先處理原收件備份，不重複新增');
  }
  if(recoveryV3FindOfficial_(ss,id))return recoveryV3Response_('duplicate','正式成績已有此提交編號，未新增');
  // 題庫經修正時允許多種舊答案版本；但仍須有同梯次、同科目、原始題目完整相符的收件。
  const matches=[];
  for(const row of rows){
    if(String(row[2])!==roundId||String(row[5])!==quizType)continue;
    try{
      const p=JSON.parse(String(row[8])),q=JSON.parse(p.quizDataJson);
      if(p.recovery||String(p.submissionId)!==String(row[1])||String(p.roundId)!==roundId||String(p.quizType)!==quizType||String(p.group)!==String(row[3])||String(p.name)!==String(row[4]))continue;
      if(Array.isArray(q)&&q.length===answers.length&&q.every((x,i)=>x&&x.question===answers[i][0]))matches.push(row);
    }catch(_){}
  }
  const reference=matches.find(row=>String(row[1])===ref);
  if(!reference)throw Error('找不到原梯次相符的原始收件');
  const date=new Date(reference[0]);if(isNaN(date.getTime()))throw Error('參考收件日期無效');
  const month=Utilities.formatDate(date,'GMT+8','yyyy/MM');
  if(matches.some(row=>{const d=new Date(row[0]);return isNaN(d.getTime())||Utilities.formatDate(d,'GMT+8','yyyy/MM')!==month;}))throw Error('原始收件跨月份，須人工確認歸檔月份');
  // 永遠重新讀取本期實際最新題庫，不信任瀏覽器的正解與配分。
  const q=recoveryV3Bank_(quizType);
  if(q.length!==answers.length||!q.every((x,i)=>x.question===answers[i][0]))throw Error('最新題庫題目或順序已變更');
  if(recoveryV3Fingerprint_(q)!==r.bankFingerprint)throw Error('最新題庫已變更或 CSV 版本不符，請重新試算及審核');
  const now=new Date();
  const p={group,name,roundId,quizType,submissionId:id,quizDataJson:JSON.stringify(q),userAnswersJson:JSON.stringify(answers.map((d,i)=>({question:q[i].question,userAnswer:d[1],isBonus:!!q[i].isBonus}))),recovery:{month,source:r.source,referenceSubmissionId:ref,bankMode:'current',bankFingerprint:r.bankFingerprint,operator:user.name,reviewedAt:now.toISOString(),originalSubmittedAt:null}};
  const graded=quizGrade_(p),max=q.reduce((n,x)=>n+Number(x.score),0);
  if(!Number.isFinite(graded.score)||Number(r.score)!==graded.score||Number(r.maxScore)!==max)throw Error('伺服器最新題庫重新計分與審核分數不符，請重新核對');
  const payload=JSON.stringify(p);if(payload.length>49000)throw Error('考卷超過試算表單格容量，請人工處理');
  sh.appendRow([now,id,roundId,group,name,quizType,graded.score,'救援待補寫',payload,'','']);SpreadsheetApp.flush();
  const row=sh.getLastRow();
  if(String(sh.getRange(row,2).getValue())!==id)throw Error('未確認救援收件，請重新核對');
  try{logAction(name,group,'最新題庫救援補登','提交編號: '+id+'；歸檔: '+month+'；最新題庫校驗: '+r.bankFingerprint,user.name);}catch(_){/* 操作者與時間已一併持久儲存於收件 JSON。 */}
  return recoveryV3TryFinish_(ss,sh,row,p);
}
