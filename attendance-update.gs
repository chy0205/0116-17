/**
 * 崇華十七期：手動調整出席修正（針對 V2 安全登入架構）
 *
 * 安裝：在目前實際部署的 Apps Script 中搜尋 function v2SignIn(p,user)，
 * 以此函式完整取代原函式，不要將這份檔案額外加入專案造成重複函式。
 * 依賴現有 v2WithLock、v2Require、v2Find、checkAttendanceStatus、
 * legacyHandleSignIn、logAction、SPREADSHEET_ID；不覆蓋其他功能。
 * 儲存後在「部署 → 管理部署」編輯原 Web App 部署、選擇新版本，
 * 保留原部署網址及存取權限。不要新建部署或更換前端 API 網址。
 */
function v2SignIn(p,user) {
  return v2WithLock(()=>{
    const group=String(p.group||user.group).trim();
    const name=String(p.name||user.name).trim();
    const userGroup=String(user.group||'').trim();
    const userName=String(user.name||'').trim();
    const manual=!!String(p.leaveType||'').trim();
    const proxy=(group!==userGroup || name!==userName || manual);
    if(proxy) v2Require(user,['admin','teacher','leader']);
    if(user.level==='leader' && group!==userGroup) throw Error('組長只能處理自己的組別');
    if(!group || !name || !v2Find(group,name)) throw Error('簽到名單不存在');

    // 管理員、老師及組長（限本組）才可手動更新；一般簽到仍禁止重複。
    if(manual) {
      const nextStatus=String(p.leaveType).trim();
      const allowed=['正常出席','晚到','公假','事假','病假'];
      if(!allowed.includes(nextStatus)) throw Error('不支援的出席狀態');
      const nextReason=String(p.reason||'');
      // 防止以等號開頭的備註被 Google Sheets 當作公式執行。
      const safeReason=/^\s*=/.test(nextReason) ? "'"+nextReason : nextReason;
      const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
      const today=Utilities.formatDate(new Date(),'GMT+8','yyyy/MM/dd');
      const sheet=ss.getSheetByName('簽到'+today);
      if(sheet && sheet.getLastRow()>1) {
        const rows=sheet.getRange(2,1,sheet.getLastRow()-1,5).getValues();
        for(let i=rows.length-1;i>=0;i--) {
          const row=rows[i];
          if(String(row[1]||'').trim()!==group || String(row[2]||'').trim()!==name) continue;
          const oldStatus=String(row[3]||'');
          const oldReason=String(row[4]||'');
          if(oldStatus===nextStatus && oldReason===nextReason) {
            return {success:true,updated:false,message:'出席紀錄已是指定狀態'};
          }
          // 一次更新 D/E 欄，保留 A 欄簽到時間、B/C 欄身分，不新增重複紀錄。
          sheet.getRange(i+2,4,1,2).setValues([[nextStatus,safeReason]]);
          SpreadsheetApp.flush();
          logAction(name,group,'修改出席紀錄',
            '狀態：「'+oldStatus+'」→「'+nextStatus+'」；備註：「'+oldReason+'」→「'+nextReason+'」；工作表：簽到'+today+'；列號：'+(i+2),
            user.name);
          return {success:true,updated:true,message:'出席紀錄已更新'};
        }
      }
      // 有權限代為首次簽到；避免既有紀錄位置異常時再新增一筆。
      if(checkAttendanceStatus(group,name).signedIn) {
        return {success:false,error:'已有簽到紀錄，但無法定位原始列，請先檢查試算表'};
      }
      return legacyHandleSignIn({...p,group,name,leaveType:nextStatus,reason:safeReason,admin:user.name});
    }

    const status=checkAttendanceStatus(group,name);
    if(status.signedIn) return {success:false,error:'今日已有簽到紀錄，請勿重複提交'};
    return legacyHandleSignIn({...p,group,name,admin:user.name});
  });
}
