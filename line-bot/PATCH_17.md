# 十七期 GS 最小修改（維持原系統）
基礎核對：2026-12-27 保存的 GS_V2_17_整合版.gs。若你後來修改過正式 GS，請使用目前版本做以下兩處最小修改，勿用舊版覆蓋。
在 17 的 v2Post(e) 中，原本有 lineBind 分支。緊接它下方、v2Session(p.token) 之前，新增：
```js
if(action==='lineBotIdentity') return JSONResponse(lineBotIdentity_(p));
if(action==='lineBotCommand') return JSONResponse(lineBotCommand_(p));
```

原本 v2SignIn 開頭：
```js
function v2SignIn(p,user) {
  return v2WithLock(()=>{
```
改為：
```js
function v2SignIn(p,user) {
  return v2WithLock(()=>v2SignInLocked_(p,user));
}
function v2SignInLocked_(p,user) {
```
保留函式內既有全部邏輯。原本該函式最後：
```js
    return {...result,updated:false};
  });
}
```
改為：
```js
    return {...result,updated:false};
}
```
若正式版本已有 v2SignInLocked_，不要再拆。這樣 LINE 確認與網站仍共用同一個 ScriptLock，避免重複上鎖。
另將本分支 GS_identity_17.gs 完整新增成獨立檔案。只在 17 專案設定 Script Properties（密鑰與 00 獨立），不要改 00。先以指定測試者的唯讀/預覽進行驗證。
