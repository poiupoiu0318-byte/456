// Paste into Apps Script attached to your private Google Sheet.
function setup() {
  var ss=SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID',ss.getId());
  var s=ss.getSheetByName('借用紀錄')||ss.insertSheet('借用紀錄');
  if(s.getLastRow()===0)s.appendRow(['登記時間','教具編號','教具名稱','借用數量','借用人','單位','借用日期','預計歸還日期','用途','狀態']);
  s.setFrozenRows(1);
}
function doPost(e) {
  var lock=LockService.getScriptLock();
  try {
    var p=e.parameter||{}, id=Number(p.equipment), qty=Number(p.quantity);
    var items=[[1,"褥瘡／燙傷傷口模型",2],[2,"導尿管置放模型",3],[3,"傷口縫合模型",7],[4,"氣胸訓練模型",1],[5,"下肢穿刺模擬訓練模型",1],[6,"脊椎穿刺模型",1],[7,"氣管插管練習模型",3],[8,"嬰兒氣道處理訓練模型",2],[9,"鼻胃管置入練習模型",2],[10,"靜脈軟針置入練習模型",3],[11,"婦科內診檢查模型（子宮頸抹片篩檢之操作）",2],[12,"基本救命術（BLS）模型",1],[13,"簡易燈號成人半身 CPR 模型",2],[14,"半身中央及週邊靜脈導管照護模型",2],[15,"皮下注射模型",2],[16,"肌肉注射模型",2],[17,"眼底鏡病變判讀模型",1],[18,"耳道病變判讀模型",1],[19,"Mr. Hurt Trauma Head",2],[20,"CVC 穿刺插入模擬裝置模型",1],[21,"半身中央靜脈訓練模型",1],[22,"高級心臟救命術訓練模型",1],[23,"電子式動脈採血手臂",2],[24,"成人呼吸音及心音聽診練習模型",1],[25,"嬰兒",1],[26,"哽塞娃娃",1],[27,"簡易嬰兒 QCPR",2],[28,"新生兒急救模組",1],[29,"5歲兒童護理假病人",1],[30,"耳朵檢查模型",1],[31,"肛門指診檢查模型",1],[32,"乳房觸診模型",1],[33,"氣道處理模型",1],[34,"局部麻醉超音波穿刺訓練仿體",2],[35,"行動訓練監護儀",2],[36,"超音波影像儀",2]];
    var item=items.find(function(x){return x[0]===id;});
    function clean(v,max){v=String(v||'').trim().slice(0,max);return /^[=+\-@]/.test(v)?"'"+v:v;}
    function date(v){return /^\d{4}-\d{2}-\d{2}$/.test(v||'')&&!isNaN(Date.parse(v));}
    if(!item||!Number.isInteger(qty)||qty<1||qty>item[2]||!String(p.borrower||'').trim()||!date(p.start)||!date(p.end)||p.end<p.start)throw Error('invalid');
    lock.waitLock(10000);
    var s=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID')).getSheetByName('借用紀錄');
    s.appendRow([new Date(),id,item[1],qty,clean(p.borrower,80),clean(p.department,100),p.start,p.end,clean(p.purpose,300),'待確認']);
    SpreadsheetApp.flush();
    return HtmlService.createHtmlOutput('<meta charset="utf-8"><meta name="viewport" content="width=device-width"><h1>借用申請已寫入</h1><p>狀態：待確認。請關閉此頁返回教具網站。</p>');
  } catch(err) {return HtmlService.createHtmlOutput('<meta charset="utf-8"><h1>登記未完成</h1><p>請確認欄位及系統設定，或聯絡管理員。</p>');}
  finally{if(lock.hasLock())lock.releaseLock();}
}