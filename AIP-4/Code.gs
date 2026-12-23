// コンテナバインド型。高度な Google Sheets サービスを使用。
const messages_ = [
  "",
  "指定された端末が見つかりません。",
  "貸出中です。別の端末を選択してください。",
  "修理中のため貸出できません。",
  "廃棄済みのため貸出できません。",
  "貸出可能な端末はありません。",
  "指定された社員が見つかりません。",
  "在籍状態が貸出対象外です。",
  "在籍状態が貸出対象外です。",
  "貸出台数の上限です。",
  "処理中です。再度お試しください。",
  "貸出中です。別の端末を選択してください。",
  "資産番号は必須です。",
  "返却予定日は必須です。",
  "返却予定日を正しい日付で入力してください。",
  "返却予定日は本日以降にしてください。",
  "利用目的は必須です。",
  "利用目的は100文字以内にしてください。",
  "本人の貸出記録がありません。",
  "返却済みです。",
  "延滞中の端末を返却してください。",
  "返却予定日は本日以降にしてください。",
  "処理結果を確認してから再試行してください。",
  "処理結果を確認してから再試行してください。",
  "資産番号の形式が不正です。",
  "本人確認ができません。",
  "未返却の貸出記録があります。",
  "社員IDは必須です。",
  "社員IDの形式が不正です。",
  "登録データを確認してください。"
];
function reject_(n) { return {ok:false,message:messages_[n]}; }
function lendDevice(assetNo,userId,dueDate,purpose) {
  const lock = LockService.getScriptLock();
  try {
    const args = [assetNo,userId,dueDate,purpose].map(v=>String(v == null ? '' : v).trim());
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const actor = PropertiesService.getScriptProperties().getProperty(
      'employee.' + Session.getActiveUser().getEmail().toLowerCase());
    const email = Session.getActiveUser().getEmail();
    const check = () => validate_(ss, email && actor, ...args);
    const first = check();
    if (!first.ok) return first;
    if (!lock.tryLock(5000)) return reject_(10);
    const plan = check();
    if (!plan.ok) return plan;
    Sheets.Spreadsheets.batchUpdate({requests:plan.requests},ss.getId());
    return {ok:true,message:args[0]+' を貸し出しました。返却予定日は '+args[2]+' です。'};
  } catch(e) {
    console.error(String(e));
    return reject_(22);
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function validDay_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || s<'1900-01-01') return false;
  const d=new Date(s+'T00:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0,10)===s;
}
function validate_(ss,actor,asset,uid,due,purpose) {
  if (!asset) return reject_(12);
  if (!uid) return reject_(27);
  if (!due) return reject_(13);
  if (!purpose) return reject_(16);
  if (!/^PC-\d{4}$/.test(asset)) return reject_(24);
  if (!/^[1-9]\d*$/.test(uid)||!Number.isSafeInteger(+uid)) return reject_(28);
  if (!validDay_(due)) return reject_(14);
  if (Array.from(purpose).length>100) return reject_(17);
  if (actor!==uid) return reject_(25);
  const rows = sheet=>sheet.getDataRange().getValues().slice(1);
  const people=rows(ss.getSheetByName('employees')).filter(r=>String(r[0])===uid);
  if (!people.length) return reject_(6);
  if (people.length!==1) return reject_(29);
  if (people[0][3]!=='ACTIVE') return reject_(7);
  const devices=ss.getSheetByName('devices'), all=rows(devices);
  const matches=all.filter(r=>r[1]===asset);
  if (!matches.length) return reject_(1);
  const device=matches[0], id=Number(device[0]);
  if (matches.length!==1 || !Number.isSafeInteger(id) || id<1 ||
      all.filter(r=>Number(r[0])===id).length!==1) return reject_(29);
  switch(device[4]){
    case 'LENT': return reject_(2);
    case 'REPAIR': return reject_(3);
    case 'DISPOSED': return reject_(4);
    case 'AVAILABLE': break;
    default: return reject_(29);
  }
  const now=new Date();
  const day=d=>Utilities.formatDate(d,'Asia/Tokyo','yyyy-MM-dd');
  if (due<day(now)) return reject_(15);
  const loans=ss.getSheetByName('lendings'), history=rows(loans);
  const open=history.filter(r=>r[5]==='' || r[5]==null);
  const mine=open.filter(r=>String(r[2])===uid);
  for (const r of mine) {
    const deadline=r[4] instanceof Date ? day(r[4]) : String(r[4]);
    if (!validDay_(deadline)) return reject_(29);
    if (deadline<day(now)) return reject_(20);
  }
  if (mine.length>=2) return reject_(9);
  if (open.some(r=>Number(r[1])===id)) return reject_(26);
  const next=history.reduce((max,r)=>Math.max(max,Number(r[0])),0)+1;
  if (!Number.isSafeInteger(next)) return reject_(29);
  const num=numberValue=>({userEnteredValue:{numberValue}});
  const str=stringValue=>({userEnteredValue:{stringValue}});
  const date=(v,type)=>({...num(v/86400000+25569),userEnteredFormat:{numberFormat:{type,
    pattern:type==='DATE'?'yyyy-mm-dd':'yyyy-mm-dd hh:mm:ss'}}});
  const values=[num(next),num(id),num(+uid),date(now.getTime()+9*3600000,'DATE_TIME'),
    date(Date.parse(due+'T00:00:00Z'),'DATE'),{},str(purpose)];
  return {ok:true,requests:[
    {appendCells:{sheetId:loans.getSheetId(),rows:[{values}],fields:'userEnteredValue,userEnteredFormat.numberFormat'}},
    {updateCells:{start:{sheetId:devices.getSheetId(),rowIndex:all.indexOf(device)+1,columnIndex:4},
      rows:[{values:[str('LENT')]}],fields:'userEnteredValue'}}
  ]};
}
