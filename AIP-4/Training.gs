// 研修専用。新規の空スプレッドシートでのみ使用。
function setupTraining() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw Error('研修用スプレッドシートの「拡張機能」から Apps Script を開いてください。');
  const email=(Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!email) throw Error('本人メールを取得できません。研修用アカウントでエディタから直接実行し、認可を確認してください。');
  const existing=['devices','employees','lendings'].filter(n=>ss.getSheetByName(n));
  if (existing.length===3) {
    throw Error('3シートが既にあります。初期データと社員IDの設定を確認し、準備済みなら runTrial を実行してください。未準備なら新しい空のブックを使用してください。');
  }
  if (existing.length) throw Error('既存シート（'+existing.join('、')+'）を保護するため停止しました。新しい空のブックで実行してください。');
  const used=ss.getSheets().filter(s=>s.getLastRow()>0).map(s=>s.getName());
  if (used.length) throw Error('データのあるシート（'+used.join('、')+'）を検出しました。研修用の新しい空のブックで実行してください。');
  ss.setSpreadsheetTimeZone('Asia/Tokyo');
  function put(name,data){
    const s=ss.insertSheet(name);
    s.getRange(1,1,data.length,data[0].length).setValues(data);
    s.setFrozenRows(1);
    s.autoResizeColumns(1,data[0].length);
  }
  const data=[['id','asset_no','model_name','device_type','status','purchased_at']];
  for(let i=1;i<=20;i++){
    const k=i<=4?0:i<=9?1:i===10?2:i<=14?3:4;
    const status=[3,5,7,9,12,14,15,18].includes(i)?'LENT':i===4?'REPAIR':i===10?'DISPOSED':'AVAILABLE';
    data.push([i,'PC-'+String(i).padStart(4,'0'),'ノート '+'ABBCD'[k],'LAPTOP',status,
      new Date(['2021-04-01','2022-03-15','2019-09-01','2023-06-20','2024-08-05'][k]+'T00:00:00+09:00')]);
  }
  put('devices',data);
  put('employees',[['id','name','department','employment_status'],[1011,'相沢','開発部','ACTIVE'],
    [1024,'井上','開発部','ACTIVE'],[1033,'上田','営業部','LEAVE'],[1042,'遠藤','営業部','RETIRED'],[1055,'大川','管理部','ACTIVE']]);
  put('lendings',[['id','device_id','user_id','lent_at','due_date','returned_at','purpose'],
    [1,3,1055,new Date('2025-01-01T00:00:00Z'),new Date('2025-01-10T00:00:00Z'),'','研修用延滞']]);
  PropertiesService.getScriptProperties().setProperty('employee.'+email,'1011');
}
// 更新と同じ Sheets API から保存済みの値を取得する。
function snapshot_(asset){
  const id=SpreadsheetApp.getActiveSpreadsheet().getId();
  const ranges=Sheets.Spreadsheets.Values.batchGet(id,{
    ranges:['devices!A2:F','lendings!A2:G'],valueRenderOption:'FORMATTED_VALUE'
  }).valueRanges;
  return {devices:(ranges[0].values||[]).filter(r=>r[1]===asset),
    lendings:ranges[1].values||[]};
}

// No.1 の保存結果だけを確認。貸出処理は呼び出さない。
function checkTrial(){
  const saved=snapshot_('PC-0001');
  const rows=saved.lendings.filter(r=>r[1]==='1' && !r[5]);
  const ok=saved.devices.length===1 && saved.devices[0][0]==='1' &&
    saved.devices[0][4]==='LENT' && rows.length===1 &&
    rows[0][2]==='1011' && !!rows[0][3] && rows[0][4]==='2099-01-01' && rows[0][6]==='研修';
  console.log(JSON.stringify({判定:ok?'貸出記録を確認':'要確認・再申請しないでください',...saved}));
}

function runTrial(){
  const input=['PC-0001',1011,'2099-01-01','研修'];
  console.log(JSON.stringify({input,before:snapshot_(input[0])}));
  console.log(JSON.stringify(lendDevice(...input)));
  console.log(JSON.stringify({after:snapshot_(input[0])}));
}
