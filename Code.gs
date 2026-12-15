const QM = {
  bank: '問題データベース', history: '小テスト履歴', detail: '小テスト明細', presets: '印刷プリセット',
  headers: ['ID','学年','単元','分類','問題','解答','難易度','配点','解答欄','使用回数','最終使用日','備考','お気に入り','画像ID'],
  choiceHeaders: ['選択肢1','選択肢2','選択肢3','選択肢4'],
  historyHeaders: ['履歴ID','作成日時','タイトル','問題数','設定JSON','B版順序JSON'],
  detailHeaders: ['履歴ID','順番','問題JSON'],
  presetHeaders: ['名前','設定JSON','更新日時']
};
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Quiz Maker').addItem('初期設定','setup').addItem('小テストを作成','openQuizMaker').addToUi();
}
function openQuizMaker() {
  SpreadsheetApp.getUi().showModalDialog(doGet().setWidth(1200).setHeight(780), 'Quiz Maker');
}
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Quiz Maker').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('スプレッドシートに紐付いたApps Scriptで setup を実行してください。');
  return locked_(() => {
    bankSheet_(ss);
    ensure_(ss, QM.history, QM.historyHeaders);
    ensure_(ss, QM.detail, QM.detailHeaders);
    ensure_(ss, QM.presets, QM.presetHeaders);
    PropertiesService.getScriptProperties().setProperty('QM_SPREADSHEET_ID', ss.getId());
    return '初期設定完了';
  });
}
function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('QM_SPREADSHEET_ID');
  if (!id) throw new Error('Apps Scriptエディタから setup を実行してください。');
  return SpreadsheetApp.openById(id);
}
function ensure_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1,1,1,headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e2e8f0');
    sh.setFrozenRows(1);
    if (name === QM.bank) {
      sh.setColumnWidth(5,420); sh.setColumnWidth(6,180);
      sh.getRange('E:F').setNumberFormat('@').setWrap(true);
      sh.getRange('A:A').setNumberFormat('@');
    }
  } else {
    const actual = sh.getRange(1,1,1,headers.length).getDisplayValues()[0];
    if (headers.some((h,i)=>h!==actual[i])) throw new Error(name+' の列見出しが異なります。READMEの列順をご確認ください。');
  }
  return sh;
}
function sheet_(name, headers) { return ensure_(book_(),name,headers); }
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { const value=fn(); SpreadsheetApp.flush(); return value; } finally { lock.releaseLock(); }
}
function rows_(sh,n) {
  return sh.getLastRow() > 1 ? sh.getRange(2,1,sh.getLastRow()-1,n).getDisplayValues() : [];
}
function parse_(v, fallback) { try { return JSON.parse(v); } catch(e) { return fallback; } }
function literal_(v) { const s=String(v); return s.startsWith('=') ? "'"+s : s; }
function positive_(v, fallback) { const n=Number(v); return String(v).trim() && Number.isFinite(n) && n>=0 ? n : fallback; }
function bankSheet_(ss) {
  const sh=ensure_(ss,QM.bank,QM.headers);
  const width=QM.headers.length+QM.choiceHeaders.length;
  if (sh.getMaxColumns()<width) sh.insertColumnsAfter(sh.getMaxColumns(),width-sh.getMaxColumns());
  const range=sh.getRange(1,15,1,4), got=range.getDisplayValues()[0];
  if (got.every((h,i)=>h===QM.choiceHeaders[i])) return sh;
  // Do not repurpose O:R if the owner has already stored other data there.
  if (got.some(Boolean) || (sh.getLastRow()>1 && !sh.getRange(2,15,sh.getLastRow()-1,4).isBlank())) {
    throw new Error('問題データベースのO〜R列に既存データがあります。移行のため、この範囲の内容をご確認ください。データは変更していません。');
  }
  sh.getRange('O:R').setNumberFormat('@').setWrap(true);
  range.setValues([QM.choiceHeaders]).setFontWeight('bold').setBackground('#e2e8f0');
  for (let col=15;col<=18;col++) sh.setColumnWidth(col,180);
  return sh;
}
function readChoices_(values, answer) {
  const cells=values.map(v=>String(v??'').trim());
  if (!cells.some(Boolean)) return {};
  while(cells.length&&!cells[cells.length-1])cells.pop();
  const key=String(answer??'').trim().normalize('NFKC');
  const index=/^[1-4]$/.test(key)?Number(key)-1:['ア','イ','ウ','エ'].indexOf(key);
  const duplicates=new Set(cells.map(v=>v.normalize('NFKC')));
  if(cells.length<2||cells.length>4||cells.some(v=>!v)||duplicates.size!==cells.length||index<0||index>=cells.length)
    return {choiceError:'選択肢は重複・途中の空欄なしで2〜4個、F列の正答は選択肢の番号（1〜4）を指定してください。'};
  return {choices:cells,correctChoice:index};
}
function registerChoice(payload){
  return locked_(()=>{
    if(!payload||!Array.isArray(payload.choices)||payload.choices.length<2||payload.choices.length>4)
      throw new Error('選択肢を2〜4個入力してください。');
    const stem=String(payload.question??'').trim(), answer=String(payload.correct??'').trim();
    const data=readChoices_(payload.choices,answer);
    const meta=['grade','unit','category','difficulty'].map(k=>String(payload[k]??'').trim());
    if(!stem||stem.length>1200||meta.some(v=>v.length>80)||payload.choices.some(v=>typeof v!=='string'||!v.trim()||v.length>240))
      throw new Error('問題文（1200文字以内）と各選択肢（240文字以内）を入力してください。');
    if(data.choiceError||!data.choices)throw new Error(data.choiceError||'選択肢を入力してください。');
    const [grade,unit,category,difficulty]=meta,sh=bankSheet_(book_());
    const points=positive_(payload.points,1);
    if(points>1000)throw new Error('配点は0〜1000点で指定してください。');
    const id=Utilities.getUuid();
    const row=[id,grade,unit,category,stem,String(data.correctChoice+1),difficulty,points,'自動','','','',false,'',...data.choices];
    while(row.length<18)row.push('');
    sh.getRange(sh.getLastRow()+1,1,1,18).setValues([row.map(v=>typeof v==='string'?literal_(v):v)]);
    return id;
  });
}
function bank_() {
  const sh=bankSheet_(book_()), raw=rows_(sh,18), seen=new Set(), questions=[], changes=[];
  raw.forEach((r,i)=>{
    if (!r[4].trim()) return;
    let id=r[0].trim();
    if (!id || seen.has(id)) { id=Utilities.getUuid(); changes.push([i+2,id]); }
    seen.add(id);
    questions.push({id,grade:r[1],unit:r[2],category:r[3],question:r[4],answer:r[5],difficulty:r[6],
      points:positive_(r[7],1),size:['小','中','大'].includes(r[8])?r[8]:'自動',used:positive_(r[9],0),
      last:r[10],note:r[11],favorite:/^(true|1|yes|○|★)$/i.test(r[12]),image:r[13].trim(),row:i+2,...readChoices_(r.slice(14,18),r[5])});
  });
  changes.forEach(([row,id])=>sh.getRange(row,1).setValue(id));
  return {sh,questions};
}
function getData() {
  return locked_(()=>{
    const questions=bank_().questions.map(({row,...q})=>q);
    const history=rows_(sheet_(QM.history,QM.historyHeaders),6).map(r=>({id:r[0],date:r[1],title:r[2],count:Number(r[3])})).reverse();
    const presets=rows_(sheet_(QM.presets,QM.presetHeaders),3).map(r=>({name:r[0],settings:parse_(r[1],{})}));
    return {questions,history,presets};
  });
}
function setFavorite(id, value) {
  return locked_(()=>{
    const data=bank_(), q=data.questions.find(x=>x.id===id);
    if (!q) throw new Error('問題が見つかりません。再読込してください。');
    data.sh.getRange(q.row,13).setValue(Boolean(value));
    return true;
  });
}
function getImage(id) {
  book_(); // スプレッドシートへのアクセス権限を確認
  if (!/^[a-zA-Z0-9_-]{10,200}$/.test(id)) throw new Error('画像IDが不正です。');
  // 任意のDriveファイルを取得するのではなく、登録済み問題・履歴の画像に限定。
  const known=locked_(()=>bank_().questions.some(q=>q.image===id) ||
    rows_(sheet_(QM.detail,QM.detailHeaders),3).some(r=>parse_(r[2],{}).image===id));
  if (!known) throw new Error('未登録の画像です。');
  const file=DriveApp.getFileById(id), type=file.getMimeType();
  if (!['image/png','image/jpeg','image/gif','image/webp'].includes(type) || file.getSize()>2*1024*1024)
    throw new Error('PNG/JPEG/GIF/WebP、2MB以下の画像を使用してください。');
  return 'data:'+type+';base64,'+Utilities.base64Encode(file.getBlob().getBytes());
}
function checkChoiceSnapshot_(q, hasB) {
  if(q.choiceError)throw new Error('問題データベースで選択肢を修正してください。');
  if(!Array.isArray(q.choices))return;
  const d=readChoices_(q.choices,q.correctChoice+1);
  const ok=order=>Array.isArray(order)&&order.length===q.choices.length&&new Set(order).size===order.length&&order.every(i=>Number.isInteger(i)&&i>=0&&i<q.choices.length);
  if(!Number.isInteger(q.correctChoice)||!d.choices||d.choices.length!==q.choices.length||!ok(q.choiceOrderA)||(hasB&&!ok(q.choiceOrderB)))
    throw new Error('選択肢の問題情報が不正です。選択肢を再抽選してください。');
}
function saveQuiz(payload) {
  return locked_(()=>{
    if (!payload || !Array.isArray(payload.questions) || !payload.questions.length || payload.questions.length>200) throw new Error('1〜200問を選択してください。');
    const h=sheet_(QM.history,QM.historyHeaders), d=sheet_(QM.detail,QM.detailHeaders);
    const id=String(payload.id||'');
    if (!/^[a-zA-Z0-9_-]{10,100}$/.test(id)) throw new Error('履歴IDが不正です。');
    if (rows_(h,6).some(r=>r[0]===id)) return id;
    const settings=JSON.stringify(payload.settings||{}), order=JSON.stringify(payload.orderB||[]);
    const hasB=Array.isArray(payload.orderB)&&payload.orderB.length>0;
    if (settings.length>10000 || order.length>40000) throw new Error('設定が大きすぎます。');
    const ids=new Set();
    const records=payload.questions.map((q,i)=>{
      if (!q.id || ids.has(q.id) || !String(q.question||'').trim()) throw new Error('問題情報が不正です。');
      if (!String(q.answer||'').trim()) throw new Error('解答未登録の問題があります。');
      checkChoiceSnapshot_(q,hasB);
      ids.add(q.id);
      const json=JSON.stringify(q);
      if (json.length>45000) throw new Error('問題データが長すぎます。');
      return [id,i+1,json];
    });
    // 保存失敗で残った同じIDの明細は再実行時に再利用せず削除。
    const old=rows_(d,3); for(let i=old.length-1;i>=0;i--) if(old[i][0]===id)d.deleteRow(i+2);
    d.getRange(d.getLastRow()+1,1,records.length,3).setValues(records);
    h.appendRow([id,new Date(),literal_(String(payload.settings.title||'小テスト').slice(0,200)),records.length,settings,order]);
    const b=bank_();
    b.questions.filter(q=>ids.has(q.id)).forEach(q=>b.sh.getRange(q.row,10,1,2).setValues([[q.used+1,new Date()]]));
    return id;
  });
}
function loadQuiz(id) {
  const h=rows_(sheet_(QM.history,QM.historyHeaders),6).find(r=>r[0]===id);
  if (!h) throw new Error('履歴が見つかりません。');
  const questions=rows_(sheet_(QM.detail,QM.detailHeaders),3).filter(r=>r[0]===id).sort((a,b)=>Number(a[1])-Number(b[1])).map(r=>parse_(r[2],null)).filter(Boolean);
  if (questions.length!==Number(h[3])) throw new Error('履歴の明細が不足しています。');
  return {questions,settings:parse_(h[4],{}),orderB:parse_(h[5],[])};
}
function savePreset(name, settings) {
  return locked_(()=>{
    name=String(name||'').trim();
    if (!name || name.length>80) throw new Error('プリセット名は1〜80文字です。');
    const json=JSON.stringify(settings);
    if (!json || json.length>10000) throw new Error('設定が大きすぎます。');
    const sh=sheet_(QM.presets,QM.presetHeaders), i=rows_(sh,3).findIndex(r=>r[0]===name);
    const row=[literal_(name),json,new Date()];
    if(i<0) sh.appendRow(row); else sh.getRange(i+2,1,1,3).setValues([row]);
    return true;
  });
}
