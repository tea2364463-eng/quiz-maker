'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),path=require('node:path');
const prefix=path.join(__dirname,'..');
const server=process.env.QM_TEST_CODE||fs.readFileSync(path.join(prefix,'Code.gs'),'utf8');
const html=process.env.QM_TEST_HTML||fs.readFileSync(path.join(prefix,'Index.html'),'utf8');
const copy=v=>JSON.parse(JSON.stringify(v));
const headers=['ID','学年','単元','分類','問題','解答','難易度','配点','解答欄','使用回数','最終使用日','備考','お気に入り','画像ID'];
const cHeads=['選択肢1','選択肢2','選択肢3','選択肢4'];
const newHeaders=[...headers.slice(0,5),...cHeads,...headers.slice(5)];
class Sheet {
  constructor(rows=[]){this.rows=rows.map(row=>row.slice());this.maxColumns=26;}
  getLastRow(){return this.rows.length;}
  getMaxColumns(){return this.maxColumns;}
  insertColumnsAfter(at,n){this.maxColumns+=n}
  insertColumnsBefore(at,n){for(const row of this.rows)row.splice(at-1,0,...Array(n).fill(''));this.maxColumns+=n}
  moveColumns(range,target){
    for(const row of this.rows){
      const src=row.splice(range.col-1,range.w);
      row.splice(target-1,0,...src);
    }
  }
  setFrozenRows(){return this}
  setColumnWidth(){return this}
  appendRow(row){this.rows.push(row.slice())}
  deleteRow(i){this.rows.splice(i-1,1)}
  getRange(row,col,h=1,w=1){
    const sheet=this;
    if(typeof row==='string')return {setNumberFormat:()=>({setWrap:()=>{}})};
    const r={col,w,
      getDisplayValues(){return Array.from({length:h},(_,y)=>Array.from({length:w},(_,x)=>String(sheet.rows[row-1+y]?.[col-1+x]??'').replace(/^'(=)/,'$1')))},
      isBlank(){return Array.from({length:h},(_,y)=>Array.from({length:w},(_,x)=>sheet.rows[row-1+y]?.[col-1+x])).flat().every(x=>x===''||x==null)},
      setValues(values){values.forEach((v,y)=>{const ar=sheet.rows[row-1+y]??(sheet.rows[row-1+y]=[]);v.forEach((val,x)=>ar[col-1+x]=val)});return r},
      setValue(value){return this.setValues([[value]])},setFontWeight(){return r},setBackground(){return r}
    };
    return r;
  }
}
function gas(bank){
  const sheets=new Map([['問題データベース',bank]]);
  const ss={getId:()=> 'test',getSheetByName:n=>sheets.get(n),insertSheet:n=>{const sh=new Sheet;sheets.set(n,sh);return sh}};
  let i=0;ss.toast=()=>{};
  const c=vm.createContext({
    SpreadsheetApp:{getActiveSpreadsheet:()=>ss,openById:()=>ss,flush:()=>{}},
    PropertiesService:{getScriptProperties:()=>({getProperty:()=> 'test',setProperty(){}})},
    Utilities:{getUuid:()=> 'generated-id-'+(++i)},
    LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})}
  });
  vm.runInContext(server,c);
  return {run:(s,args={})=>{Object.assign(c,args);return copy(vm.runInContext(s,c))},sheets,bank};
}
function client(){
  const script=html.split('<script>')[1].split('</script>')[0];
  new vm.Script(script); // Validate the complete shipped HTML script.
  const c=vm.createContext({document:{getElementById(){return {}}}});
  vm.runInContext(script.split("$('reload').onclick")[0],c);
  return (s,args={})=>{Object.assign(c,args);return copy(vm.runInContext(s,c))};
}
test('legacy A:N stays put until menu runs, then values and formulas shift natively',()=>{
  const old=['legacy','2','気象','','雲は？','水滴','基礎',3,'中',2,'昨日','=X1','TRUE','image123456'];
  old[18]='余分な情報';
  const {run,bank}=gas(new Sheet([headers,old]));
  assert.throws(()=>run('getData()'),/選択肢列を準備/);assert.deepEqual(bank.rows[0],headers);
  run('prepareChoiceColumns(); 0');
  assert.deepEqual(bank.rows[0].slice(0,18),newHeaders);
  assert.deepEqual(bank.rows[1].slice(9,18),old.slice(5,14));
  assert.equal(bank.rows[1][22],'余分な情報');
  const [q]=run('getData()').questions;
  assert.equal(q.answer,'水滴');assert.equal(q.choices,undefined);assert.equal(q.difficulty,'基礎');
  assert.equal(q.points,3);assert.equal(q.size,'中');assert.equal(q.used,2);assert.equal(q.last,'昨日');
  assert.equal(q.note,'=X1');assert.equal(q.favorite,true);assert.equal(q.image,'image123456');
  run('setFavorite("legacy", false)');
  assert.equal(bank.rows[1][16],false);assert.equal(bank.rows[1][12],'中');
  const prior=bank.rows.map(row=>row.slice());run('prepareChoiceColumns();0');assert.deepEqual(bank.rows,prior);
});
test('O:R choice columns move as a block with questions, values and original correct key',()=>{
  const row=['legacy','2','気象','','問題','2','基礎',1,'小',4,'今日','備考','TRUE','img00000001','水','氷','','','別用途S'];
  const {run,bank}=gas(new Sheet([[...headers,...cHeads],row]));
  assert.throws(()=>run('getData()'),/選択肢列を準備/);
  run('prepareChoiceColumns();0');
  assert.deepEqual(bank.rows[0],newHeaders);
  assert.deepEqual(bank.rows[1].slice(5,10),['水','氷','','','2']);
  assert.equal(bank.rows[1][18],'別用途S');
  const [q]=run('getData()').questions;assert.equal(q.correctChoice,1);assert.deepEqual(q.choices,['水','氷']);
});
test('unknown metadata headers or populated O:R never modify a sheet or create history',()=>{
  const existing=[...headers,'別用途'];const {run,bank,sheets}=gas(new Sheet([existing]));
  assert.throws(()=>run('prepareChoiceColumns();0'),/変更していません/);assert.deepEqual(bank.rows,[existing]);
  assert.throws(()=>run('saveQuiz(payload)',{payload:{questions:[{id:'hi'}]}}),/変更していません/);assert.equal(sheets.size,1);
  const row=[];row[14]='=IF(FALSE,1,"")';const b=gas(new Sheet([headers,row]));assert.throws(()=>b.run('prepareChoiceColumns();0'),/変更していません/);
  assert.equal(b.bank.rows[1][14],row[14]);
  const wrong=[...newHeaders];wrong[9]='回答';const bad=gas(new Sheet([wrong]));
  assert.throws(()=>bad.run('prepareChoiceColumns();0'),/変更していません/);
  assert.deepEqual(bad.bank.rows,[wrong]);
});
function bankRow(stem, answer, choices=[]){
  const row=Array(18).fill('');row[4]=stem;row[9]=answer;
  choices.forEach((v,i)=>{row[5+i]=v});return row;
}
test('sheet-only entry; preparation handles fresh and narrower legacy layouts',()=>{
  const {run,bank}=gas(new Sheet([headers]));bank.maxColumns=14;
  assert.equal(run('typeof registerChoice'),'undefined');
  assert.doesNotMatch(html,/choiceForm|api\('registerChoice'/);
  run('prepareChoiceColumns();0');assert.equal(bank.maxColumns,18);
  assert.deepEqual(bank.rows[0].slice(5,9),cHeads);
  assert.equal(bank.rows.length,1);
  const fresh=gas(new Sheet());fresh.bank.maxColumns=14;fresh.run('setup()');
  assert.deepEqual(fresh.bank.rows,[newHeaders]);assert.equal(fresh.bank.maxColumns,18);
});
test('menu can complete a previously inserted but still empty F:I range',()=>{
  const bank=new Sheet([[...headers.slice(0,5),'','','','',...headers.slice(5)],
    bankRow('問題','解答')]);
  const {run}=gas(bank);run('prepareChoiceColumns();0');assert.deepEqual(bank.rows[0],newHeaders);
  assert.equal(bank.rows[1][9],'解答');assert.equal(bank.maxColumns,26);
});
test('sheet counts 0 and 2–4 options automatically and resolves original correct position',()=>{
  const bank=new Sheet([newHeaders,
    bankRow('記述','水滴'),bankRow('二択','２',['寒気','暖気']),
    bankRow('三択','ウ',['雲','雨','雪']),bankRow('四択',1,['水','氷','液体','気体'])]);
  const {run}=gas(bank);const qs=run('getData()').questions;
  assert.deepEqual(qs.map(q=>q.choices?.length??0),[0,2,3,4]);assert.deepEqual(qs.slice(1).map(q=>q.correctChoice),[1,2,0]);
  assert.equal(qs[0].answer,'水滴');assert.equal(bank.rows[1][9],'水滴');
});
test('one option or a gap or duplicate or out-of-range answer is a sheet error, not a written question',()=>{
  const bank=new Sheet([newHeaders,
    bankRow('一つ','1',['雲']),bankRow('途中空白','1',['雲','','雨']),
    bankRow('重複','1',['雲','雲']),bankRow('正答が範囲外','4',['雲','雨'])]);
  const {run}=gas(bank);const qs=run('getData()').questions;
  for(const q of qs){assert.match(q.choiceError,/選択肢/);assert.equal(q.choices,undefined);}
});
test('2–4 choice permutations always re-key the same answer; rendering is stable',()=>{
  const run=client();
  for(const n of [2,3,4]){
    const q={id:'x',question:'質問',answer:String(n),choices:Array.from({length:n},(_,i)=>'選択肢'+(i+1)),correctChoice:n-1};
    let observed=new Set();
    for(let i=0;i<25;i++){
      const p=run("stampChoices(stampChoices(q,'A',()=>u),'B',()=>1-u)",{q,u:(i+.5)/25});
      observed.add(p.choiceOrderA.join(''));
      for (const v of ['A','B']){
        const f=run('formatted(p,v)',{p,v}), f2=run('formatted(p,v)');
        assert.deepEqual(f,f2);
        assert.equal(f.answer,['ア','イ','ウ','エ'][p['choiceOrder'+v].indexOf(n-1)]);
        assert.equal(f.choiceAnswerText,q.choices[n-1]);
        assert.match(f.question,new RegExp(f.answer+'　'+q.choices[n-1]));
      }
    }
    assert.ok(observed.size>1);
  }
  const free={id:'z',question:'自由記述',answer:'水滴'};
  assert.deepEqual(run("formatted(stampChoices(free,'A'),'A')",{free}),free);
});
test('stored A/B choices and reprint match after question bank edits',()=>{
  const {run,bank}=gas(new Sheet([newHeaders,bankRow('雲の問題','1',['水','氷'])]));
  const [q]=run('getData()').questions;
  const snapshot={...q,choiceOrderA:[0,1],choiceOrderB:[1,0]};
  const payload={id:'history-12345',questions:[snapshot],settings:{title:'気象'},orderB:[q.id]};
  run('saveQuiz(payload)',{payload});
  assert.equal(bank.rows[1][13],1);assert.ok(bank.rows[1][14] instanceof Date || Object.prototype.toString.call(bank.rows[1][14])==='[object Date]');
  assert.equal(bank.rows[1][9],'1');
  bank.rows[1][5]='別の選択肢';
  const restored=run('loadQuiz(payload.id)');
  const calc=client();
  assert.deepEqual(restored.questions,[snapshot]);
  assert.equal(calc("state.chosen=restored.questions;state.b=restored.orderB;ordered('A')[0].answer",{restored}),'ア');
  assert.equal(calc("ordered('B')[0].answer"),'イ');
  assert.equal(calc("ordered('B')[0].choiceAnswerText"),'水');
  assert.throws(()=>run('saveQuiz(payload)',{payload:{...payload,id:'history-99999',questions:[{...snapshot,choiceOrderB:[1,1]}]}}),/選択肢の問題情報/);
});