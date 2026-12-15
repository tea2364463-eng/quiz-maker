'use strict';
const test=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs'),path=require('node:path');
const prefix=path.join(__dirname,'..');
const server=process.env.QM_TEST_CODE||fs.readFileSync(path.join(prefix,'Code.gs'),'utf8');
const html=process.env.QM_TEST_HTML||fs.readFileSync(path.join(prefix,'Index.html'),'utf8');
const copy=v=>JSON.parse(JSON.stringify(v));
const headers=['ID','学年','単元','分類','問題','解答','難易度','配点','解答欄','使用回数','最終使用日','備考','お気に入り','画像ID'];
class Sheet {
  constructor(rows=[]){this.rows=rows.map(row=>row.slice());this.maxColumns=26;}
  getLastRow(){return this.rows.length;}
  getMaxColumns(){return this.maxColumns;}
  insertColumnsAfter(at,n){this.maxColumns+=n}
  setFrozenRows(){return this}
  setColumnWidth(){return this}
  appendRow(row){this.rows.push(row.slice())}
  deleteRow(i){this.rows.splice(i-1,1)}
  getRange(row,col,h=1,w=1){
    const sheet=this;
    if(typeof row==='string')return {setNumberFormat:()=>({setWrap:()=>{}})};
    const r={
      getDisplayValues(){return Array.from({length:h},(_,y)=>Array.from({length:w},(_,x)=>String(sheet.rows[row-1+y]?.[col-1+x]??'').replace(/^'(=)/,'$1')))},
      isBlank(){return this.getDisplayValues().flat().every(x=>x==='')},
      setValues(values){values.forEach((v,y)=>{const ar=sheet.rows[row-1+y]??(sheet.rows[row-1+y]=[]);v.forEach((val,x)=>ar[col-1+x]=val)});return r},
      setValue(value){return this.setValues([[value]])},setFontWeight(){return r},setBackground(){return r}
    };
    return r;
  }
}
function gas(bank){
  const sheets=new Map([['問題データベース',bank]]);
  const ss={getId:()=> 'test',getSheetByName:n=>sheets.get(n),insertSheet:n=>{const sh=new Sheet;sheets.set(n,sh);return sh}};
  let i=0;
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
test('legacy question rows still load; only empty O:R are migrated',()=>{
  const {run,bank}=gas(new Sheet([headers,['legacy','2','気象','','雲は？','水滴']]));const d=run('getData()');
  assert.deepEqual(bank.rows[0].slice(0,14),headers);assert.deepEqual(bank.rows[0].slice(14),['選択肢1','選択肢2','選択肢3','選択肢4']);
  assert.equal(d.questions[0].answer,'水滴');assert.equal(d.questions[0].choices,undefined);
  assert.deepEqual(run('getData()').questions,d.questions);
});
test('existing spreadsheet content beyond column N is never overwritten',()=>{
  const existing=[...headers,'別用途'];const {run,bank}=gas(new Sheet([existing]));
  assert.throws(()=>run('getData()'),/O〜R/);assert.deepEqual(bank.rows,[existing]);
  const row=[];row[14]='保存済み';const b=gas(new Sheet([headers,row]));assert.throws(()=>b.run('getData()'),/O〜R/);
  assert.equal(b.bank.rows[1][14],'保存済み');
});
test('registering choice questions validates input and preserves correct source index',()=>{
  const {run,bank}=gas(new Sheet([headers]));
  const payload={question:'=気象の問題',grade:'2',unit:'気象',choices:['前線','雲','雨'],correct:'2',points:2};
  run('registerChoice(payload)',{payload});const [q]=run('getData()').questions;
  assert.equal(q.question,'=気象の問題');assert.equal(q.correctChoice,1);assert.deepEqual(q.choices,['前線','雲','雨']);assert.equal(q.points,2);
  assert.throws(()=>run('registerChoice(payload)',{payload:{...payload,choices:['雲','雲']}}),/重複/);
  assert.throws(()=>run('registerChoice(payload)',{payload:{...payload,correct:'4'}}),/正答/);
  const bad=['broken','','','','壊れた行','2'];bad[14]='雲';bad[16]='雨';bank.appendRow(bad);
  assert.match(run('getData()').questions[1].choiceError,/途中の空欄/);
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
  const {run,bank}=gas(new Sheet([headers]));
  run('registerChoice(payload)',{payload:{question:'雲の問題',choices:['水','氷'],correct:'1'}});
  const [q]=run('getData()').questions;
  const snapshot={...q,choiceOrderA:[0,1],choiceOrderB:[1,0]};
  const payload={id:'history-12345',questions:[snapshot],settings:{title:'気象'},orderB:[q.id]};
  run('saveQuiz(payload)',{payload});
  bank.rows[1][14]='別の選択肢';
  const restored=run('loadQuiz(payload.id)');
  const calc=client();
  assert.deepEqual(restored.questions,[snapshot]);
  assert.equal(calc("state.chosen=restored.questions;state.b=restored.orderB;ordered('A')[0].answer",{restored}),'ア');
  assert.equal(calc("ordered('B')[0].answer"),'イ');
  assert.equal(calc("ordered('B')[0].choiceAnswerText"),'水');
  assert.throws(()=>run('saveQuiz(payload)',{payload:{...payload,id:'history-99999',questions:[{...snapshot,choiceOrderB:[1,1]}]}}),/選択肢の問題情報/);
});