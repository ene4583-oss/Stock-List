const test = require('node:test');
const assert = require('node:assert/strict');
const {readFileSync} = require('node:fs');
const vm = require('node:vm');
const model = vm.createContext({});
vm.runInContext(readFileSync('Code.gs','utf8'),model);
const day = input => model.day_(input,'Asia/Kuala_Lumpur');
const today = day('2026-12-08');
const item = ['Factory A','T1','Tissue','roll','2026-11-30',40,true,3,3,1,40,240,true];

test('November balance is not deducted again and headcount scales the forecast', () => {
  const run = workers => model.calculate_([item],[
    ['2026-11-30','Factory A','T1',20,40],
    ['2026-12-02','Factory A','T1',3,40]
  ],[['Factory A','T1',20,'2026-12-14',5,'2026-12-04',false]],[['Factory A',workers]],today,'Asia/Kuala_Lumpur')[0];
  const first = run(50);
  assert.equal(first[5],10);
  assert.equal(first[6],300);
  assert.equal(first[7],42);
  assert.equal(first[8],15);
  assert.ok(run(60)[10] > first[10]);
});

test('late incoming cannot prevent shortage before delivery and pack rounding is upward', () => {
  const plan = model.project_(today,30,10,new Map([[today+5,50]]),3,0,5,12);
  assert.equal(plan.short,today+4);
  assert.equal(plan.order,12);
});

test('unverified November balances do not generate an order', () => {
  const row = model.calculate_([[...item.slice(0,12),false]],[],[],[['Factory A',50]],today,'Asia/Kuala_Lumpur')[0];
  assert.equal(row[10],'');
  assert.equal(row[12],'Verify stock balance');
});

test('recent observed use and daily worker totals replace the November rate', () => {
  const consumption = Array.from({length:7},(_,index) => [
    model.iso_(today-index-1),'Factory A','T1',20,40
  ]);
  const row = model.calculate_([item],consumption,[],[['Factory A',50]],today,'Asia/Kuala_Lumpur')[0];
  assert.equal(row[5],25);
  assert.equal(row[13],'Recent use × current workers');
});

test('web access only returns item names to staff in their assigned factory', () => {
  const properties = new Map([['STOCK_DB','sheet'],['STOCK_OWNER','owner@example.test'],
    ['STAFF_hash',JSON.stringify({name:'Worker one',factory:'Factory A'})]]);
  const stockData = [item, ['Factory B','S1','Soap','bottle','2026-11-30',23,false]];
  const stock = {getLastRow:() => 3, getRange:(_,column) => ({getValues:() => column === 1 ? stockData : []})};
  const db = {getSpreadsheetTimeZone:() => 'Asia/Kuala_Lumpur', getSheetByName:() => stock};
  const context = vm.createContext({
    PropertiesService:{getScriptProperties:() => ({getProperty:key => properties.get(key)})},
    Session:{getActiveUser:() => ({getEmail:() => ''}), getEffectiveUser:() => ({getEmail:() => 'owner@example.test'})},
    SpreadsheetApp:{openById:() => db},
    Utilities:{DigestAlgorithm:{SHA_256:'sha256'},computeDigest:() => [],base64EncodeWebSafe:() => 'hash',
      formatDate:() => '2026-12-08'}
  });
  vm.runInContext(readFileSync('Code.gs','utf8'),context);
  assert.throws(() => context.webView(''), /sheet owner/);
  const login = context.webView('a'.repeat(64));
  assert.deepEqual(JSON.parse(JSON.stringify(login)),{admin:false,name:'Worker one',
    items:[{factory:'Factory A',code:'T1',name:'Tissue',unit:'roll'}]});
  assert.throws(() => context.webStock({mode:'workers'}), /sheet owner/);
  properties.delete('STAFF_hash');
  assert.throws(() => context.webView('a'.repeat(64)), /access code/);
});
