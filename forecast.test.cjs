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
  const stock = {getMaxColumns:() => 26, getLastRow:() => 3, getRange:(_,column) => ({getValues:() => column === 1 ? stockData : []})};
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

test('monthly Excel conversion checks month, keeps real balance and accepts day 31', () => {
  const rows = new Map([
    [3,new Map([['C',46327]])],
    [4,new Map([['BB','Balance']])],
    [5,new Map([['D','Unit'],['V',1],['AZ',31]])],
    [6,new Map([['C','Tissue'],['D','roll'],['BB',24],['V',0],['AZ',5]])]
  ]);
  rows.get(3).set('C',day('2026-10-01') + 25569);
  const result = model.monthRows_(rows,'2026-10');
  assert.equal(result.closing,'2026-10-31');
  assert.equal(result.items[0].balance,24);
  assert.deepEqual(JSON.parse(JSON.stringify(result.items[0].days)),[['2026-10-01',0],['2026-10-31',5]]);
  assert.throws(() => model.monthRows_(rows,'2026-11'),/does not match/);
});

test('current-stock balance uses movements and ignores all forecasting assumptions', () => {
  const usage = [['2026-11-30','Factory A','T1',40,100],['2026-12-01','Factory A','T1',3,0]];
  const orders = [
    [null,'Factory A','T1',10,'2026-12-02',10,'2026-12-02',false],
    [null,'Factory A','T1',50,'2026-12-15',0,'',false]
  ];
  assert.equal(model.actualBalance_(item,usage,orders,today,'Asia/Kuala_Lumpur'),47);
});

test('stock alerts use actual recorded days and warn before a late delivery', () => {
  const usage = Array.from({length:7},(_,index) => [
    model.iso_(today-index-1),'Factory A','T1',10,400
  ]);
  const arrivals = [[null,'Factory A','T1',50,model.iso_(today+5),0,'',false]];
  const alert = model.stockAlert_(30,usage,arrivals,today,'Asia/Kuala_Lumpur',3,3);
  assert.equal(alert.level,'urgent');
  assert.equal(alert.date,model.iso_(today+4));
  assert.equal(model.stockAlert_(100,usage,arrivals,today,'Asia/Kuala_Lumpur',3,3),null);
  assert.equal(model.stockAlert_(0,[],[],today,'Asia/Kuala_Lumpur',3,3).label,'Out of stock');
  assert.equal(model.stockAlert_(30,usage.slice(0,6),[],today,'Asia/Kuala_Lumpur',3,3),null);
});

test('bulk test confirmation changes only the marker and skips missing balances', () => {
  const context = vm.createContext({SpreadsheetApp:{flush(){}}});
  vm.runInContext(readFileSync('Code.gs','utf8'),context);
  const rows = [[...item.slice(0,12),'No'],[...item.slice(0,12),'Yes'],
    [...item.slice(0,5),'',...item.slice(6,12),'No']];
  const writes = [];
  const stock = {getRange(...range){return {setValues(values){writes.push([range,values]);}}}};
  const daily = {};
  context.ownerOnly_ = () => {};
  context.lockedWeb_ = action => action();
  context.webDb_ = () => ({getSheetByName:() => daily});
  context.models_ = () => ({stock,orders:[],today,zone:'Asia/Kuala_Lumpur'});
  context.table_ = sheet => sheet === stock ? rows : [];
  const result = context.webConfirmTest();
  assert.deepEqual(JSON.parse(JSON.stringify(result)),{ready:1,skipped:1});
  assert.deepEqual(JSON.parse(JSON.stringify(writes)),[[[2,13,3,1],[['Test'],['Yes'],['No']]]]);
});

test('web page reports mismatched deployments and sends requests through a fixed entry point', async () => {
  const html = readFileSync('Index.html','utf8');
  const script = html.split('<script>')[1].split('</script>')[0];
  new vm.Script(script);
  const client = vm.createContext({});
  const body = script.slice(script.indexOf('function rpc('),script.indexOf('function notice('));
  vm.runInContext(body,client);
  await assert.rejects(client.rpc('webCurrent'), /ending in \/exec/);
  client.google = {script:{run:{withSuccessHandler(resolve) {
    return {withFailureHandler() {return client.missing ? {} :
      {stockWebV1(action,input) {resolve([action,input]);}};}};
  }}}};
  client.missing = true;
  await assert.rejects(client.rpc('webCurrent'), /different versions/);
  client.missing = false;
  assert.deepEqual(await client.rpc('webConfirmTest'),['webConfirmTest',null]);
});

test('web dispatcher allows known actions and checks ownership before routing', () => {
  const context = vm.createContext({});
  vm.runInContext(readFileSync('Code.gs','utf8'),context);
  context.ownerOnly_ = () => {throw Error('Access denied');};
  context.webConfirmTest = () => 'done';
  assert.throws(() => context.stockWebV1('webConfirmTest', null), /Access denied/);
  context.ownerOnly_ = () => {};
  assert.equal(context.stockWebV1('webConfirmTest',null),'done');
  assert.throws(() => context.stockWebV1('setupStock',null), /Unknown stock action/);
});

test('a headcount increase brings the order alert forward for worker-based items', () => {
  const usage = Array.from({length:7},(_,index) => [
    model.iso_(today-index-1),'Factory A','T1',8,''
  ]);
  const alert = workers => model.stockAlert_(55,usage,[],today,'Asia/Kuala_Lumpur',3,3,workers);
  assert.equal(alert(null),null);
  assert.equal(alert({current:40,historical:40}),null);
  const increased = alert({current:50,historical:40});
  assert.equal(increased.label,'Order now');
  assert.equal(increased.basedOnWorkers,true);
  assert.equal(alert({current:50,historical:null}),null);
  usage.forEach(row => { row[4] = 40; });
  assert.equal(alert({current:50,historical:null}).basedOnWorkers,true);
});
