const TABS = {
  'Full Stock Record': ['Factory','Item code','Item','Unit','Balance date','Verified balance','Worker-based?','Lead days','Safety days','Pack size','Baseline workers','Monthly estimate','Confirmed current?'],
  'Daily Use': ['Date','Factory','Item code','Quantity used','Workers that day'],
  'Estimated Monthly Use': ['Factory','Item code','Item','Unit','Workers now','Daily estimate','Next 30 days','On hand','Confirmed incoming','First short date','Order qty','Need stock by','Status','Estimate source']
};
const ORDER_HEADERS = ['Factory','Item code','Order qty','Expected date','Received qty','Received date','Cancelled?'];
const WORKER_HEADERS = ['Factory','Current workers'];
const DAY = 86400000;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Stock planning')
    .addItem('Set up three tabs','setupStock').addItem('Refresh forecast','refreshForecast').addToUi();
}

function setupStock() {
  const db = SpreadsheetApp.getActive();
  const signedIn = Session.getActiveUser().getEmail().toLowerCase();
  if (!db || !signedIn || signedIn !== db.getOwner()?.getEmail().toLowerCase()) throw new Error('Run setup as the sheet owner.');
  for (const [name, headers] of Object.entries(TABS)) {
    const sheet = db.getSheetByName(name) || db.insertSheet(name);
    header_(sheet, 1, headers);
  }
  const stock = db.getSheetByName('Full Stock Record');
  if (stock.getMaxColumns() < 25) stock.insertColumnsAfter(stock.getMaxColumns(), 25 - stock.getMaxColumns());
  header_(stock, 16, ORDER_HEADERS);
  header_(stock, 24, WORKER_HEADERS);
  stock.getRange('E2:E').setNumberFormat('yyyy-mm-dd');
  stock.getRange('S2:S').setNumberFormat('yyyy-mm-dd');
  stock.getRange('U2:U').setNumberFormat('yyyy-mm-dd');
  const daily = db.getSheetByName('Daily Use');
  daily.getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  header_(daily,6,['Recorded by','Request ID']);
  PropertiesService.getScriptProperties().setProperties({STOCK_DB:db.getId(),STOCK_OWNER:signedIn});
  refreshForecast_(db);
}

function header_(sheet, column, values) {
  const range = sheet.getRange(1, column, 1, values.length);
  const actual = range.getValues()[0];
  if (actual.some(value => value !== '') && values.some((value, i) => value !== actual[i])) {
    throw new Error('Unexpected headers in ' + sheet.getName());
  }
  range.setValues([values]).setBackground('#173960').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  sheet.setFrozenRows(1);
}

function onEdit(event) {
  if (!event) return;
  const sheet = event.range.getSheet();
  if (!['Full Stock Record','Daily Use'].includes(sheet.getName())) return;
  if (sheet.getName() === 'Daily Use' && event.range.getColumn() <= 4) {
    const db = event.source;
    const zone = db.getSpreadsheetTimeZone();
    const today = day_(new Date(), zone);
    const record = db.getSheetByName('Full Stock Record');
    if (record) {
      const counts = new Map(table_(record,24,2).map(row => [key_(row[0],''),number_(row[1])]));
      const first = Math.max(2,event.range.getRow());
      const length = event.range.getLastRow() - first + 1;
      if (length > 0) {
        const rows = sheet.getRange(first,1,length,5).getValues();
        for (const [offset,row] of rows.entries()) {
          const count = counts.get(key_(row[1],''));
          if (day_(row[0],zone) === today && row[1] && row[2] && number_(row[3]) !== null &&
              row[4] === '' && count != null) sheet.getRange(first + offset,5).setValue(count);
        }
      }
    }
  }
  refreshForecast_(event.source);
}

function refreshForecast() {
  const db = webDb_();
  ownerOnly_();
  refreshForecast_(db);
}

function refreshForecast_(db) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const stock = db.getSheetByName('Full Stock Record');
    const usage = db.getSheetByName('Daily Use');
    const output = db.getSheetByName('Estimated Monthly Use');
    if (!stock || !usage || !output) return;
    const zone = db.getSpreadsheetTimeZone();
    const today = day_(new Date(), zone);
    const results = calculate_(table_(stock,1,13), table_(usage,1,5), table_(stock,16,7), table_(stock,24,2), today, zone);
    const previous = output.getLastRow() - 1;
    if (results.length) output.getRange(2,1,results.length,14).setValues(results);
    if (previous > results.length) output.getRange(results.length + 2,1,previous - results.length,14).clearContent();
  } finally {
    lock.releaseLock();
  }
}

function table_(sheet, col, width) {
  return sheet.getLastRow() > 1 ? sheet.getRange(2,col,sheet.getLastRow()-1,width).getValues() : [];
}

function day_(value, zone) {
  const date = value instanceof Date ? Utilities.formatDate(value,zone,'yyyy-MM-dd') : String(value || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return null;
  const time = Date.parse(date + 'T00:00:00Z');
  return Number.isFinite(time) && new Date(time).toISOString().slice(0,10) === date ? time / DAY : null;
}

function iso_(day) {
  return day === null ? '' : new Date(day * DAY).toISOString().slice(0,10);
}

function number_(input) {
  if (input === '' || input == null || typeof input === 'boolean') return null;
  const value = Number(input);
  return Number.isFinite(value) && value >= 0 ? value : null;
}

function yes_(value) {
  return value === true || /^(yes|true)$/i.test(String(value));
}

function index_(rows) {
  const map = new Map();
  for (const row of rows) {
    if (!row[1] || !row[2]) continue;
    const key = key_(row[1],row[2]);
    if (!map.has(key)) map.set(key,[]);
    map.get(key).push(row);
  }
  return map;
}

function key_(factory, code) {
  return JSON.stringify([String(factory).trim().toLowerCase(),String(code).trim().toLowerCase()]);
}

function pretty_(value) {
  return Math.round(value * 1000000) / 1000000;
}

function calculate_(items, usage, orders, headcounts, today, zone) {
  const people = new Map(headcounts.filter(row => row[0]).map(row => [key_(row[0],''),number_(row[1])]));
  const useByItem = index_(usage);
  const ordersByItem = index_(orders.map(row => [null,...row]));
  return items.filter(row => row[0] && row[1] && row[2]).map(row => {
    const [factory, code, item, unit, snapshot, balance, workerBased, leadValue, safetyValue, packValue, baseWorkers, baseMonthly, confirmed] = row;
    const workers = people.get(key_(factory,'')) ?? null;
    const id = key_(factory,code);
    const asOf = day_(snapshot,zone);
    const daily = new Map();
    let usedAfter = 0;
    for (const [when,,,quantity, count] of useByItem.get(id) || []) {
      const date = day_(when,zone);
      const used = number_(quantity);
      if (date === null || date > today || used === null) continue;
      if (asOf !== null && date > asOf) usedAfter += used;
      if (date >= today-35 && date < today) {
        const total = daily.get(date) || {used:0, workers:null, inconsistent:false};
        total.used += used;
        const headcount = number_(count);
        if (headcount !== null && total.workers !== null && headcount !== total.workers) total.inconsistent = true;
        if (headcount !== null) total.workers = headcount;
        daily.set(date,total);
      }
    }
    const pending = new Map();
    let receipts = 0;
    let uncertain = false;
    for (const [,,,ordered, expected, delivered, arrival, cancelled] of ordersByItem.get(id) || []) {
      const qty = number_(ordered);
      const received = number_(delivered) ?? 0;
      const receivedOn = day_(arrival,zone);
      if (received > 0 && (receivedOn === null || receivedOn > today || qty === null || received > qty)) uncertain = true;
      if (asOf !== null && receivedOn !== null && receivedOn > asOf && receivedOn <= today) receipts += received;
      if (yes_(cancelled) || qty === null || qty <= received) continue;
      const due = day_(expected,zone);
      if (due === null || due <= today) {
        uncertain = true;
        continue;
      }
      pending.set(due,(pending.get(due) || 0) + qty - received);
    }
    const observed = [...daily.values()];
    const perWorker = observed.filter(day => day.workers > 0 && !day.inconsistent);
    const baseline = number_(baseMonthly);
    const referenceWorkers = number_(baseWorkers);
    const headcountMode = yes_(workerBased);
    const used = days => days.reduce((sum, day) => sum + day.used,0);
    let rate = null;
    let source = '';
    if (headcountMode && workers !== null) {
      if (perWorker.length >= 7) {
        rate = used(perWorker) / perWorker.reduce((sum,day) => sum + day.workers,0) * workers;
        source = 'Recent use × current workers';
      } else if (baseline !== null && referenceWorkers > 0) {
        rate = baseline / 30 / referenceWorkers * workers;
        source = 'Baseline × current workers';
      }
    } else if (!headcountMode) {
      if (observed.length >= 7) {
        rate = used(observed) / observed.length;
        source = 'Recent use';
      } else if (baseline !== null) {
        rate = baseline / 30;
        source = 'Monthly baseline';
      }
    }
    const current = number_(balance);
    const onHand = current === null || asOf === null || asOf > today ? null : pretty_(current - usedAfter + receipts);
    const initial = [factory,code,item,unit,workers ?? '',rate === null ? '' : pretty_(rate),
      rate === null ? '' : pretty_(rate * 30),onHand ?? ''];
    if (!yes_(confirmed) || onHand === null || onHand < 0) return [...initial,'','','','','Verify stock balance',source];
    if (rate === null) return [...initial,'','','','',headcountMode ? 'Enter workers and a usage baseline' : 'Enter a monthly estimate',source];
    const lead = Math.min(365,Math.ceil(number_(leadValue) ?? 3));
    const safety = Math.min(365,Math.ceil(number_(safetyValue) ?? 3));
    const pack = number_(packValue) || 1;
    const horizon = lead + 30;
    const plan = project_(today,onHand,rate,pending,lead,safety,horizon,pack);
    const status = plan.short !== null && plan.short <= today + lead ? 'Urgent – expedite' :
      plan.need !== null && plan.need <= today + lead ? 'Order now' :
      plan.short !== null ? 'Plan order' : uncertain ? 'Check incoming order' : plan.order > 0 ? 'Plan order' : 'OK';
    return [...initial,pretty_(plan.incoming),iso_(plan.short),plan.order,iso_(plan.need),status,source];
  });
}

function project_(today, stock, daily, incoming, lead, safety, horizon, pack) {
  let firstShort = stock < 0 ? today : null;
  let firstBelow = daily > 0 && stock <= daily * safety ? today : null;
  let totalIncoming = 0;
  let balance = stock;
  let gap = 0;
  for (let offset = 1; offset <= horizon; offset++) {
    const date = today + offset;
    const receipts = incoming.get(date) || 0;
    totalIncoming += receipts;
    balance = pretty_(balance + receipts - daily);
    if (firstShort === null && balance < 0) firstShort = date;
    if (firstBelow === null && daily > 0 && balance <= daily * safety) firstBelow = date;
    if (offset >= Math.max(1,lead)) gap = Math.max(gap,daily * safety - balance);
  }
  return {short:firstShort,need:firstBelow,order:pretty_(Math.ceil(Math.max(0,gap) / pack - 1e-9) * pack),incoming:totalIncoming};
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Stock Planner')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}

function webDb_() {
  const id = PropertiesService.getScriptProperties().getProperty('STOCK_DB');
  if (!id) throw new Error('Ask the sheet owner to run setupStock.');
  return SpreadsheetApp.openById(id);
}

function ownerOnly_() {
  const owner = PropertiesService.getScriptProperties().getProperty('STOCK_OWNER');
  if (!owner || Session.getActiveUser().getEmail().toLowerCase() !== owner ||
      Session.getEffectiveUser().getEmail().toLowerCase() !== owner) throw new Error('Sign in with the sheet owner’s Google account.');
  return owner;
}

function tokenHash_(token) {
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token));
}

function user_(token) {
  if (!token) return {name:ownerOnly_(), admin:true};
  if (typeof token !== 'string' || !/^[a-f0-9]{64}$/.test(token)) throw new Error('Enter a valid access code.');
  const record = PropertiesService.getScriptProperties().getProperty('STAFF_' + tokenHash_(token));
  if (!record) throw new Error('Enter a valid access code.');
  return {...JSON.parse(record), admin:false};
}

function models_(db) {
  const stock = db.getSheetByName('Full Stock Record');
  const zone = db.getSpreadsheetTimeZone();
  return {items:table_(stock,1,13).filter(row => row[0] && row[1] && row[2]),
    orders:table_(stock,16,7), counts:table_(stock,24,2), stock,
    zone, today:day_(new Date(),zone)};
}

function webView(token) {
  const user = user_(token);
  const db = webDb_();
  const model = models_(db);
  const items = model.items.filter(row => user.admin || key_(row[0],'') === key_(user.factory,''))
    .map(row => ({factory:String(row[0]), code:String(row[1]), name:String(row[2]), unit:String(row[3])}));
  const view = {admin:user.admin, name:user.admin ? '' : user.name, items};
  if (!user.admin) return view;
  view.forecast = calculate_(model.items,table_(db.getSheetByName('Daily Use'),1,5),
    model.orders,model.counts,model.today,model.zone);
  view.estimates = model.items.map(row => ({factory:String(row[0]),code:String(row[1]),
    basedOnWorkers:yes_(row[6]), baselineWorkers:number_(row[10]), monthly:number_(row[11])}));
  view.counts = model.counts.filter(row => row[0]).map(row => [String(row[0]),number_(row[1])]);
  view.staff = staffCodes_();
  view.orders = model.orders.flatMap((row,index) => {
    const remaining = (number_(row[2]) ?? 0) - (number_(row[4]) ?? 0);
    return row[0] && row[1] && remaining > 0 && !yes_(row[6])
      ? [{row:index+2, factory:String(row[0]), code:String(row[1]), remaining, due:iso_(day_(row[3],model.zone))}] : [];
  });
  return view;
}

function staffCodes_() {
  return Object.entries(PropertiesService.getScriptProperties().getProperties()).filter(([key]) => key.startsWith('STAFF_'))
    .map(([key,value]) => ({id:key.slice(6),...JSON.parse(value)}));
}

function webStaff(input) {
  ownerOnly_();
  const properties = PropertiesService.getScriptProperties();
  if (input.id) {
    if (typeof input.id !== 'string' || !/^[a-z0-9_=-]+$/i.test(input.id)) throw new Error('Invalid account.');
    properties.deleteProperty('STAFF_' + input.id);
    return {staff:staffCodes_()};
  }
  const name = String(input.name || '').trim();
  const factory = String(input.factory || '');
  if (!name || name.length > 100 || !models_(webDb_()).items.some(row => key_(row[0],'') === key_(factory,''))) {
    throw new Error('Enter a name and select a factory.');
  }
  const code = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g,'');
  properties.setProperty('STAFF_' + tokenHash_(code),JSON.stringify({name, factory}));
  return {code, staff:staffCodes_()};
}

function lockedWeb_(action) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const result = action();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

function webUse(input, token) {
  return lockedWeb_(() => {
    const actor = user_(token);
    const db = webDb_();
    const model = models_(db);
    const item = model.items.find(row => key_(row[0],row[1]) === key_(input.factory,input.code));
    const amount = number_(input.quantity);
    if (!item || amount === null || amount <= 0 || amount > 1e9 ||
        (typeof input.request !== 'string' || !/^[a-f0-9-]{36}$/i.test(input.request)) ||
        (!actor.admin && key_(item[0],'') !== key_(actor.factory,''))) throw new Error('Select an item and enter a valid quantity.');
    const sheet = db.getSheetByName('Daily Use');
    if (sheet.getLastRow() > 1 && sheet.getRange(2,7,sheet.getLastRow()-1,1)
        .createTextFinder(input.request).matchEntireCell(true).findNext()) return true;
    const workers = model.counts.find(row => key_(row[0],'') === key_(item[0],''))?.[1] ?? '';
    sheet.appendRow([iso_(model.today),literal_(item[0]),literal_(item[1]),amount,workers,literal_(actor.name),input.request]);
    return true;
  });
}

function literal_(value) {
  return typeof value === 'string' && /^[=+\-@]/.test(value) ? "'" + value : value;
}

function webStock(input) {
  ownerOnly_();
  return lockedWeb_(() => {
    const model = models_(webDb_());
    const item = model.items.find(row => key_(row[0],row[1]) === key_(input.factory,input.code));
    if (input.mode === 'workers') {
      const count = number_(input.quantity);
      if (!Number.isInteger(count) || !model.items.some(row => key_(row[0],'') === key_(input.factory,''))) {
        throw new Error('Choose a factory and enter a whole worker count.');
      }
      const index = model.counts.findIndex(row => key_(row[0],'') === key_(input.factory,''));
      const row = index < 0 ? nextRow_(model.counts,model.stock) : index+2;
      model.stock.getRange(row,24,1,2).setValues([[literal_(input.factory),count]]);
      return true;
    }
    if (!item) throw new Error('Choose a factory and item.');
    if (input.mode === 'estimate') {
      const monthly = number_(input.quantity);
      const workers = number_(input.baselineWorkers);
      if (monthly === null || (input.basedOnWorkers && (!Number.isInteger(workers) || workers < 1))) {
        throw new Error('Enter a monthly estimate and the worker count it was based on.');
      }
      const index = table_(model.stock,1,13).findIndex(row => key_(row[0],row[1]) === key_(item[0],item[1]));
      model.stock.getRange(index+2,7).setValue(input.basedOnWorkers ? 'Yes' : 'No');
      model.stock.getRange(index+2,11,1,2).setValues([[input.basedOnWorkers ? workers : '',monthly]]);
      return true;
    }
    if (input.mode === 'balance') {
      const amount = number_(input.quantity);
      const date = day_(input.date,model.zone);
      if (amount === null || date === null || date > model.today) throw new Error('Enter the closing balance and its date.');
      const index = table_(model.stock,1,13).findIndex(row => key_(row[0],row[1]) === key_(item[0],item[1]));
      model.stock.getRange(index+2,5,1,2).setValues([[iso_(date),amount]]);
      model.stock.getRange(index+2,13).setValue('Yes');
      return true;
    }
    if (input.mode === 'order') {
      const qty = number_(input.quantity);
      const due = day_(input.date,model.zone);
      if (!(qty > 0) || due === null || due < model.today) throw new Error('Enter order quantity and the expected arrival date.');
      model.stock.getRange(nextRow_(model.orders,model.stock),16,1,7)
        .setValues([[literal_(item[0]),literal_(item[1]),qty,iso_(due),'','','']]);
      return true;
    }
    if (input.mode === 'receive') {
      const order = model.orders[input.row-2];
      if (!order || key_(order[0],order[1]) !== key_(item[0],item[1]) || yes_(order[6]) || number_(order[4]) > 0) {
        throw new Error('This order is no longer available.');
      }
      const qty = number_(input.quantity);
      const date = day_(input.date,model.zone);
      if (!(qty > 0) || qty > number_(order[2]) || date === null || date > model.today) {
        throw new Error('Check the received quantity and actual arrival date.');
      }
      // One receipt per shipment row. Split the outstanding portion before recording.
      if (qty < number_(order[2])) throw new Error('For a partial delivery, split the shipment into two order rows in the Sheet.');
      model.stock.getRange(input.row,20,1,2).setValues([[qty,iso_(date)]]);
      return true;
    }
    throw new Error('Unknown stock action.');
  });
}

function nextRow_(rows, sheet) {
  let index = rows.length - 1;
  while (index >= 0 && !rows[index].some(value => value !== '')) index--;
  const row = index + 3;
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), row - sheet.getMaxRows());
  return row;
}
