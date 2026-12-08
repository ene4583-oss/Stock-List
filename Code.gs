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
  if (stock.getMaxColumns() < 26) stock.insertColumnsAfter(stock.getMaxColumns(), 26 - stock.getMaxColumns());
  header_(stock, 16, ORDER_HEADERS);
  header_(stock, 24, WORKER_HEADERS);
  header_(stock, 26, ['Workers for past records']);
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

function actualBalance_(row, usage, orders, today, zone) {
  const snapshot = day_(row[4],zone);
  const balance = number_(row[5]);
  if (snapshot === null || snapshot > today || balance === null) return null;
  const after = value => {
    const date = day_(value,zone);
    return date !== null && date > snapshot && date <= today;
  };
  const used = usage.reduce((sum,line) => sum + (after(line[0]) ? number_(line[3]) ?? 0 : 0),0);
  const received = orders.reduce((sum,line) => sum + (after(line[6]) ? number_(line[5]) ?? 0 : 0),0);
  return pretty_(balance - used + received);
}

function calculate_(items, usage, orders, headcounts, today, zone) {
  const people = new Map(headcounts.filter(row => row[0]).map(row => [key_(row[0],''),number_(row[1])]));
  const useByItem = index_(usage);
  const ordersByItem = index_(orders.map(row => [null,...row]));
  return items.filter(row => row[0] && row[1] && row[2]).map(row => {
    const [factory, code, item, unit, , , workerBased, leadValue, safetyValue, packValue, baseWorkers, baseMonthly, confirmed] = row;
    const workers = people.get(key_(factory,'')) ?? null;
    const id = key_(factory,code);
    const daily = new Map();
    for (const [when,,,quantity, count] of useByItem.get(id) || []) {
      const date = day_(when,zone);
      const used = number_(quantity);
      if (date === null || date > today || used === null) continue;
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
    let uncertain = false;
    for (const [,,,ordered, expected, delivered, arrival, cancelled] of ordersByItem.get(id) || []) {
      const qty = number_(ordered);
      const received = number_(delivered) ?? 0;
      const receivedOn = day_(arrival,zone);
      if (received > 0 && (receivedOn === null || receivedOn > today || qty === null || received > qty)) uncertain = true;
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
    const onHand = actualBalance_(row,useByItem.get(id) || [],ordersByItem.get(id) || [],today,zone);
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
    orders:table_(stock,16,7), counts:table_(stock,24,stock.getMaxColumns() >= 26 ? 3 : 2), stock,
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
      const historical = input.historical === undefined ? model.counts[index]?.[2] ?? '' : input.historical;
      const previous = number_(historical);
      if (historical !== '' && (!Number.isInteger(previous) || previous < 1)) {
        throw new Error('Enter a whole past worker count, or leave it blank.');
      }
      const row = index < 0 ? nextRow_(model.counts,model.stock) : index+2;
      if (model.stock.getMaxColumns() < 26) model.stock.insertColumnsAfter(model.stock.getMaxColumns(), 26 - model.stock.getMaxColumns());
      header_(model.stock,26,['Workers for past records']);
      model.stock.getRange(row,24,1,3).setValues([[literal_(input.factory),count,previous ?? '']]);
      return true;
    }
    if (!item) throw new Error('Choose a factory and item.');
    if (input.mode === 'worker-item') {
      const index = table_(model.stock,1,13).findIndex(row => key_(row[0],row[1]) === key_(item[0],item[1]));
      model.stock.getRange(index+2,7).setValue(input.enabled === true ? 'Yes' : 'No');
      return true;
    }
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

function webCurrent() {
  ownerOnly_();
  const db = webDb_();
  const model = models_(db);
  const usage = index_(table_(db.getSheetByName('Daily Use'),1,5));
  const orders = index_(model.orders.map(row => [null,...row]));
  const counts = new Map(model.counts.filter(row => row[0]).map(row => [key_(row[0],''),row]));
  return {
    workerCounts:model.counts.filter(row => row[0]).map(row => ({factory:String(row[0]),
      current:number_(row[1]), historical:number_(row[2])})),
    items:model.items.map(row => {
      const id = key_(row[0],row[1]);
      const history = usage.get(id) || [];
      const supply = orders.get(id) || [];
      const balance = actualBalance_(row,history,supply,model.today,model.zone);
      const test = row[12] === 'Test';
      const confirmed = yes_(row[12]);
      const workers = counts.get(key_(row[0],'')) || [];
      const workerBased = yes_(row[6]);
      const basis = workerBased ? {current:number_(workers[1]),
        historical:number_(row[10]) ?? number_(workers[2])} : null;
      return {factory:String(row[0]),code:String(row[1]),name:String(row[2]),unit:String(row[3]),
        balance,asOf:iso_(day_(row[4],model.zone)),confirmed,test,workerBased,
        alert:confirmed || test ? stockAlert_(balance,history,supply,model.today,model.zone,row[7],row[8],basis) : null};
    }),
    orders:model.orders.flatMap((row,index) => {
      const remaining = (number_(row[2]) ?? 0) - (number_(row[4]) ?? 0);
      return row[0] && row[1] && remaining > 0 && !yes_(row[6])
        ? [{row:index+2,factory:String(row[0]),code:String(row[1]),remaining,due:iso_(day_(row[3],model.zone))}] : [];
    })
  };
}

function stockAlert_(balance, usage, orders, today, zone, leadValue, safetyValue, workers = null) {
  if (balance === null || balance < 0) return null;
  if (balance === 0) return {level:'urgent',label:'Out of stock',date:iso_(today)};
  const days = new Map();
  for (const line of usage) {
    const date = day_(line[0],zone);
    const used = number_(line[3]);
    if (date !== null && date >= today-35 && date < today && used !== null) {
      const entry = days.get(date) || {used:0,people:null,conflict:false};
      entry.used += used;
      const count = number_(line[4]);
      if (count !== null) {
        if (entry.people !== null && entry.people !== count) entry.conflict = true;
        entry.people = count;
      }
      days.set(date,entry);
    }
  }
  if (days.size < 7) return null;
  const observed = [...days.values()];
  let daily = observed.reduce((sum,value) => sum + value.used,0) / days.size;
  let basedOnWorkers = false;
  if (workers && Number.isInteger(workers.current)) {
    const covered = observed.flatMap(entry => {
      const people = entry.people ?? workers.historical;
      return !entry.conflict && people > 0 ? [{used:entry.used,people}] : [];
    });
    if (covered.length >= 7) {
      daily = covered.reduce((sum,entry) => sum + entry.used,0) /
        covered.reduce((sum,entry) => sum + entry.people,0) * workers.current;
      basedOnWorkers = true;
    }
  }
  if (!(daily > 0)) return null;
  const arrivals = new Map();
  let needsDate = false;
  for (const line of orders) {
    const remaining = (number_(line[3]) ?? 0) - (number_(line[5]) ?? 0);
    if (remaining <= 0 || yes_(line[7])) continue;
    const date = day_(line[4],zone);
    if (date === null || date <= today) {
      needsDate = true;
      continue;
    }
    arrivals.set(date,(arrivals.get(date) || 0) + remaining);
  }
  const lead = Math.min(365,Math.ceil(number_(leadValue) ?? 3));
  const safety = Math.min(365,Math.ceil(number_(safetyValue) ?? 3));
  const plan = project_(today,balance,daily,arrivals,lead,safety,lead+30,1);
  const earliestArrival = Math.min(...arrivals.keys());
  if (plan.short !== null && (plan.short <= today + lead ||
      (Number.isFinite(earliestArrival) && plan.short < earliestArrival))) {
    return {level:'urgent',label:Number.isFinite(earliestArrival) ? 'May run out before delivery' : 'May run out before restock',date:iso_(plan.short),basedOnWorkers};
  }
  if (plan.need !== null && plan.need <= today+lead) {
    return {level:'warn',label:'Order now',date:iso_(plan.need),basedOnWorkers};
  }
  if (needsDate) return {level:'warn',label:'Check incoming order date',date:''};
  return null;
}

function webConfirmTest() {
  ownerOnly_();
  return lockedWeb_(() => {
    const db = webDb_();
    const model = models_(db);
    const stock = model.stock;
    const rows = table_(stock,1,13);
    const usage = index_(table_(db.getSheetByName('Daily Use'),1,5));
    const orders = index_(model.orders.map(row => [null,...row]));
    let ready = 0;
    let skipped = 0;
    const values = rows.map(row => {
      if (!row[0] || !row[1] || !row[2] || yes_(row[12])) return [row[12]];
      const id = key_(row[0],row[1]);
      const count = actualBalance_(row,usage.get(id) || [],orders.get(id) || [],model.today,model.zone);
      if (count === null || count < 0) {
        skipped++;
        return [row[12]];
      }
      ready++;
      return ['Test'];
    });
    if (values.length) stock.getRange(2,13,values.length,1).setValues(values);
    return {ready,skipped};
  });
}

function xlsxXml_(file, path) {
  const blob = file.get(path);
  if (!blob) throw new Error('Could not read the Excel workbook.');
  return XmlService.parse(blob.getDataAsString('UTF-8')).getRootElement();
}

function xlsxStock_(encoded) {
  if (typeof encoded !== 'string' || encoded.length > 4000000 || !/^[A-Za-z0-9+/]+={0,2}$/.test(encoded)) {
    throw new Error('Choose an .xlsx file under 3 MB.');
  }
  const bytes = Utilities.base64Decode(encoded);
  if ((bytes[0] & 255) !== 80 || (bytes[1] & 255) !== 75) throw new Error('Choose a valid .xlsx file.');
  const files = new Map(Utilities.unzip(Utilities.newBlob(bytes,'application/zip','stock.zip'))
    .map(file => [file.getName(),file]));
  const book = xlsxXml_(files,'xl/workbook.xml');
  const ns = book.getNamespace();
  const relNs = XmlService.getNamespace('http://schemas.openxmlformats.org/officeDocument/2006/relationships');
  const tab = book.getChild('sheets',ns)?.getChildren('sheet',ns).find(sheet => sheet.getAttribute('name').getValue() === 'Full Stock');
  if (!tab) throw new Error('The workbook needs a tab named Full Stock.');
  if (yes_(book.getChild('workbookPr',ns)?.getAttribute('date1904')?.getValue()) ||
      book.getChild('workbookPr',ns)?.getAttribute('date1904')?.getValue() === '1') {
    throw new Error('This workbook uses a different Excel date system.');
  }
  const relId = tab.getAttribute('id',relNs)?.getValue();
  const rels = xlsxXml_(files,'xl/_rels/workbook.xml.rels');
  const target = rels.getChildren('Relationship',rels.getNamespace())
    .find(row => row.getAttribute('Id').getValue() === relId)?.getAttribute('Target').getValue();
  if (!target || !/^(?:\/xl\/)?worksheets\/[a-z0-9_.-]+\.xml$/i.test(target)) throw new Error('Could not read the Full Stock tab.');
  const shared = files.has('xl/sharedStrings.xml') ? xlsxXml_(files,'xl/sharedStrings.xml') : null;
  const strings = shared ? shared.getChildren('si',shared.getNamespace()).map(xlsxText_) : [];
  const sheet = xlsxXml_(files,target.startsWith('/') ? target.slice(1) : 'xl/' + target);
  const ws = sheet.getNamespace();
  const rows = new Map();
  for (const line of sheet.getChild('sheetData',ws)?.getChildren('row',ws) || []) {
    const cells = new Map();
    for (const cell of line.getChildren('c',ws)) {
      const col = cell.getAttribute('r')?.getValue().match(/^[A-Z]+/)?.[0];
      const type = cell.getAttribute('t')?.getValue();
      const raw = cell.getChild('v',ws)?.getText();
      if (!col || type === 'e') continue;
      if (type === 'inlineStr') cells.set(col,xlsxText_(cell.getChild('is',ws)));
      else if (type === 's') cells.set(col,strings[Number(raw)] || '');
      else if (type === 'str' || type === 'd') cells.set(col,raw || '');
      else if ((!type || type === 'n') && raw !== undefined && Number.isFinite(Number(raw))) cells.set(col,Number(raw));
    }
    if (cells.size) rows.set(Number(line.getAttribute('r')?.getValue()),cells);
  }
  return rows;
}

function xlsxText_(element) {
  if (!element) return '';
  if (element.getName() === 't') return element.getText();
  return element.getChildren().map(xlsxText_).join('');
}

function monthRows_(rows, month) {
  if (typeof month !== 'string' || !/^20\d{2}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('Choose the workbook month.');
  const headerDate = rows.get(3)?.get('C');
  const workbookDate = typeof headerDate === 'number' ? iso_(Math.floor(headerDate)-25569) : String(headerDate || '');
  if (!workbookDate.startsWith(month)) throw new Error('The selected month does not match the date in Full Stock, cell C3.');
  if (!/balance/i.test(String(rows.get(4)?.get('BB') || '')) || !/^unit$/i.test(String(rows.get(5)?.get('D') || '').trim())) {
    throw new Error('The Full Stock columns do not match the monthly template.');
  }
  const [year, m] = month.split('-').map(Number);
  const last = new Date(Date.UTC(year,m,0)).getUTCDate();
  const cols = [...(rows.get(5) || [])].filter(([col,day]) =>
    /^(?:[V-Z]|A[A-Z])$/.test(col) && Number.isInteger(day) && day >= 1 && day <= last);
  const items = [];
  let missing = 0;
  for (const [line, cells] of rows) {
    if (line < 6) continue;
    const name = cells.get('C');
    const unit = cells.get('D');
    if (typeof name !== 'string' || !name.trim() || typeof unit !== 'string' || !unit.trim()) continue;
    const balance = number_(cells.get('BB'));
    if (balance === null) missing++;
    items.push({name:name.trim(),unit:unit.trim(),balance,line,
      days:cols.flatMap(([col,day]) => {
        const value = cells.get(col);
        return typeof value === 'number' && value >= 0 ? [[month + '-' + String(day).padStart(2,'0'),value]] : [];
      })});
  }
  if (!items.length) throw new Error('No stock items found.');
  return {items,missing,closing:month + '-' + String(last).padStart(2,'0')};
}

function webImportMonth(input) {
  ownerOnly_();
  const factory = String(input.factory || '').trim();
  if (!factory || factory.length > 120) throw new Error('Enter the factory or warehouse name.');
  const incoming = monthRows_(xlsxStock_(input.file),input.month);
  const db = webDb_();
  return lockedWeb_(() => {
    const model = models_(db);
    const daily = db.getSheetByName('Daily Use');
    const closing = day_(incoming.closing,model.zone);
    if (closing > model.today) throw new Error('Choose a completed stock month.');
    const stockRows = table_(model.stock,1,13);
    const archiveHeaders = ['Month end','Factory','Item code','Item','Unit','Imported balance'];
    if (model.stock.getMaxColumns() < 32) model.stock.insertColumnsAfter(model.stock.getMaxColumns(),32-model.stock.getMaxColumns());
    header_(model.stock,27,archiveHeaders);
    const archived = new Map(table_(model.stock,27,6).filter(row => row[0] && row[1] && row[2])
      .map(row => [JSON.stringify([day_(row[0],model.zone),key_(row[1],row[2])]),row[5]]));
    const archiveRows = [];
    const usageRows = table_(daily,1,7);
    const sameFactory = value => key_(value,'') === key_(factory,'');
    const itemKey = (name,unit) => key_(String(name).replace(/\s+/g,' '),unit);
    const existing = new Map();
    for (const [index,row] of stockRows.entries()) {
      if (!sameFactory(row[0]) || !row[1]) continue;
      const key = itemKey(row[2],row[3]);
      existing.set(key, existing.has(key) ? null : {row,index});
    }
    const frequency = new Map();
    for (const item of incoming.items) {
      const key = itemKey(item.name,item.unit);
      frequency.set(key,(frequency.get(key) || 0)+1);
    }
    const priorUsage = index_(usageRows);
    const nextStock = [];
    const nextUsage = [];
    const updates = [];
    let conflicts = 0;
    let older = 0;
    for (const entry of incoming.items) {
      const key = itemKey(entry.name,entry.unit);
      if (frequency.get(key) > 1 || (existing.has(key) && !existing.get(key))) {
        conflicts++;
        continue;
      }
      const old = existing.get(key);
      const id = old ? old.row[1] : 'IMP-' + Utilities.getUuid().slice(0,12);
      const location = old?.row[0] || factory;
      if (entry.balance !== null) {
        const archiveKey = JSON.stringify([closing,key_(location,id)]);
        if (!archived.has(archiveKey)) {
          archiveRows.push([incoming.closing,literal_(location),literal_(id),literal_(entry.name),literal_(entry.unit),entry.balance]);
        } else if (number_(archived.get(archiveKey)) !== entry.balance) {
          conflicts++;
        }
      }
      if (!old) {
        nextStock.push([literal_(location),id,literal_(entry.name),literal_(entry.unit),entry.balance === null ? '' : incoming.closing,
          entry.balance ?? '','No',3,3,1,'','','No']);
      } else if (entry.balance !== null) {
        const oldDate = day_(old.row[4],model.zone);
        if (oldDate !== null && oldDate > closing) older++;
        else if (oldDate === closing && number_(old.row[5]) !== entry.balance) conflicts++;
        else if (oldDate === null || oldDate < closing) updates.push({index:old.index,balance:entry.balance});
      }
      const logged = new Map();
      for (const line of priorUsage.get(key_(location,id)) || []) {
        const date = day_(line[0],model.zone);
        if (date !== null) logged.set(date,(logged.get(date)||0)+(number_(line[3]) ?? 0));
      }
      for (const [day, amount] of entry.days) {
        const date = day_(day,model.zone);
        if (!logged.has(date)) nextUsage.push([day,literal_(location),literal_(id),amount,'','Monthly Excel','']);
        else if (pretty_(logged.get(date)) !== pretty_(amount)) conflicts++;
      }
    }
    webAppend_(model.stock,13,nextStock);
    for (const update of updates) {
      model.stock.getRange(update.index+2,5,1,2).setValues([[incoming.closing,update.balance]]);
      model.stock.getRange(update.index+2,13).setValue('No');
    }
    webAppend_(daily,7,nextUsage);
    webAppend_(model.stock,6,archiveRows,27);
    return {items:nextStock.length, updated:updates.length, usage:nextUsage.length, conflicts, older, missing:incoming.missing};
  });
}

function webAppend_(sheet,width,rows,column = 1) {
  if (!rows.length) return;
  const start = nextRow_(table_(sheet,column,width),sheet);
  const extra = start + rows.length - 1 - sheet.getMaxRows();
  if (extra > 0) sheet.insertRowsAfter(sheet.getMaxRows(),extra);
  sheet.getRange(start,column,rows.length,width).setValues(rows);
}

/** Stable entry point for the stock web page. */
function stockWebV1(action, input) {
  ownerOnly_();
  switch (action) {
    case 'webCurrent': return webCurrent();
    case 'webUse': return webUse(input, '');
    case 'webStock': return webStock(input);
    case 'webImportMonth': return webImportMonth(input);
    case 'webConfirmTest': return webConfirmTest();
    default: throw new Error('Unknown stock action.');
  }
}
