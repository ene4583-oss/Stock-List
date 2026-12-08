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
  db.getSheetByName('Daily Use').getRange('A2:A').setNumberFormat('yyyy-mm-dd');
  refreshForecast();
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
  refreshForecast();
}

function refreshForecast() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const db = SpreadsheetApp.getActive();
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
