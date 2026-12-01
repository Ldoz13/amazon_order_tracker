/**
 * Amazon Seller Central Email Tracker  (Google Apps Script)  v4
 * --------------------------------------------------------------
 * Tabs it builds in your Google Sheet:
 *   Summary       – counts per status: today / 7 days / this month / all time
 *   Order Status  – ONE ROW PER ORDER: dispatched on, tracking, refund/return, reason, ₹, latest status
 *   Order Events  – every order-related email event (one row per order item)
 *   Other Emails  – FBA inbound shipments, removals, Seller Support cases, buyer messages, etc.
 *
 * HOW TO USE (script.google.com project, or Sheet -> Extensions -> Apps Script)
 *  1. Replace all code with this file, Save.
 *  2. Run "findSellerEmails"  – checks that your dispatch + refund emails are found.
 *  3. Run "setup"             – builds the tabs + hourly timer (removes the old "Email Log" tab).
 *  4. Run "backfill"          – loads older emails (re-run if it says time limit reached).
 *  Lost the sheet? Run "showSheetLink".   Start over? Run "resetAll", then "backfill".
 */

// ============================ SETTINGS ============================
const CONFIG = {
  SEARCH_QUERY: 'from:amazon ("Seller Central" OR "seller account" OR "selling on Amazon" OR ' +
                '"Fulfilment by Amazon" OR "Fulfillment by Amazon" OR "shipped by Amazon" OR ' +
                '"initiated a refund" OR "Amazon customer" OR "ship now") -in:trash -in:spam',
  HOURLY_LOOKBACK_DAYS: 3,
  BACKFILL_DAYS: 180,
  TIMEZONE: 'Asia/Kolkata',
  SHEET_ID: '',                 // optional: ID of an existing Google Sheet to write into
  GMAIL_LABEL: 'Seller-Tracker',// '' to turn off
  MAX_RUNTIME_MS: 5 * 60 * 1000,
  TABS: { SUMMARY: 'Summary', STATUS: 'Order Status', EVENTS: 'Order Events', OTHER: 'Other Emails' },
};

// ============================ CATEGORY RULES ============================
// group 'order' -> Order Events / Order Status.  group 'other' -> Other Emails.
// BODY rules use Amazon's exact wording and are checked first.
// SUBJECT rules are checked next, top to bottom, first match wins.
const BODY_RULES = [
  ['Order Dispatched', /order items? (?:have|has) been shipped by Amazon|have been shipped by Amazon/i, 'order'],
  ['Refund',           /we have initiated a refund|refund in the amount of/i,                          'order'],
];
const SUBJECT_RULES = [
  ['Buyer Message',           /enquiry from (an? )?amazon customer|message from (an? |the )?(amazon )?(buyer|customer)|buyer message/i, 'other'],
  ['Seller Support Case',     /case\s*id|\[case \d+\]|seller support/i,                         'other'],
  ['FBA Inbound',             /fba inbound shipment/i,                                          'other'],
  ['FBA Removal',             /removal (request|order)/i,                                       'other'],
  ['A-to-z Claim',            /a-to-z/i,                                                        'order'],
  ['SAFE-T Claim',            /\bsafe-?t\b/i,                                                   'order'],
  ['Chargeback',              /chargeback/i,                                                    'order'],
  ['Refund',                  /refund/i,                                                        'order'],
  ['Customer Rejected / RTO', /customer reject|rejected by|\bRTO\b|return(ed)? to origin|undeliver|delivery (failed|attempt)/i, 'order'],
  ['Return Received',         /return.{0,40}(delivered|received)/i,                             'order'],
  ['Return Requested',        /return request|return authori[sz]ation|requested (a|to) return|return (initiated|created|approved)/i, 'order'],
  ['Cancellation',            /cancel/i,                                                        'order'],
  ['New Order',               /sold,? ship now|new order|ship now|sold:/i,                      'order'],
  ['Order Delivered',         /\bdelivered\b/i,                                                 'order'],
  ['Order Dispatched',        /dispatch|shipped|out for delivery/i,                             'order'],
  ['Payment / Disbursement',  /disburse|payment|settlement|remittance/i,                        'other'],
  ['Account / Performance',   /account health|policy|violation|performance|listing (removed|suppressed|deactivated)|suspend/i, 'other'],
  ['FBA / Inventory',         /inventory|stranded|restock|fulfil?l?ment cent/i,                 'other'],
];
const OTHER = 'Other';

const HEADER_MAP = [
  [/^return\s*quantity$/i,         'returnQty'],
  [/^(order\s*)?quantity$|^qty$/i, 'qty'],
  [/^order\s*item$|^item$|^product( name)?$|^title$/i, 'item'],
  [/^asin$/i,                      'asin'],
  [/^(seller\s*)?sku$/i,           'sku'],
  [/reason/i,                      'reason'],
  [/^shipped\s*by$|^carrier$/i,    'shippedBy'],
  [/^price$|^item price$|^amount$/i, 'price'],
];

const EVENT_HEADERS = ['Email Date', 'Category', 'Order ID', 'ASIN', 'SKU', 'Item', 'Qty', 'Return Qty',
  'Amount (₹)', 'Reason', 'Tracking', 'Fulfilment', 'Subject', 'Gmail Link', 'Message ID', 'Key'];
const OTHER_HEADERS = ['Email Date', 'Category', 'Reference', 'Order ID', 'Subject', 'From', 'Gmail Link', 'Message ID'];
const STATUS_HEADERS = ['Order ID', 'Latest Status', 'Last Update', 'Item', 'SKU', 'ASIN', 'Qty',
  'Ordered On', 'Dispatched On', 'Tracking', 'Delivered On', 'Return Requested On', 'Return Received On',
  'Refund On', 'Refund Reason', 'Refund Amount (₹)', 'Cancelled On', 'Claim'];
const EC = idx_(EVENT_HEADERS), OC = idx_(OTHER_HEADERS);
const ORDER_ID_RE = /\b\d{3}-\d{7}-\d{7}\b/g;

// ============================ ENTRY POINTS ============================

function setup() {
  const ss = getSpreadsheet_();
  ss.setSpreadsheetTimeZone(CONFIG.TIMEZONE);
  const old = ss.getSheetByName('Email Log');           // tab from earlier versions
  if (old && ss.getSheets().length > 1) ss.deleteSheet(old);

  styleSheet_(getSheet_(ss, CONFIG.TABS.EVENTS, EVENT_HEADERS), EVENT_HEADERS, ['Email Date'], ['Message ID', 'Key']);
  styleSheet_(getSheet_(ss, CONFIG.TABS.OTHER, OTHER_HEADERS), OTHER_HEADERS, ['Email Date'], ['Message ID']);
  styleSheet_(getSheet_(ss, CONFIG.TABS.STATUS, STATUS_HEADERS), STATUS_HEADERS,
    ['Last Update', 'Ordered On', 'Dispatched On', 'Delivered On', 'Return Requested On', 'Return Received On', 'Refund On', 'Cancelled On'], []);
  if (old && ss.getSheetByName('Email Log')) ss.deleteSheet(old);
  buildSummary_(ss);
  arrangeTabs_(ss);

  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runTracker')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runTracker').timeBased().everyHours(1).create();
  Logger.log('Setup done, hourly tracking ON. Now run "backfill".  Sheet: ' + ss.getUrl());
}

function runTracker() { processEmails_(CONFIG.HOURLY_LOOKBACK_DAYS); }
function backfill()   { processEmails_(CONFIG.BACKFILL_DAYS); }

/** Wipes all logged rows so "backfill" can rebuild everything from scratch. */
function resetAll() {
  const ss = getSpreadsheet_();
  [CONFIG.TABS.EVENTS, CONFIG.TABS.OTHER, CONFIG.TABS.STATUS].forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  });
  Logger.log('Cleared. Now run "backfill".');
}

/** Diagnostic: finds your FBA dispatch + refund emails anywhere in Gmail and shows who sent them. */
function findSellerEmails() {
  const checks = [
    ['Dispatch summaries', '"have been shipped by Amazon"'],
    ['Refund emails',      '"initiated a refund"'],
    ['Sold, ship now',     'subject:"ship now"'],
  ];
  checks.forEach(([name, q]) => {
    const all = GmailApp.search(q + ' newer_than:180d', 0, 50);
    const matched = GmailApp.search(q + ' newer_than:180d ' + CONFIG.SEARCH_QUERY, 0, 50);
    Logger.log(`\n${name}: ${all.length} found in Gmail, ${matched.length} picked up by the tracker`);
    all.slice(0, 3).forEach(t => {
      const m = t.getMessages()[0];
      Logger.log(`   ${Utilities.formatDate(m.getDate(), CONFIG.TIMEZONE, 'dd-MMM-yyyy')} | ${m.getFrom()} | ${m.getSubject()}`);
    });
  });
}

/** Dry run: shows how recent emails would be logged, writes nothing. */
function previewMatches() {
  GmailApp.search(CONFIG.SEARCH_QUERY + ' newer_than:30d', 0, 20).forEach(t => {
    const msg = t.getMessages()[t.getMessageCount() - 1];
    const res = parseMessage_(msg, t);
    Logger.log(`\n[${res.group}] ${msg.getSubject()}`);
    if (res.group === 'order') res.rows.slice(0, 4).forEach(r => Logger.log(
      `   ${r[EC['Category']]} | order ${r[EC['Order ID']]} | qty ${r[EC['Qty']]} | ₹${r[EC['Amount (₹)']]} | ${r[EC['Reason']]} | track ${r[EC['Tracking']]}`));
    else Logger.log(`   ${res.rows[0][OC['Category']]} | ref ${res.rows[0][OC['Reference']]}`);
  });
}

function stopTracker() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runTracker')
    .forEach(t => ScriptApp.deleteTrigger(t));
  Logger.log('Hourly tracking stopped.');
}

function showSheetLink() { Logger.log('Your tracker sheet: ' + getSpreadsheet_().getUrl()); }

// ============================ CORE ============================

function processEmails_(days) {
  const startTime = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10 * 1000)) return;
  try {
    const ss = getSpreadsheet_();
    const evSheet = getSheet_(ss, CONFIG.TABS.EVENTS, EVENT_HEADERS);
    const otSheet = getSheet_(ss, CONFIG.TABS.OTHER, OTHER_HEADERS);
    const seenMsgs = new Set([...colValues_(evSheet, EC['Message ID']), ...colValues_(otSheet, OC['Message ID'])]);
    const seenKeys = new Set(colValues_(evSheet, EC['Key']));
    const label = CONFIG.GMAIL_LABEL
      ? (GmailApp.getUserLabelByName(CONFIG.GMAIL_LABEL) || GmailApp.createLabel(CONFIG.GMAIL_LABEL)) : null;

    const query = `${CONFIG.SEARCH_QUERY} newer_than:${days}d`;
    const evRows = [], otRows = [], toLabel = [];
    let offset = 0, timedOut = false;
    const PAGE = 100;

    outer:
    while (true) {
      const threads = GmailApp.search(query, offset, PAGE);
      if (!threads.length) break;
      for (const thread of threads) {
        let added = false;
        for (const msg of thread.getMessages()) {
          if (Date.now() - startTime > CONFIG.MAX_RUNTIME_MS) { timedOut = true; break outer; }
          const id = msg.getId();
          if (seenMsgs.has(id) || !/amazon/i.test(msg.getFrom())) continue;
          seenMsgs.add(id);
          const res = parseMessage_(msg, thread);
          if (res.group === 'order') {
            res.rows.forEach(r => { if (!seenKeys.has(r[EC['Key']])) { seenKeys.add(r[EC['Key']]); evRows.push(r); } });
          } else {
            otRows.push(...res.rows);
          }
          added = true;
        }
        if (added) toLabel.push(thread);
      }
      if (threads.length < PAGE) break;
      offset += PAGE;
    }

    appendSorted_(evSheet, evRows, EVENT_HEADERS.length);
    appendSorted_(otSheet, otRows, OTHER_HEADERS.length);
    if (label) for (let i = 0; i < toLabel.length; i += 100) label.addToThreads(toLabel.slice(i, i + 100));
    buildOrderStatus_(ss);

    Logger.log(`Added ${evRows.length} order event(s) and ${otRows.length} other email(s).` +
      (timedOut ? '  Time limit reached: run again to continue.' : '') + '  Sheet: ' + ss.getUrl());
  } finally {
    lock.releaseLock();
  }
}

function parseMessage_(msg, thread) {
  return buildRows_({
    subject: msg.getSubject() || '', html: msg.getBody() || '', plain: msg.getPlainBody() || '',
    date: msg.getDate(), from: msg.getFrom(),
    link: 'https://mail.google.com/mail/u/0/#all/' + thread.getId(), msgId: msg.getId(),
  });
}

/** Returns {group: 'order'|'other', rows: [...]} */
function buildRows_(m) {
  const htmlText = htmlToText_(m.html);
  const bodyText = (m.plain && m.plain.trim().length > 20) ? m.plain : htmlText;
  const { name: baseCat, group } = classify_(m.subject, bodyText);
  const allIds = unique_((m.subject + '\n' + bodyText).match(ORDER_ID_RE) || []);

  if (group === 'other') {
    return { group, rows: [[m.date, refineOther_(baseCat, m.subject), otherRef_(baseCat, m.subject, bodyText),
      allIds.join(', '), m.subject, m.from, m.link, m.msgId]] };
  }

  let amountStr = firstMatch_(bodyText, /refund in the amount of\s*(?:INR|₹|Rs\.?)\s*(\d[\d,]*(?:\.\d{1,2})?)/i);
  if (!amountStr && baseCat !== 'Order Dispatched')
    amountStr = firstMatch_(bodyText, /(?:\bINR|₹|\bRs\.?)\s*(\d[\d,]*(?:\.\d{1,2})?)/i);
  const amount = amountStr ? Number(amountStr.replace(/,/g, '')) : '';
  const fulfilment = firstMatch_(bodyText, /Fulfil?l?ment\s*:\s*([^\n\r<]{2,40})/i).trim();

  const htmlSegs = segmentByOrder_(stripNoise_(m.html));
  const plainSegs = segmentByOrder_(bodyText);
  const items = [];
  for (const oid of unique_([...plainSegs.keys(), ...htmlSegs.keys()])) {
    let found = htmlSegs.has(oid) ? itemsFromHtml_(htmlSegs.get(oid)) : [];
    if (!found.length && plainSegs.has(oid)) found = itemsFromPlain_(plainSegs.get(oid));
    const segText = plainSegs.get(oid) || htmlToText_(htmlSegs.get(oid) || '');
    const tracking = firstMatch_(segText, /Tracking\s*(?:ID|No\.?|number)?\s*:\s*([A-Z0-9]{6,40})/i);
    if (!found.length) found = [{}];
    found.forEach(it => { it.orderId = oid; if (!it.tracking) it.tracking = tracking; items.push(it); });
  }
  if (!items.length) items.push({ orderId: allIds[0] || '' });
  // "Sold, ship now: [..] SKU Title" -> pick up SKU / title from the subject when the body has none
  if (baseCat === 'New Order') {
    const sm = m.subject.match(/ship now:\s*(?:\[[^\]]*\]\s*)*(\S+)\s+(.+)$/i);
    if (sm) items.forEach(it => { it.sku = it.sku || sm[1]; it.item = it.item || sm[2]; });
  }

  const rows = items.map((it, i) => {
    const reason = (it.reason || (items.length === 1 ? firstMatch_(bodyText, /reason\s*[:\-]\s*([^\n\r]{2,100})/i) : '')).trim();
    const category = (baseCat === 'Refund' && reason) ? `Refund – ${titleCase_(reason)}` : baseCat;
    const key = it.orderId
      ? [baseCat, it.orderId, it.asin || it.sku || (it.item || '').slice(0, 40), baseCat === 'Refund' ? amount : ''].join('|')
      : m.msgId + '|' + i;
    return [m.date, category, it.orderId, it.asin || '', it.sku || '', it.item || '',
      toNum_(it.qty), toNum_(it.returnQty), i === 0 ? amount : '', reason, it.tracking || '', fulfilment,
      m.subject, m.link, m.msgId, key];
  });
  return { group, rows };
}

function classify_(subject, body) {
  for (const [name, re, group] of BODY_RULES) if (re.test(body)) return { name, group };
  for (const [name, re, group] of SUBJECT_RULES) if (re.test(subject)) return { name, group };
  return { name: OTHER, group: 'other' };
}

function refineOther_(cat, subject) {
  if (cat === 'FBA Inbound') {
    const s = firstMatch_(subject, /FBA Inbound Shipment\s+(.+?)\s*\(/i);
    return s ? `FBA Inbound – ${s}` : cat;
  }
  if (cat === 'FBA Removal' && /shipped/i.test(subject)) return 'FBA Removal – Shipped';
  return cat;
}

function otherRef_(cat, subject, body) {
  if (cat === 'FBA Inbound')         return firstMatch_(subject, /\b(FBA[0-9A-Z]{6,})\b/);
  if (cat === 'FBA Removal')         return firstMatch_(subject, /\(([A-Za-z0-9]{5,})\)/);
  if (cat === 'Seller Support Case') return firstMatch_(subject, /(?:case\s*id\s*:?\s*|\[case\s+)(\d{6,})/i);
  if (cat === 'Buyer Message')       return firstMatch_(subject, /customer\s+(.+?)(?:\s*\(|$)/i);
  return '';
}

// ============================ ORDER STATUS TAB ============================

function buildOrderStatus_(ss) {
  const ev = getSheet_(ss, CONFIG.TABS.EVENTS, EVENT_HEADERS);
  const st = getSheet_(ss, CONFIG.TABS.STATUS, STATUS_HEADERS);
  const last = ev.getLastRow();
  if (last < 2) return;
  const data = ev.getRange(2, 1, last - 1, EVENT_HEADERS.length).getValues()
    .filter(r => r[EC['Order ID']])
    .sort((a, b) => new Date(a[EC['Email Date']]) - new Date(b[EC['Email Date']]));

  const orders = new Map();
  for (const r of data) {
    const id = r[EC['Order ID']], cat = String(r[EC['Category']]), d = r[EC['Email Date']];
    if (!orders.has(id)) orders.set(id, { id, refundAmt: 0 });
    const o = orders.get(id);
    o.item = o.item || r[EC['Item']]; o.sku = o.sku || r[EC['SKU']]; o.asin = o.asin || r[EC['ASIN']];
    if (cat === 'New Order') o.ordered = o.ordered || d;
    if (cat === 'Order Dispatched') { o.dispatched = o.dispatched || d; o.tracking = o.tracking || r[EC['Tracking']]; o.qty = o.qty || r[EC['Qty']]; }
    if (cat === 'Order Delivered') o.delivered = d;
    if (cat === 'Return Requested') o.retReq = o.retReq || d;
    if (cat === 'Return Received') o.retRecv = d;
    if (cat.startsWith('Refund')) { o.refund = d; o.reason = r[EC['Reason']] || o.reason; o.refundAmt += Number(r[EC['Amount (₹)']]) || 0; }
    if (cat === 'Customer Rejected / RTO') o.reason = o.reason || 'Customer Reject';
    if (cat === 'Cancellation') o.cancelled = d;
    if (/claim|chargeback/i.test(cat)) o.claim = cat;
    if (!o.qty) o.qty = r[EC['Qty']];
    o.status = cat; o.updated = d;
  }
  const rows = [...orders.values()]
    .sort((a, b) => new Date(b.updated) - new Date(a.updated))
    .map(o => [o.id, o.status, o.updated, o.item || '', o.sku || '', o.asin || '', o.qty || '',
      o.ordered || '', o.dispatched || '', o.tracking || '', o.delivered || '', o.retReq || '', o.retRecv || '',
      o.refund || '', o.reason || '', o.refundAmt || '', o.cancelled || '', o.claim || '']);

  if (st.getLastRow() > 1) st.getRange(2, 1, st.getLastRow() - 1, STATUS_HEADERS.length).clearContent();
  if (rows.length) st.getRange(2, 1, rows.length, STATUS_HEADERS.length).setValues(rows);
}

// ============================ SUMMARY TAB ============================

function buildSummary_(ss) {
  const sh = ss.getSheetByName(CONFIG.TABS.SUMMARY) || ss.insertSheet(CONFIG.TABS.SUMMARY);
  sh.clear();
  const E = `'${CONFIG.TABS.EVENTS}'!`, O = `'${CONFIG.TABS.OTHER}'!`;
  const ecol = h => E + letter_(EC[h] + 1) + ':' + letter_(EC[h] + 1);
  const ocol = h => O + letter_(OC[h] + 1) + ':' + letter_(OC[h] + 1);

  // Orders block (A:G)
  sh.getRange('A1:G1').setValues([['Order events', 'Today', 'Last 7 days', 'This month', 'All time', 'Units (all time)', '₹ (all time)']]);
  const cat = ecol('Category'), dt = ecol('Email Date');
  const catData = E + letter_(EC['Category'] + 1) + '2:' + letter_(EC['Category'] + 1);
  sh.getRange('A2').setFormula(`=IFERROR(SORT(UNIQUE(FILTER(${catData},${catData}<>""))),"No data yet")`);
  sh.getRange('B2').setFormula(`=ARRAYFORMULA(IF(A2:A30="","",COUNTIFS(${cat},A2:A30,${dt},">="&TODAY())))`);
  sh.getRange('C2').setFormula(`=ARRAYFORMULA(IF(A2:A30="","",COUNTIFS(${cat},A2:A30,${dt},">="&(TODAY()-6))))`);
  sh.getRange('D2').setFormula(`=ARRAYFORMULA(IF(A2:A30="","",COUNTIFS(${cat},A2:A30,${dt},">="&(EOMONTH(TODAY(),-1)+1))))`);
  sh.getRange('E2').setFormula(`=ARRAYFORMULA(IF(A2:A30="","",COUNTIF(${cat},A2:A30)))`);
  sh.getRange('F2').setFormula(`=ARRAYFORMULA(IF(A2:A30="","",SUMIF(${cat},A2:A30,${ecol('Qty')})))`);
  sh.getRange('G2').setFormula(`=ARRAYFORMULA(IF(A2:A30="","",SUMIF(${cat},A2:A30,${ecol('Amount (₹)')})))`);

  // Other emails block (I:J)
  sh.getRange('I1:J1').setValues([['Other emails', 'All time']]);
  const oc = ocol('Category');
  const ocData = O + letter_(OC['Category'] + 1) + '2:' + letter_(OC['Category'] + 1);
  sh.getRange('I2').setFormula(`=IFERROR(SORT(UNIQUE(FILTER(${ocData},${ocData}<>""))),"No data yet")`);
  sh.getRange('J2').setFormula(`=ARRAYFORMULA(IF(I2:I40="","",COUNTIF(${oc},I2:I40)))`);

  [sh.getRange('A1:G1'), sh.getRange('I1:J1')].forEach(r =>
    r.setFontWeight('bold').setBackground('#232f3e').setFontColor('#ffffff'));
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 230); sh.setColumnWidth(9, 230);
}

// ============================ PARSING HELPERS ============================

function segmentByOrder_(text) {
  const segs = new Map();
  if (!text) return segs;
  const hits = []; let mm;
  const re = new RegExp(ORDER_ID_RE.source, 'g');
  while ((mm = re.exec(text)) !== null) hits.push({ id: mm[0], pos: mm.index });
  const starts = hits.filter((h, i) => i === 0 || h.id !== hits[i - 1].id);
  starts.forEach((h, i) => {
    const end = i + 1 < starts.length ? starts[i + 1].pos : text.length;
    segs.set(h.id, (segs.get(h.id) || '') + text.slice(h.pos, end));
  });
  return segs;
}

function itemsFromHtml_(html) {
  const rows = [];
  const trRe = /<tr\b[^>]*>((?:(?!<tr\b)[\s\S])*?)<\/tr>/gi;
  let t;
  while ((t = trRe.exec(html)) !== null) {
    const cells = []; const tdRe = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi; let c;
    while ((c = tdRe.exec(t[1])) !== null) cells.push(htmlToText_(c[1]).replace(/\s+/g, ' ').trim());
    if (cells.length) rows.push(cells);
  }
  return itemsFromGrid_(rows);
}

function itemsFromPlain_(text) {
  const lines = text.split(/\r?\n/).map(l => l.trim()).filter(Boolean);
  const grid = [];
  lines.forEach(l => { if (l.includes('\t')) grid.push(l.split('\t').map(s => s.trim())); });
  const items = itemsFromGrid_(grid);
  if (items.length) return items;
  for (let i = 0; i < lines.length; i++) {
    const hdrs = []; let j = i;
    while (j < lines.length && fieldFor_(lines[j])) { hdrs.push(lines[j]); j++; }
    if (hdrs.length >= 2 && j + hdrs.length <= lines.length) return itemsFromGrid_([hdrs, lines.slice(j, j + hdrs.length)]);
  }
  return [];
}

function itemsFromGrid_(rows) {
  const items = [];
  for (let i = 0; i < rows.length; i++) {
    const fields = rows[i].map(fieldFor_);
    if (fields.filter(Boolean).length < 2) continue;
    for (let k = i + 1; k < rows.length; k++) {
      const r = rows[k];
      if (r.length !== fields.length || r.map(fieldFor_).filter(Boolean).length >= 2) break;
      const it = {};
      fields.forEach((f, idx) => { if (f) it[f] = r[idx]; });
      if (it.shippedBy) {
        const tr = firstMatch_(it.shippedBy, /Tracking\s*:?\s*([A-Z0-9]{6,40})/i);
        if (tr) it.tracking = tr;
      }
      if (Object.values(it).some(v => v)) items.push(it);
    }
    if (items.length) break;
  }
  return items;
}

function fieldFor_(cell) {
  const s = String(cell || '').replace(/\s+/g, ' ').trim();
  if (!s || s.length > 30) return null;
  for (const [re, f] of HEADER_MAP) if (re.test(s)) return f;
  return null;
}

// ============================ SHEET HELPERS ============================

function getSpreadsheet_() {
  if (CONFIG.SHEET_ID) return SpreadsheetApp.openById(CONFIG.SHEET_ID);
  let active = null;
  try { active = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (active) return active;
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('SHEET_ID');
  if (saved) { try { return SpreadsheetApp.openById(saved); } catch (e) {} }
  const ss = SpreadsheetApp.create('Amazon Seller Tracker');
  props.setProperty('SHEET_ID', ss.getId());
  ss.getSheets()[0].setName(CONFIG.TABS.EVENTS).getRange(1, 1, 1, EVENT_HEADERS.length).setValues([EVENT_HEADERS]);
  Logger.log('Created your tracker sheet: ' + ss.getUrl());
  return ss;
}

function getSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getRange(1, 1).getValue() !== headers[0]) sh.getRange(1, 1, 1, headers.length).setValues([headers]);
  return sh;
}

function styleSheet_(sh, headers, dateCols, hiddenCols) {
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#232f3e').setFontColor('#ffffff');
  dateCols.forEach(h => { const c = letter_(headers.indexOf(h) + 1); sh.getRange(c + ':' + c).setNumberFormat('dd-mmm-yyyy hh:mm'); });
  ['Tracking', 'Order ID'].forEach(h => { const i = headers.indexOf(h); if (i >= 0) { const c = letter_(i + 1); sh.getRange(c + ':' + c).setNumberFormat('@'); } });
  ['Item', 'Subject'].forEach(h => { const i = headers.indexOf(h); if (i >= 0) sh.setColumnWidth(i + 1, 280); });
  hiddenCols.forEach(h => sh.hideColumns(headers.indexOf(h) + 1));
}

function arrangeTabs_(ss) {
  [CONFIG.TABS.SUMMARY, CONFIG.TABS.STATUS, CONFIG.TABS.EVENTS, CONFIG.TABS.OTHER].forEach((n, i) => {
    const sh = ss.getSheetByName(n);
    if (!sh) return;
    try { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); } catch (e) {}
  });
  try { ss.setActiveSheet(ss.getSheetByName(CONFIG.TABS.SUMMARY)); } catch (e) {}
}

function appendSorted_(sh, rows, width) {
  if (!rows.length) return;
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, width).setValues(rows);
  sh.getRange(2, 1, sh.getLastRow() - 1, width).sort({ column: 1, ascending: false }); // newest first
}

function colValues_(sh, idx0) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, idx0 + 1, last - 1, 1).getValues().map(r => String(r[0]));
}

// ============================ SMALL HELPERS ============================

function stripNoise_(html) {
  return String(html || '')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ').replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<!--[\s\S]*?-->/g, ' ').replace(/\shref="[^"]*"/gi, '');
}
function htmlToText_(html) {
  return stripNoise_(html)
    .replace(/<br\s*\/?>|<\/p>|<\/tr>|<\/div>|<\/h\d>/gi, '\n').replace(/<\/t[dh]>/gi, '\t')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&#8377;|&#x20B9;/gi, '₹')
    .replace(/&#39;|&rsquo;/g, "'").replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/[  ]+/g, ' ');
}
function idx_(headers) { return Object.fromEntries(headers.map((h, i) => [h, i])); }
function firstMatch_(text, re) { const m = String(text || '').match(re); return m ? m[1] : ''; }
function unique_(arr) { return [...new Set(arr)]; }
function toNum_(v) { const n = Number(String(v || '').replace(/,/g, '')); return v !== undefined && v !== '' && !isNaN(n) ? n : ''; }
function titleCase_(s) { return s.toLowerCase().replace(/\b\w/g, c => c.toUpperCase()); }
function letter_(n) { let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }
