/**
 * Library payment reconciliation (IIT Tirupati)
 * Cross-checks workflow_alerts acknowledgement mails in THIS mailbox against the
 * rows of the Koha "ERP duplicate payment / overpayment audit" (Report 168).
 *
 * Run as the library@iittp.ac.in account.
 * L2C2 Technologies
 *
 * Canonical subject:
 *   Library due acknowledgement mail for amount <n> against Library Card No: <x>
 *
 * Output: a "Merged" tab = every input column verbatim (with "Txn Refs (in order)"
 * split into First ref / Last ref, N/A on placeholder rows) plus the email fields.
 * One row per matched email; cards with no email kept once with blank email fields.
 *
 * Matching: a mail is kept only if it is from the sender, to the library mailbox,
 * not a forward/reply, its subject card matches exactly, and its date falls within
 * [First Txn - PAD, Last Txn + PAD]. Each kept mail is tied to an accountline by
 * exact gateway-ref equality (email Transaction ID == First/Last ref) when a ref
 * exists, otherwise by nearest Transaction Timestamp. The matched side is greened:
 * First/Last Txn + First/Last id, and the ref cell too when a real ref matched.
 *
 * Setup:
 *   1. Paste or import Report 168 (keep its header row) into a tab named "input".
 *      Needs columns: Cardnumber, First Txn, Last Txn, First id, Last id, Txn Refs.
 *   2. Run reconcilePayments(). Approve the Gmail + Sheets scopes on first run.
 *   3. Read the "Merged" tab.
 */

const SENDER      = 'workflow_alerts@iittp.ac.in';
const INPUT_TAB   = 'input';
const MERGED_TAB  = 'Merged';
const RECIPIENT   = 'library@iittp.ac.in';
const PAD_DAYS    = 1;    // calendar days padded on each side of the txn window
const MAX_THREADS = 50;   // per-card safety cap

// subject -> [full, amount, card]
const SUBJ_RE = /amount\s+(\S+)\s+against\s+Library\s+Card\s+No:\s*([A-Za-z0-9]+)/i;

const PREDATES_LABEL = 'Transaction pre-dates existing mails from\nworkflow_alerts@iittp.ac.in in library@iittp.ac.in mailbox';

function reconcilePayments() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Kolkata';

  const inp = readInput_(ss);
  if (!inp.rows.length) throw new Error('No card rows read from the "' + INPUT_TAB + '" tab.');

  const EMAIL_HEADERS = [
    'TXN_ID', 'TXN_TS', 'MODE', 'TXN_MAIL_TS', 'TXN_MSG_ID'
  ];
  const BLANK = ['', '', '', '', ''];
  const cR = inp.cRefs;

  // Split the single "Txn Refs (in order)" column into First ref / Last ref, then append email cols.
  // Relabel a couple of input headers without touching their values.
  const RELABEL = { 'amount': 'Amt', 'txn count': 'Requests', 'fees lost (prob.)': 'Fees lost' };
  const header = inp.header.map(function (h) {
    return RELABEL[String(h).trim().toLowerCase()] || h;
  });
  if (cR > -1) header.splice(cR, 1, 'First ref', 'Last ref');
  const outRows = [header.concat(EMAIL_HEADERS)];
  const emailStartCol = header.length + 1;   // 1-based; the five email cols start here
  const marks = [];        // per data row: {first, last, rFirst, rLast} highlight flags
  const mergeRows = [];    // sheet rows whose email cells should be merged (predate the mailbox)
  const earliest = earliestSenderDate_();    // earliest workflow_alerts mail in this mailbox (cached)
  let mailCount = 0;

  inp.rows.forEach(function (r) {
    var refs = (cR > -1) ? splitRefs_(r.raw[cR]) : ['', ''];   // [firstRef, lastRef], 'N/A' on placeholder
    var base = r.raw.slice();
    // Render First Txn / Last Txn as full datetime strings (Sheets shows raw Dates date-only).
    if (inp.cFirst > -1) base[inp.cFirst] = fmtTs_(toDate_(base[inp.cFirst]), tz);
    if (inp.cLast  > -1) base[inp.cLast]  = fmtTs_(toDate_(base[inp.cLast]),  tz);
    if (cR > -1) base.splice(cR, 1, refs[0], refs[1]);

    const mails = searchCard_(r.card, r.firstTxn, r.lastTxn);  // already window-scoped
    if (!mails.length) {
      // Both accountlines older than the oldest mail in the box -> no mail could exist.
      var predates = earliest && r.firstTxn && r.lastTxn &&
                     r.firstTxn < earliest && r.lastTxn < earliest;
      if (predates) {
        mergeRows.push(outRows.length + 1);   // this row's sheet position
        outRows.push(base.concat(['', '', '', '', '']));
      } else {
        outRows.push(base.concat(BLANK));     // within the mail era but none found -> review
      }
      marks.push({ first: false, last: false, rFirst: false, rLast: false });
      return;
    }
    mails.forEach(function (m) {
      mailCount++;
      outRows.push(base.concat([m.txnId, m.txnTs, m.mode, m.mailTs, m.msgId]));

      var tid = String(m.txnId || '').trim();
      var rFirst = tid !== '' && tid === refs[0];   // exact gateway-ref match (N/A never matches)
      var rLast  = tid !== '' && tid === refs[1];
      if (rFirst && rLast) {                         // identical-ref double-post: one mail = one real payment
        var dp = closestSide_(toDate_(m.mailTs), r.firstTxn, r.lastTxn);  // mail-generated TS (~7s) picks the real side
        rFirst = (dp !== 'last');                    // keep the side the mail aligns to; tie -> first
        rLast  = (dp === 'last');
      }
      var first = rFirst, last = rLast;
      if (!first && !last) {                        // no ref to match on -> nearest accountline by time
        var side = closestSide_(toDate_(m.txnTs), r.firstTxn, r.lastTxn);
        if (side === 'first') first = true;
        else if (side === 'last') last = true;
      }
      // first/last -> green First/Last Txn + id ; rFirst/rLast -> green the ref cell (skip when N/A)
      marks.push({ first: first, last: last, rFirst: rFirst, rLast: rLast });
    });
  });

  writeTab_(ss, MERGED_TAB, outRows);
  highlightMerged_(ss, MERGED_TAB, marks, cR, inp.cFirst, inp.cLast, inp.cFid, inp.cLid);
  mergePredates_(ss, MERGED_TAB, mergeRows, emailStartCol,
    PREDATES_LABEL + (earliest ? '\n\n(Earliest email is dated ' + fmtTs_(earliest, tz) + ')' : ''));
  styleHeaderAndLegend_(ss, MERGED_TAB, outRows[0], outRows.length);
  setCellPadding_(ss, MERGED_TAB, outRows.length, outRows[0].length);
  SpreadsheetApp.getActive().toast(
    mailCount + ' mails across ' + inp.rows.length + ' cards.', 'Done', 8);
}

/* ---- input ---- */

function readInput_(ss) {
  const sh = ss.getSheetByName(INPUT_TAB);
  if (!sh) throw new Error('Create a tab named "' + INPUT_TAB + '" and paste Report 168 into it.');
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return { header: [], rows: [], cRefs: -1, cFirst: -1, cLast: -1, cFid: -1, cLid: -1 };

  // Drop the Validity column entirely (header + every row) before computing any indices.
  var cVal = col_(data[0].map(function (h) { return String(h).toLowerCase(); }), 'validity');
  if (cVal > -1) data = data.map(function (row) { var r = row.slice(); r.splice(cVal, 1); return r; });

  const head  = data[0].map(function (h) { return String(h).toLowerCase(); });
  const cCard  = col_(head, 'card');
  const cFirst = col_(head, 'first');
  const cLast  = col_(head, 'last');
  const cFid   = col_(head, 'first id');
  const cLid   = col_(head, 'last id');
  const cRefs  = col_(head, 'ref');
  if (cCard < 0 || cFirst < 0 || cLast < 0) {
    throw new Error('Header row must contain Card, First Txn and Last Txn columns.');
  }

  const rows = [];
  for (var i = 1; i < data.length; i++) {
    var card = String(data[i][cCard]).trim();
    if (!card || !/\d/.test(card)) continue;   // skip blanks and the TOTAL row
    rows.push({
      card: card,
      raw: data[i],                            // full input row, copied verbatim
      firstTxn: toDate_(data[i][cFirst]),      // used only for the Gmail search window
      lastTxn:  toDate_(data[i][cLast])
    });
  }
  return {
    header: data[0], rows: rows,
    cRefs: cRefs, cFirst: cFirst, cLast: cLast, cFid: cFid, cLid: cLid
  };
}

function col_(head, kw) {
  for (var i = 0; i < head.length; i++) if (head[i].indexOf(kw) > -1) return i;
  return -1;
}

function toDate_(v) {
  if (v == null || v === '') return null;
  // getValues() returns Date objects from a different V8 realm, so instanceof Date
  // is unreliable. Object.prototype.toString is realm-safe.
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? null : v;
  }
  var s = String(v).trim();
  var m = s.match(/(\d{4})-(\d{1,2})-(\d{1,2})[ T]?(\d{1,2})?:?(\d{1,2})?:?(\d{1,2})?/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
  var d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

/* ---- gmail ---- */

function searchCard_(card, firstTxn, lastTxn) {
  if (!firstTxn || !lastTxn) return [];
  var lo = shift_(firstTxn, -PAD_DAYS).getTime();
  var hi = shift_(lastTxn,  PAD_DAYS).getTime() + 86400000;  // inclusive of the padded last day

  var q = 'from:' + SENDER + ' to:' + RECIPIENT + ' "' + card + '"';  // both ends pinned
  var threads = GmailApp.search(q, 0, MAX_THREADS);
  var seen = {}, out = [];
  threads.forEach(function (t) {
    t.getMessages().forEach(function (msg) {
      var id = msg.getId();
      if (seen[id]) return;

      // Per-message gate: the matched thread can also hold forwards/replies. Keep a
      // message only if it is itself the original system mail to the library mailbox.
      var from = (msg.getFrom() || '').toLowerCase();
      var to   = (msg.getTo()   || '').toLowerCase();
      if (from.indexOf(SENDER) < 0) return;     // must be from the system sender
      if (to.indexOf(RECIPIENT) < 0) return;    // must be addressed to the library

      var subj = msg.getSubject() || '';
      if (/^\s*(fwd?|re)\s*:/i.test(subj)) return;            // no forwards or replies
      var sm = subj.match(SUBJ_RE);
      if (!sm) return;                                       // not an acknowledgement mail
      if (sm[2].toUpperCase() !== card.toUpperCase()) return; // exact card from the subject
      seen[id] = true;

      var when = msg.getDate();
      if (when.getTime() < lo || when.getTime() > hi) return;   // keep only within the txn window
      var html  = msg.getBody() || '';        // HTML, deterministic label/value boundaries
      var plain = msg.getPlainBody() || '';
      out.push({
        msgId:    id,
        cardNo:   field_(html, 'Library Card No')        || sm[2],
        amount:   field_(html, 'Amount')                 || sm[1],
        txnId:    field_(html, 'Transaction ID'),
        txnTs:    field_(html, 'Transaction Timestamp'),
        mode:     field_(html, 'Transaction Mode'),
        date:     field_(html, 'Date'),
        mailTs:   genTs_(plain)
      });
    });
  });
  return out;
}

// Extract a labelled value from the acknowledgement HTML, e.g. for
// "<b>Transaction ID:</b> 8924841689333<br>" field_(html,'Transaction ID') -> "8924841689333".
function field_(html, label) {
  var esc = label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  var m = html.match(new RegExp(esc + '\\s*:\\s*<\\/b>\\s*([^<]+)', 'i'));
  return m ? m[1].trim() : '';
}

function grab_(s, re)    { var m = s.match(re); return m ? m[1].trim() : ''; }
function shift_(d, days) { var x = new Date(d.getTime()); x.setDate(x.getDate() + days); return x; }
function fmtTs_(d, tz)   { return d ? Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss') : ''; }

// Nearest accountline to the email's Transaction Timestamp (fallback when no ref to match on).
function closestSide_(emailTxn, firstTxn, lastTxn) {
  if (!emailTxn) return null;
  var df = firstTxn ? Math.abs(firstTxn.getTime() - emailTxn.getTime()) : Infinity;
  var dl = lastTxn  ? Math.abs(lastTxn.getTime()  - emailTxn.getTime()) : Infinity;
  if (df === Infinity && dl === Infinity) return null;
  return (df <= dl) ? 'first' : 'last';
}

// Split "Txn Refs (in order)" into [firstRef, lastRef]; 'N/A' when no ref was captured.
function splitRefs_(v) {
  var s = String(v == null ? '' : v).trim();
  if (!s || /previous provider/i.test(s)) return ['N/A', 'N/A'];
  var parts = s.split(/\s*\|\s*/);
  var f = String(parts[0] || '').trim();
  var l = String(parts.length > 1 ? parts[1] : parts[0] || '').trim();
  return [f || 'N/A', l || 'N/A'];
}

// Footer "generated" timestamp printed under the institute name (distinct from the
// Transaction Timestamp). Anchored to the institute line, fallback to the last
// full datetime in the body.
function genTs_(body) {
  var TS = /([0-9]{4}-[0-9]{2}-[0-9]{2}\s+[0-9]{2}:[0-9]{2}:[0-9]{2})/;
  var m = body.match(new RegExp('INDIAN INSTITUTE OF TECHNOLOGY TIRUPATI[\\s\\S]*?' + TS.source, 'i'));
  if (m) return m[1];
  var all = body.match(/[0-9]{4}-[0-9]{2}-[0-9]{2}\s+[0-9]{2}:[0-9]{2}:[0-9]{2}/g);
  return (all && all.length) ? all[all.length - 1] : '';
}

/* ---- output ---- */

function writeTab_(ss, name, rows) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();  // clear merges from prior runs
  sh.clearContents();
  sh.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, rows[0].length);
}

// Merge the five email cells across each run of consecutive predate rows into one
// centered, light-grey cell carrying the explanation.
function mergePredates_(ss, name, mergeRows, startCol, label) {
  if (!mergeRows.length) return;
  var sh = ss.getSheetByName(name);
  if (!sh) return;
  var GREY = '#d9d9d9';
  groupConsecutive_(mergeRows).forEach(function (run) {
    var startRow = run[0], n = run[1] - run[0] + 1;
    var rng = sh.getRange(startRow, startCol, n, 5);
    rng.breakApart();
    rng.merge();
    rng.setValue(label)
       .setHorizontalAlignment('center')
       .setVerticalAlignment('middle')
       .setWrap(true)
       .setBackground(GREY);
  });
}

// Collapse a sorted-ascending list of row numbers into [startRow, endRow] runs.
function groupConsecutive_(rows) {
  var runs = [], i = 0;
  while (i < rows.length) {
    var s = i;
    while (i + 1 < rows.length && rows[i + 1] === rows[i] + 1) i++;
    runs.push([rows[s], rows[i]]);
    i++;
  }
  return runs;
}

// Colour the header row by data source and write the legend below the data.
function styleHeaderAndLegend_(ss, name, fullHeader, lastDataRow) {
  var sh = ss.getSheetByName(name);
  if (!sh) return;
  var GOLD = '#ffd966', LIME = '#b6d7a8', BLUE = '#cfe2f3';
  var group = {};
  ['cardnumber', 'patron', 'validity', 'amt', 'requests', 'first txn', 'last txn',
   'first id', 'last id', 'first ref', 'last ref'].forEach(function (k) { group[k] = GOLD; });
  ['time gap', 'owed to user', 'fees lost'].forEach(function (k) { group[k] = LIME; });
  ['txn_id', 'txn_ts', 'mode', 'txn_mail_ts', 'txn_msg_id'].forEach(function (k) { group[k] = BLUE; });

  var bg = [fullHeader.map(function (h) { return group[String(h).trim().toLowerCase()] || '#ffffff'; })];
  sh.getRange(1, 1, 1, fullHeader.length).setBackgrounds(bg);

  var lc = fullHeader.map(function (h) { return String(h).trim().toLowerCase(); });
  var nDataRows = lastDataRow - 1;
  if (nDataRows > 0) {
    // Right-align Time gap values.
    var tg = lc.indexOf('time gap');
    if (tg > -1) sh.getRange(2, tg + 1, nDataRows, 1).setHorizontalAlignment('right');
    // Center N/A cells in the ref columns (leave real refs left-aligned).
    ['first ref', 'last ref'].forEach(function (refName) {
      var c = lc.indexOf(refName);
      if (c < 0) return;
      var rng = sh.getRange(2, c + 1, nDataRows, 1);
      var aligns = rng.getValues().map(function (v) {
        return [String(v[0]).trim() === 'N/A' ? 'center' : 'left'];
      });
      rng.setHorizontalAlignments(aligns);
    });
  }

  var r = lastDataRow + 2;
  var legend = [
    [GOLD, 'Gold', 'Data directly from IITTP Koha ILS (accountlines and action_logs)'],
    [LIME, 'Lime green', 'Computed values'],
    [BLUE, 'Light blue', 'Captured from emails sent from workflow_alerts@iittp.ac.in']
  ];
  legend.forEach(function (item, i) {
    sh.getRange(r + i, 1).setValue(item[1]).setBackground(item[0]);
    sh.getRange(r + i, 2).setValue(item[2]);
  });

  // 1px solid black grid over the data table (header + rows). Clear stale borders first.
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns())
    .setBorder(false, false, false, false, false, false);
  sh.getRange(1, 1, lastDataRow, fullHeader.length)
    .setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID);
}

// ~1mm (4px) padding on all sides of every table cell. Needs the "Google Sheets API"
// advanced service enabled (Apps Script > Services > add Google Sheets API).
function setCellPadding_(ss, name, lastDataRow, numCols) {
  var PX = 4;  // 1mm ~ 3.78px -> 4
  var sh = ss.getSheetByName(name);
  var sheetId = sh.getSheetId();
  Sheets.Spreadsheets.batchUpdate({
    requests: [{
      repeatCell: {
        range: {
          sheetId: sheetId,
          startRowIndex: 0, endRowIndex: lastDataRow,
          startColumnIndex: 0, endColumnIndex: numCols
        },
        cell: { userEnteredFormat: { padding: { top: PX, right: PX, bottom: PX, left: PX } } },
        fields: 'userEnteredFormat.padding'
      }
    }]
  }, ss.getId());

  // autoResize ran before padding existed, so wide cells now look cramped; add room for it.
  for (var c = 1; c <= numCols; c++) sh.setColumnWidth(c, sh.getColumnWidth(c) + 2 * PX);
}

// Earliest workflow_alerts mail date in this mailbox. Cached in Script Properties
// (historical, so stable); clear property 'earliest_<sender>' to force a recompute.
function earliestSenderDate_() {
  var props = PropertiesService.getScriptProperties();
  var key = 'earliest_' + SENDER;
  var cached = props.getProperty(key);
  if (cached) return new Date(cached);

  var q = 'from:' + SENDER, earliest = null, start = 0, B = 100;
  while (true) {
    var threads = GmailApp.search(q, start, B);
    if (!threads.length) break;
    for (var i = 0; i < threads.length; i++) {
      var msgs = threads[i].getMessages();
      for (var j = 0; j < msgs.length; j++) {
        if ((msgs[j].getFrom() || '').toLowerCase().indexOf(SENDER) < 0) continue;
        var d = msgs[j].getDate();
        if (!earliest || d < earliest) earliest = d;
      }
    }
    start += B;
  }
  if (earliest) props.setProperty(key, earliest.toISOString());
  return earliest;   // Date or null
}

// Green, per side that the email's Txn ID matched: the ref cell, plus that accountline's
// Txn timestamp and id cells. cRefs/cFirst/cLast/cFid/cLid are 0-based input indices.
function highlightMerged_(ss, name, marks, cRefs, cFirst, cLast, cFid, cLid) {
  var sh = ss.getSheetByName(name);
  if (!sh || cRefs < 0) return;
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setBackground(null);  // clear prior (clearContents keeps formatting)
  var GREEN = '#b7e1cd';

  // Map a 0-based input index to its 1-based column after the refs cell was split into two.
  function adj(c) {
    if (c < 0) return -1;
    return (c < cRefs ? c + 1 : c + 2);   // columns past the split shift right by one
  }
  var colFirstRef = cRefs + 1, colLastRef = cRefs + 2;
  var colFirstTxn = adj(cFirst), colLastTxn = adj(cLast);
  var colFirstId  = adj(cFid),   colLastId  = adj(cLid);

  function green(sh, row, col) { if (col > 0) sh.getRange(row, col).setBackground(GREEN); }

  marks.forEach(function (mk, i) {
    if (!mk) return;
    var row = i + 2;  // data starts at row 2
    if (mk.first)  { green(sh, row, colFirstTxn); green(sh, row, colFirstId); }
    if (mk.last)   { green(sh, row, colLastTxn);  green(sh, row, colLastId); }
    if (mk.rFirst)   green(sh, row, colFirstRef);   // ref cell only when an actual ref matched
    if (mk.rLast)    green(sh, row, colLastRef);
  });
}
