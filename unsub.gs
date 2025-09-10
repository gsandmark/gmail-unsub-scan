/**
 * Gmail Unsubscribe Scanner for Google Sheets
 *
 * When you choose "📥 Scan Inbox" from the "Unsub Tools" menu,
 * a prompt will ask how many days back to scan (default = 1 day).
 * The script scans your Gmail inbox for the most recent messages
 * and looks for clear unsubscribe paths (headers or body links).
 *
 * Output is written to a sheet tab named "Unsub Scan".
 * Each result includes metadata and detected unsubscribe links.
 *
 * Columns in the output:
 *  A. First Unsubscribe Link (clickable "Open" link)
 *  B. Run (checkbox to mark links you want to act on)
 *  C. Date
 *  D. From
 *  E. Subject
 *  F. Thread ID
 *  G. Message ID
 *  H. List-Unsubscribe (header)
 *  I. In-body Unsubscribe Links (all found)
 *
 * After scanning, use "🚀 Run Checked" from the menu to
 * review and open all checked links in a new browser tab.
 */

const BATCH_SIZE = 500;             // Gmail limit per search call
const MAX_THREADS = 2000;           // raise/lower as desired
const RUNTIME_GUARD_MS = 5*60*1000; // stop ~5 min in

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Unsub Tools')
    .addItem('📥 Scan Inbox', 'promptAndRunScan')
    .addItem('🚀 Run Checked', 'runChecked')
    .addToUi();
}

function runScan(daysBack) {
  const ss = SpreadsheetApp.getActive();
  const sheetName = 'Unsub Scan';
  const sh = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  sh.clear();
  sh.appendRow([
  'First Unsubscribe Link (click)', // now in col A
  'Run',                            // col B, checkbox
  'Date','From','Subject','Thread ID','Message ID',
  'List-Unsubscribe (header)',
  'In-body Unsubscribe Links (all)'
  ]);

  // Tip: narrow to likely newsletters:
  // const query = `in:inbox newer_than:${DAYS_BACK}d (category:promotions OR category:updates)`;
 const query = `in:inbox newer_than:${daysBack}d`;;

  let start = 0, processed = 0;
  const startTime = Date.now();
  const rows = [];

  while (processed < MAX_THREADS) {
    const threads = GmailApp.search(query, start, BATCH_SIZE);
    if (threads.length === 0) break;

    threads.forEach(thread => {
      const msg = thread.getMessages().pop(); // latest in thread

      // Headers (RFC 2369 / 8058)
      const listUnsub = safeHeader_(msg, 'List-Unsubscribe');
      const listUnsubPost = safeHeader_(msg, 'List-Unsubscribe-Post');
      const headerUnsub = [listUnsub, listUnsubPost].filter(Boolean).join(' | ');

      // Body
      const bodyUrls   = extractUnsubLinksFromBody_(msg); // URLs/mailto containing unsubscribe-ish words
      const anchorUrls = extractUnsubAnchors_(msg);       // <a>…Unsubscribe…</a> hrefs (even if URL lacks word)
      const allBodyArr = Array.from(new Set([...bodyUrls, ...anchorUrls]));
      const allBodyStr = allBodyArr.join('\n');           // keep ALL (reference)
      const firstUrl   = allBodyArr[0] || '';             // clickable target

      // Keep ONLY if a clear unsubscribe path exists
      if (!headerUnsub && allBodyArr.length === 0) return;

      rows.push([
        firstUrl,        // col A
        false,            // checkbox in col B
        formatDate_(msg.getDate()),
        msg.getFrom(),
        msg.getSubject() || '',
        thread.getId(),
        msg.getId(),
        headerUnsub,
        allBodyStr
      ]);
    });

    processed += threads.length;
    start += BATCH_SIZE;

    // write periodically and respect runtime guard
    if (rows.length >= 500 || Date.now() - startTime > RUNTIME_GUARD_MS) {
      writeRowsAndLink_(sh, rows);
      rows.length = 0;
      if (Date.now() - startTime > RUNTIME_GUARD_MS) break;
    }
  }

  if (rows.length) writeRowsAndLink_(sh, rows);

  // Make every newline-separated URL in column G clickable
  makeColGRichLinks_(sh);

  sh.autoResizeColumns(1, 9);
  SpreadsheetApp.flush();
}

/** Write rows and convert the last column (H) to a clickable "Open" link */
function writeRowsAndLink_(sh, rows) {
  const startRow = sh.getLastRow() + 1;
  sh.getRange(startRow, 1, rows.length, rows[0].length).setValues(rows);

  // Turn the last column (col 8) into rich "Open" links if URL present
  for (let i = 0; i < rows.length; i++) {
    const url = rows[i][0]; // index 0 = col A
    if (url) {
      const rich = SpreadsheetApp.newRichTextValue()
        .setText('Open')
        .setLinkUrl(url)
        .build();
      sh.getRange(startRow + i, 1).setRichTextValue(rich); // col A
    }
  }
  // Set checkbox in column B to TRUE
  const range = sh.getRange(startRow, 2, rows.length, 1); // col B
  range.insertCheckboxes();
  range.setValue(false);
}

/** Make each URL in column G a clickable link (RichText). */
function makeColGRichLinks_(sh) {
  const firstDataRow = 2;                 // header is row 1
  const lastRow = sh.getLastRow();
  if (lastRow < firstDataRow) return;

  const numRows = lastRow - firstDataRow + 1;
  const rng = sh.getRange(firstDataRow, 9, numRows, 1); // new: col I
  const values = rng.getValues();

  // Detect http(s) and mailto URLs anywhere in the cell
  const linkRe = /(https?:\/\/[^\s"'<>]+|mailto:[^\s"'<>]+)/g;

  const richValues = values.map(([cellText]) => {
    const text = (cellText ?? '').toString();
    const builder = SpreadsheetApp.newRichTextValue().setText(text);

    let m;
    while ((m = linkRe.exec(text)) !== null) {
      const url = m[0];
      builder.setLinkUrl(m.index, m.index + url.length, url);
    }
    return [builder.build()];  // always return RichTextValue
  });

  rng.setRichTextValues(richValues);
}

/** Safely fetch a header */
function safeHeader_(msg, name) {
  try {
    const v = msg.getHeader(name);
    return v ? String(v).trim() : '';
  } catch (_) { return ''; }
}

/** Finds URLs/mailto whose URL contains unsubscribe-ish words (HTML + plain) */
function extractUnsubLinksFromBody_(msg) {
  const links = new Set();
  try { collectLinks_(msg.getBody() || '', links); } catch (_) {}
  try { collectLinks_(msg.getPlainBody() || '', links); } catch (_) {}
  return Array.from(links).filter(l =>
    /unsubscribe|optout|opt-out|preference|preferences/i.test(l)
  );
}

/** Catches <a href="...">Unsubscribe</a> even if href lacks the word */
function extractUnsubAnchors_(msg) {
  let html = '';
  try { html = msg.getBody() || ''; } catch (_) { return []; }
  const out = new Set();
  const anchorRe = /<a\b[^>]*href=["']([^"']+)["'][^>]*>([\s\S]{0,200}?)<\/a>/gi;
  let m;
  while ((m = anchorRe.exec(html)) !== null) {
    const href = m[1];
    const text = m[2].replace(/<[^>]*>/g, ' ').trim();
    if (/unsubscribe/i.test(text)) out.add(href);
  }
  return Array.from(out);
}

/** Collect URLs + mailto from a string */
function collectLinks_(s, linksSet) {
  const urlRegex = /https?:\/\/[^\s"'<>]+/gi;
  let m;
  while ((m = urlRegex.exec(s)) !== null) linksSet.add(m[0]);
  const mailtoRegex = /mailto:[^\s"'<>]+/gi;
  while ((m = mailtoRegex.exec(s)) !== null) linksSet.add(m[0]);
}

/** Local time formatter */
function formatDate_(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}

function runChecked() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('Unsub Scan');
  const numRows = sh.getLastRow();
  if (numRows < 2) return;

  const runColumn = sh.getRange(2, 2, numRows - 1, 1).getValues(); // Column B (Run)
  const urlColumn = sh.getRange(2, 9, numRows - 1, 1).getValues(); // Column I (Unsubscribe URL)

  const urls = [];

  for (let i = 0; i < runColumn.length; i++) {
    const isChecked = runColumn[i][0];
    const url = urlColumn[i][0];
    if (isChecked && url && typeof url === 'string' && url.startsWith('http')) {
      urls.push(url.trim());
    }
  }

  if (urls.length === 0) {
    SpreadsheetApp.getUi().alert("No checked rows with valid links found.");
    return;
  }

  const html = HtmlService.createHtmlOutput(renderOpenLinks(urls))
    .setWidth(400)
    .setHeight(200);
  
  SpreadsheetApp.getUi().showModelessDialog(html, 'Opening Unsubscribe Links');
}

function renderOpenLinks(urls) {
  const linksHtml = urls.map((url, i) =>
    `<li><a href="${url}" target="_blank" rel="noopener">Link ${i + 1}</a></li>`).join("");

  return `
    <html>
      <head>
        <style>
          body { font-family: sans-serif; padding: 1em; }
          ul { padding-left: 1.2em; }
        </style>
      </head>
      <body>
        <p>Click the links below to unsubscribe:</p>
        <ul>
          ${linksHtml}
        </ul>
        <p><small>Tip: Hold ⌘ (Mac) or Ctrl (Windows) while clicking to open in new tabs.</small></p>
      </body>
    </html>
  `;
}

function promptAndRunScan() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Scan Inbox',
    'How many days back should we scan? (Default is 1)',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() === ui.Button.CANCEL) return;

  const daysStr = response.getResponseText().trim();
  const days = parseInt(daysStr, 10);
  const validDays = isNaN(days) ? 1 : Math.max(days, 1); // default to 1 if invalid

  runScan(validDays);
}
