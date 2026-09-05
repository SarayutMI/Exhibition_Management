/**
 * Google Apps Script backend for แบบบันทึกจำนวนผู้เข้าชมกิจกรรม.
 *
 * Setup:
 * 1. Create a Google Sheet (or open an existing one).
 * 2. Extensions > Apps Script, paste this whole file in as Code.gs.
 * 3. Deploy > New deployment > type "Web app".
 *    - Execute as: Me
 *    - Who has access: Anyone (or "Anyone with Google account" if you want to lock it down)
 * 4. Copy the /exec URL it gives you.
 *    - Paste it into SHEET_WEBAPP_URL in index.html to enable "บันทึกลง Sheet".
 *    - Paste it into WEBAPP_URL in dashboard.html to enable the dashboard.
 * 5. Re-run "Deploy > Manage deployments > Edit > New version" any time you edit this file,
 *    the /exec URL stays the same across versions.
 */

const SHEET_NAME = "Data";

// Fields summed/aggregated for the dashboard. Must match <input id="..."> in index.html.
const NUMERIC_FIELDS = [
  "walkin_grand_total",
  "group_grand_total",
  "exhibition_grand_total",
  "inspire_rooms_total",
  "innovation_rooms_total",
  "external_rooms_total",
  "summary_activity_total",
  "summary_AllDay_participants",
  "pos_child_th",
  "pos_adult_th",
  "pos_child_intl",
  "pos_adult_intl",
];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  return sheet;
}

function doPost(e) {
  const data = JSON.parse(e.postData.contents);
  const sheet = getSheet_();

  let header = [];
  if (sheet.getLastRow() === 0) {
    header = ["timestamp", ...Object.keys(data)];
    sheet.appendRow(header);
  } else {
    header = sheet
      .getRange(1, 1, 1, sheet.getLastColumn())
      .getValues()[0];
    // append any new field the form started sending that isn't a column yet
    const missing = Object.keys(data).filter((k) => header.indexOf(k) === -1);
    if (missing.length) {
      sheet
        .getRange(1, header.length + 1, 1, missing.length)
        .setValues([missing]);
      header = header.concat(missing);
    }
  }

  const row = header.map((key) =>
    key === "timestamp" ? new Date() : (data[key] !== undefined ? data[key] : ""),
  );
  sheet.appendRow(row);

  return ContentService.createTextOutput(
    JSON.stringify({ ok: true }),
  ).setMimeType(ContentService.MimeType.JSON);
}

function readAllRows_() {
  const sheet = getSheet_();
  if (sheet.getLastRow() < 2) return { header: [], rows: [] };
  const values = sheet
    .getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn())
    .getValues();
  const header = values.shift();
  return { header, rows: values };
}

function rowToRecord_(header, row) {
  const rec = {};
  header.forEach((key, i) => {
    rec[key] = row[i];
  });
  return rec;
}

function toDateKey_(record) {
  // visitDate comes from <input type="date"> as "YYYY-MM-DD" string, but the
  // Sheet may also store it as a real Date if Sheets auto-converted it.
  const v = record.visitDate;
  if (!v) return null;
  const d = v instanceof Date ? v : new Date(v);
  if (isNaN(d.getTime())) return null;
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, "0");
  const day = String(d.getDate()).padStart(2, "0");
  return { date: `${y}-${m}-${day}`, month: `${y}-${m}`, year: `${y}` };
}

function emptyTotals_() {
  const t = {};
  NUMERIC_FIELDS.forEach((f) => (t[f] = 0));
  t.records = 0;
  return t;
}

function addTotals_(target, record) {
  NUMERIC_FIELDS.forEach((f) => {
    target[f] += Number(record[f]) || 0;
  });
  target.records += 1;
}

function doGet(e) {
  const { header, rows } = readAllRows_();
  const records = rows
    .map((row) => rowToRecord_(header, row))
    .filter((r) => r.visitDate);

  const daily = {};
  const monthly = {};
  const yearly = {};
  const grand = emptyTotals_();

  records.forEach((record) => {
    const keys = toDateKey_(record);
    if (!keys) return;

    if (!daily[keys.date]) daily[keys.date] = emptyTotals_();
    if (!monthly[keys.month]) monthly[keys.month] = emptyTotals_();
    if (!yearly[keys.year]) yearly[keys.year] = emptyTotals_();

    addTotals_(daily[keys.date], record);
    addTotals_(monthly[keys.month], record);
    addTotals_(yearly[keys.year], record);
    addTotals_(grand, record);
  });

  const toSortedArray = (obj, keyName) =>
    Object.keys(obj)
      .sort()
      .map((k) => Object.assign({ [keyName]: k }, obj[k]));

  const dailyArr = toSortedArray(daily, "date");
  let maxDay = null;
  let minDay = null;
  dailyArr.forEach((d) => {
    const total = d.summary_AllDay_participants || 0;
    if (!maxDay || total > maxDay.summary_AllDay_participants) maxDay = d;
    if (!minDay || total < minDay.summary_AllDay_participants) minDay = d;
  });

  const result = {
    daily: dailyArr,
    monthly: toSortedArray(monthly, "month"),
    yearly: toSortedArray(yearly, "year"),
    summary: {
      totalRecords: records.length,
      dateFrom: dailyArr.length ? dailyArr[0].date : null,
      dateTo: dailyArr.length ? dailyArr[dailyArr.length - 1].date : null,
      grand: grand,
      avgVisitorsPerDay: dailyArr.length
        ? Math.round(grand.summary_AllDay_participants / dailyArr.length)
        : 0,
      maxDay: maxDay,
      minDay: minDay,
    },
  };

  const callback = e && e.parameter && e.parameter.callback;
  const json = JSON.stringify(result);
  const output = callback ? `${callback}(${json})` : json;

  return ContentService.createTextOutput(output).setMimeType(
    callback ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON,
  );
}
