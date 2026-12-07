/**
 * Saturday shuttle counts from "Form Responses 1".
 * Reads the responses once, counts bookings per time slot for one date,
 * and writes each summary in a single call.
 */

const ss = SpreadsheetApp.getActiveSpreadsheet();
const RESPONSES = ss.getSheetByName("Form Responses 1");

// Column letters on the form sheet (date column, time column)
const ROUND_TRIP = ["C", "D"];
const ONE_WAY    = ["E", "F"];
const PICKUP     = ["I", "J"];

const DROPOFF_SLOTS = ["(10:00 AM)", "16:00PM (4:00 PM)", "19:00PM (7:00 PM)"];
const PICKUP_SLOTS  = ["(11:30 AM)", "17:30PM (5:30 PM)", "20:30PM (8:30 PM)"];

function main() {
  run("Saturday, January 21, 2023");
}

function run(date) {
  const lastRow = RESPONSES.getLastRow();
  if (lastRow < 2) return; // no responses yet

  const lastCol = Math.max(...[ROUND_TRIP, ONE_WAY, PICKUP].flat().map(colIndex)) + 1;
  const rows = RESPONSES.getRange(2, 1, lastRow - 1, lastCol).getValues();

  const roundTrip = countSlots(rows, date, ROUND_TRIP, DROPOFF_SLOTS);
  const oneWay    = countSlots(rows, date, ONE_WAY, DROPOFF_SLOTS);
  const pickup    = countSlots(rows, date, PICKUP, PICKUP_SLOTS);

  const dropoffTotal = roundTrip.map((n, i) => n + oneWay[i]);

  writeCounts("Saturday(time)", dropoffTotal);   // all drop-offs to school
  writeCounts("oneway-time-sat", oneWay);        // one-way drop-offs only
  writeCounts("Saturday(Pickup)", pickup);

  Logger.log(`${date}  drop-off: ${dropoffTotal}  one-way: ${oneWay}  pickup: ${pickup}`);
}

/** Counts rows whose date cell matches `date`, grouped by time slot. */
function countSlots(rows, date, [dateCol, timeCol], slots) {
  const d = colIndex(dateCol);
  const t = colIndex(timeCol);
  const counts = slots.map(() => 0);

  for (const row of rows) {
    if (String(row[d]).trim() !== date) continue;
    const i = slots.indexOf(String(row[t]).trim());
    if (i > -1) counts[i]++;
  }
  return counts;
}

/** Writes counts down column B starting at B2. */
function writeCounts(sheetName, counts) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error(`Sheet not found: ${sheetName}`);
  sheet.getRange(2, 2, counts.length, 1).setValues(counts.map(c => [c]));
}

/** "A" -> 0, "J" -> 9 */
function colIndex(letter) {
  return letter.toUpperCase().charCodeAt(0) - 65;
}