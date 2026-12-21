const {
  CAIRO_TIMEZONE,
  FIRST_CONFIRMATION_COLUMN_INDEX,
  TAX_ITEM_CODE_COLUMN_INDEX,
  TAX_ITEM_NAME_COLUMN_INDEX,
} = require("../config/sheetConstants");
const { SOURCE_COLUMN, OFFER_COLUMN, SECTOR_COLUMN, CRM_SOURCES, PROJECT_SOURCE, normalizeSectorValue } = require("./sourceColumns");

const fields = {
  [TAX_ITEM_NAME_COLUMN_INDEX]: "item",
  [FIRST_CONFIRMATION_COLUMN_INDEX]: "confirmation",
  [TAX_ITEM_CODE_COLUMN_INDEX]: "code",
  [SOURCE_COLUMN]: "source",
  [OFFER_COLUMN]: "offer",
  [SECTOR_COLUMN]: "sector",
};
const ACTIVITY_COLUMNS = Object.keys(fields).map(Number);
const ACTIVITY_RESET_ADDRESS = "ITEM_ACTIVITY_RESET";
const cairoDay = new Intl.DateTimeFormat("en-CA", {
  timeZone: CAIRO_TIMEZONE, year: "numeric", month: "2-digit", day: "2-digit",
});

const parseDay = (value) => {
  if (typeof value !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return null;
  const day = new Date(value + "T00:00:00Z");
  return Number.isFinite(day.getTime()) && day.toISOString().slice(0, 10) === value ? day : null;
};

const startOfCairoDay = (day) => {
  const target = day.toISOString().slice(0, 10);
  let low = day.getTime() - 86400000;
  let high = day.getTime() + 86400000;
  // Find the first instant of the date, including the DST jump at midnight.
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    const parts = Object.fromEntries(cairoDay.formatToParts(middle).map(({ type, value }) => [type, value]));
    const localDay = [parts.year.padStart(4, "0"), parts.month, parts.day].join("-");
    if (localDay < target) low = middle + 1;
    else high = middle;
  }
  return new Date(low);
};

const getReportPeriod = (from, to) => {
  const start = parseDay(from);
  const last = parseDay(to);
  if (!start || !last || start > last) return null;
  last.setUTCDate(last.getUTCDate() + 1);
  return { start: startOfCairoDay(start), end: startOfCairoDay(last) };
};

// The database supplies the latest change per field as of the end of the period.
const buildActivityRows = (changes, start) => {
  const rows = new Map();
  const active = new Set();
  for (const change of changes) {
    const { rowIndex, colIndex, createdAt } = change;
    if (!rows.has(rowIndex)) rows.set(rowIndex, { rowIndex, item: null, confirmation: null, code: null });
    rows.get(rowIndex)[fields[colIndex]] = change;
    if (colIndex < SOURCE_COLUMN && createdAt >= start) active.add(rowIndex);
  }
  return [...active].sort((a, b) => a - b).map((rowIndex) => {
    const row = rows.get(rowIndex);
    const source = String(row.source?.newValue ?? "");
    return {
      ...row,
      source,
      offer: CRM_SOURCES.includes(source) ? String(row.offer?.newValue ?? "") : "",
      sector: source === PROJECT_SOURCE ? normalizeSectorValue(String(row.sector?.newValue ?? "")) : "",
    };
  });
};

module.exports = { ACTIVITY_COLUMNS, ACTIVITY_RESET_ADDRESS, getReportPeriod, buildActivityRows };
