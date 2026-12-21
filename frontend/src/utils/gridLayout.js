// Display order only. Cell indexes are part of the stored sheet format.
export const DISPLAY_COLUMN_ORDER = Object.freeze([
  0, 1, 15, 16, 17, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14,
]);

// Compact widths in storage order; keep both identifiers at their fixed widths.
const MIN_WIDTHS_THROUGH_CODE = {
  0: 100, 1: 110, 2: 70, 3: 70, 4: 74, 5: 70, 6: 70,
  7: 50, 8: 44, 9: 44, 10: 62, 11: 64, 12: 120,
  15: 84, 16: 100, 17: 82,
};

export const fitColumnsThroughCode = (preferredWidths, viewportWidth) => {
  const widths = [...preferredWidths];
  if (viewportWidth <= 0) return widths;

  const columns = DISPLAY_COLUMN_ORDER.slice(0, DISPLAY_COLUMN_ORDER.indexOf(12) + 1);
  const minimums = columns.map((column) => Math.min(widths[column], MIN_WIDTHS_THROUGH_CODE[column]));
  const minimumTotal = getSheetTableWidth(minimums);
  const preferredTotal = getSheetTableWidth(columns.map((column) => widths[column]));
  // Leave a few pixels for the table borders at fractional zoom levels.
  const budget = Math.max(minimumTotal, Math.floor(viewportWidth) - 3);
  if (preferredTotal <= budget) return widths;

  const fraction = (budget - minimumTotal) / (preferredTotal - minimumTotal);
  columns.forEach((column, index) => {
    widths[column] = minimums[index] + Math.floor((widths[column] - minimums[index]) * fraction);
  });
  return widths;
};

export const getDisplayColumnRange = (first, last) => {
  const start = DISPLAY_COLUMN_ORDER.indexOf(first);
  const end = DISPLAY_COLUMN_ORDER.indexOf(last);
  if (start < 0 || end < 0) return [];
  return DISPLAY_COLUMN_ORDER.slice(Math.min(start, end), Math.max(start, end) + 1);
};

export const getMergeColumnBounds = (first, last) => {
  const columns = getDisplayColumnRange(first, last);
  if (!columns.length) return null;
  if (columns.some((column, index) => column !== columns[0] + index)) return null;
  return { colStart: columns[0], colEnd: columns.at(-1) };
};

export const getSheetTableWidth = (columnWidths = [], rowHeaderWidth = 42) => (
  rowHeaderWidth + columnWidths.reduce((total, width) => total + Math.max(0, Number(width) || 0), 0)
);

export const getCellClipboardText = (cell = {}) => (
  String((cell?.formula || cell?.value) ?? "")
);
