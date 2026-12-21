// Display order only. Cell indexes are part of the stored sheet format.
export const DISPLAY_COLUMN_ORDER = Object.freeze([
  0, 1, 15, 16, 17, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 14, 12,
]);

export const getDisplayColumnRange = (first, last) => {
  const start = DISPLAY_COLUMN_ORDER.indexOf(first);
  const end = DISPLAY_COLUMN_ORDER.indexOf(last);
  if (start < 0 || end < 0) return [];
  return DISPLAY_COLUMN_ORDER.slice(Math.min(start, end), Math.max(start, end) + 1);
};

export const getMergeColumnBounds = (first, last) => {
  const columns = getDisplayColumnRange(first, last);
  if (!columns.length || (columns.length > 1 && columns.includes(12))) return null;
  if (columns.some((column, index) => column !== columns[0] + index)) return null;
  return { colStart: columns[0], colEnd: columns.at(-1) };
};

export const getSheetTableWidth = (columnWidths = [], rowHeaderWidth = 42) => (
  rowHeaderWidth + columnWidths.reduce((total, width) => total + Math.max(0, Number(width) || 0), 0)
);

export const getCellClipboardText = (cell = {}) => (
  String((cell?.formula || cell?.value) ?? "")
);
