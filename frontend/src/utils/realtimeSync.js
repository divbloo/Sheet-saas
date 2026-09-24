export const getSheetReconnectPlan = (sheetId, wasDisconnected) => ({
  sheetId: sheetId || null,
  shouldJoin: Boolean(sheetId),
  shouldResync: Boolean(sheetId && wasDisconnected),
});

export const getLoadedRowRanges = (rows = [], maxRangeSize = 100) => {
  const rangeSize = Math.max(1, Number(maxRangeSize) || 1);
  const ranges = [];
  let rangeStart = null;

  const closeRange = (end) => {
    if (rangeStart === null) return;
    ranges.push({ start: rangeStart, end });
    rangeStart = null;
  };

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    if (!Array.isArray(rows[rowIndex])) {
      closeRange(rowIndex);
      continue;
    }

    if (rangeStart === null) rangeStart = rowIndex;
    if (rowIndex - rangeStart + 1 >= rangeSize) closeRange(rowIndex + 1);
  }

  closeRange(rows.length);
  return ranges;
};

export const mergeRefreshedRowChunks = (
  currentRows = [],
  chunks = [],
  isDraftedCell = () => false
) => {
  const nextRows = [...currentRows];

  chunks.forEach(({ start, rows }) => {
    rows.forEach((serverRow, offset) => {
      const rowIndex = start + offset;
      const currentRow = currentRows[rowIndex] || [];
      const nextRow = [...serverRow];

      currentRow.forEach((cell, colIndex) => {
        if (isDraftedCell(rowIndex, colIndex)) nextRow[colIndex] = cell;
      });

      nextRows[rowIndex] = nextRow;
    });
  });

  return nextRows;
};
