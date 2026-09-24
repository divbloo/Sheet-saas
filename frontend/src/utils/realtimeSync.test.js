import assert from "node:assert/strict";
import test from "node:test";

import {
  getLoadedRowRanges,
  getSheetReconnectPlan,
  mergeRefreshedRowChunks,
} from "./realtimeSync.js";

test("getSheetReconnectPlan requests a row resync after reconnecting to an active sheet", () => {
  assert.deepEqual(getSheetReconnectPlan("sheet-1", true), {
    sheetId: "sheet-1",
    shouldJoin: true,
    shouldResync: true,
  });
  assert.equal(getSheetReconnectPlan("sheet-1", false).shouldResync, false);
  assert.equal(getSheetReconnectPlan(null, true).shouldJoin, false);
});

test("getLoadedRowRanges groups only loaded sparse rows and splits large ranges", () => {
  const rows = [];
  rows[0] = [];
  rows[1] = [];
  rows[4] = [];
  rows[5] = [];
  rows[6] = [];

  assert.deepEqual(getLoadedRowRanges(rows, 2), [
    { start: 0, end: 2 },
    { start: 4, end: 6 },
    { start: 6, end: 7 },
  ]);
});

test("mergeRefreshedRowChunks keeps local draft cells while refreshing the rest", () => {
  const currentRows = [
    [{ value: "old-0" }, { value: "old-1" }],
    [{ value: "local draft" }, { value: "old-3" }],
  ];
  const chunks = [{
    start: 0,
    rows: [
      [{ value: "server-0" }, { value: "server-1" }],
      [{ value: "server-2" }, { value: "server-3" }],
    ],
  }];

  const merged = mergeRefreshedRowChunks(
    currentRows,
    chunks,
    (rowIndex, colIndex) => rowIndex === 1 && colIndex === 0
  );

  assert.equal(merged[0][0].value, "server-0");
  assert.equal(merged[1][0].value, "local draft");
  assert.equal(merged[1][1].value, "server-3");
  assert.notEqual(merged, currentRows);
  assert.notEqual(merged[1], currentRows[1]);
});
