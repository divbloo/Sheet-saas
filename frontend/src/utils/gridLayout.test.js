import test from "node:test";
import assert from "node:assert/strict";

import { DISPLAY_COLUMN_ORDER, getDisplayColumnRange, getMergeColumnBounds, getCellClipboardText, getSheetTableWidth } from "./gridLayout.js";

test("sheet width preserves every configured column instead of shrinking with viewport zoom", () => {
  assert.equal(getSheetTableWidth([300, 220, 150]), 712);
});

test("copying a code preserves its complete text and leading zeros", () => {
  assert.equal(
    getCellClipboardText({ value: "00012345678901234567890", formula: "" }),
    "00012345678901234567890"
  );
  assert.equal(getCellClipboardText({ value: 0, formula: "" }), "0");
});

test("source fields precede the main group and the code is the rightmost pinned column", () => {
  assert.deepEqual(DISPLAY_COLUMN_ORDER.slice(0, 6), [0, 1, 15, 16, 17, 2]);
  assert.equal(DISPLAY_COLUMN_ORDER.at(-1), 12);
  assert.deepEqual([...DISPLAY_COLUMN_ORDER].sort((a, b) => a - b), Array.from({ length: 18 }, (_, index) => index));
  assert.deepEqual(getDisplayColumnRange(16, 2), [16, 17, 2]);
});

test("merges cannot cross reordered column boundaries or include the frozen code with other columns", () => {
  assert.deepEqual(getMergeColumnBounds(17, 15), { colStart: 15, colEnd: 17 });
  assert.equal(getMergeColumnBounds(1, 2), null);
  assert.equal(getMergeColumnBounds(11, 13), null);
  assert.equal(getMergeColumnBounds(14, 12), null);
  assert.deepEqual(getMergeColumnBounds(12, 12), { colStart: 12, colEnd: 12 });
});
