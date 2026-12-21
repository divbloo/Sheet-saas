import test from "node:test";
import assert from "node:assert/strict";

import { DISPLAY_COLUMN_ORDER, fitColumnsThroughCode, getDisplayColumnRange, getMergeColumnBounds, getCellClipboardText, getSheetTableWidth } from "./gridLayout.js";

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

test("source fields precede the main group and code stays between the confirmations", () => {
  assert.deepEqual(DISPLAY_COLUMN_ORDER.slice(0, 6), [0, 1, 15, 16, 17, 2]);
  assert.deepEqual(DISPLAY_COLUMN_ORDER.slice(-4), [11, 12, 13, 14]);
  assert.deepEqual([...DISPLAY_COLUMN_ORDER].sort((a, b) => a - b), Array.from({ length: 18 }, (_, index) => index));
  assert.deepEqual(getDisplayColumnRange(16, 2), [16, 17, 2]);
});

test("merges cannot cross reordered boundaries but can include code again", () => {
  assert.deepEqual(getMergeColumnBounds(17, 15), { colStart: 15, colEnd: 17 });
  assert.equal(getMergeColumnBounds(1, 2), null);
  assert.deepEqual(getMergeColumnBounds(11, 13), { colStart: 11, colEnd: 13 });
  assert.deepEqual(getMergeColumnBounds(14, 12), { colStart: 12, colEnd: 14 });
  assert.deepEqual(getMergeColumnBounds(12, 12), { colStart: 12, colEnd: 12 });
});

const preferredWidths = [300, 300, 220, 220, 180, 220, 180, 82, 64, 64, 165, 92, 120, 92, 220, 125, 100, 125];

test("desktop view fits every column through code without changing fixed offer and code widths", () => {
  for (const viewport of [1260, 1350, 1420, 1900]) {
    const widths = fitColumnsThroughCode(preferredWidths, viewport);
    const throughCode = DISPLAY_COLUMN_ORDER.slice(0, DISPLAY_COLUMN_ORDER.indexOf(12) + 1);
    assert.ok(getSheetTableWidth(throughCode.map((column) => widths[column])) <= viewport);
    assert.equal(widths[16], 100);
    assert.equal(widths[12], 120);
    assert.equal(widths[13], preferredWidths[13]);
    assert.equal(widths[14], preferredWidths[14]);
  }
});

test("narrow or zoomed-in views retain readable minimum widths and scroll instead of clipping", () => {
  const widths = fitColumnsThroughCode(preferredWidths, 780);
  assert.equal(widths[16], 100);
  assert.equal(widths[12], 120);
  assert.ok(widths[0] >= 100);
  assert.ok(widths[2] >= 70);
  assert.ok(getSheetTableWidth(DISPLAY_COLUMN_ORDER.map((column) => widths[column])) > 780);
});

test("large screens retain the preferred widths", () => {
  assert.deepEqual(fitColumnsThroughCode(preferredWidths, 4000), preferredWidths);
});
