const assert = require("node:assert/strict");
const test = require("node:test");
const { getReportPeriod, buildActivityRows } = require("../utils/itemActivity");
const { normalizeRowCells, compactRowCells, compactStoredRowCells } = require("../utils/sheetRows");
const { validateSourceEdits } = require("../utils/sourceColumns");

test("source restricts edits to the matching field and accepts literal offer text", () => {
  const crm = [{ colIndex: 15, value: "CRM B" }];
  const project = [{ colIndex: 15, value: "PROJECT" }];
  const offer = { colIndex: 16, value: "=0012/7" };
  const location = { colIndex: 17, value: "aquatics" };

  assert.equal(validateSourceEdits([], [...crm, offer]), null);
  assert.equal(validateSourceEdits([], [...project, location]), null);
  assert.match(validateSourceEdits([], [...crm, location]), /when the source is PROJECT/);
  assert.match(validateSourceEdits([], [...project, offer]), /when the source is CRM/);
  assert.match(validateSourceEdits([], [offer]), /when the source is CRM/);
  assert.match(validateSourceEdits([], [...project, { ...location, value: "Other" }]), /STP or aquatics/);
});

test("Source alone survives compact storage without shifting existing columns", () => {
  const cells = Array(18).fill("");
  cells[12] = "0123";
  cells[15] = "PROJECT";
  for (const compact of [compactRowCells, compactStoredRowCells]) {
    const restored = normalizeRowCells(compact(cells));
    assert.equal(restored[12].value, "0123");
    assert.equal(restored[15].value, "PROJECT");
  }
});

test("groups require a valid source and its matching detail before selection", () => {
  const group = { colIndex: 2, value: "Main group" };
  const crm = { colIndex: 15, value: "CRM A" };
  const project = { colIndex: 15, value: "PROJECT" };
  const offer = { colIndex: 16, value: "0003" };
  const sector = { colIndex: 17, value: "STP" };
  assert.match(validateSourceEdits([], [group]), /Source/);
  assert.match(validateSourceEdits([], [group, crm]), /Source/);
  assert.match(validateSourceEdits([], [group, crm, { ...offer, value: "  " }]), /Source/);
  assert.match(validateSourceEdits([], [group, project]), /Source/);
  assert.equal(validateSourceEdits([], [group, crm, offer]), null);
  assert.equal(validateSourceEdits([], [group, project, sector]), null);
  const oldRow = normalizeRowCells([]);
  oldRow[15].value = "PROJECT";
  oldRow[16].value = "0003";
  assert.match(validateSourceEdits(oldRow, [{ colIndex: 6, value: "Detail" }]), /Source/);
  assert.equal(validateSourceEdits(oldRow, [{ ...group, value: "" }]), null);
});

test("only admins and owners can select groups without completing source details", () => {
  const group = { colIndex: 2, value: "Main group" };
  assert.equal(validateSourceEdits([], [group], "admin"), null);
  assert.equal(validateSourceEdits([], [group], "owner"), null);
  assert.match(validateSourceEdits([], [group], "editor"), /Source/);
  assert.match(validateSourceEdits([], [group], "viewer"), /Source/);
  assert.match(validateSourceEdits([], [{ colIndex: 17, value: "SCTP" }], "admin"), /when the source is PROJECT/);
  assert.match(validateSourceEdits([], [{ colIndex: 15, value: "invalid" }], "owner"), /Select CRM A/);
});

test("legacy SCTP and STP both satisfy the project prerequisite while reports show STP", () => {
  const project = { colIndex: 15, value: "PROJECT" };
  const group = { colIndex: 2, value: "Main group" };
  assert.equal(validateSourceEdits([], [project, { colIndex: 17, value: "STP" }, group], "editor"), null);
  assert.equal(validateSourceEdits([], [project, { colIndex: 17, value: "SCTP" }, group], "editor"), null);
  const now = new Date("2026-04-23T10:00Z");
  const changes = [project, { colIndex: 17, value: "SCTP" }, { colIndex: 0, value: "Item" }].map(({ colIndex, value }) => ({
    rowIndex: 1, colIndex, newValue: value, createdAt: now,
  }));
  assert.equal(buildActivityRows(changes, now)[0].sector, "STP");
});

test("the last Cairo day is included and invalid calendar dates are rejected", () => {
  const period = getReportPeriod("2026-04-24", "2026-04-24");
  assert.equal(period.start.toISOString(), "2026-04-23T22:00:00.000Z");
  assert.equal(period.end.toISOString(), "2026-04-24T21:00:00.000Z");
  assert.equal(getReportPeriod("2026-02-30", "2026-03-01"), null);
});

test("a code event brings prior item and confirmation attribution into the report", () => {
  const item = { rowIndex: 1, colIndex: 0, newValue: "Pump", userEmail: "item@example.com", createdAt: new Date("2026-04-22T10:00Z") };
  const confirmation = { ...item, colIndex: 11, newValue: "Approved", userEmail: "review@example.com" };
  const code = { ...item, colIndex: 12, newValue: "0010", userEmail: "code@example.com", createdAt: new Date("2026-04-23T10:00Z") };
  const [row] = buildActivityRows([item, confirmation, code], code.createdAt);
  assert.deepEqual(row, { rowIndex: 1, item, confirmation, code, source: "", offer: "", sector: "" });
});

test("the report shows the active Source details and preserves offer identifiers as text", () => {
  const start = new Date("2026-04-23T00:00Z");
  const previous = new Date("2026-04-22T10:00Z");
  const changes = [
    { rowIndex: 1, colIndex: 15, newValue: "CRM B", createdAt: previous },
    { rowIndex: 1, colIndex: 16, newValue: "0007 / 02", createdAt: previous },
    { rowIndex: 1, colIndex: 17, newValue: "SCTP", createdAt: previous },
    { rowIndex: 1, colIndex: 12, newValue: "CAB-01", createdAt: start },
    { rowIndex: 2, colIndex: 15, newValue: "PROJECT", createdAt: start },
    { rowIndex: 2, colIndex: 16, newValue: "0004", createdAt: previous },
    { rowIndex: 2, colIndex: 17, newValue: "aquatics", createdAt: start },
    { rowIndex: 2, colIndex: 11, newValue: "Approved", createdAt: start },
    { rowIndex: 3, colIndex: 15, newValue: "CRM A", createdAt: start },
  ];

  const sourceDetails = buildActivityRows(changes, start).map(({ source, offer, sector }) => [source, offer, sector]);
  assert.deepEqual(sourceDetails, [["CRM B", "0007 / 02", ""], ["PROJECT", "", "aquatics"]]);
});
