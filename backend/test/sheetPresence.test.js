const assert = require("node:assert/strict");
const test = require("node:test");
const { createSheetPresence } = require("../utils/sheetPresence");

test("an account appears once and stays online until its final connection leaves", () => {
  const presence = createSheetPresence();
  const firstTab = { socketId: "socket-1", userId: "account-1" };
  const secondDevice = { socketId: "socket-2", userId: "account-1" };

  presence.join("sheet-a", firstTab);
  presence.join("sheet-a", secondDevice);
  assert.deepEqual(presence.list("sheet-a").map((user) => user.userId), ["account-1"]);

  assert.equal(presence.leave("sheet-a", firstTab.socketId), true);
  assert.deepEqual(presence.list("sheet-a"), [secondDevice]);

  assert.equal(presence.leave("sheet-a", secondDevice.socketId), true);
  assert.deepEqual(presence.list("sheet-a"), []);
  assert.equal(presence.leave("sheet-a", secondDevice.socketId), false);
});

test("presence is isolated by sheet and accounts with matching names stay distinct", () => {
  const presence = createSheetPresence();
  const first = { socketId: "socket-1", userId: "account-1", username: "Alex" };
  const second = { socketId: "socket-2", userId: "account-2", username: "Alex" };
  const otherSheet = { socketId: "socket-3", userId: "account-1", username: "Alex" };

  presence.join("sheet-a", first);
  presence.join("sheet-a", first);
  presence.join("sheet-a", second);
  presence.join("sheet-b", otherSheet);
  presence.leave("sheet-a", first.socketId);

  assert.deepEqual(presence.list("sheet-a"), [second]);
  assert.deepEqual(presence.list("sheet-b"), [otherSheet]);
});
