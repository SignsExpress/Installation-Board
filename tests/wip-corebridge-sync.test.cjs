const test = require("node:test");
const assert = require("node:assert/strict");

const {
  isCoreBridgeWipStatus,
  normalizeCoreBridgeWipOrder,
  pickCoreBridgeWipStatus
} = require("../server/index.js");

test("recognises WIP statuses from nested CoreBridge custom fields", () => {
  const record = {
    ID: "order-1",
    FormattedNumber: "ORD-12029",
    EnumOrderOrderStatus: { Name: "Open" },
    CustomFields: { WIPStatus: "Pre-WIP" },
    Company: { DisplayName: "Example customer" }
  };

  assert.equal(pickCoreBridgeWipStatus(record, "Open"), "Pre-WIP");
  assert.equal(normalizeCoreBridgeWipOrder(record).orderStatus, "Pre-WIP");
});

test("recognises direct WIP fields but rejects ordinary open statuses", () => {
  assert.equal(pickCoreBridgeWipStatus({ SE_Status: "WIP" }, "Open"), "WIP");
  assert.equal(isCoreBridgeWipStatus("Pre WIP"), true);
  assert.equal(isCoreBridgeWipStatus("Open"), false);
  assert.equal(pickCoreBridgeWipStatus({ Status: "Open" }, "Open"), "");
});
