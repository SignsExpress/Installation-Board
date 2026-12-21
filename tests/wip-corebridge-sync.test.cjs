const test = require("node:test");
const assert = require("node:assert/strict");

const {
  COREBRIDGE_INVOICED_STATUS_IDS,
  findCoreBridgeInvoiceRecordDate,
  findCoreBridgeInvoicedDate,
  getCoreBridgeInvoicePreTaxTotal,
  getCoreBridgeWipStatusFromId,
  isCoreBridgeWipStatus,
  normalizeCoreBridgeWipOrder,
  pickCoreBridgeOrderStatusId,
  pickCoreBridgeOrderStatusResponse,
  pickCoreBridgeWipStatus
} = require("../server/index.js");

test("includes invoiced, past-due and closed CoreBridge statuses in the monthly total", () => {
  assert.deepEqual(COREBRIDGE_INVOICED_STATUS_IDS, [25, 26, 27]);
});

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

test("recognises every status included by the CoreBridge WIP by Order report", () => {
  for (const status of ["Pre-WIP", "WIP", "Built", "Invoicing"]) {
    assert.equal(isCoreBridgeWipStatus(status), true);
  }
  assert.equal(pickCoreBridgeOrderStatusResponse({ Status: { Name: "WIP" } }), "WIP");
  assert.equal(pickCoreBridgeOrderStatusResponse({ Name: "Invoicing" }), "Invoicing");
  assert.equal(isCoreBridgeWipStatus("Closed"), false);
});

test("reads the numeric CoreBridge order status used by the statusid filter", () => {
  assert.equal(pickCoreBridgeOrderStatusId({ OrderStatusID: 2 }), 2);
  assert.equal(pickCoreBridgeOrderStatusId({ EnumOrderOrderStatus: { ID: 4, Name: "WIP" } }), 4);
  assert.equal(pickCoreBridgeOrderStatusId({ Status: "WIP" }), null);
});

test("maps CoreBridge's fixed production status IDs", () => {
  assert.equal(getCoreBridgeWipStatusFromId(21), "Pre-WIP");
  assert.equal(getCoreBridgeWipStatusFromId(22), "WIP");
  assert.equal(getCoreBridgeWipStatusFromId(23), "Built");
  assert.equal(getCoreBridgeWipStatusFromId(24), "Invoicing");
  assert.equal(getCoreBridgeWipStatusFromId(25), "");
});

test("maps the CoreBridge pre-tax order value onto WIP cards", () => {
  const card = normalizeCoreBridgeWipOrder({
    ID: 123,
    FormattedNumber: "ORD-12696",
    OrderStatusID: 22,
    PricePreTax: 1842.75
  });
  assert.equal(card.preTaxTotal, 1842.75);
});

test("maps nested CoreBridge company names onto WIP cards", () => {
  const card = normalizeCoreBridgeWipOrder({
    ID: 12355,
    FormattedNumber: "ORD-12355",
    OrderStatusID: 22,
    Company: { CompanyName: "Fazila Foods Ltd" }
  });
  assert.equal(card.company, "Fazila Foods Ltd");
});

test("finds an invoiced date in CoreBridge status history", () => {
  assert.equal(
    findCoreBridgeInvoicedDate({
      OrderStatusLog: [
        { OrderStatusID: 24, OrderStatusStartDT: "2026-12-01T09:00:00Z" },
        { OrderStatusID: 25, OrderStatusStartDT: "2026-12-12T14:30:00Z" }
      ]
    }),
    "2026-12-12T14:30:00.000Z"
  );
});

test("finds the direct invoiced key date on a closed CoreBridge order", () => {
  assert.equal(
    findCoreBridgeInvoicedDate({
      OrderStatusID: 27,
      KeyDates: { InvoicedDT: "2026-12-16T11:45:00Z" }
    }),
    "2026-12-16T11:45:00.000Z"
  );
});

test("finds the invoiced date in CoreBridge's actual key-date array shape", () => {
  assert.equal(
    findCoreBridgeInvoicedDate({
      OrderStatusID: 27,
      Dates: [
        { KeyDateType: "Built", KeyDT: "2026-12-02T11:20:46.5Z" },
        { KeyDateType: "Invoiced", KeyDT: "2026-12-02T11:20:46.51Z" },
        { KeyDateType: "Closed", KeyDT: "2026-12-21T09:17:58.95Z" }
      ]
    }),
    "2026-12-02T11:20:46.510Z"
  );
});

test("reads invoice date and pre-tax value from CoreBridge invoice records", () => {
  const invoice = {
    ID: 91,
    InvoiceDate: "2026-12-14T10:15:00Z",
    PricePreTax: 1234.56,
    PriceTotal: 1481.47
  };
  assert.equal(findCoreBridgeInvoiceRecordDate(invoice), "2026-12-14T10:15:00.000Z");
  assert.equal(getCoreBridgeInvoicePreTaxTotal(invoice), 1234.56);
});
