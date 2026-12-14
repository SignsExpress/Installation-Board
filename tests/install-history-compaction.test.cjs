const assert = require("node:assert/strict");
const test = require("node:test");

const { compactHistoricalInstallJob } = require("../server/index.js");

test("keeps recent installation data intact", () => {
  const source = {
    id: "recent-job",
    date: "2026-12-01",
    customerName: "Recent customer",
    photos: [{ id: "photo-1", storageName: "recent.jpg" }],
    ramsDocuments: [{ id: "rams-1", questions: { access: "ladder" } }]
  };

  const result = compactHistoricalInstallJob(source, "2026-11-13", "2026-12-14T10:00:00.000Z");

  assert.equal(result.changed, false);
  assert.equal(result.job.photos.length, 1);
  assert.deepEqual(result.job.ramsDocuments[0].questions, { access: "ladder" });
});

test("compacts old linked data and retains visible history markers", () => {
  const source = {
    id: "old-job",
    date: "2026-10-01",
    orderReference: "ORD-100",
    customerName: "Historic customer",
    description: "Historic install",
    archivedPhotoCount: 1,
    photos: [
      { id: "photo-1", storageName: "old-1.jpg" },
      { id: "photo-2", storageName: "old-2.jpg" }
    ],
    ramsDocuments: [{
      id: "rams-1",
      reference: "RAMS-100",
      pdfStorageName: "rams-100.pdf",
      questions: { access: "ladder" },
      cardOrder: ["access"],
      edits: { access: "amended" },
      viewPayload: { customerName: "Historic customer" }
    }]
  };

  const result = compactHistoricalInstallJob(source, "2026-11-13", "2026-12-14T10:00:00.000Z");

  assert.equal(result.changed, true);
  assert.equal(result.job.orderReference, "ORD-100");
  assert.equal(result.job.customerName, "Historic customer");
  assert.equal(result.job.description, "Historic install");
  assert.equal(result.job.photos.length, 0);
  assert.equal(result.job.archivedPhotoCount, 3);
  assert.deepEqual(result.photoStorageNames, ["old-1.jpg", "old-2.jpg"]);
  assert.equal(result.job.ramsDocuments[0].reference, "RAMS-100");
  assert.equal(result.job.ramsDocuments[0].pdfStorageName, "rams-100.pdf");
  assert.deepEqual(result.job.ramsDocuments[0].questions, {});
  assert.deepEqual(result.job.ramsDocuments[0].cardOrder, []);
  assert.deepEqual(result.job.ramsDocuments[0].edits, {});
  assert.deepEqual(result.job.ramsDocuments[0].viewPayload, {});
  assert.equal(result.job.ramsDocuments[0].detailsArchivedAt, "2026-12-14T10:00:00.000Z");
});

test("does not repeatedly count photos after a job has been compacted", () => {
  const source = {
    id: "old-job",
    date: "2026-10-01",
    customerName: "Historic customer",
    archivedPhotoCount: 2,
    photos: [],
    ramsDocuments: [{ id: "rams-1", detailsArchivedAt: "2026-12-01T10:00:00.000Z" }]
  };

  const result = compactHistoricalInstallJob(source, "2026-11-13", "2026-12-14T10:00:00.000Z");

  assert.equal(result.changed, false);
  assert.equal(result.job.archivedPhotoCount, 2);
});
