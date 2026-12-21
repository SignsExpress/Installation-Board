const express = require("express");
const { createGosRouter } = require("./gos/router.cjs");
const { createStaffHistoryRouter } = require("./staff-history");
const { createStaffEventsRouter } = require("./staff-events");
const cors = require("cors");
const compression = require("compression");
const webPush = require("web-push");
const nodemailer = require("nodemailer");
const fs = require("node:fs");
const fsp = require("node:fs/promises");
const path = require("node:path");
const crypto = require("node:crypto");
const zlib = require("node:zlib");
const { snapshotFile, writeTextFileAtomically, writeJsonFileAtomically } = require("./backup-store");
const {
  bootstrapPasswordsFromEnv,
  createUser,
  deleteUser,
  ensureUsersFile,
  readUsersStore,
  sanitizeUser,
  setUserPasswordById,
  updateUserAttendanceProfile,
  updateUserPermissions,
  updateUserProfile,
  verifyPassword
} = require("./auth-store");

const PORT = Number(process.env.PORT || 3030);
const HOST = process.env.HOST || "0.0.0.0";
const DEV_FRONTEND_PORT = Number(process.env.DEV_FRONTEND_PORT || 5173);
const DIST_DIR = path.join(__dirname, "..", "dist");
const DEFAULT_DATA_FILE = path.join(__dirname, "..", "data", "jobs.json");
const DEFAULT_INSTALLERS_FILE = path.join(__dirname, "..", "data", "installers-live.json");
const DEFAULT_REQUESTS_FILE = path.join(__dirname, "..", "data", "requests.json");
const DEFAULT_HOLIDAY_SEED_FILE = path.join(__dirname, "..", "data", "holiday-seed.json");
const DEFAULT_SOCIAL_TONE_FILE = path.join(__dirname, "..", "data", "social-tone-matt-rutlidge.xlsx");
const LEGACY_INSTALLER_DIRECTORY = "/var/data/sx-installer-directory";
const LEGACY_INSTALLERS_FILE = path.join(LEGACY_INSTALLER_DIRECTORY, "installers.json");
const LEGACY_REQUESTS_FILE = path.join(LEGACY_INSTALLER_DIRECTORY, "requests.json");
const PUBLIC_DIR = path.join(__dirname, "..", "public");
const TIME_ZONE = "Europe/London";
const streamClients = new Set();
const DEFAULT_COREBRIDGE_BASE_URL = "https://corebridgev3.azure-api.net";
const DEFAULT_COREBRIDGE_ORDER_PATH = "/core/api/order";
const DEFAULT_COREBRIDGE_ESTIMATE_PATH = "/core/api/estimate";
const DEFAULT_COREBRIDGE_INVOICE_PATH = "/core/api/invoice";
const DEFAULT_COREBRIDGE_MATERIAL_PATH = "/core/api/material";
const COREBRIDGE_WIP_STATUS_BY_ID = new Map([
  [21, "Pre-WIP"],
  [22, "WIP"],
  [23, "Built"],
  [24, "Invoicing"]
]);
const COREBRIDGE_INVOICED_STATUS_IDS = Object.freeze([25, 26, 27]);
const coreBridgeLineItemCategoryCache = new Map();
const coreBridgeMonthlyInvoiceCache = new Map();
const coreBridgeMonthlyInvoiceRequests = new Map();
const SESSION_COOKIE_NAME = "installation_board_session";
const SESSION_TTL_MS = 1000 * 60 * 60 * 24 * 30;
const sessions = new Map();
const TIMEMOTO_WEBHOOK_TOKEN = String(process.env.TIMEMOTO_WEBHOOK_TOKEN || "").trim();
const PUSH_VAPID_SUBJECT = String(process.env.PUSH_VAPID_SUBJECT || "mailto:portal@sxpreston.com").trim();
const PUSH_VAPID_PUBLIC_KEY_ENV = String(process.env.PUSH_VAPID_PUBLIC_KEY || "").trim();
const PUSH_VAPID_PRIVATE_KEY_ENV = String(process.env.PUSH_VAPID_PRIVATE_KEY || "").trim();
let cachedPushKeys = null;
let coreBridgeFetchQueue = Promise.resolve();
let coreBridgeRequestTimes = [];
let coreBridgeBlockedUntil = 0;
let coreBridgeWipSnapshotCache = null;
let coreBridgeWipRefreshPromise = null;
const CREDIT_APPLICATION_TO = "accounts.preston@signs-express.co.uk";
const CREDIT_APPLICATION_CC = [
  "matt.rutlidge@signs-express.co.uk",
  "tom.van-boyd@signs-express.co.uk"
];

const weekdayFormatter = new Intl.DateTimeFormat("en-GB", { weekday: "short", timeZone: TIME_ZONE });
const longDateFormatter = new Intl.DateTimeFormat("en-GB", {
  weekday: "long",
  day: "numeric",
  month: "long",
  year: "numeric",
  timeZone: TIME_ZONE
});
const monthFormatter = new Intl.DateTimeFormat("en-GB", { month: "long", year: "numeric", timeZone: TIME_ZONE });
const dayFormatter = new Intl.DateTimeFormat("en-CA", {
  year: "numeric",
  month: "2-digit",
  day: "2-digit",
  timeZone: TIME_ZONE
});
const HOLIDAY_STAFF = [
  { code: "MR", name: "Matt Rutlidge", person: "Matt R", birthDate: "" },
  { code: "DD", name: "Dawn Dewhurst", person: "Dawn D", birthDate: "" },
  { code: "TVB", name: "Tom Van-Boyd", person: "Tom V-B", birthDate: "" },
  { code: "AH", name: "Amber Hardman", person: "Amber H", birthDate: "" },
  { code: "ED", name: "Eddy D'Antonio", person: "Eddy D'A", birthDate: "" },
  { code: "PM", name: "Paul Morris", person: "Paul M", birthDate: "" },
  { code: "KW", name: "Kyle Wright", person: "Kyle W", birthDate: "" },
  { code: "MC", name: "Matt Carroll", person: "Matt C", birthDate: "" },
  { code: "KC", name: "Keilan Curtis", person: "Keilan C", birthDate: "" }
];
const HOLIDAY_RESET_VERSION = 1;
const IGLOO_TEMPLATE_UPLOAD_LIMIT_BYTES = 10 * 1024 * 1024;
const IGLOO_IMAGE_UPLOAD_LIMIT_BYTES = 10 * 1024 * 1024;
const IGLOO_CUSTOMER_PASSWORD = String(process.env.IGLOO_CUSTOMER_PASSWORD || "SX123");
const IGLOO_CUSTOMER_COOKIE_NAME = "igloo_customer_access";
const IGLOO_CUSTOMER_COOKIE_VALUE = crypto.createHash("sha256").update("igloo:" + IGLOO_CUSTOMER_PASSWORD).digest("hex");
const SCOUTS_CUSTOMER_USERNAME = String(process.env.SCOUTS_CUSTOMER_USERNAME || "Scouts");
const SCOUTS_CUSTOMER_PASSWORD = String(process.env.SCOUTS_CUSTOMER_PASSWORD || "Signs01x");
const SCOUTS_CUSTOMER_COOKIE_NAME = "scouts_customer_access";
const SCOUTS_CUSTOMER_COOKIE_VALUE = crypto.createHash("sha256").update(`scouts:${SCOUTS_CUSTOMER_USERNAME}:${SCOUTS_CUSTOMER_PASSWORD}`).digest("hex");
const SCOUTS_ORDER_TO = String(process.env.SCOUTS_ORDER_TO || CREDIT_APPLICATION_TO).trim();
const SCOUTS_SIGN_PRODUCTS = [
  { id: "landscape-600x400", title: "Landscape Sign", width: 600, height: 400, unitPrice: 25, code: "GE-46STACK-SIGN-C-P" },
  { id: "landscape-800x600", title: "Landscape Sign", width: 800, height: 600, unitPrice: 30, code: "GE-86STACK-SIGN-C-P" },
  { id: "landscape-1200x800", title: "Landscape Sign", width: 1200, height: 800, unitPrice: 50, code: "GE-128STACK-SIGN-C-P" },
  { id: "portrait-600x800", title: "Portrait Sign", width: 600, height: 800, unitPrice: 30, code: "GE-68STACK-SIGN-C-P" }
];
const SCOUTS_CUSTOM_PRODUCT_ID = "custom";
const INSTALL_HISTORY_RETENTION_DAYS = Math.max(7, Number(process.env.INSTALL_HISTORY_RETENTION_DAYS) || 31);
const DEFAULT_SCOUTS_DELIVERY_RATES = [
  { id: "small", label: "Up to 1.00m²", maxArea: 1, costPrice: 8, sellPrice: 21 },
  { id: "medium", label: "Over 1.00m² to 1.20m²", maxArea: 1.2, costPrice: 17, sellPrice: 30 },
  { id: "large", label: "Over 1.20m²", maxArea: null, costPrice: 75, sellPrice: 95 }
];
const DEFAULT_SCOUTS_PRODUCT_INFO = {
  material: "3mm Dibond",
  finish: "Full-colour outdoor print",
  leadTime: "Dispatch in 5 working days",
  priceNote: "Exclude VAT"
};

function getScoutsCustomUnitPrice(width, height) {
  const areaSquareMetres = (width * height) / 1000000;
  return Math.round(Math.max(25, 10 + areaSquareMetres * (125 / 3)) * 100) / 100;
}
const IGLOO_COOLER_FAMILIES = [
  ["Playmate", ["Playmate Mini (4 qt)", "Little Playmate (7 qt)", "Playmate Elite (16 qt)", "KoolTunes (16 qt Bluetooth Speaker)"]],
  ["Legacy", ["Legacy 20", "Legacy 54"]],
  ["Gripper", ["Gripper 10"]],
  ["BMX", ["BMX 25", "BMX 52", "BMX 72"]],
  ["IMX", ["IMX 24", "IMX 70"]],
  ["Latitude", ["Latitude 30", "Latitude 52", "Latitude 62 Roller", "Latitude 90 Roller"]],
  ["MaxCold", ["MaxCold 70", "MaxCold 100", "MaxCold 150", "MaxCold 165"]],
  ["Marine Ultra", ["Marine Ultra 30", "Marine Ultra 54", "Marine Ultra 70"]],
  ["Trailmate", ["Trailmate 25", "Trailmate 50", "Trailmate 52 Roller", "Trailmate Journey (70 qt)", "Trailmate Marine"]],
  ["Party Bar", ["Party Bar 125"]],
  ["Electric (ICF Compressor)", ["ICF18", "ICF32", "ICF40", "ICF60", "ICF80DZ"]],
  ["Beverage Coolers", ["Half Gallon Jug", "1 Gallon Jug", "2 Gallon Jug", "3 Gallon Beverage Cooler", "5 Gallon Beverage Cooler", "10 Gallon Beverage Cooler"]]
];
let boardStoreWriteQueue = Promise.resolve();
let boardStoreCorruptionError = null;
let socialPostQueueProcessing = false;
let socialPostQueueInterval = null;
let memoryMonitorInterval = null;
let coreBridgeSyncInterval = null;
let coreBridgeSyncRunning = false;
let coreBridgeRecentOrdersCache = { orders: [], updatedAt: "", lastSyncType: "" };
let lastHighMemoryLogAt = 0;
let lastMemorySnapshot = null;
let boardStoreCache = null;
let boardStoreReadPromise = null;
let iglooUpdateQueue = Promise.resolve();

function bytesToMegabytes(bytes = 0) {
  return Math.round((Number(bytes) || 0) / 1024 / 1024);
}

function getFileSizeMegabytes(filePath) {
  try {
    return fs.existsSync(filePath) ? bytesToMegabytes(fs.statSync(filePath).size) : 0;
  } catch (error) {
    return 0;
  }
}

function getMemoryDiagnostics() {
  const usage = process.memoryUsage();
  const diagnostics = {
    rssMb: bytesToMegabytes(usage.rss),
    heapUsedMb: bytesToMegabytes(usage.heapUsed),
    heapTotalMb: bytesToMegabytes(usage.heapTotal),
    externalMb: bytesToMegabytes(usage.external),
    arrayBuffersMb: bytesToMegabytes(usage.arrayBuffers),
    uptimeSeconds: Math.round(process.uptime()),
    dataFileMb: getFileSizeMegabytes(getDataFile()),
    activeSseClients: streamClients.size,
    activeSessions: sessions.size,
    socialPostQueueProcessing
  };
  lastMemorySnapshot = { ...diagnostics, capturedAt: new Date().toISOString() };
  return diagnostics;
}

function logMemoryDiagnostics(label, extra = {}, force = false) {
  const diagnostics = getMemoryDiagnostics();
  const now = Date.now();
  const shouldLog = force || diagnostics.rssMb >= 700 || diagnostics.heapUsedMb >= 450 || now - lastHighMemoryLogAt > 10 * 60 * 1000;
  if (!shouldLog) return diagnostics;
  lastHighMemoryLogAt = now;
  console.log(`[memory] ${label}`, JSON.stringify({ ...diagnostics, ...extra }));
  return diagnostics;
}

function ensureMemoryMonitor() {
  if (memoryMonitorInterval) return;
  logMemoryDiagnostics("startup", {}, true);
  memoryMonitorInterval = setInterval(() => {
    logMemoryDiagnostics("heartbeat");
  }, 60000);
  if (typeof memoryMonitorInterval.unref === "function") {
    memoryMonitorInterval.unref();
  }
}
const MATERIAL_REQUEST_CATEGORIES = [
  {
    id: "consumables",
    label: "Consumables",
    description: "Rags, blades, cleaners and everyday shop items.",
    imagePath: "/materials/consumables.jpg"
  },
  {
    id: "epson-surecolor",
    label: "Epson Surecolor SC-R5000",
    description: "Resin print materials and matched production choices.",
    imagePath: "/materials/epson-surecolor-sc-r5000.jpg"
  },
  {
    id: "hp-latex",
    label: "HP Latex 365",
    description: "Latex roll media and print-ready stock.",
    imagePath: "/materials/hp-latex-365.jpg"
  },
  {
    id: "fixings",
    label: "Fixings",
    description: "Stand-offs, screws, tapes and mounting hardware.",
    imagePath: "/materials/fixings.jpg"
  },
  {
    id: "flatbed-uv",
    label: "Mimaki JFX200-2513 EX Flatbed UV",
    description: "Flatbed-ready boards, inks and specialist stock.",
    imagePath: "/materials/mimaki-jfx200-2513-ex-flatbed-uv.jpg"
  },
  {
    id: "pos",
    label: "POS",
    description: "Display pockets, holders and point-of-sale parts.",
    imagePath: "/materials/pos.jpg"
  },
  {
    id: "sheet-media",
    label: "Sheet Media",
    description: "Foamex, ACM, acrylic and sheet stock.",
    imagePath: "/materials/sheet-media.jpg"
  },
  {
    id: "roll-media",
    label: "Roll Media",
    description: "Printable rolls, laminates and speciality films.",
    imagePath: "/materials/roll-media.jpg"
  }
];
const MATERIAL_REQUEST_CATEGORY_IDS = new Set(MATERIAL_REQUEST_CATEGORIES.map((category) => category.id));

const DEFAULT_MUSTANG_SPEC = {
  title: "1968 Ford Mustang Coupe",
  details: [
    { id: "built", label: "Built", value: "22 February 1968" },
    { id: "colour", label: "Colour", value: "Highland Green Metallic" },
    { id: "engine", label: "Engine", value: "Ford 302 Windsor V8" },
    { id: "transmission", label: "Transmission", value: "4-Speed Manual" },
    { id: "induction", label: "Induction", value: "Edelbrock Performer Intake & Carburettor" },
    { id: "ignition", label: "Ignition", value: "Electronic Ignition Conversion" },
    { id: "cooling", label: "Cooling", value: "Aluminium Radiator" },
    { id: "chassis-bracing", label: "Chassis Bracing", value: "Export Brace & Monte Carlo Bar" },
    { id: "power", label: "Power", value: "Estimated 240-280 bhp" },
    { id: "torque", label: "Torque", value: "Estimated 290-320 lb-ft" },
    { id: "fuel", label: "Fuel", value: "Shell V-Power" },
    { id: "dash", label: "Dash", value: "Dakota Digital VFD3-68M (being fitted)" },
    { id: "audio", label: "Audio", value: "Bluetooth Radio Conversion (being fitted)" },
    { id: "lighting", label: "Lighting", value: "Sequential LED Tail Lights (being fitted)" }
  ],
  history: [
    "Originally a T-Code six-cylinder car.",
    "Converted to a 302 Windsor V8 at some point in its life.",
    "Historic restoration carried out with some welding repairs to floors and bodywork.",
    "Currently undergoing a reliability and usability refresh rather than a full concours restoration."
  ].join("\n\n"),
  categories: ["Engine", "Transmission", "Electrical", "Cooling", "Interior", "Lighting", "Body & Hardware"],
  stages: ["Wishlist", "Ordered", "Dispatched", "Arrived", "Installation in Progress", "Installed"],
  parts: [
    { part: "Rear Main Seal", partNumber: "Fel-Pro BS30136", supplier: "Belcher Engineering", eta: "Jun 2026", category: "Engine", stage: "Arrived", highlight: true, url: "" },
    { part: "Sump Pan Gasket Set", partNumber: "Fel-Pro OS13260C", supplier: "Belcher Engineering", eta: "Jun 2026", category: "Engine", stage: "Arrived", highlight: false, url: "" },
    { part: "Clutch Kit", partNumber: "07014", supplier: "Belcher Engineering", eta: "Jun 2026", category: "Transmission", stage: "Arrived", highlight: true, url: "" },
    { part: "Clutch Fork", partNumber: "Scott Drake C8OZ-7515-A", supplier: "Top Speed Automotive", eta: "Jun 2026", category: "Transmission", stage: "Ordered", highlight: false, url: "" },
    { part: "Indicator Relay", partNumber: "EP35 Electronic", supplier: "eBay", eta: "Jun 2026", category: "Electrical", stage: "Arrived", highlight: false, url: "" },
    { part: "Oil Filter", partNumber: "FL1A", supplier: "Belcher Engineering", eta: "Jun 2026", category: "Engine", stage: "Arrived", highlight: false, url: "" },
    { part: "Spark Plugs x8", partNumber: "R83TS", supplier: "Belcher Engineering", eta: "Jun 2026", category: "Engine", stage: "Arrived", highlight: false, url: "" },
    { part: "Engine Oil (5 Quart / 4.73L)", partNumber: "SAE 10W-30 Hot Rod & Classic 10679", supplier: "Belcher Engineering", eta: "Jun 2026", category: "Engine", stage: "Arrived", highlight: true, url: "" },
    { part: "Dakota Digital Dash (Teal)", partNumber: "VFD3-68M", supplier: "Dakota Digital", eta: "Jun 2026", category: "Interior", stage: "Installation in Progress", highlight: true, url: "" },
    { part: "Upper Radiator Hose", partNumber: "OEM Style 390/428", supplier: "Essex Mustang", eta: "Jun 2026", category: "Cooling", stage: "Arrived", highlight: false, url: "" },
    { part: "Lower Radiator Hose", partNumber: "OEM Style 390/428", supplier: "Essex Mustang", eta: "Jun 2026", category: "Cooling", stage: "Arrived", highlight: false, url: "" },
    { part: "Emergency Brake Handle Assembly", partNumber: "C8ZZ-2780-A Style", supplier: "Essex Mustang", eta: "Jun 2026", category: "Interior", stage: "Ordered", highlight: false, url: "" },
    { part: "Bluetooth Radio", partNumber: "USA-740", supplier: "CJ Pony Parts", eta: "Jun 2026", category: "Interior", stage: "Ordered", highlight: true, url: "" },
    { part: "Dual Voice Coil Dash Speaker", partNumber: "67-68 Mustang", supplier: "CJ Pony Parts", eta: "Jun 2026", category: "Interior", stage: "Ordered", highlight: false, url: "" },
    { part: "Door Latch Screw Set", partNumber: "356782-S", supplier: "CJ Pony Parts", eta: "Jun 2026", category: "Body & Hardware", stage: "Ordered", highlight: false, url: "" },
    { part: "Interior LED Light Kit", partNumber: "67-68 Mustang", supplier: "CJ Pony Parts", eta: "Jun 2026", category: "Lighting", stage: "Ordered", highlight: false, url: "" },
    { part: "Sequential LED Tail Light Kit", partNumber: "Scott Drake 14680", supplier: "Kentucky Mustang", eta: "Jun 2026", category: "Lighting", stage: "Ordered", highlight: true, url: "" }
  ],
  photos: []
};

function sanitizeCoreBridgeSyncState(value) {
  const source = value && typeof value === "object" && !Array.isArray(value) ? value : {};
  const normalizeIso = (input) => {
    if (!input) return "";
    const date = new Date(String(input));
    return Number.isNaN(date.getTime()) ? "" : date.toISOString();
  };
  return {
    lastOrderModifiedDT: normalizeIso(source.lastOrderModifiedDT),
    lastFullResyncAt: normalizeIso(source.lastFullResyncAt),
    updatedAt: normalizeIso(source.updatedAt)
  };
}

function createEmptyBoardStore() {
  return {
    jobs: [],
    morningMeetingTalkingPoints: {},
    mustang: sanitizeMustangTracker(),
    igloo: sanitizeIglooTracker(),
    designBoard: {
      cards: [],
      settings: {
        signOffFollowUpHours: 48
      }
    },
    filteringBoard: {
      cards: []
    },
    wipBoard: {
      cards: [],
      placementMemory: {},
      detailMemory: { orders: {}, companies: {} },
      previousCards: [],
      completionReviewCards: [],
      removedOrderNumbers: [],
      updatedAt: ""
    },
    holidays: [],
    subcontractorEvents: [],
    holidayRequests: [],
    holidayAllowances: [],
    holidayEvents: [],
    notifications: [],
    pushSubscriptions: [],
    attendanceEntries: [],
    attendanceMonthNotes: [],
    attendanceWebhookEvents: [],
    mileageClaims: [],
    materialRequestCatalog: {},
    materialRequests: [],
    ramsLogic: null,
    proFormaTemplate: null,
    vehiclePricingSettings: null,
    socialPostToneVoices: [],
    socialPostDeletedToneVoiceIds: [],
    socialPostSuggestions: [],
    socialPostQueue: [],
    coreBridgeSync: sanitizeCoreBridgeSyncState(),
    holidayResetVersion: HOLIDAY_RESET_VERSION
  };
}

function getPushKeysFile() {
  return path.join(path.dirname(getDataFile()), "push-vapid.json");
}

function ensurePushKeysFile() {
  const file = getPushKeysFile();
  fs.mkdirSync(path.dirname(file), { recursive: true });
  if (PUSH_VAPID_PUBLIC_KEY_ENV && PUSH_VAPID_PRIVATE_KEY_ENV) {
    const payload = {
      publicKey: PUSH_VAPID_PUBLIC_KEY_ENV,
      privateKey: PUSH_VAPID_PRIVATE_KEY_ENV
    };
    if (!fs.existsSync(file)) {
      fs.writeFileSync(file, `${JSON.stringify(payload, null, 2)}\n`, "utf8");
    }
    return payload;
  }
  if (!fs.existsSync(file)) {
    const generated = webPush.generateVAPIDKeys();
    fs.writeFileSync(file, `${JSON.stringify(generated, null, 2)}\n`, "utf8");
    return generated;
  }
  try {
    const parsed = JSON.parse(fs.readFileSync(file, "utf8"));
    if (parsed?.publicKey && parsed?.privateKey) {
      return {
        publicKey: String(parsed.publicKey).trim(),
        privateKey: String(parsed.privateKey).trim()
      };
    }
  } catch (error) {
    console.error("Invalid push VAPID key file, regenerating.", error);
  }
  const generated = webPush.generateVAPIDKeys();
  fs.writeFileSync(file, `${JSON.stringify(generated, null, 2)}\n`, "utf8");
  return generated;
}

function getPushKeys() {
  if (!cachedPushKeys) {
    cachedPushKeys = ensurePushKeysFile();
    webPush.setVapidDetails(PUSH_VAPID_SUBJECT, cachedPushKeys.publicKey, cachedPushKeys.privateKey);
  }
  return cachedPushKeys;
}

function getDefaultProFormaTemplate() {
  return {
    version: 2,
    overlayOpacity: 0.34,
    referencePdfAsset: null,
    termsPdfAsset: null,
    accreditationAssets: [],
    sections: {
      title: { x: 11.5, y: 10, w: 58, h: 16 },
      logo: { x: 147, y: 10, w: 48, h: 26 },
      billing: { x: 12.5, y: 57, w: 78, h: 30 },
      company: { x: 128, y: 57, w: 66, h: 38 },
      metaLeft: { x: 12.5, y: 100, w: 84, h: 25 },
      metaRight: { x: 128, y: 100, w: 66, h: 13 },
      table: { x: 12.5, y: 124, w: 182, h: 86 },
      tableHeaderBand: { x: 12.5, y: 124, w: 182, h: 14 },
      tableHeaderNumber: { x: 12.5, y: 124, w: 14, h: 14 },
      tableHeaderTitle: { x: 26.5, y: 124, w: 74, h: 14 },
      tableHeaderQty: { x: 111, y: 124, w: 14, h: 14 },
      tableHeaderUnitPrice: { x: 127, y: 124, w: 25, h: 14 },
      tableHeaderLineTotal: { x: 156, y: 124, w: 38.5, h: 14 },
      tableNumber: { x: 14.5, y: 145, w: 8, h: 8 },
      tableTitle: { x: 28, y: 143.5, w: 72, h: 8 },
      tableQty: { x: 112.5, y: 143.5, w: 12, h: 8 },
      tableUnitPrice: { x: 133, y: 143.5, w: 20, h: 8 },
      tableLineTotal: { x: 173.5, y: 143.5, w: 18, h: 8 },
      tableDescription: { x: 28, y: 154.5, w: 146, h: 16 },
      bank: { x: 12.5, y: 218, w: 78, h: 27 },
      totals: { x: 140, y: 214, w: 55, h: 43 },
      approval: { x: 12.5, y: 251, w: 108, h: 11 },
      paymentTerms: { x: 12.5, y: 266, w: 112, h: 13 },
      accreditations: { x: 12.5, y: 281, w: 182, h: 11 },
      footerMeta: { x: 12.5, y: 292, w: 182, h: 4.5 }
    }
  };
}

function getProFormaAssetsDir() {
  return path.join(path.dirname(getDataFile()), "pro-forma-assets");
}

function ensureProFormaAssetsDir() {
  fs.mkdirSync(getProFormaAssetsDir(), { recursive: true });
}

function sanitizeProFormaSectionRect(value = {}, fallback = {}) {
  const numberOr = (next, safe) => {
    const numeric = Number(next);
    return Number.isFinite(numeric) ? numeric : safe;
  };
  return {
    x: Math.max(numberOr(value.x, fallback.x || 0), 0),
    y: Math.max(numberOr(value.y, fallback.y || 0), 0),
    w: Math.max(numberOr(value.w, fallback.w || 1), 1),
    h: Math.max(numberOr(value.h, fallback.h || 1), 1)
  };
}

function sanitizeStoredAssetRef(value) {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    return null;
  }
  const storedName = String(value.storedName || value.storageName || value.name || "").trim();
  if (!storedName) return null;
  return {
    storedName,
    originalName: String(value.originalName || value.fileName || "").trim() || storedName,
    contentType: String(value.contentType || "").trim() || "application/octet-stream"
  };
}

function sanitizeProFormaTemplate(template) {
  const defaults = getDefaultProFormaTemplate();
  const source = template && typeof template === "object" && !Array.isArray(template) ? template : {};
  const sections = source.sections && typeof source.sections === "object" && !Array.isArray(source.sections)
    ? source.sections
    : {};
  const sanitizedSections = Object.fromEntries(
    Object.entries(defaults.sections).map(([key, rect]) => [
      key,
      sanitizeProFormaSectionRect(sections[key], rect)
    ])
  );
  const headerBottom = sanitizedSections.tableHeaderBand.y + sanitizedSections.tableHeaderBand.h;
  const firstRowTop = Math.min(
    sanitizedSections.tableNumber.y,
    sanitizedSections.tableTitle.y,
    sanitizedSections.tableQty.y,
    sanitizedSections.tableUnitPrice.y,
    sanitizedSections.tableLineTotal.y
  );
  const suspiciousTableRowLayout = firstRowTop < headerBottom + 4;
  if (suspiciousTableRowLayout) {
    sanitizedSections.tableNumber = { ...sanitizedSections.tableNumber, ...defaults.sections.tableNumber };
    sanitizedSections.tableTitle = { ...sanitizedSections.tableTitle, ...defaults.sections.tableTitle };
    sanitizedSections.tableQty = { ...sanitizedSections.tableQty, ...defaults.sections.tableQty };
    sanitizedSections.tableUnitPrice = { ...sanitizedSections.tableUnitPrice, ...defaults.sections.tableUnitPrice };
    sanitizedSections.tableLineTotal = { ...sanitizedSections.tableLineTotal, ...defaults.sections.tableLineTotal };
    sanitizedSections.tableDescription = { ...sanitizedSections.tableDescription, ...defaults.sections.tableDescription };
  }
  return {
    version: Number(source.version || defaults.version),
    overlayOpacity: Math.min(Math.max(Number(source.overlayOpacity ?? defaults.overlayOpacity), 0), 1),
    referencePdfAsset: sanitizeStoredAssetRef(source.referencePdfAsset),
    termsPdfAsset: sanitizeStoredAssetRef(source.termsPdfAsset),
    accreditationAssets: Array.isArray(source.accreditationAssets)
      ? source.accreditationAssets.map((asset) => sanitizeStoredAssetRef(asset)).filter(Boolean)
      : [],
    sections: sanitizedSections
  };
}

function decodeDataUrl(value = "") {
  const match = String(value || "").match(/^data:([^;]+);base64,(.+)$/);
  if (!match) return null;
  try {
    return {
      contentType: match[1],
      buffer: Buffer.from(match[2], "base64")
    };
  } catch (error) {
    return null;
  }
}

function extensionForContentType(contentType = "") {
  switch (String(contentType).toLowerCase()) {
    case "application/pdf":
      return ".pdf";
    case "image/png":
      return ".png";
    case "image/jpeg":
      return ".jpg";
    case "image/svg+xml":
      return ".svg";
    case "image/webp":
      return ".webp";
    default:
      return "";
  }
}

function contentTypeForExtension(extension = "") {
  switch (String(extension).toLowerCase()) {
    case ".png":
      return "image/png";
    case ".jpg":
    case ".jpeg":
      return "image/jpeg";
    case ".svg":
      return "image/svg+xml";
    case ".webp":
      return "image/webp";
    default:
      return "";
  }
}

async function writeProFormaAssetUpload(asset, prefix) {
  if (!asset || typeof asset !== "object" || Array.isArray(asset)) {
    return null;
  }
  if (!asset.dataUrl) {
    return sanitizeStoredAssetRef(asset);
  }
  const decoded = decodeDataUrl(asset.dataUrl);
  if (!decoded) return null;
  ensureProFormaAssetsDir();
  const extension = extensionForContentType(decoded.contentType);
  const storedName = `${prefix}-${Date.now()}-${crypto.randomUUID()}${extension}`;
  const filePath = path.join(getProFormaAssetsDir(), storedName);
  await fsp.writeFile(filePath, decoded.buffer);
  return {
    storedName,
    originalName: String(asset.originalName || asset.fileName || storedName).trim() || storedName,
    contentType: decoded.contentType
  };
}

function getDataFile() {
  return process.env.DATA_FILE || DEFAULT_DATA_FILE;
}

function getScoutsOrdersFile() {
  return process.env.SCOUTS_ORDERS_FILE || path.join(path.dirname(getDataFile()), "scouts-orders.json");
}

function getScoutsPricingFile() {
  return process.env.SCOUTS_PRICING_FILE || path.join(path.dirname(getDataFile()), "scouts-pricing.json");
}

function sanitizeScoutsPricing(payload = {}) {
  const costPerSquareMetre = Math.max(0, Math.min(10000, Number(payload.costPerSquareMetre) || 0));
  const grossProfitMargin = Math.max(0, Math.min(95, Number(payload.grossProfitMargin) || 0));
  const customerNotes = sanitizeCreditApplicationMultiLine(payload.customerNotes, 2000);
  const suppliedProductInfo = payload.productInfo && typeof payload.productInfo === "object" ? payload.productInfo : {};
  const suppliedPriceNote = sanitizeCreditApplicationText(suppliedProductInfo.priceNote, 180);
  const productInfo = {
    material: sanitizeCreditApplicationText(suppliedProductInfo.material, 180) || DEFAULT_SCOUTS_PRODUCT_INFO.material,
    finish: sanitizeCreditApplicationText(suppliedProductInfo.finish, 180) || DEFAULT_SCOUTS_PRODUCT_INFO.finish,
    leadTime: sanitizeCreditApplicationText(suppliedProductInfo.leadTime, 180) || DEFAULT_SCOUTS_PRODUCT_INFO.leadTime,
    priceNote: !suppliedPriceNote || suppliedPriceNote === "Include VAT at 20%" ? DEFAULT_SCOUTS_PRODUCT_INFO.priceNote : suppliedPriceNote
  };
  const rawCcEmails = Array.isArray(payload.ccEmails) ? payload.ccEmails : String(payload.ccEmails || "").split(/[\n,;]+/);
  const ccEmails = [...new Set(rawCcEmails.map((email) => String(email || "").trim().toLowerCase()).filter(looksLikeEmail))].slice(0, 20);
  const suppliedRates = Array.isArray(payload.deliveryRates) ? payload.deliveryRates : [];
  const deliveryRates = DEFAULT_SCOUTS_DELIVERY_RATES.map((fallback) => {
    const supplied = suppliedRates.find((rate) => String(rate?.id || "") === fallback.id) || {};
    return {
      ...fallback,
      costPrice: Math.round(Math.max(0, Math.min(10000, Number(supplied.costPrice ?? fallback.costPrice) || 0)) * 100) / 100,
      sellPrice: Math.round(Math.max(0, Math.min(10000, Number(supplied.sellPrice ?? fallback.sellPrice) || 0)) * 100) / 100
    };
  });
  return {
    configured: Boolean(payload.configured) && costPerSquareMetre > 0,
    costPerSquareMetre: Math.round(costPerSquareMetre * 100) / 100,
    deliveryRates,
    grossProfitMargin: Math.round(grossProfitMargin * 100) / 100,
    customerNotes,
    productInfo,
    ccEmails,
    vatRate: 20,
    updatedAt: sanitizeCreditApplicationText(payload.updatedAt, 80)
  };
}

async function readScoutsPricing() {
  try {
    const raw = await fsp.readFile(getScoutsPricingFile(), "utf8");
    return sanitizeScoutsPricing(JSON.parse(raw));
  } catch (error) {
    if (error.code === "ENOENT") return sanitizeScoutsPricing();
    throw error;
  }
}

async function writeScoutsPricing(payload) {
  const file = getScoutsPricingFile();
  const pricing = sanitizeScoutsPricing({ ...payload, configured: true, updatedAt: new Date().toISOString() });
  await fsp.mkdir(path.dirname(file), { recursive: true });
  const temporaryFile = `${file}.${process.pid}.tmp`;
  await fsp.writeFile(temporaryFile, JSON.stringify(pricing, null, 2) + "\n", "utf8");
  await fsp.rename(temporaryFile, file);
  return pricing;
}

function getScoutsPublicPricing(settings) {
  if (!settings?.configured) {
    return {
      configured: false,
      vatRate: 20,
      customerNotes: "",
      productInfo: DEFAULT_SCOUTS_PRODUCT_INFO,
      deliveryRates: DEFAULT_SCOUTS_DELIVERY_RATES.map(({ id, label, maxArea, sellPrice }) => ({ id, label, maxArea, sellPrice })),
      products: SCOUTS_SIGN_PRODUCTS.map((product) => ({ ...product, sellPrice: product.unitPrice }))
    };
  }
  const marginMultiplier = 1 / (1 - settings.grossProfitMargin / 100);
  const sellFromCost = (cost) => Math.round(cost * marginMultiplier * 100) / 100;
  return {
    configured: true,
    vatRate: settings.vatRate,
    customerNotes: settings.customerNotes,
    productInfo: settings.productInfo,
    deliveryRates: settings.deliveryRates.map(({ id, label, maxArea, sellPrice }) => ({ id, label, maxArea, sellPrice })),
    products: SCOUTS_SIGN_PRODUCTS.map((product) => ({
      ...product,
      sellPrice: sellFromCost((product.width * product.height / 1000000) * settings.costPerSquareMetre)
    }))
  };
}

function getScoutsDeliverySellPrice(signs, publicPricing) {
  const largestPanelArea = (Array.isArray(signs) ? signs : []).reduce((largest, sign) => {
    const area = (Number(sign.width) || 0) * (Number(sign.height) || 0) / 1000000;
    return Math.max(largest, area);
  }, 0);
  const rates = Array.isArray(publicPricing?.deliveryRates) && publicPricing.deliveryRates.length
    ? publicPricing.deliveryRates
    : DEFAULT_SCOUTS_DELIVERY_RATES;
  const rate = rates.find((entry) => entry.maxArea === null || largestPanelArea <= Number(entry.maxArea)) || rates[rates.length - 1];
  return Math.round((Number(rate?.sellPrice) || 0) * 100) / 100;
}

function getScoutsCustomSellPrice(width, height, publicPricing) {
  if (!publicPricing?.configured) return getScoutsCustomUnitPrice(width, height);
  const reference = publicPricing.products.find((product) => product.id === SCOUTS_SIGN_PRODUCTS[0].id);
  const sellPerSquareMetre = reference.sellPrice / ((reference.width * reference.height) / 1000000);
  return Math.round((width * height / 1000000) * sellPerSquareMetre * 100) / 100;
}

function sanitizeScoutsSign(payload = {}, index = 0, publicPricing = getScoutsPublicPricing(), preservePrice = false) {
  const requestedProductId = sanitizeCreditApplicationText(payload.productId, 100);
  const custom = requestedProductId === SCOUTS_CUSTOM_PRODUCT_ID;
  const customWidth = Math.min(5000, Math.max(50, Math.round(Number(payload.width) || 0)));
  const customHeight = Math.min(5000, Math.max(50, Math.round(Number(payload.height) || 0)));
  const product = SCOUTS_SIGN_PRODUCTS.find((entry) => entry.id === requestedProductId)
    || SCOUTS_SIGN_PRODUCTS.find((entry) => entry.width === Number(payload.width) && entry.height === Number(payload.height))
    || SCOUTS_SIGN_PRODUCTS[0];
  const width = custom ? customWidth : product.width;
  const height = custom ? customHeight : product.height;
  const configuredProduct = publicPricing.products.find((entry) => entry.id === product.id);
  const calculatedUnitPrice = custom ? getScoutsCustomSellPrice(width, height, publicPricing) : (configuredProduct?.sellPrice ?? product.unitPrice);
  const unitPrice = preservePrice && Number.isFinite(Number(payload.unitPrice)) ? Number(payload.unitPrice) : calculatedUnitPrice;
  const quantity = Math.min(100, Math.max(1, Math.round(Number(payload.quantity) || 1)));
  return {
    id: sanitizeCreditApplicationText(payload.id, 100) || `sign-${index + 1}`,
    productId: custom ? SCOUTS_CUSTOM_PRODUCT_ID : product.id,
    title: custom ? "Custom Sign" : product.title,
    code: custom ? "CUSTOM" : product.code,
    groupName: sanitizeCreditApplicationText(payload.groupName, 180),
    width,
    height,
    quantity,
    unitPrice,
    lineTotal: Math.round(unitPrice * quantity * 100) / 100
  };
}

function sanitizeScoutsOrder(payload = {}, publicPricing = getScoutsPublicPricing(), preservePrices = false) {
  const signs = (Array.isArray(payload.signs) ? payload.signs : [])
    .map((entry, index) => sanitizeScoutsSign(entry, index, publicPricing, preservePrices))
    .filter((entry) => entry.groupName && entry.width >= 50 && entry.height >= 50);
  const collection = Boolean(payload.collection);
  const signsTotal = Math.round(signs.reduce((sum, sign) => sum + sign.lineTotal, 0) * 100) / 100;
  const deliveryFee = collection ? 0 : (preservePrices && Number.isFinite(Number(payload.deliveryFee)) ? Number(payload.deliveryFee) : getScoutsDeliverySellPrice(signs, publicPricing));
  const pricesIncludeVat = preservePrices ? payload.pricesIncludeVat !== false : false;
  const calculatedSubtotalExVat = Math.round((signsTotal + deliveryFee) * 100) / 100;
  const calculatedVatAmount = Math.round(calculatedSubtotalExVat * 0.2 * 100) / 100;
  const preservedTotal = preservePrices && Number.isFinite(Number(payload.total)) ? Number(payload.total) : null;
  const subtotalExVat = preservePrices && Number.isFinite(Number(payload.subtotalExVat))
    ? Number(payload.subtotalExVat)
    : (preservedTotal !== null && pricesIncludeVat ? Math.round((preservedTotal / 1.2) * 100) / 100 : calculatedSubtotalExVat);
  const vatAmount = preservePrices && Number.isFinite(Number(payload.vatAmount))
    ? Number(payload.vatAmount)
    : (preservedTotal !== null ? Math.round((preservedTotal - subtotalExVat) * 100) / 100 : calculatedVatAmount);
  const total = preservedTotal !== null ? preservedTotal : Math.round((subtotalExVat + vatAmount) * 100) / 100;
  return {
    id: sanitizeCreditApplicationText(payload.id, 100) || makeId(),
    fullName: sanitizeCreditApplicationText(payload.fullName, 180),
    mobile: sanitizeCreditApplicationText(payload.mobile, 80),
    email: sanitizeCreditApplicationText(payload.email, 180).toLowerCase(),
    groupName: sanitizeCreditApplicationText(payload.groupName, 180),
    address: sanitizeCreditApplicationMultiLine(payload.address, 1200),
    orderNotes: sanitizeCreditApplicationMultiLine(payload.orderNotes, 2000),
    collection,
    signs,
    signsTotal,
    deliveryFee,
    subtotalExVat,
    vatAmount,
    total,
    pricesIncludeVat,
    status: sanitizeCreditApplicationText(payload.status, 80) || "Awaiting payment link",
    emailSent: Boolean(payload.emailSent),
    submittedAt: sanitizeCreditApplicationText(payload.submittedAt, 80) || new Date().toISOString()
  };
}

async function readScoutsOrders() {
  const file = getScoutsOrdersFile();
  try {
    const raw = await fsp.readFile(file, "utf8");
    const parsed = JSON.parse(raw);
    return (Array.isArray(parsed) ? parsed : []).map((order) => sanitizeScoutsOrder(order, getScoutsPublicPricing(), true));
  } catch (error) {
    if (error.code === "ENOENT") return [];
    throw error;
  }
}

async function writeScoutsOrders(orders) {
  const file = getScoutsOrdersFile();
  await fsp.mkdir(path.dirname(file), { recursive: true });
  const nextOrders = (Array.isArray(orders) ? orders : []).map((order) => sanitizeScoutsOrder(order, getScoutsPublicPricing(), true));
  const temporaryFile = `${file}.${process.pid}.tmp`;
  await fsp.writeFile(temporaryFile, JSON.stringify(nextOrders, null, 2) + "\n", "utf8");
  await fsp.rename(temporaryFile, file);
  return nextOrders;
}

function buildScoutsSignArtworkSvg(sign, order) {
  const safeGroupName = escapeHtml(sign.groupName || order.groupName || "Scouts Group");
  const portrait = Number(sign.height) > Number(sign.width);
  const drawingWidth = portrait ? 600 : 900;
  const drawingHeight = Math.round(drawingWidth * Number(sign.height) / Number(sign.width));
  const logoWidth = portrait ? 210 : 180;
  const logoHeight = Math.round(logoWidth * 0.748);
  const logoX = Math.round((drawingWidth - logoWidth) / 2);
  const logoY = Math.round(drawingHeight * 0.07);
  const groupY = Math.round(drawingHeight * 0.35);
  const dividerY = Math.round(drawingHeight * 0.525);
  const sectionsY = Math.round(drawingHeight * 0.61);
  const footerY = Math.round(drawingHeight * 0.92);
  const fontSize = Math.max(24, Math.min(portrait ? 42 : 48, Math.round(drawingWidth / Math.max(9, safeGroupName.length * 0.62))));
  let logoData = "";
  try {
    logoData = fs.readFileSync(path.join(__dirname, "..", "public", "scouts", "scouts-logo-stack-white.png")).toString("base64");
  } catch (_error) {
    logoData = "";
  }
  const sections = [
    ["Beavers", "6-8"], ["Cubs", "8-10½"], ["Scouts", "10½-14"], ["Explorers", "14-18"], ["Network", "18-25"]
  ];
  const sectionWidth = drawingWidth / sections.length;
  return `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="${drawingWidth}" height="${drawingHeight}" viewBox="0 0 ${drawingWidth} ${drawingHeight}">
  <rect width="100%" height="100%" fill="#7413dc"/>
  ${logoData ? `<image href="data:image/png;base64,${logoData}" x="${logoX}" y="${logoY}" width="${logoWidth}" height="${logoHeight}" preserveAspectRatio="xMidYMid meet"/>` : ""}
  <text x="50%" y="${groupY}" text-anchor="middle" font-family="Nunito Sans, Arial, sans-serif" font-size="${fontSize}" font-weight="800" fill="#ffffff">${safeGroupName}</text>
  <line x1="10%" x2="90%" y1="${dividerY}" y2="${dividerY}" stroke="#ffffff" stroke-opacity="0.3" stroke-width="2"/>
  ${sections.map(([name, ages], index) => `<text x="${sectionWidth * index + sectionWidth / 2}" y="${sectionsY}" text-anchor="middle" font-family="Nunito Sans, Arial, sans-serif" font-size="${portrait ? 21 : 23}" font-weight="800" fill="#ffffff">${name}</text><text x="${sectionWidth * index + sectionWidth / 2}" y="${sectionsY + 25}" text-anchor="middle" font-family="Nunito Sans, Arial, sans-serif" font-size="${portrait ? 13 : 14}" fill="#ffffff">${ages}</text>`).join("")}
  <text x="8%" y="${footerY}" font-family="Nunito Sans, Arial, sans-serif" font-size="${portrait ? 20 : 22}" font-weight="700" fill="#ffffff">scouts.org.uk/join</text>
  <text x="92%" y="${footerY}" text-anchor="end" font-family="Nunito Sans, Arial, sans-serif" font-size="${portrait ? 20 : 22}" font-weight="700" fill="#ffffff">0345 300 1818</text>
</svg>`;
}

function getInstallersFile() {
  if (process.env.INSTALLERS_FILE) {
    return process.env.INSTALLERS_FILE;
  }

  if (fs.existsSync(LEGACY_INSTALLERS_FILE)) {
    return LEGACY_INSTALLERS_FILE;
  }

  if (process.env.DATA_FILE) {
    return path.join(path.dirname(process.env.DATA_FILE), "installers.json");
  }

  return DEFAULT_INSTALLERS_FILE;
}

function getRequestsFile() {
  if (process.env.REQUESTS_FILE) {
    return process.env.REQUESTS_FILE;
  }

  if (fs.existsSync(LEGACY_REQUESTS_FILE)) {
    return LEGACY_REQUESTS_FILE;
  }

  if (process.env.DATA_FILE) {
    return path.join(path.dirname(process.env.DATA_FILE), "requests.json");
  }

  return DEFAULT_REQUESTS_FILE;
}

function getJobUploadsDir() {
  return path.join(path.dirname(getDataFile()), "job-photos");
}

async function ensureJobUploadsDir() {
  const directory = getJobUploadsDir();
  await fsp.mkdir(directory, { recursive: true });
  return directory;
}

function getMustangUploadsDir() {
  return path.join(path.dirname(getDataFile()), "mustang-photos");
}

async function ensureMustangUploadsDir() {
  const directory = getMustangUploadsDir();
  await fsp.mkdir(directory, { recursive: true });
  return directory;
}

function getIglooTemplateUploadsDir() {
  return path.join(path.dirname(getDataFile()), "igloo-templates");
}

async function ensureIglooTemplateUploadsDir() {
  const directory = getIglooTemplateUploadsDir();
  await fsp.mkdir(directory, { recursive: true });
  return directory;
}

function getIglooImageUploadsDir() {
  return path.join(path.dirname(getDataFile()), "igloo-images");
}

async function ensureIglooImageUploadsDir() {
  const directory = getIglooImageUploadsDir();
  await fsp.mkdir(directory, { recursive: true });
  return directory;
}

function getIglooCompletionUploadsDir() {
  return path.join(path.dirname(getDataFile()), "igloo-completion-photos");
}

async function ensureIglooCompletionUploadsDir() {
  const directory = getIglooCompletionUploadsDir();
  await fsp.mkdir(directory, { recursive: true });
  return directory;
}

function getRamsUploadsDir() {
  return path.join(path.dirname(getDataFile()), "rams-pdfs");
}

async function ensureRamsUploadsDir() {
  const directory = getRamsUploadsDir();
  await fsp.mkdir(directory, { recursive: true });
  return directory;
}

function parseCookies(headerValue) {
  return String(headerValue || "")
    .split(";")
    .map((part) => part.trim())
    .filter(Boolean)
    .reduce((accumulator, pair) => {
      const separator = pair.indexOf("=");
      if (separator === -1) return accumulator;
      const key = decodeURIComponent(pair.slice(0, separator).trim());
      const value = decodeURIComponent(pair.slice(separator + 1).trim());
      accumulator[key] = value;
      return accumulator;
    }, {});
}

function serializeIglooCustomerCookie({ clear = false } = {}) {
  const parts = [
    `${IGLOO_CUSTOMER_COOKIE_NAME}=${clear ? "" : encodeURIComponent(IGLOO_CUSTOMER_COOKIE_VALUE)}`,
    "HttpOnly",
    "Path=/",
    "SameSite=Lax"
  ];

  if (process.env.NODE_ENV === "production") {
    parts.push("Secure");
  }

  if (clear) {
    parts.push("Max-Age=0");
    parts.push("Expires=Thu, 01 Jan 1970 00:00:00 GMT");
  } else {
    parts.push("Max-Age=" + (60 * 60 * 24 * 14));
  }

  return parts.join("; ");
}

function serializeScoutsCustomerCookie() {
  const parts = [
    `${SCOUTS_CUSTOMER_COOKIE_NAME}=${encodeURIComponent(SCOUTS_CUSTOMER_COOKIE_VALUE)}`,
    "HttpOnly",
    "Path=/",
    "SameSite=Lax",
    "Max-Age=" + (60 * 60 * 24 * 14)
  ];
  if (process.env.NODE_ENV === "production") parts.push("Secure");
  return parts.join("; ");
}

function hasIglooCustomerAccess(request) {
  const cookies = parseCookies(request.headers.cookie);
  return cookies[IGLOO_CUSTOMER_COOKIE_NAME] === IGLOO_CUSTOMER_COOKIE_VALUE;
}

function hasScoutsCustomerAccess(request) {
  const cookies = parseCookies(request.headers.cookie);
  return cookies[SCOUTS_CUSTOMER_COOKIE_NAME] === SCOUTS_CUSTOMER_COOKIE_VALUE;
}

function serializeSessionCookie(sessionId, { expiresAt, clear = false } = {}) {
  const parts = [
    `${SESSION_COOKIE_NAME}=${clear ? "" : encodeURIComponent(sessionId)}`,
    "HttpOnly",
    "Path=/",
    "SameSite=Lax"
  ];

  if (process.env.NODE_ENV === "production") {
    parts.push("Secure");
  }

  if (clear) {
    parts.push("Max-Age=0");
    parts.push("Expires=Thu, 01 Jan 1970 00:00:00 GMT");
  } else if (expiresAt) {
    parts.push(`Expires=${new Date(expiresAt).toUTCString()}`);
  }

  return parts.join("; ");
}


function createSession(user) {
  const sessionId = crypto.randomUUID();
  const expiresAt = Date.now() + SESSION_TTL_MS;
  sessions.set(sessionId, {
    user,
    expiresAt
  });
  return { sessionId, expiresAt };
}

function getSessionFromRequest(request) {
  const cookies = parseCookies(request.headers.cookie);
  const sessionId = cookies[SESSION_COOKIE_NAME];
  if (!sessionId) return null;

  const session = sessions.get(sessionId);
  if (!session) return null;
  if (session.expiresAt <= Date.now()) {
    sessions.delete(sessionId);
    return null;
  }

  return { sessionId, ...session };
}

async function getFreshSessionUser(session) {
  if (!session?.user?.id) return session?.user || null;
  const store = await readUsersStore();
  const storedUser = store.users.find((user) => String(user.id || "") === String(session.user.id || ""));
  return storedUser ? sanitizeUser(storedUser) : session.user;
}

function clearExpiredSessions() {
  const now = Date.now();
  for (const [sessionId, session] of sessions.entries()) {
    if (session.expiresAt <= now) {
      sessions.delete(sessionId);
    }
  }
}

function requireHost(request, response) {
  if (request.user?.role === "host") return true;
  response.status(403).json({ error: "Host access required." });
  return false;
}

function getUserPermission(user, key, fallback = "none") {
  const value = String(user?.permissions?.[key] || "").trim().toLowerCase();
  return ["admin", "user", "none"].includes(value) ? value : fallback;
}

function canAccessBoard(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "board", user?.role === "host" ? "admin" : "user") !== "none";
}

function canEditBoard(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "board", user?.role === "host" ? "admin" : "user") === "admin";
}

function canAccessInstaller(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "installer", user?.role === "host" ? "admin" : "none") !== "none";
}

function canEditInstaller(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "installer", user?.role === "host" ? "admin" : "none") === "admin";
}

function canAccessHolidays(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "holidays", user?.role === "host" ? "admin" : "user") !== "none";
}

function canEditHolidays(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "holidays", user?.role === "host" ? "admin" : "user") === "admin";
}

function canAccessAttendance(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "attendance", user?.role === "host" ? "admin" : "user") !== "none";
}

function canEditAttendance(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "attendance", user?.role === "host" ? "admin" : "user") === "admin";
}

function canAccessMileage(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "mileage", user?.role === "host" ? "admin" : "user") !== "none";
}

function canEditMileage(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "mileage", user?.role === "host" ? "admin" : "user") === "admin";
}

function canAccessMaterials(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "materials", user?.role === "host" ? "admin" : "none") !== "none";
}

function canEditMaterials(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "materials", user?.role === "host" ? "admin" : "none") === "admin";
}

function canAccessOrderPanels(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "orderPanels", user?.role === "host" ? "admin" : "none") !== "none";
}

function canAccessVanEstimator(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "vanEstimator", "none") !== "none";
}

function canEditVanEstimator(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "vanEstimator", "none") === "admin";
}

function canAccessRams(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "rams", user?.role === "host" ? "admin" : "none") !== "none";
}

function canEditRams(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "rams", user?.role === "host" ? "admin" : "none") === "admin";
}

function canAccessSocialPost(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "socialPost", user?.role === "host" ? "admin" : "none") !== "none";
}

function canEditSocialPost(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "socialPost", user?.role === "host" ? "admin" : "none") === "admin";
}

function canAccessDescriptionPull(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "descriptionPull", user?.role === "host" ? "admin" : "none") !== "none";
}

function canAccessProForma(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "proForma", user?.role === "host" ? "admin" : "none") !== "none";
}

function canEditProForma(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "proForma", user?.role === "host" ? "admin" : "none") === "admin";
}

function canAccessDesignBoard(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "designBoard", user?.role === "host" ? "admin" : "none") !== "none";
}

function canEditDesignBoard(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "designBoard", user?.role === "host" ? "admin" : "none") === "admin";
}

function canAccessFiltering(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "filtering", user?.role === "host" ? "admin" : "none") !== "none";
}

function canEditFiltering(user) {
  if (canManagePermissions(user)) return true;
  return getUserPermission(user, "filtering", user?.role === "host" ? "admin" : "none") === "admin";
}

function toPublicRamsProfile(user = {}) {
  const safeUser = sanitizeUser(user);
  return {
    id: safeUser.id,
    displayName: safeUser.displayName,
    jobTitle: safeUser.jobTitle || "",
    phoneNumber: safeUser.phoneNumber || "",
    qualifications: Array.isArray(safeUser.qualifications) ? safeUser.qualifications : [],
    photoDataUrl: safeUser.photoDataUrl || ""
  };
}

function canManagePermissions(user) {
  return String(user?.displayName || "").trim().toLowerCase() === "matt rutlidge";
}

function toHolidayPersonLabel(displayName) {
  const normalized = String(displayName || "").trim();
  if (!normalized) return "";
  const parts = normalized.split(/\s+/).filter(Boolean);
  if (parts.length >= 2) {
    return `${parts[0]} ${String(parts[1] || "").charAt(0)}${parts.length > 2 && String(parts[1] || "").length <= 2 ? parts.slice(2).map((part) => `-${String(part).charAt(0)}`).join("") : ""}`.trim();
  }
  return normalized;
}

function toHolidayCode(displayName) {
  return String(displayName || "")
    .trim()
    .split(/[\s'-]+/)
    .filter(Boolean)
    .map((part) => String(part).charAt(0).toUpperCase())
    .join("")
    .slice(0, 4);
}

function buildHolidayStaffList(users = [], allowanceEntries = []) {
  const merged = [];
  const seen = new Set();
  function addEntry(entry) {
    const normalizedName = String(entry?.name || entry?.fullName || "").trim();
    const normalizedPerson = String(entry?.person || "").trim();
    const normalizedCode = String(entry?.code || "").trim();
    if (!normalizedName || seen.has(normalizedName.toLowerCase())) return;
    merged.push({
      ...entry,
      name: normalizedName,
      fullName: entry.fullName || normalizedName,
      person: normalizedPerson || toHolidayPersonLabel(normalizedName)
    });
    seen.add(normalizedName.toLowerCase());
    if (normalizedPerson) seen.add(normalizedPerson.toLowerCase());
    if (normalizedCode) seen.add(normalizedCode.toLowerCase());
  }

  HOLIDAY_STAFF.forEach((entry) => {
    const matchingUser = users.find((user) => String(user.displayName || "").trim().toLowerCase() === String(entry.name || "").trim().toLowerCase());
    if (matchingUser) {
      addEntry({ ...entry, userId: matchingUser.id || "", fullName: entry.name });
    }
  });

  users.forEach((user) => {
    const displayName = user.displayName;
    const normalizedName = String(displayName || "").trim();
    if (!normalizedName) return;
    if (seen.has(normalizedName.toLowerCase())) return;

    const code = toHolidayCode(normalizedName) || normalizedName.slice(0, 2).toUpperCase();
    const person = toHolidayPersonLabel(normalizedName);
    const entry = {
      userId: user.id || "",
      code,
      name: normalizedName,
      fullName: normalizedName,
      person,
      birthDate: ""
    };
    merged.push(entry);
    seen.add(normalizedName.toLowerCase());
    seen.add(code.toLowerCase());
    seen.add(person.toLowerCase());
  });

  return merged;
}

function getHolidayStaffCode(displayName) {
  const normalized = String(displayName || "").trim().toLowerCase();
  return HOLIDAY_STAFF.find((entry) => entry.name.toLowerCase() === normalized)?.code || "";
}

function getHolidayStaffName(codeOrName) {
  const normalized = String(codeOrName || "").trim().toLowerCase();
  const match =
    HOLIDAY_STAFF.find((entry) => entry.code.toLowerCase() === normalized) ||
    HOLIDAY_STAFF.find((entry) => entry.name.toLowerCase() === normalized);
  return match?.name || "";
}

function getHolidayStaffEntry(codeOrName) {
  const normalized = String(codeOrName || "").trim().toLowerCase();
  return (
    HOLIDAY_STAFF.find((entry) => entry.code.toLowerCase() === normalized) ||
    HOLIDAY_STAFF.find((entry) => entry.person.toLowerCase() === normalized) ||
    HOLIDAY_STAFF.find((entry) => entry.name.toLowerCase() === normalized) ||
    null
  );
}

function getHolidayStaffPerson(displayName) {
  return HOLIDAY_STAFF.find((entry) => entry.name.toLowerCase() === String(displayName || "").trim().toLowerCase())?.person || toHolidayPersonLabel(displayName);
}

function getHolidayStaffPersonForUser(user, staffEntries = []) {
  const userId = String(user?.id || "").trim();
  const displayName = String(user?.displayName || "").trim().toLowerCase();
  const match = (Array.isArray(staffEntries) ? staffEntries : []).find((entry) =>
    (userId && String(entry?.userId || "").trim() === userId) ||
    (displayName && [entry?.fullName, entry?.name].some((value) => String(value || "").trim().toLowerCase() === displayName))
  );
  return match?.person || getHolidayStaffPerson(user?.displayName);
}

function formatHolidayRequestDateRange(startDate, endDate) {
  const start = String(startDate || "").trim();
  const end = String(endDate || startDate || "").trim();
  if (!start) return "";
  return end && end !== start ? `${start} to ${end}` : start;
}

function getHolidayNotificationRecipients(users, excludedUserIds = []) {
  const excluded = new Set(excludedUserIds.map((value) => String(value || "")));
  return users.filter((user) => canEditHolidays(sanitizeUser(user)) && !excluded.has(String(user.id || "")));
}

function getBoardNotificationRecipients(users) {
  return users.filter((user) => canAccessBoard(sanitizeUser(user)));
}

function getBoardEditorNotificationRecipients(users) {
  return users.filter((user) => canEditBoard(sanitizeUser(user)));
}

function getBoardLinkForUser(user, jobId = "") {
  const basePath = canEditBoard(sanitizeUser(user)) ? "/board" : "/client/board";
  if (!jobId) return basePath;
  const params = new URLSearchParams({ job: String(jobId) });
  return `${basePath}?${params.toString()}`;
}

function formatBoardNotificationDate(isoDate) {
  const parsed = parseIsoDate(isoDate);
  if (!parsed) return String(isoDate || "");
  return new Intl.DateTimeFormat("en-GB", {
    day: "2-digit",
    month: "2-digit",
    year: "2-digit",
    timeZone: TIME_ZONE
  }).format(parsed);
}

function getJobNotificationLabel(job) {
  return String(job?.orderReference || "").trim() || String(job?.customerName || "").trim() || "Job";
}

function getJobNotificationSummary(job) {
  const parts = [
    String(job?.orderReference || "").trim(),
    String(job?.customerName || "").trim(),
    String(job?.description || "").trim()
  ].filter(Boolean);
  return parts.join(" - ") || getJobNotificationLabel(job);
}

function getSiteOrigin(request = null) {
  const configured = String(process.env.PUBLIC_APP_ORIGIN || process.env.APP_ORIGIN || "").trim();
  if (configured) return configured.replace(/\/+$/, "");
  if (request?.headers?.host) {
    const proto = String(request.headers["x-forwarded-proto"] || request.protocol || "https").trim();
    return `${proto}://${request.headers.host}`;
  }
  return "https://www.sxpreston.com";
}

function getBoardStoreFileSignature() {
  try {
    const dataFile = getDataFile();
    const stat = fs.statSync(dataFile);
    return { file: dataFile, size: stat.size, mtimeMs: stat.mtimeMs };
  } catch (error) {
    return null;
  }
}

function isBoardStoreCacheFresh(signature) {
  return Boolean(
    boardStoreCache?.signature &&
      signature &&
      boardStoreCache.signature.file === signature.file &&
      boardStoreCache.signature.size === signature.size &&
      boardStoreCache.signature.mtimeMs === signature.mtimeMs
  );
}

function setBoardStoreCache(store) {
  const signature = getBoardStoreFileSignature();
  if (!signature) return store;
  boardStoreCache = { signature, store, notifications: [...(store.notifications || [])] };
  return store;
}

function safeParseStoreJson(raw) {
  try {
    return JSON.parse(raw);
  } catch (error) {
    return null;
  }
}

function createPushPayload(notification, origin) {
  return JSON.stringify({
    title: String(notification?.title || "SX Portal").trim() || "SX Portal",
    body: String(notification?.message || "").trim(),
    link: String(notification?.link || "/notifications").trim() || "/notifications",
    url: `${origin}${String(notification?.link || "/notifications").startsWith("/") ? String(notification?.link || "/notifications") : `/${String(notification?.link || "/notifications")}`}`,
    notificationId: String(notification?.id || "").trim(),
    type: String(notification?.type || "general").trim().toLowerCase(),
    createdAt: String(notification?.createdAt || new Date().toISOString())
  });
}

async function dispatchPushNotifications(previousStore, nextStore, request = null) {
  const previousIds = new Set(
    Array.isArray(previousStore?.notifications)
      ? previousStore.notifications.map((entry) => String(entry?.id || "")).filter(Boolean)
      : []
  );
  const subscriptions = Array.isArray(nextStore?.pushSubscriptions)
    ? nextStore.pushSubscriptions.map((entry) => sanitizePushSubscription(entry)).filter((entry) => entry.userId && entry.endpoint && entry.keys?.p256dh && entry.keys?.auth)
    : [];
  if (!subscriptions.length) return nextStore;

  const freshNotifications = (Array.isArray(nextStore?.notifications) ? nextStore.notifications : [])
    .filter((entry) => entry && !previousIds.has(String(entry.id || "")));
  if (!freshNotifications.length) return nextStore;

  getPushKeys();
  const origin = getSiteOrigin(request);
  const subscriptionsByUser = new Map();
  subscriptions.forEach((entry) => {
    const bucket = subscriptionsByUser.get(entry.userId) || [];
    bucket.push(entry);
    subscriptionsByUser.set(entry.userId, bucket);
  });

  const nextSubscriptions = [...subscriptions];
  let subscriptionsChanged = false;
  const removeSubscriptionById = (subscriptionId) => {
    const index = nextSubscriptions.findIndex((entry) => String(entry.id || "") === String(subscriptionId || ""));
    if (index >= 0) {
      nextSubscriptions.splice(index, 1);
      subscriptionsChanged = true;
    }
  };

  for (const notification of freshNotifications) {
    const userSubscriptions = subscriptionsByUser.get(String(notification.userId || "")) || [];
    if (!userSubscriptions.length) continue;
    const payload = createPushPayload(notification, origin);
    await Promise.all(
      userSubscriptions.map(async (subscription) => {
        try {
          await webPush.sendNotification(
            {
              endpoint: subscription.endpoint,
              keys: subscription.keys
            },
            payload
          );
          const target = nextSubscriptions.find((entry) => String(entry.id || "") === String(subscription.id || ""));
          if (target) {
            target.lastSuccessAt = new Date().toISOString();
            target.lastErrorAt = "";
            target.lastError = "";
          }
        } catch (error) {
          const statusCode = Number(error?.statusCode || 0);
          const target = nextSubscriptions.find((entry) => String(entry.id || "") === String(subscription.id || ""));
          if (statusCode === 404 || statusCode === 410) {
            removeSubscriptionById(subscription.id);
            return;
          }
          if (target) {
            target.lastErrorAt = new Date().toISOString();
            target.lastError = String(error?.body || error?.message || "Push send failed");
          }
          console.error("Could not deliver browser push notification.", error);
        }
      })
    );
  }

  if (subscriptionsChanged) {
    nextStore.pushSubscriptions = nextSubscriptions.map((entry) => sanitizePushSubscription(entry));
  } else {
    nextStore.pushSubscriptions = nextSubscriptions.map((entry) => sanitizePushSubscription(entry));
  }
  return nextStore;
}

function pushBoardNotification(store, users, buildPayload) {
  store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
  getBoardNotificationRecipients(users).forEach((user) => {
    const payload = buildPayload(user) || {};
    store.notifications.unshift(
      createNotification({
        userId: user.id,
        link: getBoardLinkForUser(user, payload.jobId),
        ...payload
      })
    );
  });
}

function pushBoardEditorNotification(store, users, buildPayload) {
  store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
  getBoardEditorNotificationRecipients(users).forEach((user) => {
    const payload = buildPayload(user) || {};
    store.notifications.unshift(
      createNotification({
        userId: user.id,
        link: getBoardLinkForUser(user, payload.jobId),
        ...payload
      })
    );
  });
}

function getHolidayStaffIdentityKey(value) {
  const match = getHolidayStaffEntry(value);
  if (match?.code) return match.code.toLowerCase();
  return String(value || "").trim().toLowerCase();
}

function requireBoardAccess(request, response) {
  if (canAccessBoard(request.user)) return true;
  response.status(403).json({ error: "Board access required." });
  return false;
}

function requireBoardOrRamsAccess(request, response) {
  if (canAccessBoard(request.user) || canAccessRams(request.user)) return true;
  response.status(403).json({ error: "Board or RAMS access required." });
  return false;
}

function requireRamsAccess(request, response) {
  if (canAccessRams(request.user)) return true;
  response.status(403).json({ error: "RAMS access required." });
  return false;
}

function requireRamsAdmin(request, response) {
  if (canEditRams(request.user)) return true;
  response.status(403).json({ error: "RAMS admin access required." });
  return false;
}

function requireSocialPostAccess(request, response) {
  if (canAccessSocialPost(request.user)) return true;
  response.status(403).json({ error: "Social Post access required." });
  return false;
}

function requireBoardAdmin(request, response) {
  if (canEditBoard(request.user)) return true;
  response.status(403).json({ error: "Board admin access required." });
  return false;
}

function requireInstallerAccess(request, response) {
  if (canAccessInstaller(request.user)) return true;
  response.status(403).json({ error: "Subcontractor directory access required." });
  return false;
}

function requireInstallerAdmin(request, response) {
  if (canEditInstaller(request.user)) return true;
  response.status(403).json({ error: "Subcontractor directory admin access required." });
  return false;
}

function requirePermissionsManager(request, response) {
  if (canManagePermissions(request.user)) return true;
  response.status(403).json({ error: "Permissions manager access required." });
  return false;
}

function canAccessMustang(user) {
  return String(user?.displayName || "").trim().toLowerCase() === "matt rutlidge";
}

function requireMustangAccess(request, response) {
  if (canAccessMustang(request.user)) return true;
  response.status(403).json({ error: "Mustang access required." });
  return false;
}

function requireHolidayAccess(request, response) {
  if (canAccessHolidays(request.user)) return true;
  response.status(403).json({ error: "Holiday access required." });
  return false;
}

function requireHolidayAdmin(request, response) {
  if (canEditHolidays(request.user)) return true;
  response.status(403).json({ error: "Holiday admin access required." });
  return false;
}

function requireAttendanceAccess(request, response) {
  if (canAccessAttendance(request.user)) return true;
  response.status(403).json({ error: "Attendance access required." });
  return false;
}

function requireAttendanceAdmin(request, response) {
  if (canEditAttendance(request.user)) return true;
  response.status(403).json({ error: "Attendance admin access required." });
  return false;
}

function requireMileageAccess(request, response) {
  if (canAccessMileage(request.user)) return true;
  response.status(403).json({ error: "Mileage access required." });
  return false;
}

function requireMileageAdmin(request, response) {
  if (canEditMileage(request.user)) return true;
  response.status(403).json({ error: "Mileage admin access required." });
  return false;
}

function requireMaterialsAccess(request, response) {
  if (canAccessMaterials(request.user)) return true;
  response.status(403).json({ error: "Material Request access required." });
  return false;
}

function requireMaterialsAdmin(request, response) {
  if (canEditMaterials(request.user)) return true;
  response.status(403).json({ error: "Material Request admin access required." });
  return false;
}

function requireVanEstimatorAccess(request, response) {
  if (canAccessVanEstimator(request.user)) return true;
  response.status(403).json({ error: "Vehicle pricing access required." });
  return false;
}

function requireVanEstimatorAdmin(request, response) {
  if (canEditVanEstimator(request.user)) return true;
  response.status(403).json({ error: "Vehicle pricing admin access required." });
  return false;
}

function requireDescriptionPullAccess(request, response) {
  if (canAccessDescriptionPull(request.user)) return true;
  response.status(403).json({ error: "Description Pull access required." });
  return false;
}

function requireProFormaAccess(request, response) {
  if (canAccessProForma(request.user)) return true;
  response.status(403).json({ error: "Pro-Forma access required." });
  return false;
}

function requireProFormaAdmin(request, response) {
  if (canEditProForma(request.user)) return true;
  response.status(403).json({ error: "Pro-Forma admin access required." });
  return false;
}

function requireDesignBoardAccess(request, response) {
  if (canAccessDesignBoard(request.user)) return true;
  response.status(403).json({ error: "Design Board access required." });
  return false;
}

function requireDesignBoardAdmin(request, response) {
  if (canEditDesignBoard(request.user)) return true;
  response.status(403).json({ error: "Design Board admin access required." });
  return false;
}

function requireFilteringAccess(request, response) {
  if (canAccessFiltering(request.user)) return true;
  response.status(403).json({ error: "Filtering access required." });
  return false;
}

function requireFilteringAdmin(request, response) {
  if (canEditFiltering(request.user)) return true;
  response.status(403).json({ error: "Filtering admin access required." });
  return false;
}

function ensureStoreFile() {
  const file = getDataFile();
  fs.mkdirSync(path.dirname(file), { recursive: true });
  if (!fs.existsSync(file)) {
    fs.writeFileSync(file, `${JSON.stringify(createEmptyBoardStore(), null, 2)}\n`, "utf8");
  }
}

function readHolidaySeed() {
    if (!fs.existsSync(DEFAULT_HOLIDAY_SEED_FILE)) {
    return { holidays: [], holidayAllowances: [], holidayEvents: [] };
  }

  try {
    const raw = fs.readFileSync(DEFAULT_HOLIDAY_SEED_FILE, "utf8");
    const parsed = JSON.parse(raw);
      return {
        holidays: Array.isArray(parsed.holidays) ? parsed.holidays : [],
      holidayAllowances: Array.isArray(parsed.holidayAllowances) ? parsed.holidayAllowances : [],
      holidayEvents: Array.isArray(parsed.holidayEvents) ? parsed.holidayEvents : []
      };
  } catch (error) {
    console.error("Invalid holiday seed JSON, ignoring seed.", error);
    return { holidays: [], holidayAllowances: [], holidayEvents: [] };
  }
}

function mergeHolidaySeed(store) {
  const seed = readHolidaySeed();
      const nextStore = {
        jobs: Array.isArray(store.jobs) ? store.jobs : [],
        morningMeetingTalkingPoints: sanitizeMorningMeetingTalkingPoints(store.morningMeetingTalkingPoints),
        mustang: sanitizeMustangTracker(store.mustang),
        igloo: sanitizeIglooTracker(store.igloo),
        designBoard: sanitizeDesignBoardState(store.designBoard),
        filteringBoard: sanitizeFilteringBoardState(store.filteringBoard),
        wipBoard: sanitizeWipBoardState(store.wipBoard),
        holidays: Array.isArray(store.holidays) ? [...store.holidays] : [],
        subcontractorEvents: Array.isArray(store.subcontractorEvents) ? store.subcontractorEvents.map((entry) => sanitizeSubcontractorEvent(entry)) : [],
        holidayRequests: Array.isArray(store.holidayRequests) ? [...store.holidayRequests] : [],
        holidayAllowances: Array.isArray(store.holidayAllowances) ? [...store.holidayAllowances] : [],
        holidayEvents: Array.isArray(store.holidayEvents) ? [...store.holidayEvents] : [],
        notifications: Array.isArray(store.notifications) ? [...store.notifications] : [],
        pushSubscriptions: Array.isArray(store.pushSubscriptions) ? store.pushSubscriptions.map((entry) => sanitizePushSubscription(entry)) : [],
        attendanceEntries: Array.isArray(store.attendanceEntries) ? [...store.attendanceEntries] : [],
        attendanceMonthNotes: Array.isArray(store.attendanceMonthNotes) ? [...store.attendanceMonthNotes] : [],
        attendanceWebhookEvents: Array.isArray(store.attendanceWebhookEvents) ? [...store.attendanceWebhookEvents] : [],
        mileageClaims: Array.isArray(store.mileageClaims) ? [...store.mileageClaims] : [],
        materialRequestCatalog: sanitizeMaterialRequestCatalog(store.materialRequestCatalog),
        materialRequests: Array.isArray(store.materialRequests) ? [...store.materialRequests] : [],
        ramsLogic: store.ramsLogic && typeof store.ramsLogic === "object" ? store.ramsLogic : null,
        proFormaTemplate: store.proFormaTemplate && typeof store.proFormaTemplate === "object" ? sanitizeProFormaTemplate(store.proFormaTemplate) : null,
        vehiclePricingSettings: store.vehiclePricingSettings && typeof store.vehiclePricingSettings === "object" ? store.vehiclePricingSettings : null,
        socialPostToneVoices: Array.isArray(store.socialPostToneVoices) ? [...store.socialPostToneVoices] : [],
        socialPostDeletedToneVoiceIds: Array.isArray(store.socialPostDeletedToneVoiceIds) ? [...store.socialPostDeletedToneVoiceIds] : [],
        socialPostSuggestions: Array.isArray(store.socialPostSuggestions) ? [...store.socialPostSuggestions] : [],
        socialPostQueue: Array.isArray(store.socialPostQueue) ? [...store.socialPostQueue] : [],
        holidayResetVersion: Number(store.holidayResetVersion || HOLIDAY_RESET_VERSION)
      };

  seed.holidays.forEach((holiday) => {
    const normalized = sanitizeStaffHoliday(holiday);
    const exists = nextStore.holidays.some(
      (entry) =>
        String(entry.date || "") === normalized.date &&
        String(entry.person || "").trim().toLowerCase() === String(normalized.person || "").trim().toLowerCase() &&
        String(entry.duration || "Full Day").trim().toLowerCase() === String(normalized.duration || "Full Day").trim().toLowerCase()
    );
    if (!exists) {
      nextStore.holidays.push(normalized);
    }
  });

  seed.holidayAllowances.forEach((allowance) => {
    const normalized = sanitizeHolidayAllowance(allowance);
    const exists = nextStore.holidayAllowances.some(
      (entry) =>
        Number(entry.yearStart || 0) === Number(normalized.yearStart || 0) &&
        String(entry.person || "").trim().toLowerCase() === String(normalized.person || "").trim().toLowerCase()
    );
    if (!exists) {
      nextStore.holidayAllowances.push(normalized);
    }
  });

  return nextStore;
}

function applyHolidayResetMigration(store) {
  const currentVersion = Number(store?.holidayResetVersion || 0);
  if (currentVersion >= HOLIDAY_RESET_VERSION) {
    return {
      ...store,
      holidayResetVersion: currentVersion
    };
  }

    return {
      ...store,
      holidays: [],
      holidayRequests: [],
      holidayAllowances: Array.isArray(store.holidayAllowances)
      ? store.holidayAllowances.map((entry) => ({
          ...entry,
          birthDate: ""
        }))
        : [],
      holidayEvents: [],
      notifications: Array.isArray(store.notifications) ? store.notifications : [],
      pushSubscriptions: Array.isArray(store.pushSubscriptions) ? store.pushSubscriptions : [],
      holidayResetVersion: HOLIDAY_RESET_VERSION
    };
}

function ensureInstallersFile() {
  const file = getInstallersFile();
  fs.mkdirSync(path.dirname(file), { recursive: true });
  if (!fs.existsSync(file)) {
    const seedInstallers = fs.existsSync(DEFAULT_INSTALLERS_FILE)
      ? fs.readFileSync(DEFAULT_INSTALLERS_FILE, "utf8")
      : "[]\n";
    fs.writeFileSync(file, seedInstallers, "utf8");
  }
}

function ensureRequestsFile() {
  const file = getRequestsFile();
  fs.mkdirSync(path.dirname(file), { recursive: true });
  if (!fs.existsSync(file)) {
    const seedRequests = fs.existsSync(DEFAULT_REQUESTS_FILE)
      ? fs.readFileSync(DEFAULT_REQUESTS_FILE, "utf8")
      : "[]\n";
    fs.writeFileSync(file, seedRequests, "utf8");
  }
}

async function readStore() {
  // Wait for atomic saves, and share cold loads across simultaneous API requests.
  await boardStoreWriteQueue.catch(() => {});
  if (!boardStoreCorruptionError && isBoardStoreCacheFresh(getBoardStoreFileSignature())) {
    return boardStoreCache.store;
  }
  if (!boardStoreReadPromise) {
    boardStoreReadPromise = loadBoardStore().finally(() => { boardStoreReadPromise = null; });
  }
  return boardStoreReadPromise;
}

async function loadBoardStore() {
  ensureStoreFile();
  const signature = getBoardStoreFileSignature();
  if (!boardStoreCorruptionError && isBoardStoreCacheFresh(signature)) {
    return boardStoreCache.store;
  }
  const raw = await fsp.readFile(getDataFile(), "utf8");

  try {
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed)) {
          const migrated = applyHolidayResetMigration({
            jobs: parsed,
            morningMeetingTalkingPoints: {},
            mustang: sanitizeMustangTracker(),
            igloo: sanitizeIglooTracker(),
            designBoard: { cards: [], settings: { signOffFollowUpHours: 48 } },
            filteringBoard: { cards: [] },
            wipBoard: { cards: [], placementMemory: {}, detailMemory: { orders: {}, companies: {} }, previousCards: [], completionReviewCards: [], removedOrderNumbers: [], updatedAt: "" },
            holidays: [],
            subcontractorEvents: [],
            holidayRequests: [],
            holidayAllowances: [],
            holidayEvents: [],
            notifications: [],
            pushSubscriptions: [],
            attendanceEntries: [],
            attendanceMonthNotes: [],
            attendanceWebhookEvents: [],
            mileageClaims: [],
            materialRequestCatalog: {},
            materialRequests: [],
            ramsLogic: null,
            proFormaTemplate: null,
            vehiclePricingSettings: null,
            socialPostToneVoices: [],
            socialPostDeletedToneVoiceIds: [],
            socialPostSuggestions: [],
            socialPostQueue: [],
            coreBridgeSync: sanitizeCoreBridgeSyncState()
          });
      const iglooRecovery = await recoverIglooTrackerFromBackupsIfReset(migrated.igloo);
      migrated.igloo = iglooRecovery.tracker;
      if (Number(migrated.holidayResetVersion || 0) !== 0 || iglooRecovery.recovered) {
        await writeStore(migrated);
      }
      boardStoreCorruptionError = null;
      return setBoardStoreCache(mergeHolidaySeed(migrated));
    }
        const migrated = applyHolidayResetMigration({
          jobs: Array.isArray(parsed.jobs) ? parsed.jobs : [],
          morningMeetingTalkingPoints: sanitizeMorningMeetingTalkingPoints(parsed.morningMeetingTalkingPoints),
          mustang: sanitizeMustangTracker(parsed.mustang),
          igloo: sanitizeIglooTracker(parsed.igloo),
          designBoard: sanitizeDesignBoardState(parsed.designBoard),
          filteringBoard: sanitizeFilteringBoardState(parsed.filteringBoard),
          wipBoard: sanitizeWipBoardState(parsed.wipBoard),
          holidays: Array.isArray(parsed.holidays) ? parsed.holidays : [],
          subcontractorEvents: Array.isArray(parsed.subcontractorEvents) ? parsed.subcontractorEvents.map((entry) => sanitizeSubcontractorEvent(entry)) : [],
          holidayRequests: Array.isArray(parsed.holidayRequests) ? parsed.holidayRequests : [],
          holidayAllowances: Array.isArray(parsed.holidayAllowances) ? parsed.holidayAllowances : [],
          holidayEvents: Array.isArray(parsed.holidayEvents) ? parsed.holidayEvents : [],
          notifications: Array.isArray(parsed.notifications) ? parsed.notifications : [],
          pushSubscriptions: Array.isArray(parsed.pushSubscriptions) ? parsed.pushSubscriptions : [],
          attendanceEntries: Array.isArray(parsed.attendanceEntries) ? parsed.attendanceEntries : [],
          attendanceMonthNotes: Array.isArray(parsed.attendanceMonthNotes) ? parsed.attendanceMonthNotes : [],
          attendanceWebhookEvents: Array.isArray(parsed.attendanceWebhookEvents) ? parsed.attendanceWebhookEvents : [],
          mileageClaims: Array.isArray(parsed.mileageClaims) ? parsed.mileageClaims : [],
          materialRequestCatalog:
            parsed.materialRequestCatalog && typeof parsed.materialRequestCatalog === "object" && !Array.isArray(parsed.materialRequestCatalog)
              ? parsed.materialRequestCatalog
              : {},
          materialRequests: Array.isArray(parsed.materialRequests) ? parsed.materialRequests : [],
          ramsLogic: parsed.ramsLogic && typeof parsed.ramsLogic === "object" ? parsed.ramsLogic : null,
          proFormaTemplate: parsed.proFormaTemplate && typeof parsed.proFormaTemplate === "object" ? sanitizeProFormaTemplate(parsed.proFormaTemplate) : null,
          vehiclePricingSettings: parsed.vehiclePricingSettings && typeof parsed.vehiclePricingSettings === "object" ? parsed.vehiclePricingSettings : null,
          socialPostToneVoices: Array.isArray(parsed.socialPostToneVoices) ? parsed.socialPostToneVoices : [],
          socialPostDeletedToneVoiceIds: Array.isArray(parsed.socialPostDeletedToneVoiceIds) ? parsed.socialPostDeletedToneVoiceIds : [],
          socialPostSuggestions: Array.isArray(parsed.socialPostSuggestions) ? parsed.socialPostSuggestions : [],
          socialPostQueue: Array.isArray(parsed.socialPostQueue) ? parsed.socialPostQueue : [],
          coreBridgeSync: sanitizeCoreBridgeSyncState(parsed.coreBridgeSync),
          holidayResetVersion: Number(parsed.holidayResetVersion || 0)
        });
    const iglooRecovery = await recoverIglooTrackerFromBackupsIfReset(migrated.igloo);
    migrated.igloo = iglooRecovery.tracker;
    if (hasInlineMustangPhotos(migrated.mustang)) {
      migrated.mustang = await prepareMustangTrackerForSave(migrated.mustang);
      await writeStore(migrated);
    } else if (Number(migrated.holidayResetVersion || 0) !== Number(parsed.holidayResetVersion || 0) || iglooRecovery.recovered) {
      await writeStore(migrated);
    }
    boardStoreCorruptionError = null;
    return setBoardStoreCache(mergeHolidaySeed(migrated));
  } catch (error) {
    boardStoreCache = null;
    boardStoreCorruptionError = new Error(
      "Board store JSON is invalid. Refusing to overwrite live data automatically."
    );
    console.error("Invalid board store JSON detected. Live data was not auto-reset.", error);
    try {
      await snapshotFile(getDataFile(), "jobs-store-invalid");
    } catch (snapshotError) {
      console.error("Could not snapshot invalid board store JSON.", snapshotError);
    }
    throw boardStoreCorruptionError;
  }
}

function prepareBoardStoreForSave(store) {
  const nextStore = {
    jobs: [...store.jobs].sort((left, right) => {
      if (left.date !== right.date) return left.date.localeCompare(right.date);
      return String(left.customerName || "").localeCompare(String(right.customerName || ""));
    }),
    morningMeetingTalkingPoints: sanitizeMorningMeetingTalkingPoints(store.morningMeetingTalkingPoints),
    mustang: sanitizeMustangTracker(store.mustang),
    igloo: sanitizeIglooTracker(store.igloo),
    designBoard: {
      cards: [...sanitizeDesignBoardState(store.designBoard).cards].sort((left, right) =>
        String(right.updatedAt || right.createdAt || "").localeCompare(String(left.updatedAt || left.createdAt || ""))
      ),
      settings: sanitizeDesignBoardSettings(store.designBoard?.settings)
    },
    filteringBoard: {
      cards: [...sanitizeFilteringBoardState(store.filteringBoard).cards].sort((left, right) =>
        String(right.approvedAt || right.updatedAt || right.createdAt || "").localeCompare(String(left.approvedAt || left.updatedAt || left.createdAt || ""))
      )
    },
    wipBoard: {
      ...sanitizeWipBoardState(store.wipBoard),
      updatedAt: String(store.wipBoard?.updatedAt || "").trim()
    },
    holidays: [...store.holidays].sort((left, right) => {
      if (left.date !== right.date) return left.date.localeCompare(right.date);
      return String(left.person || "").localeCompare(String(right.person || ""));
    }),
    subcontractorEvents: [...(store.subcontractorEvents || [])]
      .map((entry) => sanitizeSubcontractorEvent(entry))
      .sort((left, right) => {
        if (left.date !== right.date) return String(left.date || "").localeCompare(String(right.date || ""));
        return String(left.label || "").localeCompare(String(right.label || ""));
      }),
    holidayRequests: [...(store.holidayRequests || [])].sort((left, right) => {
      if (left.startDate !== right.startDate) return String(left.startDate || "").localeCompare(String(right.startDate || ""));
      return String(left.person || "").localeCompare(String(right.person || ""));
    }),
      holidayAllowances: [...(store.holidayAllowances || [])].sort((left, right) => {
        if (left.yearStart !== right.yearStart) return Number(left.yearStart || 0) - Number(right.yearStart || 0);
        return String(left.person || "").localeCompare(String(right.person || ""));
      }),
      holidayEvents: [...(store.holidayEvents || [])].sort((left, right) => {
        if (left.date !== right.date) return String(left.date || "").localeCompare(String(right.date || ""));
        return String(left.title || "").localeCompare(String(right.title || ""));
      }),
      attendanceEntries: [...(store.attendanceEntries || [])]
        .map((entry) => sanitizeAttendanceEntry(entry))
        .sort((left, right) => {
          if (left.date !== right.date) return String(left.date || "").localeCompare(String(right.date || ""));
          return String(left.person || "").localeCompare(String(right.person || ""));
        }),
      attendanceMonthNotes: [...(store.attendanceMonthNotes || [])]
        .map((entry) => sanitizeAttendanceMonthNote(entry))
        .sort((left, right) => {
          if (left.monthId !== right.monthId) return String(left.monthId || "").localeCompare(String(right.monthId || ""));
          return String(left.person || "").localeCompare(String(right.person || ""));
        }),
      attendanceWebhookEvents: [...(store.attendanceWebhookEvents || [])]
        .map((entry) => sanitizeAttendanceWebhookEvent(entry))
        .sort((left, right) => String(right.receivedAt || "").localeCompare(String(left.receivedAt || "")))
        .slice(0, 100),
      mileageClaims: [...(store.mileageClaims || [])]
        .map((entry) => sanitizeMileageClaim(entry))
        .sort((left, right) => {
          if (left.monthId !== right.monthId) return String(right.monthId || "").localeCompare(String(left.monthId || ""));
          return String(left.userName || "").localeCompare(String(right.userName || ""));
        }),
      materialRequestCatalog: sanitizeMaterialRequestCatalog(store.materialRequestCatalog),
      materialRequests: [...(store.materialRequests || [])]
        .map((entry) => sanitizeMaterialRequest(entry))
        .sort((left, right) => String(right.createdAt || "").localeCompare(String(left.createdAt || ""))),
      ramsLogic: store.ramsLogic && typeof store.ramsLogic === "object" ? store.ramsLogic : null,
      proFormaTemplate: store.proFormaTemplate && typeof store.proFormaTemplate === "object" ? sanitizeProFormaTemplate(store.proFormaTemplate) : null,
      socialPostToneVoices: Array.isArray(store.socialPostToneVoices) ? store.socialPostToneVoices : [],
      socialPostDeletedToneVoiceIds: Array.isArray(store.socialPostDeletedToneVoiceIds) ? store.socialPostDeletedToneVoiceIds : [],
      socialPostSuggestions: [...(store.socialPostSuggestions || [])]
        .map((entry) => sanitizeSocialPostSuggestion(entry))
        .sort((left, right) => String(right.createdAt || "").localeCompare(String(left.createdAt || ""))),
      socialPostQueue: [...(store.socialPostQueue || [])]
        .map((entry) => sanitizeSocialPostQueueEntry(entry))
        .sort((left, right) => String(left.scheduledFor || "").localeCompare(String(right.scheduledFor || ""))),
      vehiclePricingSettings: store.vehiclePricingSettings && typeof store.vehiclePricingSettings === "object" ? store.vehiclePricingSettings : null,
      notifications: [...(store.notifications || [])].sort((left, right) =>
        String(right.createdAt || "").localeCompare(String(left.createdAt || ""))
      ),
      pushSubscriptions: [...(store.pushSubscriptions || [])]
        .map((entry) => sanitizePushSubscription(entry))
        .sort((left, right) => {
          if (left.userId !== right.userId) return String(left.userId || "").localeCompare(String(right.userId || ""));
          return String(left.endpoint || "").localeCompare(String(right.endpoint || ""));
        }),
      coreBridgeSync: sanitizeCoreBridgeSyncState(store.coreBridgeSync),
      holidayResetVersion: Number(store.holidayResetVersion || HOLIDAY_RESET_VERSION)
    };
  return nextStore;
}

async function writeStore(store) {
  boardStoreWriteQueue = boardStoreWriteQueue.catch(() => {}).then(async () => {
      ensureStoreFile();
      const dataFile = getDataFile();
      const nextStore = prepareBoardStoreForSave(store);
      if (boardStoreCorruptionError && fs.existsSync(dataFile)) {
        try {
          JSON.parse(await fsp.readFile(dataFile, "utf8"));
          boardStoreCorruptionError = null;
        } catch (error) {
          throw boardStoreCorruptionError;
        }
      }
      // Reuse the parsed store; re-reading 241 MB on every autosave multiplies heap use.
      const previousStore = isBoardStoreCacheFresh(getBoardStoreFileSignature())
        ? { ...boardStoreCache.store, notifications: boardStoreCache.notifications }
        : (fs.existsSync(dataFile) ? safeParseStoreJson(await fsp.readFile(dataFile, "utf8")) : null) || createEmptyBoardStore();
      if (store.igloo === undefined && previousStore.igloo !== undefined) {
        nextStore.igloo = sanitizeIglooTracker(previousStore.igloo);
      }
      if (store.wipBoard === undefined && previousStore.wipBoard !== undefined) {
        nextStore.wipBoard = sanitizeWipBoardState(previousStore.wipBoard);
      }
      if (store.coreBridgeSync === undefined && previousStore.coreBridgeSync !== undefined) {
        nextStore.coreBridgeSync = sanitizeCoreBridgeSyncState(previousStore.coreBridgeSync);
      }
      await snapshotFile(dataFile, "jobs-store");
      await writeJsonFileAtomically(dataFile, nextStore);
      const savedSubscriptions = JSON.stringify(nextStore.pushSubscriptions || []);
      setBoardStoreCache(nextStore);
      const updatedStore = await dispatchPushNotifications(previousStore, nextStore);
      if (JSON.stringify(updatedStore.pushSubscriptions || []) !== savedSubscriptions) {
        await writeJsonFileAtomically(dataFile, updatedStore);
      }
      boardStoreCorruptionError = null;
      setBoardStoreCache(updatedStore);
      return updatedStore;
    });
  return boardStoreWriteQueue;
}

async function readInstallersStore() {
  ensureInstallersFile();
  const installersFile = getInstallersFile();
  const raw = await fsp.readFile(installersFile, "utf8");

  try {
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed) && installersFile !== DEFAULT_INSTALLERS_FILE && fs.existsSync(DEFAULT_INSTALLERS_FILE)) {
      const seedRaw = await fsp.readFile(DEFAULT_INSTALLERS_FILE, "utf8");
      const seedParsed = JSON.parse(seedRaw);

      if (Array.isArray(seedParsed) && seedParsed.length > 0) {
        const isSubsetOfSeed =
          parsed.length === 0 ||
          parsed.every((item) => seedParsed.some((seedItem) => String(seedItem?.id || "") === String(item?.id || "")));

        if (isSubsetOfSeed && parsed.length < seedParsed.length) {
          await fsp.writeFile(installersFile, `${JSON.stringify(seedParsed, null, 2)}\n`, "utf8");
          return seedParsed;
        }

        if (parsed.length === 0) {
          await fsp.writeFile(installersFile, `${JSON.stringify(seedParsed, null, 2)}\n`, "utf8");
          return seedParsed;
        }
      }
    }

    return Array.isArray(parsed) ? parsed : [];
  } catch (error) {
    console.error("Invalid installers store JSON, returning empty list.", error);
    return [];
  }
}

async function writeInstallersStore(installers) {
  ensureInstallersFile();
  const nextInstallers = [...installers].sort((left, right) =>
    String(left.name || "").localeCompare(String(right.name || ""))
  );
  const installersFile = getInstallersFile();
  await snapshotFile(installersFile, "installers");
  await writeTextFileAtomically(installersFile, `${JSON.stringify(nextInstallers, null, 2)}\n`);
  return nextInstallers;
}

async function readRequestsStore() {
  ensureRequestsFile();
  const raw = await fsp.readFile(getRequestsFile(), "utf8");

  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch (error) {
    console.error("Invalid requests store JSON, returning empty list.", error);
    return [];
  }
}

async function writeRequestsStore(requests) {
  ensureRequestsFile();
  const nextRequests = [...requests].sort((left, right) =>
    String(right.createdAt || "").localeCompare(String(left.createdAt || ""))
  );
  const requestsFile = getRequestsFile();
  await snapshotFile(requestsFile, "requests");
  await writeTextFileAtomically(requestsFile, `${JSON.stringify(nextRequests, null, 2)}\n`);
  return nextRequests;
}

async function inspectJsonArrayFile(file) {
  const exists = fs.existsSync(file);
  if (!exists) {
    return { file, exists: false, size: 0, count: 0 };
  }

  const raw = await fsp.readFile(file, "utf8");
  try {
    const parsed = JSON.parse(raw);
    return {
      file,
      exists: true,
      size: Buffer.byteLength(raw, "utf8"),
      count: Array.isArray(parsed) ? parsed.length : 0
    };
  } catch (error) {
    return {
      file,
      exists: true,
      size: Buffer.byteLength(raw, "utf8"),
      count: 0,
      invalidJson: true
    };
  }
}

function makeId() {
  return crypto.randomUUID();
}

function parseIsoDate(isoDate) {
  const [year, month, day] = String(isoDate || "").split("-").map(Number);
  if (!year || !month || !day) return null;
  return new Date(Date.UTC(year, month - 1, day));
}

function toIsoDate(date) {
  return dayFormatter.format(date);
}

function addDays(date, days) {
  const next = new Date(date);
  next.setUTCDate(next.getUTCDate() + days);
  return next;
}

function getTodayInLondon() {
  return parseIsoDate(dayFormatter.format(new Date()));
}

function getStartOfWeek(date) {
  const weekday = date.getUTCDay();
  const diff = weekday === 0 ? -6 : 1 - weekday;
  return addDays(date, diff);
}

function getRollingWindow(today = getTodayInLondon()) {
  return {
    start: addDays(today, -7),
    end: addDays(today, 21)
  };
}

function getStartOfMonth(date) {
  return new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), 1));
}

function getEndOfMonth(date) {
  return new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + 1, 0));
}

function addMonths(date, months) {
  return new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + months, 1));
}

function toMonthId(date) {
  return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}`;
}

function parseMonthId(value) {
  const match = String(value || "").trim().match(/^(\d{4})-(\d{2})$/);
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  if (!year || month < 1 || month > 12) return null;
  return new Date(Date.UTC(year, month - 1, 1));
}

function getCurrentMonthId() {
  return toMonthId(getStartOfMonth(getTodayInLondon()));
}

function formatMileageMonthLabel(monthId) {
  const parsed = parseMonthId(monthId);
  return parsed ? monthFormatter.format(parsed) : String(monthId || "");
}

function extractUkPostcode(value) {
  const match = String(value || "")
    .toUpperCase()
    .match(/\b([A-Z]{1,2}\d[A-Z\d]?\s*\d[A-Z]{2})\b/);
  return match ? match[1].replace(/\s+/g, "") : "";
}

async function geocodeMileagePostcode(query) {
  const postcode = extractUkPostcode(query);
  if (!postcode) return null;
  try {
    const response = await fetch(`https://api.postcodes.io/postcodes/${encodeURIComponent(postcode)}`, {
      headers: { Accept: "application/json" }
    });
    if (!response.ok) return null;
    const payload = await response.json();
    const lat = Number(payload?.result?.latitude);
    const lon = Number(payload?.result?.longitude);
    if (!Number.isFinite(lat) || !Number.isFinite(lon)) return null;
    return { lat, lon, label: payload?.result?.postcode || postcode };
  } catch (error) {
    return null;
  }
}

async function geocodeMileageLocation(query) {
  const normalized = String(query || "").trim();
  if (!normalized) return null;

  const postcodeMatch = await geocodeMileagePostcode(normalized);
  if (postcodeMatch) return postcodeMatch;

  const queryAttempts = [
    normalized,
    `${normalized}, UK`,
    `${normalized}, United Kingdom`
  ];

  for (const attempt of [...new Set(queryAttempts)]) {
    try {
      const url = new URL("https://nominatim.openstreetmap.org/search");
      url.searchParams.set("format", "jsonv2");
      url.searchParams.set("addressdetails", "1");
      url.searchParams.set("limit", "1");
      url.searchParams.set("countrycodes", "gb");
      url.searchParams.set("q", attempt);

      const response = await fetch(url, {
        headers: {
          Accept: "application/json",
          "Accept-Language": "en-GB,en;q=0.9",
          "User-Agent": "sxpreston-mileage/1.0 (https://www.sxpreston.com)"
        }
      });
      if (!response.ok) continue;
      const payload = await response.json();
      const first = Array.isArray(payload) ? payload[0] : null;
      const lat = Number(first?.lat);
      const lon = Number(first?.lon);
      if (Number.isFinite(lat) && Number.isFinite(lon)) {
        return { lat, lon, label: first?.display_name || attempt };
      }
    } catch (error) {
      continue;
    }
  }

  return null;
}

async function estimateDrivingMiles(from, to) {
  const [origin, destination] = await Promise.all([
    geocodeMileageLocation(from),
    geocodeMileageLocation(to)
  ]);

  if (!origin || !destination) {
    return { miles: 0, resolved: false, message: "Could not resolve one of those addresses." };
  }

  const routeUrl = new URL(
    `https://router.project-osrm.org/route/v1/driving/${origin.lon},${origin.lat};${destination.lon},${destination.lat}`
  );
  routeUrl.searchParams.set("overview", "false");
  const response = await fetch(routeUrl, { headers: { Accept: "application/json" } });
  if (!response.ok) {
    return { miles: 0, resolved: false, message: "Could not calculate a driving route." };
  }
  const payload = await response.json();
  const distanceMeters = Number(payload?.routes?.[0]?.distance);
  if (!Number.isFinite(distanceMeters)) {
    return { miles: 0, resolved: false, message: "Could not calculate a driving route." };
  }

  return {
    miles: Math.round((distanceMeters / 1609.344) * 10) / 10,
    resolved: true,
    origin: origin.label,
    destination: destination.label
  };
}

function getDistanceKmBetween(left, right) {
  const earthRadiusKm = 6371;
  const leftLat = Number(left?.lat);
  const leftLon = Number(left?.lon);
  const rightLat = Number(right?.lat);
  const rightLon = Number(right?.lon);
  if (![leftLat, leftLon, rightLat, rightLon].every(Number.isFinite)) return 0;
  const toRadians = (value) => (value * Math.PI) / 180;
  const dLat = toRadians(rightLat - leftLat);
  const dLon = toRadians(rightLon - leftLon);
  const a =
    Math.sin(dLat / 2) * Math.sin(dLat / 2) +
    Math.cos(toRadians(leftLat)) * Math.cos(toRadians(rightLat)) *
    Math.sin(dLon / 2) * Math.sin(dLon / 2);
  return earthRadiusKm * 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
}

function formatHospitalAddress(tags = {}) {
  const explicit = String(tags["addr:full"] || tags.address || tags["contact:address"] || "").trim();
  if (explicit) return explicit;
  return [
    tags["addr:housename"],
    tags["addr:housenumber"],
    tags["addr:street"],
    tags["addr:place"],
    tags["addr:suburb"],
    tags["addr:city"],
    tags["addr:county"],
    tags["addr:postcode"]
  ].filter(Boolean).join(", ");
}

async function reverseGeocodeHospitalAddress(lat, lon) {
  if (!Number.isFinite(lat) || !Number.isFinite(lon)) return "";
  try {
    const url = new URL("https://nominatim.openstreetmap.org/reverse");
    url.searchParams.set("format", "jsonv2");
    url.searchParams.set("lat", String(lat));
    url.searchParams.set("lon", String(lon));
    url.searchParams.set("zoom", "18");
    url.searchParams.set("addressdetails", "1");
    const response = await fetch(url, {
      headers: {
        Accept: "application/json",
        "User-Agent": "sxpreston-rams/1.0 (https://www.sxpreston.com)"
      }
    });
    if (!response.ok) return "";
    const payload = await response.json();
    const address = payload?.address || {};
    const parts = [
      address.road || address.pedestrian || address.footway,
      address.suburb || address.neighbourhood,
      address.city || address.town || address.village,
      address.county,
      address.postcode
    ].filter(Boolean);
    return parts.join(", ") || String(payload?.display_name || "").trim();
  } catch (error) {
    return "";
  }
}

async function findNearestHospitals(address) {
  const origin = await geocodeMileageLocation(address);
  if (!origin) {
    return { origin: null, hospitals: [], message: "Could not resolve the installation address." };
  }

  const query = `
    [out:json][timeout:25];
    (
      node["amenity"="hospital"](around:40000,${origin.lat},${origin.lon});
      way["amenity"="hospital"](around:40000,${origin.lat},${origin.lon});
      relation["amenity"="hospital"](around:40000,${origin.lat},${origin.lon});
    );
    out center tags;
  `;

  const response = await fetch("https://overpass-api.de/api/interpreter", {
    method: "POST",
    headers: {
      "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
      Accept: "application/json",
      "User-Agent": "sxpreston-rams/1.0 (https://www.sxpreston.com)"
    },
    body: new URLSearchParams({ data: query })
  });
  if (!response.ok) {
    return { origin, hospitals: [], message: "Could not load nearby hospitals." };
  }

  const payload = await response.json();
  const seen = new Set();
  const hospitals = await Promise.all((Array.isArray(payload?.elements) ? payload.elements : [])
    .map((element) => {
      const tags = element.tags || {};
      const lat = Number(element.lat ?? element.center?.lat);
      const lon = Number(element.lon ?? element.center?.lon);
      const name = String(tags.name || tags.operator || "Hospital").trim();
      if (!name || !Number.isFinite(lat) || !Number.isFinite(lon)) return null;
      const dedupeKey = `${name.toLowerCase()}-${Math.round(lat * 1000)}-${Math.round(lon * 1000)}`;
      if (seen.has(dedupeKey)) return null;
      seen.add(dedupeKey);
      const distanceKm = getDistanceKmBetween(origin, { lat, lon });
      const addressLabel = formatHospitalAddress(tags);
      return {
        id: String(element.id || dedupeKey),
        name,
        address: addressLabel,
        lat,
        lon,
        distanceKm: Math.round(distanceKm * 10) / 10
      };
    })
    .filter(Boolean));

  const nearestHospitalCandidates = hospitals
    .sort((left, right) => left.distanceKm - right.distanceKm)
    .slice(0, 5);

  const enrichedHospitals = await Promise.all(nearestHospitalCandidates.map(async (hospital) => {
    const addressLabel = hospital.address || await reverseGeocodeHospitalAddress(hospital.lat, hospital.lon);
    const distanceLabel = Number.isFinite(hospital.distanceKm) ? ` (${hospital.distanceKm} km)` : "";
    return {
      id: hospital.id,
      name: hospital.name,
      address: addressLabel,
      distanceKm: hospital.distanceKm,
      label: `${hospital.name}${addressLabel ? ` - ${addressLabel}` : ""}${distanceLabel}`
    };
  }));

  return { origin, hospitals: enrichedHospitals };
}

function buildMonthNavigation(today = getTodayInLondon()) {
  const currentMonth = getStartOfMonth(today);
  const previousMonths = [];
  const futureMonths = [];

  for (let offset = 1; offset <= 6; offset += 1) {
    const previousDate = addMonths(currentMonth, -offset);
    previousMonths.push({
      id: toMonthId(previousDate),
      label: monthFormatter.format(previousDate)
    });

    const futureDate = addMonths(currentMonth, offset);
    futureMonths.push({
      id: toMonthId(futureDate),
      label: monthFormatter.format(futureDate)
    });
  }

  return { previousMonths, futureMonths };
}

function getWeekdaysInRange(start, end) {
  const dates = [];
  let cursor = start;
  while (cursor <= end) {
    const day = cursor.getUTCDay();
    if (day >= 1 && day <= 5) dates.push(cursor);
    cursor = addDays(cursor, 1);
  }
  return dates;
}

function formatWeekLabel(date) {
  const weekEnd = addDays(date, 4);
  const startLabel = `${date.getUTCDate()} ${monthFormatter.format(date).split(" ")[0]}`;
  const endLabel = `${weekEnd.getUTCDate()} ${monthFormatter.format(weekEnd).split(" ")[0]}`;
  return `${startLabel} to ${endLabel}`;
}

function getEasterSunday(year) {
  const a = year % 19;
  const b = Math.floor(year / 100);
  const c = year % 100;
  const d = Math.floor(b / 4);
  const e = b % 4;
  const f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4);
  const k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31);
  const day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(Date.UTC(year, month - 1, day));
}

function nthWeekdayOfMonth(year, month, weekday, occurrence) {
  const first = new Date(Date.UTC(year, month, 1));
  const firstWeekday = first.getUTCDay();
  const delta = (weekday - firstWeekday + 7) % 7;
  return new Date(Date.UTC(year, month, 1 + delta + (occurrence - 1) * 7));
}

function lastWeekdayOfMonth(year, month, weekday) {
  const last = new Date(Date.UTC(year, month + 1, 0));
  const lastWeekday = last.getUTCDay();
  const delta = (lastWeekday - weekday + 7) % 7;
  return new Date(Date.UTC(year, month, last.getUTCDate() - delta));
}

function applySubstituteHoliday(date) {
  const weekday = date.getUTCDay();
  if (weekday === 6) return addDays(date, 2);
  if (weekday === 0) return addDays(date, 1);
  return date;
}

function getUkBankHolidays(year) {
  const easterSunday = getEasterSunday(year);
  const goodFriday = addDays(easterSunday, -2);
  const easterMonday = addDays(easterSunday, 1);
  const newYearsDay = applySubstituteHoliday(new Date(Date.UTC(year, 0, 1)));
  const earlyMay = nthWeekdayOfMonth(year, 4, 1, 1);
  const springBank = lastWeekdayOfMonth(year, 4, 1);
  const summerBank = lastWeekdayOfMonth(year, 7, 1);

  let christmasDayObserved = new Date(Date.UTC(year, 11, 25));
  let boxingDayObserved = new Date(Date.UTC(year, 11, 26));
  const christmasWeekday = christmasDayObserved.getUTCDay();
  const boxingWeekday = boxingDayObserved.getUTCDay();

  if (christmasWeekday === 6) {
    christmasDayObserved = new Date(Date.UTC(year, 11, 27));
    boxingDayObserved = new Date(Date.UTC(year, 11, 28));
  } else if (christmasWeekday === 0) {
    christmasDayObserved = new Date(Date.UTC(year, 11, 27));
    boxingDayObserved = new Date(Date.UTC(year, 11, 26));
  } else if (boxingWeekday === 6 || boxingWeekday === 0) {
    boxingDayObserved = new Date(Date.UTC(year, 11, 28));
  }

  return [
    { date: toIsoDate(newYearsDay), label: "New Year's Day" },
    { date: toIsoDate(goodFriday), label: "Good Friday" },
    { date: toIsoDate(easterMonday), label: "Easter Monday" },
    { date: toIsoDate(earlyMay), label: "Early May Bank Holiday" },
    { date: toIsoDate(springBank), label: "Spring Bank Holiday" },
    { date: toIsoDate(summerBank), label: "Summer Bank Holiday" },
    { date: toIsoDate(christmasDayObserved), label: "Christmas Day" },
    { date: toIsoDate(boxingDayObserved), label: "Boxing Day" }
  ];
}

function getHolidayMap(start, end) {
  const years = new Set([start.getUTCFullYear(), end.getUTCFullYear()]);
  const map = new Map();
  for (const year of years) {
    getUkBankHolidays(year).forEach((holiday) => {
      map.set(holiday.date, holiday.label);
    });
  }
  return map;
}

function buildBoardRows(jobs, staffHolidays, options = {}) {
  const today = options.today || getTodayInLondon();
  const mode = options.mode === "month" ? "month" : "rolling";
  const start = options.start || (mode === "month" ? getStartOfMonth(today) : getRollingWindow(today).start);
  const end = options.end || (mode === "month" ? getEndOfMonth(today) : getRollingWindow(today).end);
  const weekdayDates = getWeekdaysInRange(start, end);
  const holidayMap = getHolidayMap(start, end);
  const todayIso = toIsoDate(today);
  const displayStaffHolidays = getDisplayStaffHolidays(
    staffHolidays || [],
    toIsoDate(start),
    toIsoDate(end),
    Array.isArray(options.birthdayEntries) ? options.birthdayEntries : []
  );
  const displayHolidayEvents = (options.holidayEvents || []).filter((event) => {
    const eventDate = String(event?.date || "");
    return eventDate >= toIsoDate(start) && eventDate <= toIsoDate(end);
  });
  const displaySubcontractorEvents = (options.subcontractorEvents || []).filter((event) => {
    const eventDate = String(event?.date || "");
    return eventDate >= toIsoDate(start) && eventDate <= toIsoDate(end);
  });

  const jobsByDate = jobs.reduce((map, job) => {
    if (!isValidIsoDate(job.date)) {
      return map;
    }
    const existing = map.get(job.date) || [];
    existing.push(job);
    map.set(job.date, existing);
    return map;
  }, new Map());

  const unscheduled = jobs
    .filter((job) => !isValidIsoDate(job.date))
    .sort((left, right) => String(left.customerName || "").localeCompare(String(right.customerName || "")));

  const staffHolidaysByDate = displayStaffHolidays.reduce((map, entry) => {
    const existing = map.get(entry.date) || [];
    existing.push(entry);
    map.set(entry.date, existing);
    return map;
  }, new Map());
  const holidayEventsByDate = displayHolidayEvents.reduce((map, entry) => {
    const existing = map.get(entry.date) || [];
    existing.push(entry);
    map.set(entry.date, existing);
    return map;
  }, new Map());
  const subcontractorEventsByDate = displaySubcontractorEvents.reduce((map, entry) => {
    const existing = map.get(entry.date) || [];
    existing.push(entry);
    map.set(entry.date, existing);
    return map;
  }, new Map());

  const rows = weekdayDates.map((date) => {
    const isoDate = toIsoDate(date);
    const sameDayJobs = (jobsByDate.get(isoDate) || []).sort((left, right) =>
      String(left.customerName || "").localeCompare(String(right.customerName || ""))
    );
      const sameDayStaffHolidays = (staffHolidaysByDate.get(isoDate) || []).sort((left, right) =>
        String(left.person || "").localeCompare(String(right.person || ""))
      );
      const sameDayHolidayEvents = (holidayEventsByDate.get(isoDate) || []).sort((left, right) =>
        String(left.title || "").localeCompare(String(right.title || ""))
      );
      const sameDaySubcontractorEvents = (subcontractorEventsByDate.get(isoDate) || []).sort((left, right) =>
        String(left.label || "").localeCompare(String(right.label || ""))
      );

      return {
        isoDate,
      dayLabel: weekdayFormatter.format(date).toUpperCase(),
      dayNumber: String(date.getUTCDate()).padStart(2, "0"),
      fullDateLabel: longDateFormatter.format(date),
        bankHoliday: holidayMap.get(isoDate) || "",
        staffHolidays: sameDayStaffHolidays,
        holidayEvents: sameDayHolidayEvents,
        subcontractorEvents: sameDaySubcontractorEvents,
        isToday: isoDate === todayIso,
        isPast: isoDate < todayIso,
        jobs: sameDayJobs
    };
  });

  const weeks = [];
  const weekMap = new Map();
  rows.forEach((row) => {
    const rowDate = parseIsoDate(row.isoDate);
    const weekStart = getStartOfWeek(rowDate);
    const weekId = toIsoDate(weekStart);
    if (!weekMap.has(weekId)) {
      weekMap.set(weekId, {
        id: weekId,
        label: formatWeekLabel(weekStart),
        rows: []
      });
      weeks.push(weekMap.get(weekId));
    }
    weekMap.get(weekId).rows.push(row);
  });

  return {
    generatedAt: new Date().toISOString(),
    mode,
    today: todayIso,
    start: toIsoDate(start),
    end: toIsoDate(end),
    rangeLabel:
      mode === "month"
        ? monthFormatter.format(start)
        : `${start.getUTCDate()} ${monthFormatter.format(start).split(" ")[0]} to ${end.getUTCDate()} ${monthFormatter.format(end).split(" ")[0]}`,
    weeks,
    unscheduled
  };
}

function buildBirthdayEntriesForRange(store, startIso, endIso) {
  const startYear = getHolidayYearStartForIsoDate(startIso) || getCurrentHolidayYearStart();
  const endYear = getHolidayYearStartForIsoDate(endIso) || startYear;
  const entries = [];

  for (let yearStart = startYear; yearStart <= endYear; yearStart += 1) {
    const allowanceRows = buildBaseHolidayAllowanceRows(store, yearStart);
    entries.push(...buildBirthdayHolidayEntries(allowanceRows, yearStart));
  }

  return entries;
}

async function inspectBoardStoreFile(file) {
  const stats = await fsp.stat(file);
  const raw = await fsp.readFile(file, "utf8");
  const parsed = JSON.parse(raw);
  const jobs = Array.isArray(parsed) ? parsed : Array.isArray(parsed?.jobs) ? parsed.jobs : [];
  const dates = jobs.map((job) => String(job?.date || "")).filter(isValidIsoDate).sort();
  return {
    name: path.basename(file),
    size: stats.size,
    modifiedAt: stats.mtime.toISOString(),
    jobCount: jobs.length,
    referencedJobCount: jobs.filter((job) => String(job?.orderReference || "").trim()).length,
    firstJobDate: dates[0] || "",
    lastJobDate: dates[dates.length - 1] || ""
  };
}

async function recoverHistoricalJobsFromBackups() {
  const cutoff = toIsoDate(getStartOfMonth(getTodayInLondon()));
  const currentStore = await readStore();
  const currentJobs = Array.isArray(currentStore.jobs) ? currentStore.jobs : [];
  const protectedJobs = currentJobs.filter((job) => String(job?.date || "") >= cutoff);
  const getProtectedSignature = (jobs) => JSON.stringify(
    [...jobs].sort((left, right) => {
      const dateDifference = String(left?.date || "").localeCompare(String(right?.date || ""));
      return dateDifference || String(left?.id || "").localeCompare(String(right?.id || ""));
    })
  );
  const protectedSignature = getProtectedSignature(protectedJobs);
  const backupDirectory = path.join(path.dirname(getDataFile()), "backups");
  const names = fs.existsSync(backupDirectory)
    ? (await fsp.readdir(backupDirectory)).filter((name) => /^jobs-store-\d+.*\.json$/i.test(name))
    : [];
  const recoveredHistoricalJobs = new Map();
  const recoverySources = [];
  const getRecoveryKey = (job) => String(job?.id || "").trim() || [
    job?.date,
    job?.orderReference,
    job?.customerName,
    job?.description
  ].map((value) => String(value || "").trim().toLowerCase()).join("|");

  for (const name of names.sort()) {
    try {
      const parsed = JSON.parse(await fsp.readFile(path.join(backupDirectory, name), "utf8"));
      const jobs = Array.isArray(parsed) ? parsed : Array.isArray(parsed?.jobs) ? parsed.jobs : [];
      const historicalJobs = jobs.filter((job) => {
        const date = String(job?.date || "");
        return isValidIsoDate(date) && date < cutoff;
      });
      if (historicalJobs.length) {
        recoverySources.push({ name, jobCount: historicalJobs.length });
        historicalJobs.forEach((job) => recoveredHistoricalJobs.set(getRecoveryKey(job), job));
      }
    } catch (error) {
      console.error(`Could not inspect historical recovery backup ${name}.`, error.message || error);
    }
  }

  if (!recoveredHistoricalJobs.size) {
    return { changed: false, cutoff, restored: 0, backups: [], reason: "No backup contains historical jobs." };
  }

  const currentHistoricalJobs = currentJobs.filter((job) => String(job?.date || "") < cutoff);
  const mergedHistoricalJobs = new Map();
  recoveredHistoricalJobs.forEach((job, key) => mergedHistoricalJobs.set(key, job));
  currentHistoricalJobs.forEach((job) => mergedHistoricalJobs.set(getRecoveryKey(job), job));
  const nextJobs = [...mergedHistoricalJobs.values(), ...protectedJobs];
  const nextProtectedJobs = nextJobs.filter((job) => String(job?.date || "") >= cutoff);
  if (getProtectedSignature(nextProtectedJobs) !== protectedSignature) {
    throw new Error(`Historical recovery aborted because jobs dated ${cutoff} or later would change.`);
  }
  const restored = nextJobs.length - currentJobs.length;
  if (restored <= 0) {
    return { changed: false, cutoff, restored: 0, backups: recoverySources, reason: "Current store already contains all recoverable history." };
  }

  await snapshotFile(getDataFile(), "jobs-store-pre-history-recovery", 40);
  const savedStore = await writeStore({ ...currentStore, jobs: nextJobs });
  const savedProtectedJobs = savedStore.jobs.filter((job) => String(job?.date || "") >= cutoff);
  if (getProtectedSignature(savedProtectedJobs) !== protectedSignature) {
    throw new Error(`Historical recovery verification failed because jobs dated ${cutoff} or later changed.`);
  }
  return {
    changed: true,
    cutoff,
    restored,
    backups: recoverySources,
    historicalJobCount: mergedHistoricalJobs.size
  };
}

function buildInstallationValueSummary(store, today = getTodayInLondon()) {
  const currentMonthStart = getStartOfMonth(today);
  const previousMonthStart = getStartOfMonth(addMonths(today, -1));
  const currentMonthId = toIsoDate(currentMonthStart).slice(0, 7);
  const previousMonthId = toIsoDate(previousMonthStart).slice(0, 7);
  const getMonthWeekRanges = (monthStart) => {
    const monthEnd = getEndOfMonth(monthStart);
    const ranges = [];
    for (let cursor = getStartOfWeek(monthStart); cursor <= monthEnd; cursor = addDays(cursor, 7)) {
      ranges.push({
        start: cursor < monthStart ? monthStart : cursor,
        end: addDays(cursor, 6) > monthEnd ? monthEnd : addDays(cursor, 6)
      });
    }
    return ranges;
  };
  const currentWeekRanges = getMonthWeekRanges(currentMonthStart);
  const previousWeekRanges = getMonthWeekRanges(previousMonthStart);
  const values = Array.from({ length: currentWeekRanges.length }, () => ({ current: 0, previous: 0 }));
  const linkedValues = new Map();
  const linkedCards = [
    ...(Array.isArray(store?.designBoard?.cards) ? store.designBoard.cards : []),
    ...(Array.isArray(store?.filteringBoard?.cards) ? store.filteringBoard.cards : [])
  ];
  linkedCards.forEach((card) => {
    const value = Number(card?.jobTotalExVat || 0);
    if (!Number.isFinite(value) || value <= 0) return;
    const reference = String(card?.orderReference || "").trim().toLowerCase();
    if (reference) linkedValues.set(reference, value);
  });

  let currentTotal = 0;
  let previousTotal = 0;
  const jobs = Array.isArray(store?.jobs) ? store.jobs : [];
  const getDuplicateReference = (job) => getCoreBridgeReferenceFamilyKey(job?.orderReference || "");
  const latestJobByReference = new Map();
  jobs.forEach((job, index) => {
    const reference = getDuplicateReference(job);
    if (!reference) return;
    const existing = latestJobByReference.get(reference);
    const date = String(job?.date || "");
    if (!existing || date > existing.date || (date === existing.date && index > existing.index)) {
      latestJobByReference.set(reference, { job, date, index });
    }
  });

  jobs
    .forEach((job) => {
      const jobDate = parseIsoDate(job?.date);
      const storedValue = Number(job?.jobTotalExVat || 0);
      const linkedValue = getCoreBridgeReferenceFamily(job?.orderReference || "")
        .map((reference) => linkedValues.get(reference.toLowerCase()) || 0)
        .find((value) => value > 0) || 0;
      const value = storedValue > 0 ? storedValue : linkedValue;
      if (!jobDate || !Number.isFinite(value) || value <= 0) return;
      const referenceKey = getDuplicateReference(job);
      if (referenceKey && latestJobByReference.get(referenceKey)?.job !== job) return;
      const monthId = toIsoDate(jobDate).slice(0, 7);
      const weekRanges = monthId === currentMonthId ? currentWeekRanges : previousWeekRanges;
      const weekIndex = weekRanges.findIndex((range) => jobDate >= range.start && jobDate <= range.end);
      if (monthId === currentMonthId && values[weekIndex]) {
        values[weekIndex].current += value;
        currentTotal += value;
      } else if (monthId === previousMonthId && values[weekIndex]) {
        values[weekIndex].previous += value;
        previousTotal += value;
      }
    });

  const buildPeriod = (label, current, previous, isTotal = false) => {
    const roundedCurrent = Math.round(current * 100) / 100;
    const roundedPrevious = Math.round(previous * 100) / 100;
    return {
      label,
      current: roundedCurrent,
      previous: roundedPrevious,
      changePercent: roundedPrevious > 0 ? Math.round(((roundedCurrent - roundedPrevious) / roundedPrevious) * 100) : null,
      progress: Math.max(roundedCurrent, roundedPrevious) > 0
        ? Math.round((roundedCurrent / Math.max(roundedCurrent, roundedPrevious)) * 100)
        : 0,
      isTotal
    };
  };

  return {
    monthId: currentMonthId,
    periods: [
      ...values.map((value, index) => buildPeriod(`Week ${index + 1}`, value.current, value.previous)),
      buildPeriod("Month total", currentTotal, previousTotal, true)
    ]
  };
}

function buildBoardRowsFromStore(store, options = {}) {
  const today = options.today || getTodayInLondon();
  const mode = options.mode === "month" ? "month" : options.mode === "range" ? "range" : "rolling";
  const rangeStart = options.start || (mode === "month" ? getStartOfMonth(today) : getRollingWindow(today).start);
  const rangeEnd = options.end || (mode === "month" ? getEndOfMonth(today) : getRollingWindow(today).end);
  const birthdayEntries = buildBirthdayEntriesForRange(store, toIsoDate(rangeStart), toIsoDate(rangeEnd));
  return {
    ...buildBoardRows(store.jobs, store.holidays, {
      ...options,
      today,
      mode,
      start: rangeStart,
      end: rangeEnd,
      birthdayEntries,
      holidayEvents: store.holidayEvents || [],
      subcontractorEvents: store.subcontractorEvents || []
    }),
    valueSummary: buildInstallationValueSummary(store, today)
  };
}

function sanitizeMorningMeetingTalkingPoints(payload = {}) {
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) return {};
  return Object.fromEntries(
    Object.entries(payload)
      .filter(([date, value]) => /^\d{4}-\d{2}-\d{2}$/.test(date) && String(value || "").trim())
      .map(([date, value]) => [date, String(value || "").trim().slice(0, 10000)])
  );
}

function getNextWorkingDayIso(date) {
  let candidate = addDays(date, 1);
  while ([0, 6].includes(candidate.getUTCDay())) candidate = addDays(candidate, 1);
  return toIsoDate(candidate);
}

function getMorningMeetingAdjacentInstallDate(jobs, today, direction) {
  const immediate = addDays(today, direction);
  const immediateIso = toIsoDate(immediate);
  const hasJobs = (isoDate) => jobs.some((job) => String(job?.date || "") === isoDate);
  if (hasJobs(immediateIso)) return immediateIso;

  const todayDay = today.getUTCDay();
  const shouldCrossWeekend = (direction > 0 && todayDay === 5) || (direction < 0 && todayDay === 1);
  if (!shouldCrossWeekend) return immediateIso;

  for (let offset = 2; offset <= 3; offset += 1) {
    const candidate = addDays(today, direction * offset);
    const candidateIso = toIsoDate(candidate);
    if (hasJobs(candidateIso) || ![0, 6].includes(candidate.getUTCDay())) return candidateIso;
  }
  return immediateIso;
}

function buildMorningMeetingPayload(store, today = getTodayInLondon()) {
  const todayIso = toIsoDate(today);
  const jobs = Array.isArray(store?.jobs) ? store.jobs : [];
  const yesterdayIso = getMorningMeetingAdjacentInstallDate(jobs, today, -1);
  const tomorrowIso = getMorningMeetingAdjacentInstallDate(jobs, today, 1);
  const tomorrowMeetingIso = getNextWorkingDayIso(today);
  const talkingPoints = sanitizeMorningMeetingTalkingPoints(store?.morningMeetingTalkingPoints);
  const filteringCards = sanitizeFilteringBoardState(store?.filteringBoard).cards;
  const sortJobs = (items) => [...items].sort((left, right) =>
    String(left?.customerName || "").localeCompare(String(right?.customerName || ""))
  );

  return {
    generatedAt: new Date().toISOString(),
    todayIso,
    yesterdayIso,
    tomorrowIso,
    tomorrowMeetingIso,
    todayTalkingPoints: talkingPoints[todayIso] || "",
    tomorrowTalkingPoints: talkingPoints[tomorrowMeetingIso] || "",
    yesterdayJobs: toPublicJobs(sortJobs(jobs.filter((job) => String(job?.date || "") === yesterdayIso))),
    todayJobs: toPublicJobs(sortJobs(jobs.filter((job) => String(job?.date || "") === todayIso))),
    tomorrowJobs: toPublicJobs(sortJobs(jobs.filter((job) => String(job?.date || "") === tomorrowIso))),
    approvedYesterday: filteringCards
      .filter((card) => {
        const approvedAt = new Date(card?.approvedAt || "");
        return Number.isFinite(approvedAt.getTime()) && toIsoDate(approvedAt) === yesterdayIso;
      })
      .sort((left, right) => String(left?.approvedAt || "").localeCompare(String(right?.approvedAt || "")))
  };
}

function sanitizeMustangText(value = "", limit = 600) {
  return String(value || "").replace(/\r\n/g, "\n").trim().slice(0, limit);
}

function sanitizeMustangUrl(value = "") {
  const url = String(value || "").trim();
  if (!url) return "";
  if (/^https?:\/\//i.test(url)) return url.slice(0, 2000);
  return `https://${url}`.slice(0, 2000);
}

function sanitizeMustangSpecDetail(entry = {}, index = 0) {
  return {
    id: sanitizeMustangText(entry.id || `spec-${index + 1}`, 80) || `spec-${index + 1}`,
    label: sanitizeMustangText(entry.label, 80),
    value: sanitizeMustangText(entry.value, 300)
  };
}

function sanitizeMustangList(values = [], fallback = []) {
  const source = Array.isArray(values) ? values : fallback;
  const seen = new Set();
  const list = source
    .map((value) => sanitizeMustangText(value, 80))
    .filter((value) => {
      const key = value.toLowerCase();
      if (!value || seen.has(key)) return false;
      seen.add(key);
      return true;
    });
  return list.length ? list : fallback.map((value) => sanitizeMustangText(value, 80)).filter(Boolean);
}

function inferMustangPartCategory(entry = {}) {
  const text = `${entry.part || ""} ${entry.partNumber || ""} ${entry.supplier || ""}`.toLowerCase();
  if (/clutch|fork|transmission/.test(text)) return "Transmission";
  if (/relay|spark|dakota|radio|speaker|led|light|dash/.test(text)) {
    if (/tail|led light/.test(text)) return "Lighting";
    if (/dakota|radio|speaker/.test(text)) return "Interior";
    return "Electrical";
  }
  if (/radiator|hose|cool/.test(text)) return "Cooling";
  if (/brake|latch|door|handle|screw/.test(text)) return "Body & Hardware";
  return "Engine";
}

function sanitizeMustangPart(entry = {}) {
  const eta = entry.eta !== undefined ? entry.eta : entry.dateOrdered;
  const category = sanitizeMustangText(entry.category, 80) || inferMustangPartCategory(entry);
  const stage = sanitizeMustangText(entry.stage, 80) || (entry.eta ? "Ordered" : "Wishlist");
  return {
    id: sanitizeMustangText(entry.id || makeId(), 80) || makeId(),
    part: sanitizeMustangText(entry.part, 160),
    partNumber: sanitizeMustangText(entry.partNumber, 160),
    supplier: sanitizeMustangText(entry.supplier, 160),
    eta: sanitizeMustangText(eta, 80),
    category,
    stage,
    highlight: Boolean(entry.highlight),
    url: sanitizeMustangUrl(entry.url)
  };
}

function sanitizeMustangPhoto(entry = {}, index = 0) {
  const src = String(entry.src || "").trim();
  const storageName = path.basename(String(entry.storageName || "").trim());
  return {
    id: sanitizeMustangText(entry.id || `photo-${index + 1}`, 80) || `photo-${index + 1}`,
    src: /^data:image\/(png|jpe?g|webp|gif);base64,/i.test(src) || /^https?:\/\//i.test(src) ? src.slice(0, 3500000) : "",
    storageName,
    contentType: sanitizeMustangText(entry.contentType || "image/jpeg", 80) || "image/jpeg",
    size: Math.max(0, Number(entry.size) || 0),
    caption: sanitizeMustangText(entry.caption, 160),
    uploadedAt: sanitizeMustangText(entry.uploadedAt || new Date().toISOString(), 80)
  };
}

function toPublicMustangPhoto(entry = {}, index = 0) {
  const photo = sanitizeMustangPhoto(entry, index);
  if (photo.storageName) {
    return {
      ...photo,
      src: `/api/mustang/photos/${encodeURIComponent(photo.id)}`
    };
  }
  return photo;
}

function toPublicMustangTracker(payload = {}) {
  const tracker = sanitizeMustangTracker(payload);
  return {
    ...tracker,
    photos: tracker.photos.map((entry, index) => toPublicMustangPhoto(entry, index)).filter((entry) => entry.src)
  };
}

async function storeMustangPhotoUploads(photos = []) {
  const uploadDirectory = getMustangUploadsDir();
  const stored = [];
  for (const [index, entry] of (Array.isArray(photos) ? photos : []).entries()) {
    const photo = sanitizeMustangPhoto(entry, index);
    const decoded = decodeDataUrl(photo.src);
    const isSupportedImage = decoded && /^image\/(png|jpe?g|webp|gif)$/i.test(decoded.contentType || "");
    if (isSupportedImage) {
      const id = photo.id || makeId();
      const extension = extensionForContentType(decoded.contentType) || ".jpg";
      const storageName = `${id}-${Date.now()}${extension}`;
      await fsp.mkdir(uploadDirectory, { recursive: true });
      await fsp.writeFile(path.join(uploadDirectory, storageName), decoded.buffer);
      stored.push({
        id,
        storageName,
        contentType: decoded.contentType,
        size: decoded.buffer.length,
        caption: photo.caption,
        uploadedAt: photo.uploadedAt || new Date().toISOString()
      });
      continue;
    }
    stored.push(photo);
  }
  return stored.filter((entry) => entry.storageName || /^https?:\/\//i.test(entry.src || ""));
}

async function prepareMustangTrackerForSave(payload = {}) {
  const tracker = sanitizeMustangTracker({
    ...(payload || {}),
    photos: [],
    updatedAt: payload.updatedAt
  });
  tracker.photos = await storeMustangPhotoUploads(Array.isArray(payload.photos) ? payload.photos : []);
  return tracker;
}

function hasInlineMustangPhotos(payload = {}) {
  return (Array.isArray(payload.photos) ? payload.photos : []).some((entry) =>
    /^data:image\/(png|jpe?g|webp|gif);base64,/i.test(String(entry?.src || "").trim())
  );
}

async function migrateMustangInlinePhotos(store) {
  if (!store?.mustang || !hasInlineMustangPhotos(store.mustang)) return store;
  store.mustang = await prepareMustangTrackerForSave(store.mustang);
  return writeStore(store);
}

function sanitizeMustangTracker(payload = {}) {
  const source = payload && typeof payload === "object" && !Array.isArray(payload) ? payload : {};
  const defaultParts = DEFAULT_MUSTANG_SPEC.parts.map((part) => sanitizeMustangPart(part));
  const hasSource = Boolean(payload && typeof payload === "object" && !Array.isArray(payload));
  const details = Array.isArray(source.details)
    ? source.details
    : DEFAULT_MUSTANG_SPEC.details;
  const parts = Array.isArray(source.parts)
    ? source.parts
    : defaultParts;
  const sanitizedParts = parts
    .map((entry) => sanitizeMustangPart(entry))
    .filter((entry) => entry.part || entry.partNumber || entry.supplier || entry.eta || entry.url);
  const categories = sanitizeMustangList(
    [...(Array.isArray(source.categories) ? source.categories : DEFAULT_MUSTANG_SPEC.categories), ...sanitizedParts.map((entry) => entry.category)],
    DEFAULT_MUSTANG_SPEC.categories
  );
  const stages = sanitizeMustangList(
    [...(Array.isArray(source.stages) ? source.stages : DEFAULT_MUSTANG_SPEC.stages), ...sanitizedParts.map((entry) => entry.stage)],
    DEFAULT_MUSTANG_SPEC.stages
  );
  return {
    title: sanitizeMustangText(hasSource && source.title !== undefined ? source.title : DEFAULT_MUSTANG_SPEC.title, 160),
    categories,
    stages,
    details: details
      .map((entry, index) => sanitizeMustangSpecDetail(entry, index))
      .filter((entry) => entry.label || entry.value),
    history: sanitizeMustangText(hasSource && source.history !== undefined ? source.history : DEFAULT_MUSTANG_SPEC.history, 6000),
    parts: sanitizedParts,
    photos: (Array.isArray(source.photos) ? source.photos : DEFAULT_MUSTANG_SPEC.photos)
      .map((entry, index) => sanitizeMustangPhoto(entry, index))
      .filter((entry) => entry.src || entry.storageName),
    updatedAt: sanitizeMustangText(source.updatedAt, 80)
  };
}

function sanitizeIglooText(value = "", limit = 600) {
  return String(value || "").replace(/\r\n/g, "\n").trim().slice(0, limit);
}

function toIglooId(value = "") {
  return sanitizeIglooText(value, 120)
    .toLowerCase()
    .replace(/&/g, "and")
    .replace(/[^a-z0-9]+/g, "-")
    .replace(/^-+|-+$/g, "");
}

function sanitizeIglooUrl(value = "") {
  const url = String(value || "").trim();
  if (!url) return "";
  if (/^https?:\/\//i.test(url)) return url.slice(0, 2000);
  return ("https://" + url).slice(0, 2000);
}

function sanitizeIglooTemplateStatus(value = "", fallbackTested = false) {
  const normalized = String(value || "").trim().toLowerCase();
  if (["good", "wrong", "untested"].includes(normalized)) return normalized;
  return fallbackTested ? "good" : "untested";
}

function sanitizeIglooStorageName(value = "") {
  return path.basename(sanitizeIglooText(value, 240));
}

function getIglooStoredImageUrl(cooler = {}) {
  if (!cooler?.id) return "";
  const storageName = sanitizeIglooStorageName(cooler?.imageStorageName);
  const version = storageName || sanitizeIglooText(cooler?.updatedAt, 80) || String(cooler?.sortOrder || "");
  return "/api/igloo/images/" + encodeURIComponent(cooler.id) + (version ? "?v=" + encodeURIComponent(version) : "");
}

async function findLatestIglooUploadForCooler(directory, coolerId) {
  const safeCoolerId = sanitizeIglooText(coolerId, 120);
  if (!safeCoolerId) return "";
  try {
    const entries = await fsp.readdir(directory, { withFileTypes: true });
    const candidates = [];
    for (const entry of entries) {
      if (!entry.isFile() || !entry.name.startsWith(safeCoolerId + "-")) continue;
      const filePath = path.join(directory, entry.name);
      try {
        const stat = await fsp.stat(filePath);
        candidates.push({ name: entry.name, mtimeMs: stat.mtimeMs });
      } catch {
        // Ignore files that disappear during lookup.
      }
    }
    candidates.sort((left, right) => right.mtimeMs - left.mtimeMs);
    return candidates[0]?.name || "";
  } catch {
    return "";
  }
}

function sanitizeIglooCompletionPhoto(entry = {}, index = 0) {
  const id = sanitizeIglooText(entry.id || crypto.randomUUID(), 80);
  const storageName = sanitizeIglooStorageName(entry.storageName);
  return {
    id,
    storageName,
    fileName: sanitizeIglooText(entry.fileName || "Completion photo " + (index + 1), 240),
    contentType: sanitizeIglooText(entry.contentType || "image/jpeg", 80) || "image/jpeg",
    size: Math.max(0, Number(entry.size) || 0),
    uploadedAt: sanitizeIglooText(entry.uploadedAt, 80)
  };
}

function getIglooImageUrl(model = "") {
  const cleanModel = String(model || "").replace(/\s*\([^)]*\)/g, "").trim();
  const known = {
    "Legacy 54": "https://www.igloocoolers.com/cdn/shop/files/00050655-F.jpg?v=1711034797&width=400",
    "Trailmate 25": "https://www.igloocoolers.com/cdn/shop/files/00033130-F.jpg?v=1770966739&width=400",
    "Party Bar 125": "https://www.igloocoolers.com/cdn/shop/files/00035144-F.jpg?v=1742419718&width=400"
  };
  return known[cleanModel] || "";
}

function getIglooProductUrl(model = "") {
  const cleanModel = String(model || "").replace(/\s*\([^)]*\)/g, "").trim();
  const known = {
    "Legacy 54": "https://www.igloocoolers.com/products/legacy-54-qt-cooler",
    "Playmate Mini": "https://www.campingworld.com/igloo-retro-playmate-mini-4-quart-cooler-728206.html",
    "Trailmate 52 Roller": "https://www.dickssportinggoods.com/p/igloo-trailmate-52-quart-roller-cooler-23iglu52qttrlmtrlrec/23iglu52qttrlmtrlrec"
  };
  return known[cleanModel] || ("https://www.igloocoolers.com/search?q=" + encodeURIComponent(cleanModel));
}

function createDefaultIglooCoolers() {
  return IGLOO_COOLER_FAMILIES.flatMap(([family, models]) =>
    models.map((model) => ({
      id: toIglooId(family + "-" + model),
      family,
      model,
      imageUrl: getIglooImageUrl(model),
      productUrl: getIglooProductUrl(model),
      imageStorageName: "",
      imageFileName: "",
      imageContentType: "",
      material: "",
      startingPrice: "",
      templateStatus: "untested",
      templateTested: false,
      clientNote: "",
      templatePdfStorageName: "",
      templatePdfFileName: "",
      templatePdfContentType: "application/pdf",
      templatePdfSize: 0,
      completionPhotos: [],
      notes: "",
      updatedAt: ""
    }))
  );
}


function hasIglooUserData(cooler = {}, fallback = {}) {
  const status = sanitizeIglooTemplateStatus(cooler.templateStatus, Boolean(cooler.templateTested));
  return Boolean(
    sanitizeIglooStorageName(cooler.imageStorageName) ||
    sanitizeIglooStorageName(cooler.templatePdfStorageName || cooler.storageName) ||
    (Array.isArray(cooler.completionPhotos) && cooler.completionPhotos.some((photo) => sanitizeIglooStorageName(photo?.storageName))) ||
    sanitizeIglooText(cooler.clientNote, 1200) ||
    sanitizeIglooText(cooler.notes, 2000) ||
    sanitizeIglooText(cooler.material, 80) ||
    sanitizeIglooText(cooler.startingPrice, 80) ||
    status !== "untested" ||
    (sanitizeIglooUrl(cooler.imageUrl) && sanitizeIglooUrl(cooler.imageUrl) !== sanitizeIglooUrl(fallback.imageUrl)) ||
    (sanitizeIglooUrl(cooler.productUrl) && sanitizeIglooUrl(cooler.productUrl) !== sanitizeIglooUrl(fallback.productUrl))
  );
}
function getIglooRecoveryScore(payload = {}) {
  const tracker = sanitizeIglooTracker(payload);
  const defaults = createDefaultIglooCoolers();
  const defaultLookup = new Map(defaults.map((entry, index) => [entry.id, sanitizeIglooCooler(entry, index)]));
  const userDataScore = tracker.coolers.reduce((score, cooler) => {
    const fallback = defaultLookup.get(cooler.id) || {};
    let nextScore = score;
    if (hasIglooUserData(cooler, fallback)) nextScore += 100;
    if (sanitizeIglooStorageName(cooler.imageStorageName)) nextScore += 25;
    if (sanitizeIglooStorageName(cooler.templatePdfStorageName || cooler.storageName)) nextScore += 25;
    if (Array.isArray(cooler.completionPhotos)) nextScore += cooler.completionPhotos.filter((photo) => sanitizeIglooStorageName(photo?.storageName)).length * 10;
    if (!defaultLookup.has(cooler.id)) nextScore += 8;
    return nextScore;
  }, 0);
  const deletedScore = (Array.isArray(tracker.deletedCoolerIds) ? tracker.deletedCoolerIds.length : 0) * 8;
  const manualOrderScore = Number(tracker.orderVersion || 0) >= 2 ? 5 : 0;
  const missingDefaultCount = defaults.filter((entry) => !tracker.coolers.some((cooler) => cooler.id === entry.id)).length;
  const missingDefaultScore = Number(tracker.orderVersion || 0) >= 2 ? Math.min(20, missingDefaultCount) : 0;
  return userDataScore + deletedScore + manualOrderScore + missingDefaultScore;
}

async function recoverIglooTrackerFromBackupsIfReset(currentIgloo) {
  const currentTracker = sanitizeIglooTracker(currentIgloo);
  const currentScore = getIglooRecoveryScore(currentTracker);
  if (currentScore > 0) return { tracker: currentTracker, recovered: false };
  const backupDirectory = path.join(path.dirname(getDataFile()), "backups");
  if (!fs.existsSync(backupDirectory)) return { tracker: currentTracker, recovered: false };
  const names = (await fsp.readdir(backupDirectory)).filter((name) => /^jobs-store-\d+.*\.json$/i.test(name));
  let best = null;
  for (const name of names) {
    try {
      const parsed = JSON.parse(await fsp.readFile(path.join(backupDirectory, name), "utf8"));
      if (!parsed || typeof parsed !== "object" || Array.isArray(parsed) || parsed.igloo === undefined) continue;
      const tracker = sanitizeIglooTracker(parsed.igloo);
      const score = getIglooRecoveryScore(tracker);
      if (score > 0 && (!best || score > best.score || (score === best.score && name > best.name))) {
        best = { name, score, tracker };
      }
    } catch (error) {
      console.error(`Could not inspect IGLOO recovery backup ${name}.`, error.message || error);
    }
  }
  if (!best) return { tracker: currentTracker, recovered: false };
  console.warn(`[igloo] Restoring catalogue from backup ${best.name} because current IGLOO state looked reset.`);
  return { tracker: best.tracker, recovered: true, source: best.name, score: best.score };
}

async function updateIglooTracker(mutator) {
  iglooUpdateQueue = iglooUpdateQueue
    .catch(() => {})
    .then(async () => {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const result = await mutator(tracker, store);
      store.igloo = tracker;
      const updated = await writeStore(store);
      return { updated, result };
    });
  return iglooUpdateQueue;
}

function sanitizeIglooCooler(entry = {}, index = 0) {
  const family = sanitizeIglooText(entry.family, 120);
  const model = sanitizeIglooText(entry.model, 180);
  const fallbackId = toIglooId((family || "cooler") + "-" + (model || index + 1));
  const storageName = sanitizeIglooStorageName(entry.templatePdfStorageName || entry.storageName);
  const imageStorageName = sanitizeIglooStorageName(entry.imageStorageName);
  return {
    id: sanitizeIglooText(entry.id || fallbackId || "cooler-" + (index + 1), 120),
    family,
    model,
    imageUrl: sanitizeIglooUrl(entry.imageUrl),
    productUrl: sanitizeIglooUrl(entry.productUrl),
    imageStorageName,
    imageFileName: sanitizeIglooText(entry.imageFileName, 240),
    imageContentType: sanitizeIglooText(entry.imageContentType, 80),
    material: sanitizeIglooText(entry.material, 80),
    startingPrice: sanitizeIglooText(entry.startingPrice, 80),
    templateStatus: sanitizeIglooTemplateStatus(entry.templateStatus, Boolean(entry.templateTested)),
    templateTested: sanitizeIglooTemplateStatus(entry.templateStatus, Boolean(entry.templateTested)) === "good",
    clientNote: sanitizeIglooText(entry.clientNote, 1200),
    templatePdfStorageName: storageName,
    templatePdfFileName: sanitizeIglooText(entry.templatePdfFileName || entry.fileName, 240),
    templatePdfContentType: sanitizeIglooText(entry.templatePdfContentType || "application/pdf", 80) || "application/pdf",
    templatePdfSize: Math.max(0, Number(entry.templatePdfSize || entry.size) || 0),
    sortOrder: Number.isFinite(Number(entry.sortOrder)) ? Number(entry.sortOrder) : index,
    completionPhotos: (Array.isArray(entry.completionPhotos) ? entry.completionPhotos : []).map((photo, photoIndex) => sanitizeIglooCompletionPhoto(photo, photoIndex)).filter((photo) => photo.storageName),
    notes: sanitizeIglooText(entry.notes, 2000),
    updatedAt: sanitizeIglooText(entry.updatedAt, 80)
  };
}

function mergeIglooCoolerCatalogue(coolers = [], deletedCoolerIds = [], useManualOrder = false) {
  const deletedIds = new Set((Array.isArray(deletedCoolerIds) ? deletedCoolerIds : []).map((entry) => sanitizeIglooText(entry, 120)).filter(Boolean));
  const suppliedCoolers = Array.isArray(coolers) ? coolers : [];
  const defaults = createDefaultIglooCoolers();
  const defaultLookup = new Map(defaults.map((entry, index) => [entry.id, sanitizeIglooCooler(entry, index)]));
  const sourceCoolers = useManualOrder ? suppliedCoolers : (suppliedCoolers.length ? suppliedCoolers : defaults);
  const byId = new Map();
  sourceCoolers.forEach((entry, index) => {
    const sanitized = sanitizeIglooCooler(entry, index);
    const fallback = defaultLookup.get(sanitized.id);
    const existing = byId.get(sanitized.id);
    byId.set(sanitized.id, {
      ...(fallback || {}),
      ...(existing || {}),
      ...sanitized,
      imageUrl: sanitized.imageUrl || existing?.imageUrl || fallback?.imageUrl || getIglooImageUrl(sanitized.model),
      imageStorageName: sanitized.imageStorageName || existing?.imageStorageName || fallback?.imageStorageName || "",
      imageFileName: sanitized.imageFileName || existing?.imageFileName || fallback?.imageFileName || "",
      imageContentType: sanitized.imageContentType || existing?.imageContentType || fallback?.imageContentType || "",
      material: sanitized.material || existing?.material || fallback?.material || "",
      startingPrice: sanitized.startingPrice || existing?.startingPrice || fallback?.startingPrice || "",
      completionPhotos: sanitized.completionPhotos?.length ? sanitized.completionPhotos : existing?.completionPhotos || fallback?.completionPhotos || [],
      productUrl: sanitized.productUrl || existing?.productUrl || fallback?.productUrl || getIglooProductUrl(sanitized.model)
    });
  });
  const sorted = [...byId.values()]
    .filter((entry) => {
      if (deletedIds.has(entry.id)) return false;
      return true;
    })
    .sort((left, right) => {
      if (useManualOrder) {
        const leftOrder = Number.isFinite(Number(left.sortOrder)) ? Number(left.sortOrder) : 999999;
        const rightOrder = Number.isFinite(Number(right.sortOrder)) ? Number(right.sortOrder) : 999999;
        if (leftOrder !== rightOrder) return leftOrder - rightOrder;
      }
      if (left.family !== right.family) return String(left.family || "").localeCompare(String(right.family || ""));
      return String(left.model || "").localeCompare(String(right.model || ""));
    });
  return sorted.map((entry, index) => ({
    ...entry,
    sortOrder: useManualOrder ? (Number.isFinite(Number(entry.sortOrder)) ? Number(entry.sortOrder) : index * 10) : index * 10
  }));
}

function sanitizeIglooTracker(payload = {}) {
  const source = payload && typeof payload === "object" && !Array.isArray(payload) ? payload : {};
  const hasSavedCoolerList = Array.isArray(source.coolers);
  const deletedCoolerIds = (Array.isArray(source.deletedCoolerIds) ? source.deletedCoolerIds : [])
    .map((entry) => sanitizeIglooText(entry, 120))
    .filter(Boolean);
  const orderVersion = hasSavedCoolerList || Number(source.orderVersion || 0) >= 2 ? 2 : 0;
  return {
    deletedCoolerIds,
    orderVersion,
    coolers: mergeIglooCoolerCatalogue(hasSavedCoolerList ? source.coolers : undefined, deletedCoolerIds, orderVersion >= 2)
  };
}

function toPublicIglooCooler(entry = {}, index = 0) {
  const cooler = sanitizeIglooCooler(entry, index);
  return {
    ...cooler,
    imageUrl: getIglooStoredImageUrl(cooler) || cooler.imageUrl,
    fallbackImageUrl: cooler.imageUrl,
    completionPhotos: (cooler.completionPhotos || []).map((photo) => ({ ...photo, url: "/api/igloo/completion-photos/" + encodeURIComponent(cooler.id) + "/" + encodeURIComponent(photo.id) })),
    templatePdfUrl: cooler.templatePdfStorageName ? "/api/igloo/templates/" + encodeURIComponent(cooler.id) : ""
  };
}

function toPublicIglooTracker(payload = {}) {
  const tracker = sanitizeIglooTracker(payload);
  return {
    deletedCoolerIds: tracker.deletedCoolerIds || [],
    orderVersion: tracker.orderVersion || 0,
    coolers: tracker.coolers.map((entry, index) => toPublicIglooCooler(entry, index))
  };
}

async function findIglooProductImage(productUrl = "") {
  const url = sanitizeIglooUrl(productUrl);
  if (!url) return "";
  const result = await fetch(url, { headers: { "User-Agent": "SX Portal IGLOO catalogue" } });
  if (!result.ok) return "";
  const html = await result.text();
  const patterns = [
    /https:\/\/www\.igloocoolers\.com\/cdn\/shop\/files\/[^"'\s<]+?\.(?:jpg|jpeg|png|webp)(?:\?[^"'\s<]*)?/i,
    /https:\/\/cdn\.shopify\.com\/[^"'\s<]+?\.(?:jpg|jpeg|png|webp)(?:\?[^"'\s<]*)?/i,
    /<meta[^>]+property=["']og:image["'][^>]+content=["']([^"']+)["']/i
  ];
  for (const pattern of patterns) {
    const match = html.match(pattern);
    if (match) return sanitizeIglooUrl(match[1] || match[0]);
  }
  return "";
}

async function storeIglooTemplateUpload(cooler, upload = {}) {
  const dataUrl = String(upload.dataUrl || "").trim();
  if (!dataUrl) return cooler;
  const decoded = decodeDataUrl(dataUrl);
  if (!decoded) {
    throw new Error("Please upload a valid template document.");
  }
  if (decoded.buffer.length > IGLOO_TEMPLATE_UPLOAD_LIMIT_BYTES) {
    throw new Error("Template documents must be 10MB or under.");
  }
  const directory = await ensureIglooTemplateUploadsDir();
  const contentType = sanitizeIglooText(decoded.contentType || "application/octet-stream", 80) || "application/octet-stream";
  const originalName = sanitizeIglooText(upload.fileName || upload.originalName || cooler.model || "igloo-template", 240);
  const fallbackExtension = extensionForContentType(contentType) || path.extname(originalName) || ".bin";
  const storedName = cooler.id + "-" + Date.now() + "-" + crypto.randomUUID() + fallbackExtension;
  await fsp.writeFile(path.join(directory, storedName), decoded.buffer);
  return {
    ...cooler,
    templateStatus: "untested",
    templateTested: false,
    templatePdfStorageName: storedName,
    templatePdfFileName: originalName,
    templatePdfContentType: contentType,
    templatePdfSize: decoded.buffer.length,
    updatedAt: new Date().toISOString()
  };
}

async function storeIglooCompletionPhotoUpload(cooler, upload = {}) {
  const dataUrl = String(upload.dataUrl || "").trim();
  if (!dataUrl) return cooler;
  const decoded = decodeDataUrl(dataUrl);
  const contentType = String(decoded?.contentType || "").toLowerCase();
  if (!decoded || !contentType.startsWith("image/")) {
    throw new Error("Please upload a valid completion photo.");
  }
  if (decoded.buffer.length > IGLOO_IMAGE_UPLOAD_LIMIT_BYTES) {
    throw new Error("Completion photos must be 10MB or under.");
  }
  const directory = await ensureIglooCompletionUploadsDir();
  const originalName = sanitizeIglooText(upload.fileName || upload.originalName || cooler.model || "completion-photo", 240);
  const photoId = crypto.randomUUID();
  const storedName = cooler.id + "-" + Date.now() + "-" + photoId + (extensionForContentType(contentType) || path.extname(originalName) || ".img");
  await fsp.writeFile(path.join(directory, storedName), decoded.buffer);
  return {
    ...cooler,
    completionPhotos: [
      ...(Array.isArray(cooler.completionPhotos) ? cooler.completionPhotos : []),
      { id: photoId, storageName: storedName, fileName: originalName, contentType, size: decoded.buffer.length, uploadedAt: new Date().toISOString() }
    ],
    updatedAt: new Date().toISOString()
  };
}

async function storeIglooImageUpload(cooler, upload = {}) {
  const dataUrl = String(upload.dataUrl || "").trim();
  if (!dataUrl) return cooler;
  const decoded = decodeDataUrl(dataUrl);
  const contentType = String(decoded?.contentType || "").toLowerCase();
  if (!decoded || !contentType.startsWith("image/")) {
    throw new Error("Please upload a valid image.");
  }
  if (decoded.buffer.length > IGLOO_IMAGE_UPLOAD_LIMIT_BYTES) {
    throw new Error("Product photos must be 10MB or under.");
  }
  const directory = await ensureIglooImageUploadsDir();
  const originalName = sanitizeIglooText(upload.fileName || upload.originalName || cooler.model || "igloo-photo", 240);
  const storedName = cooler.id + "-" + Date.now() + "-" + crypto.randomUUID() + (extensionForContentType(contentType) || path.extname(originalName) || ".img");
  await fsp.writeFile(path.join(directory, storedName), decoded.buffer);
  return {
    ...cooler,
    imageStorageName: storedName,
    imageFileName: originalName,
    imageContentType: contentType,
    imageUrl: "",
    updatedAt: new Date().toISOString()
  };
}

function getMorningMeetingItemSummary(item = {}) {
  const reference = String(item.orderReference || "No reference").trim();
  const customer = String(item.customerName || "Unnamed customer").trim();
  const description = String(item.description || "No description added").trim();
  const value = Number(item.jobTotalExVat || 0);
  return `${reference} - ${customer}: ${description}${value > 0 ? ` (£${value.toLocaleString("en-GB", { maximumFractionDigits: 0 })})` : ""}`;
}

function buildMorningMeetingEmail(payload, notes, senderName) {
  const sections = [
    ["Yesterday's jobs", payload.yesterdayJobs],
    ["Today's jobs", payload.todayJobs],
    ["Artwork approved yesterday", payload.approvedYesterday]
  ];
  const textSections = sections.map(([title, items]) => [
    title,
    ...(items.length ? items.map((item) => `- ${getMorningMeetingItemSummary(item)}`) : ["- Nothing to discuss"])
  ].join("\n"));
  const htmlSections = sections.map(([title, items]) => `
    <h2 style="margin:24px 0 8px;color:#4f2f72;font-size:18px;">${escapeHtml(title)}</h2>
    ${items.length
      ? `<ul style="margin:0;padding-left:20px;">${items.map((item) => `<li style="margin:0 0 8px;">${escapeHtml(getMorningMeetingItemSummary(item))}</li>`).join("")}</ul>`
      : '<p style="margin:0;color:#667085;">Nothing to discuss.</p>'}
  `).join("");
  const todayLabel = formatBoardNotificationDate(payload.todayIso);
  return {
    subject: `Morning Meeting - ${todayLabel}`,
    text: [
      `Morning Meeting - ${todayLabel}`,
      `Sent by ${senderName}`,
      "",
      "Meeting notes and actions",
      notes,
      "",
      ...textSections
    ].join("\n"),
    html: `
      <div style="font-family:Arial,sans-serif;max-width:760px;margin:auto;color:#172033;line-height:1.5;">
        <h1 style="margin:0 0 4px;font-size:24px;">Morning Meeting</h1>
        <p style="margin:0 0 20px;color:#667085;">${escapeHtml(todayLabel)} · Sent by ${escapeHtml(senderName)}</p>
        <div style="padding:16px 18px;border:1px solid #ded5e8;border-radius:14px;background:#f8f5fb;">
          <strong style="color:#4f2f72;">Meeting notes and actions</strong>
          <p style="margin:8px 0 0;white-space:pre-wrap;">${escapeHtml(notes)}</p>
        </div>
        ${htmlSections}
      </div>
    `
  };
}

function renderMorningMeetingMentions(value, people = []) {
  let rendered = escapeHtml(value);
  [...new Set(people.map((person) => String(person || "").trim()).filter(Boolean))]
    .sort((left, right) => right.length - left.length)
    .forEach((person) => {
      const mention = escapeHtml(`@${person}`);
      rendered = rendered.split(mention).join(`<strong style="color:#166534;">${mention}</strong>`);
    });
  return rendered.replace(/\r?\n/g, "<br />");
}

function getMorningMeetingPeople(usersStore) {
  return [...new Set(
    (usersStore?.users || [])
      .map((user) => String(sanitizeUser(user).displayName || "").trim())
      .filter(Boolean)
  )].sort((left, right) => left.localeCompare(right));
}

function buildMorningMeetingEmailV2(payload, notes, senderName, people = []) {
  const sections = [
    ["Yesterday's installs", payload.yesterdayJobs],
    ["Today's installs", payload.todayJobs],
    ["Tomorrow's installs", payload.tomorrowJobs],
    ["Approved artwork", payload.approvedYesterday]
  ];
  const summarize = (item = {}) => {
    const summary = `${item.orderReference || "No reference"} - ${item.customerName || "Unnamed customer"}: ${item.description || "No description added"}`;
    return item.morningMeetingNotes ? `${summary}\n  Morning meeting: ${item.morningMeetingNotes}` : summary;
  };
  const textSections = sections.map(([title, items]) => [
    title,
    ...(items.length ? items.map((item) => `- ${summarize(item)}`) : ["- Nothing to discuss"])
  ].join("\n"));
  const htmlSections = sections.map(([title, items]) => `
    <section style="margin-top:20px;">
      <h2 style="margin:0 0 8px;color:#172033;font-size:16px;">${escapeHtml(title)}</h2>
      ${items.length
        ? items.map((item) => `
          <div style="margin:0 0 8px;padding:11px 12px;border:1px solid #dfe5ee;border-left:3px solid #67428b;border-radius:7px;background:#ffffff;">
            <div style="color:#67428b;font-size:11px;font-weight:700;">${escapeHtml(item.orderReference || "No reference")}</div>
            <strong style="display:block;margin-top:2px;color:#172033;font-size:13px;">${escapeHtml(item.customerName || "Unnamed customer")}</strong>
            <div style="margin-top:3px;color:#526075;font-size:12px;">${escapeHtml(item.description || "No description added.")}</div>
            ${item.morningMeetingNotes ? `<div style="margin-top:7px;padding:7px 8px;border:1px solid #bbdfc8;border-radius:5px;background:#eefbf3;color:#166534;font-size:12px;"><strong>Morning meeting:</strong> ${renderMorningMeetingMentions(item.morningMeetingNotes, people)}</div>` : ""}
          </div>
        `).join("")
        : '<p style="margin:0;color:#667085;font-size:12px;">Nothing to discuss.</p>'}
    </section>
  `).join("");
  const todayLabel = formatBoardNotificationDate(payload.todayIso);
  return {
    subject: `Morning Meeting - ${todayLabel}`,
    text: [
      `Morning Meeting - ${todayLabel}`,
      `Sent by ${senderName}`,
      "",
      ...(payload.todayTalkingPoints ? ["Talking points carried into today's meeting", payload.todayTalkingPoints, ""] : []),
      ...(notes ? ["Meeting notes and actions", notes, ""] : []),
      ...textSections
    ].join("\n"),
    html: `
      <div style="font-family:Arial,sans-serif;max-width:760px;margin:auto;color:#172033;line-height:1.5;">
        <h1 style="margin:0 0 4px;font-size:22px;">Morning Meeting</h1>
        <p style="margin:0 0 16px;color:#667085;font-size:12px;">${escapeHtml(todayLabel)} - Sent by ${escapeHtml(senderName)}</p>
        ${payload.todayTalkingPoints ? `<div style="margin-bottom:10px;padding:12px 14px;border:1px solid #b9dfca;border-radius:7px;background:#eefbf3;">
          <strong style="color:#166534;font-size:13px;">Talking points carried into today's meeting</strong>
          <p style="margin:6px 0 0;white-space:pre-wrap;font-size:12px;">${renderMorningMeetingMentions(payload.todayTalkingPoints, people)}</p>
        </div>` : ""}
        ${notes ? `<div style="padding:12px 14px;border:1px solid #ded5e8;border-radius:7px;background:#f8f5fb;">
          <strong style="color:#4f2f72;font-size:13px;">Meeting notes and actions</strong>
          <p style="margin:6px 0 0;white-space:pre-wrap;font-size:12px;">${escapeHtml(notes)}</p>
        </div>` : ""}
        ${htmlSections}
      </div>
    `
  };
}

function getMorningMeetingJobMatchKey(job = {}) {
  const reference = String(job?.orderReference || "").trim();
  const parsedReference = parseCoreBridgeReference(reference);
  if (parsedReference) {
    return getCoreBridgeReferenceFamilyKey(reference);
  }

  const normalizeIdentityPart = (value) => String(value || "").trim().replace(/\s+/g, " ").toLowerCase();
  const customerName = normalizeIdentityPart(job?.customerName);
  const description = normalizeIdentityPart(job?.description);
  if (customerName && description) {
    return `job-details:${customerName}|${description}`;
  }
  return `job:${String(job?.id || "").trim()}`;
}

function applyMorningMeetingJobNotes(store, entries = []) {
  const jobs = Array.isArray(store?.jobs) ? store.jobs : [];
  const processedKeys = new Set();
  let updatedCount = 0;

  (Array.isArray(entries) ? entries : []).forEach((entry) => {
    const sourceJob = jobs.find((job) => String(job?.id || "") === String(entry?.jobId || ""));
    if (!sourceJob) return;
    const updateKey = getMorningMeetingJobMatchKey(sourceJob);
    if (processedKeys.has(updateKey)) return;
    processedKeys.add(updateKey);
    const note = String(entry?.note || "").trim();
    jobs.forEach((job, index) => {
      if (getMorningMeetingJobMatchKey(job) !== updateKey) return;
      jobs[index] = sanitizeJob({ ...job, morningMeetingNotes: note, createdAt: job.createdAt });
      updatedCount += 1;
    });
  });

  store.jobs = jobs;
  return updatedCount;
}

function sanitizeJobPhoto(payload) {
  return {
    id: String(payload.id || makeId()),
    storageName: String(payload.storageName || "").trim(),
    fileName: String(payload.fileName || "job-photo.jpg").trim() || "job-photo.jpg",
    contentType: String(payload.contentType || "image/jpeg").trim() || "image/jpeg",
    size: Math.max(0, Number(payload.size) || 0),
    width: Math.max(0, Number(payload.width) || 0),
    height: Math.max(0, Number(payload.height) || 0),
    uploadedAt: String(payload.uploadedAt || new Date().toISOString()),
    uploadedByName: String(payload.uploadedByName || "").trim()
  };
}

function sanitizeRamsDocument(payload = {}) {
  return {
    id: String(payload.id || makeId()),
    reference: String(payload.reference || "").trim(),
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: String(payload.updatedAt || new Date().toISOString()),
    createdByName: String(payload.createdByName || "").trim(),
    pdfStorageName: String(payload.pdfStorageName || "").trim(),
    pdfFileName: String(payload.pdfFileName || "").trim(),
    pdfSize: Math.max(0, Number(payload.pdfSize) || 0),
    detailsArchivedAt: String(payload.detailsArchivedAt || "").trim(),
    questions: payload.questions && typeof payload.questions === "object" ? payload.questions : {},
    cardOrder: Array.isArray(payload.cardOrder) ? payload.cardOrder.map(String).filter(Boolean) : [],
    edits: payload.edits && typeof payload.edits === "object" ? payload.edits : {},
    viewPayload: payload.viewPayload && typeof payload.viewPayload === "object" ? payload.viewPayload : {}
  };
}

function buildRamsPdfFileName(job, documentId, existingDocuments = []) {
  const baseReference = String(job?.orderReference || job?.id || "RAMS").trim() || "RAMS";
  const safeBase = `${baseReference} RAMS`.replace(/[\\/:*?"<>|]+/g, "-").replace(/\s+/g, " ").trim();
  const used = new Set(
    existingDocuments
      .filter((document) => String(document?.id || "") !== String(documentId || ""))
      .map((document) => String(document?.pdfFileName || "").trim().toLowerCase())
      .filter(Boolean)
  );
  let candidate = `${safeBase}.pdf`;
  let suffix = 1;
  while (used.has(candidate.toLowerCase())) {
    candidate = `${safeBase} (${suffix}).pdf`;
    suffix += 1;
  }
  return candidate;
}

function toPublicJob(job) {
  const normalized = sanitizeJob(job);
  return {
    ...normalized,
    photos: normalized.photos.map((photo) => ({
      ...photo,
      url: `/api/jobs/${encodeURIComponent(normalized.id)}/photos/${encodeURIComponent(photo.id)}`
    })),
    ramsDocuments: normalized.ramsDocuments
  };
}

function escapePdfText(value) {
  return String(value || "")
    .replace(/\\/g, "\\\\")
    .replace(/\(/g, "\\(")
    .replace(/\)/g, "\\)");
}

function escapeHtml(value) {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function wrapPdfText(value, maxLength = 78) {
  const words = String(value || "").split(/\s+/).filter(Boolean);
  if (!words.length) return [""];
  const lines = [];
  let current = "";
  words.forEach((word) => {
    const next = current ? `${current} ${word}` : word;
    if (next.length > maxLength && current) {
      lines.push(current);
      current = word;
    } else {
      current = next;
    }
  });
  if (current) lines.push(current);
  return lines;
}

function formatDateTimeForPdf(value) {
  const parsed = new Date(value);
  if (Number.isNaN(parsed.getTime())) return String(value || "");
  return new Intl.DateTimeFormat("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
    timeZone: TIME_ZONE
  }).format(parsed);
}

function formatJobDateForPdf(value) {
  const parsed = parseIsoDate(value);
  if (!parsed) return String(value || "");
  return new Intl.DateTimeFormat("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
    timeZone: TIME_ZONE
  }).format(parsed);
}

function sanitizePdfLine(value, fallback = "-") {
  const text = String(value || "").replace(/\s+/g, " ").trim();
  return text || fallback;
}

function buildSimpleTextPdf(title, lines = []) {
  const pageWidth = 595.28;
  const pageHeight = 841.89;
  const margin = 42;
  const bottomMargin = 42;
  const lineHeight = 12;
  const objects = [];
  const pages = [];
  let currentLines = [];
  let y = pageHeight - margin;

  function addObject(body) {
    objects.push(body);
    return objects.length;
  }

  function makeStream(bodyText) {
    const content = Buffer.from(String(bodyText || ""), "utf8");
    return Buffer.concat([
      Buffer.from(`<< /Length ${content.length} >>\nstream\n`, "utf8"),
      content,
      Buffer.from("\nendstream", "utf8")
    ]);
  }

  function addPage() {
    pages.push(currentLines);
    currentLines = [];
    y = pageHeight - margin;
  }

  function writeLine(text, options = {}) {
    const size = options.size || 9;
    const font = options.bold ? "F2" : "F1";
    const gap = options.gap ?? 3;
    const maxLength = options.maxLength || (size >= 13 ? 60 : 88);
    const segments = wrapPdfText(text, maxLength);
    segments.forEach((segment) => {
      if (y < bottomMargin) addPage();
      currentLines.push({ text: segment, x: margin + (options.indent || 0), y, size, font });
      y -= lineHeight;
    });
    y -= gap;
  }

  writeLine(title || "RAMS Document", { bold: true, size: 16, gap: 8, maxLength: 58 });
  lines.forEach((line) => {
    if (line === "__GAP__") {
      y -= 8;
      return;
    }
    if (typeof line === "string") {
      writeLine(line);
      return;
    }
    writeLine(line.text, line);
  });
  if (currentLines.length) addPage();

  const pagesId = addObject("");
  const catalogId = addObject(`<< /Type /Catalog /Pages ${pagesId} 0 R >>`);
  const fontRegularId = addObject("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  const fontBoldId = addObject("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>");
  const pageIds = [];

  pages.forEach((pageLines, pageIndex) => {
    const commands = [
      "BT",
      "/F2 8 Tf",
      `${pageWidth - margin - 122} ${pageHeight - margin + 10} Td`,
      "(SX SIGNS EXPRESS) Tj",
      "ET"
    ];
    pageLines.forEach((line) => {
      commands.push("BT");
      commands.push(`/${line.font} ${line.size} Tf`);
      commands.push(`${line.x} ${line.y} Td`);
      commands.push(`(${escapePdfText(line.text)}) Tj`);
      commands.push("ET");
    });
    commands.push("BT");
    commands.push("/F1 7 Tf");
    commands.push(`${pageWidth - margin - 45} ${bottomMargin - 20} Td`);
    commands.push(`(Page ${pageIndex + 1} of ${pages.length}) Tj`);
    commands.push("ET");
    const contentId = addObject(makeStream(commands.join("\n")));
    const pageId = addObject(
      `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${pageWidth} ${pageHeight}] /Resources << /Font << /F1 ${fontRegularId} 0 R /F2 ${fontBoldId} 0 R >> >> /Contents ${contentId} 0 R >>`
    );
    pageIds.push(pageId);
  });

  objects[pagesId - 1] = `<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(" ")}] /Count ${pageIds.length} >>`;
  objects[catalogId - 1] = `<< /Type /Catalog /Pages ${pagesId} 0 R >>`;

  const chunks = [Buffer.from("%PDF-1.4\n", "utf8")];
  const offsets = [0];
  objects.forEach((object, index) => {
    offsets.push(Buffer.concat(chunks).length);
    chunks.push(Buffer.from(`${index + 1} 0 obj\n`, "utf8"));
    chunks.push(Buffer.isBuffer(object) ? object : Buffer.from(String(object), "utf8"));
    chunks.push(Buffer.from("\nendobj\n", "utf8"));
  });
  const xrefOffset = Buffer.concat(chunks).length;
  chunks.push(Buffer.from(`xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`, "utf8"));
  offsets.slice(1).forEach((offset) => {
    chunks.push(Buffer.from(`${String(offset).padStart(10, "0")} 00000 n \n`, "utf8"));
  });
  chunks.push(Buffer.from(`trailer\n<< /Size ${objects.length + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`, "utf8"));
  return Buffer.concat(chunks);
}

function buildRamsPdfDocument(job, document, payload = {}) {
  const lines = [];
  const meta = Array.isArray(payload.meta) ? payload.meta : [];
  const site = Array.isArray(payload.site) ? payload.site : [];
  const arrangements = Array.isArray(payload.arrangements) ? payload.arrangements : [];
  const accessMethods = Array.isArray(payload.accessMethods) ? payload.accessMethods : [];
  const tools = Array.isArray(payload.tools) ? payload.tools : [];
  const installers = Array.isArray(payload.installers) ? payload.installers : [];
  const ppe = Array.isArray(payload.ppe) ? payload.ppe : [];
  const siteHazards = sanitizePdfLine(payload.siteHazards || "N/A");
  const firstAid = payload.firstAid && typeof payload.firstAid === "object" ? payload.firstAid : {};
  const emergencyContacts = Array.isArray(payload.emergencyContacts) ? payload.emergencyContacts : [];
  const officeAddress = sanitizePdfLine(payload.officeAddress || "Unit 3, Sherdley Road, Lostock Hall, Preston PR5 5LP");
  const risks = Array.isArray(payload.risks) ? payload.risks : [];
  const methods = Array.isArray(payload.methods) ? payload.methods : [];

  lines.push({ text: `Reference: ${sanitizePdfLine(document.reference || payload.reference || job.orderReference)}`, bold: true, size: 10 });
  meta.forEach((item) => lines.push(`${sanitizePdfLine(item.label)}: ${sanitizePdfLine(item.value)}`));
  lines.push("__GAP__");
  lines.push({ text: "Site Details", bold: true, size: 12 });
  site.forEach((item) => lines.push(`${sanitizePdfLine(item.label)}: ${sanitizePdfLine(item.value)}`));
  lines.push("__GAP__");
  lines.push({ text: "Access, Tools and PPE", bold: true, size: 12 });
  if (installers.length) {
    lines.push(`Installers: ${installers.map((installer) => {
      const name = sanitizePdfLine(installer?.name, "");
      const title = sanitizePdfLine(installer?.jobTitle, "");
      const qualifications = sanitizePdfLine(installer?.qualifications, "");
      return [name, title, qualifications].filter(Boolean).join(" - ");
    }).filter(Boolean).join("; ")}`);
  }
  lines.push(`Tools: ${tools.map((item) => sanitizePdfLine(item, "")).filter(Boolean).join(", ") || "-"}`);
  lines.push(`Access: ${accessMethods.map((item) => sanitizePdfLine(item, "")).filter(Boolean).join(", ") || "-"}`);
  lines.push(`Site Specific Hazards or Information: ${siteHazards}`);
  lines.push(`PPE: ${ppe.map((item) => sanitizePdfLine(item, "")).filter(Boolean).join(", ") || "-"}`);
  lines.push(`First Aid Facilities: ${sanitizePdfLine(firstAid.facility)}`);
  lines.push(`First Aid Box Location: ${sanitizePdfLine(firstAid.boxLocation || "Signs Express Van")}`);
  lines.push("__GAP__");
  lines.push({ text: "Arrangements", bold: true, size: 12 });
  arrangements.forEach((item) => lines.push(`${sanitizePdfLine(item.label)}: ${sanitizePdfLine(item.value)}`));
  lines.push("__GAP__");
  lines.push({ text: "Risk Assessment", bold: true, size: 12 });
  risks.forEach((risk) => {
    lines.push({ text: sanitizePdfLine(risk.title), bold: true, size: 10 });
    lines.push(`Who may be harmed: ${sanitizePdfLine(risk.whoAtRisk)}`);
    lines.push(`Initial L/C/R: ${sanitizePdfLine(risk.initialL)}/${sanitizePdfLine(risk.initialC)}/${sanitizePdfLine(risk.initialR)}   Residual L/C/R: ${sanitizePdfLine(risk.residualL)}/${sanitizePdfLine(risk.residualC)}/${sanitizePdfLine(risk.residualR)}   Risk: ${sanitizePdfLine(risk.risk)}`);
    lines.push(`Responsibility: ${sanitizePdfLine(risk.responsibility)}`);
    (Array.isArray(risk.controls) ? risk.controls : []).forEach((control) => lines.push({ text: `- ${sanitizePdfLine(control, "")}`, indent: 12 }));
    lines.push("__GAP__");
  });
  lines.push({ text: "Method Statement", bold: true, size: 12 });
  methods.forEach((method) => {
    lines.push({ text: sanitizePdfLine(method.title), bold: true, size: 10 });
    (Array.isArray(method.lines) ? method.lines : []).forEach((line) => lines.push({ text: `- ${sanitizePdfLine(line, "")}`, indent: 12 }));
    lines.push("__GAP__");
  });
  lines.push({ text: "Emergency Contacts", bold: true, size: 12 });
  emergencyContacts.forEach((contact) => {
    lines.push(`${sanitizePdfLine(contact?.label || "Contact")}: ${[contact?.name, contact?.jobTitle, contact?.phone].map((item) => sanitizePdfLine(item, "")).filter(Boolean).join(" - ")}`);
  });
  lines.push(`Signs Express Office: ${officeAddress}`);
  lines.push("__GAP__");

  return buildSimpleTextPdf(payload.title || "Risk Assessment and Method Statement", lines);
}

function parseJpegDimensions(buffer) {
  if (!Buffer.isBuffer(buffer) || buffer.length < 4 || buffer[0] !== 0xff || buffer[1] !== 0xd8) {
    return { width: 0, height: 0 };
  }

  let offset = 2;
  while (offset < buffer.length) {
    while (offset < buffer.length && buffer[offset] !== 0xff) offset += 1;
    while (offset < buffer.length && buffer[offset] === 0xff) offset += 1;
    if (offset >= buffer.length) break;
    const marker = buffer[offset];
    offset += 1;

    if (marker === 0xd9 || marker === 0xda) break;
    if (offset + 1 >= buffer.length) break;

    const segmentLength = buffer.readUInt16BE(offset);
    if (segmentLength < 2 || offset + segmentLength > buffer.length) break;

    if ([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf].includes(marker)) {
      if (offset + 7 >= buffer.length) break;
      return {
        height: buffer.readUInt16BE(offset + 3),
        width: buffer.readUInt16BE(offset + 5)
      };
    }

    offset += segmentLength;
  }

  return { width: 0, height: 0 };
}

function buildPdfDocument(job, photoAssets = []) {
  const pageWidth = 595.28;
  const pageHeight = 841.89;
  const margin = 48;
  const lineHeight = 13;
  const brandRight = pageWidth - margin;
  const objects = [];

  function addObject(body) {
    objects.push(body);
    return objects.length;
  }

  function makeStream(bodyText) {
    const content = Buffer.from(String(bodyText || ""), "utf8");
    return Buffer.concat([
      Buffer.from(`<< /Length ${content.length} >>\nstream\n`, "utf8"),
      content,
      Buffer.from("\nendstream", "utf8")
    ]);
  }

  function makeBinaryStream(dict, bodyBuffer) {
    return Buffer.concat([
      Buffer.from(`<< ${dict} /Length ${bodyBuffer.length} >>\nstream\n`, "utf8"),
      bodyBuffer,
      Buffer.from("\nendstream", "utf8")
    ]);
  }

  const pagesId = addObject("");
  const catalogId = addObject(`<< /Type /Catalog /Pages ${pagesId} 0 R >>`);
  const fontRegularId = addObject("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  const fontBoldId = addObject("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>");

  const pageIds = [];
  const uploadedBy = [...new Set(photoAssets.map((asset) => String(asset.uploadedByName || "").trim()).filter(Boolean))].join(", ") || "-";
  const completionDate = job.date ? formatJobDateForPdf(job.date) : "-";
  const detailLines = [
    { text: job.customerName || "Job Export", font: "bold", size: 16, gap: 4 },
    ...(job.description ? [{ text: job.description, font: "regular", size: 10, gap: 10 }] : []),
    { text: `Order Ref: ${job.orderReference || "-"}`, font: "regular", size: 9, gap: 0 },
    { text: `Completion Date: ${completionDate}`, font: "regular", size: 9, gap: 0 },
    { text: `Job Type: ${job.jobType === "Other" ? job.customJobType || "Other" : job.jobType || "-"}`, font: "regular", size: 9, gap: 0 },
    {
      text: `Installers: ${[
        ...(Array.isArray(job.installers) ? job.installers.filter((entry) => entry !== "Custom") : []),
        ...(job.installers?.includes?.("Custom")
          ? Array.isArray(job.customInstallers) ? job.customInstallers : job.customInstaller ? [job.customInstaller] : []
          : [])
      ].join(", ") || "-"}`,
      font: "regular",
      size: 9,
      gap: 0
    },
    { text: `Contact: ${job.contact || "-"}`, font: "regular", size: 9, gap: 0 },
    { text: `Number: ${job.number || "-"}`, font: "regular", size: 9, gap: 0 },
    { text: `Address: ${job.address || "-"}`, font: "regular", size: 9, gap: 0 },
    { text: `Photos Uploaded By: ${uploadedBy}`, font: "regular", size: 9, gap: 0 },
    { text: `Photos: ${photoAssets.length}`, font: "regular", size: 9, gap: 0 }
  ];

  let y = pageHeight - margin - 8;
  const detailCommands = [];
  detailCommands.push("BT");
  detailCommands.push("/F2 12 Tf");
  detailCommands.push(`${brandRight - 118} ${pageHeight - margin + 4} Td`);
  detailCommands.push("(SX SIGNS EXPRESS) Tj");
  detailCommands.push("ET");
  detailCommands.push("BT");
  detailCommands.push("/F1 6 Tf");
  detailCommands.push(`${brandRight - 121} ${pageHeight - margin - 8} Td`);
  detailCommands.push("(CENTRAL LANCASHIRE AND SOUTHPORT) Tj");
  detailCommands.push("ET");

  detailLines.forEach((line) => {
    wrapPdfText(line.text, 92).forEach((segment) => {
      detailCommands.push("BT");
      detailCommands.push(`/${line.font === "bold" ? "F2" : "F1"} ${line.size} Tf`);
      detailCommands.push(`${margin} ${y} Td`);
      detailCommands.push(`(${escapePdfText(segment)}) Tj`);
      detailCommands.push("ET");
      y -= lineHeight;
    });
    y -= line.gap || 8;
  });

  const firstPageImageIds = photoAssets.slice(0, 4).map((asset) =>
    addObject(
      makeBinaryStream(
        `/Type /XObject /Subtype /Image /Width ${asset.width || 1} /Height ${asset.height || 1} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode`,
        asset.buffer
      )
    )
  );

  const firstPageSlots = [
    { x: margin, y: 290, width: 230, height: 180 },
    { x: pageWidth - margin - 230, y: 290, width: 230, height: 180 },
    { x: margin, y: 70, width: 230, height: 180 },
    { x: pageWidth - margin - 230, y: 70, width: 230, height: 180 }
  ];

  firstPageImageIds.forEach((imageId, index) => {
    const asset = photoAssets[index];
    const slot = firstPageSlots[index];
    if (!asset || !slot) return;
    const ratio = Math.min(
      slot.width / Math.max(1, asset.width || 1),
      slot.height / Math.max(1, asset.height || 1),
      1
    );
    const drawWidth = Math.max(1, Math.round((asset.width || 1) * ratio));
    const drawHeight = Math.max(1, Math.round((asset.height || 1) * ratio));
    const drawX = slot.x + (slot.width - drawWidth) / 2;
    const drawY = slot.y + (slot.height - drawHeight) / 2;
    detailCommands.push("q");
    detailCommands.push(`${drawWidth} 0 0 ${drawHeight} ${drawX} ${drawY} cm`);
    detailCommands.push(`/Im${index + 1} Do`);
    detailCommands.push("Q");
  });

  const detailContentId = addObject(makeStream(detailCommands.join("\n")));
  const detailPageId = addObject(
    `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${pageWidth} ${pageHeight}] /Resources << /Font << /F1 ${fontRegularId} 0 R /F2 ${fontBoldId} 0 R >> /XObject << ${firstPageImageIds.map((id, index) => `/Im${index + 1} ${id} 0 R`).join(" ")} >> >> /Contents ${detailContentId} 0 R >>`
  );
  pageIds.push(detailPageId);

  const remainingPhotos = photoAssets.slice(4);
  for (let pageIndex = 0; pageIndex < remainingPhotos.length; pageIndex += 4) {
    const pagePhotos = remainingPhotos.slice(pageIndex, pageIndex + 4);
    const imageIds = pagePhotos.map((asset) =>
      addObject(
        makeBinaryStream(
          `/Type /XObject /Subtype /Image /Width ${asset.width || 1} /Height ${asset.height || 1} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode`,
          asset.buffer
        )
      )
    );
    const slots = [
      { x: margin, y: 430, width: 230, height: 160 },
      { x: pageWidth - margin - 230, y: 430, width: 230, height: 160 },
      { x: margin, y: 160, width: 230, height: 160 },
      { x: pageWidth - margin - 230, y: 160, width: 230, height: 160 }
    ];
    const photoCommands = [];
    imageIds.forEach((imageId, index) => {
      const asset = pagePhotos[index];
      const slot = slots[index];
      const ratio = Math.min(
        slot.width / Math.max(1, asset.width || 1),
        slot.height / Math.max(1, asset.height || 1),
        1
      );
      const drawWidth = Math.max(1, Math.round((asset.width || 1) * ratio));
      const drawHeight = Math.max(1, Math.round((asset.height || 1) * ratio));
      const drawX = slot.x + (slot.width - drawWidth) / 2;
      const drawY = slot.y + (slot.height - drawHeight) / 2;
      photoCommands.push("q");
      photoCommands.push(`${drawWidth} 0 0 ${drawHeight} ${drawX} ${drawY} cm`);
      photoCommands.push(`/Im${index + 1} Do`);
      photoCommands.push("Q");
    });
    const photoContentId = addObject(makeStream(photoCommands.join("\n")));
    const photoPageId = addObject(
      `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${pageWidth} ${pageHeight}] /Resources << /XObject << ${imageIds.map((id, index) => `/Im${index + 1} ${id} 0 R`).join(" ")} >> >> /Contents ${photoContentId} 0 R >>`
    );
    pageIds.push(photoPageId);
  }

  objects[pagesId - 1] = `<< /Type /Pages /Count ${pageIds.length} /Kids [${pageIds.map((id) => `${id} 0 R`).join(" ")}] >>`;

  let pdf = Buffer.from("%PDF-1.4\n%\xE2\xE3\xCF\xD3\n", "binary");
  const offsets = [0];

  objects.forEach((object, index) => {
    offsets.push(pdf.length);
    const header = Buffer.from(`${index + 1} 0 obj\n`, "utf8");
    const body = Buffer.isBuffer(object) ? object : Buffer.from(String(object || ""), "utf8");
    const footer = Buffer.from("\nendobj\n", "utf8");
    pdf = Buffer.concat([pdf, header, body, footer]);
  });

  const xrefOffset = pdf.length;
  let xref = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  offsets.slice(1).forEach((offset) => {
    xref += `${String(offset).padStart(10, "0")} 00000 n \n`;
  });
  const trailer = `trailer\n<< /Size ${objects.length + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`;
  pdf = Buffer.concat([pdf, Buffer.from(xref + trailer, "utf8")]);
  return pdf;
}

function sanitizeJob(payload) {
  const rawInstallers = Array.isArray(payload.installers)
    ? payload.installers.map(String)
    : typeof payload.installers === "string" && payload.installers.trim()
      ? payload.installers.split(/[,/]+/).map((item) => item.trim()).filter(Boolean)
      : [];
  const rawPhotos = Array.isArray(payload.photos) ? payload.photos.map(sanitizeJobPhoto) : [];
  const customInstallers = Array.isArray(payload.customInstallers)
    ? payload.customInstallers.map((name) => String(name || "").trim()).filter(Boolean)
    : payload.customInstaller ? [String(payload.customInstaller).trim()] : [];
  const rawRamsDocuments = Array.isArray(payload.ramsDocuments)
    ? payload.ramsDocuments.map(sanitizeRamsDocument)
    : [];

  return {
    id: String(payload.id || makeId()),
    date: String(payload.date || "").trim(),
    orderReference: String(payload.orderReference || "").trim(),
    customerName: String(payload.customerName || "").trim(),
    description: String(payload.description || "").trim(),
    contact: String(payload.contact || "").trim(),
    number: String(payload.number || "").trim(),
    address: String(payload.address || "").trim(),
    installers: rawInstallers,
    customInstaller: customInstallers[0] || "",
    customInstallers,
    jobType: String(payload.jobType || "Install").trim(),
    customJobType: String(payload.customJobType || "").trim(),
    jobTotalExVat: Number.isFinite(Number(payload.jobTotalExVat)) ? Math.max(0, Math.round(Number(payload.jobTotalExVat) * 100) / 100) : 0,
    isPlaceholder:
      payload.isPlaceholder === true ||
      String(payload.isPlaceholder || "").trim().toLowerCase() === "true" ||
      String(payload.isPlaceholder || "").trim() === "1",
    isCompleted:
      payload.isCompleted === true ||
      String(payload.isCompleted || "").trim().toLowerCase() === "true" ||
      String(payload.isCompleted || "").trim() === "1",
    isSnagging:
      payload.isSnagging === true ||
      String(payload.isSnagging || "").trim().toLowerCase() === "true" ||
      String(payload.isSnagging || "").trim() === "1",
    completedAt: String(payload.completedAt || "").trim(),
    completedByUserId: String(payload.completedByUserId || "").trim(),
    completedByName: String(payload.completedByName || "").trim(),
    snaggingAt: String(payload.snaggingAt || "").trim(),
    snaggingByUserId: String(payload.snaggingByUserId || "").trim(),
    snaggingByName: String(payload.snaggingByName || "").trim(),
    photos: rawPhotos,
    archivedPhotoCount: Math.max(0, Number(payload.archivedPhotoCount) || 0),
    photosArchivedAt: String(payload.photosArchivedAt || "").trim(),
    ramsDocuments: rawRamsDocuments,
    historicalDataArchivedAt: String(payload.historicalDataArchivedAt || "").trim(),
    notes: String(payload.notes || "").trim(),
    morningMeetingNotes: String(payload.morningMeetingNotes || "").trim(),
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function getHistoricalInstallCutoffIso(today = getTodayInLondon()) {
  return toIsoDate(addDays(today, -INSTALL_HISTORY_RETENTION_DAYS));
}

function compactHistoricalInstallJob(job, cutoffIso, archivedAt = new Date().toISOString()) {
  const normalized = sanitizeJob(job);
  if (!isValidIsoDate(normalized.date) || normalized.date >= cutoffIso) {
    return { job, changed: false, photoStorageNames: [] };
  }

  const photoStorageNames = normalized.photos
    .map((photo) => String(photo.storageName || "").trim())
    .filter(Boolean);
  const archivedPhotoCount = normalized.archivedPhotoCount + normalized.photos.length;
  let changed = normalized.photos.length > 0;
  const ramsDocuments = normalized.ramsDocuments.map((document) => {
    const hasLinkedDetails =
      Object.keys(document.questions || {}).length > 0 ||
      document.cardOrder.length > 0 ||
      Object.keys(document.edits || {}).length > 0 ||
      Object.keys(document.viewPayload || {}).length > 0;
    if (!hasLinkedDetails) return document;
    changed = true;
    return {
      ...document,
      questions: {},
      cardOrder: [],
      edits: {},
      viewPayload: {},
      detailsArchivedAt: document.detailsArchivedAt || archivedAt
    };
  });

  if (!changed) return { job, changed: false, photoStorageNames: [] };
  return {
    changed: true,
    photoStorageNames,
    job: {
      ...normalized,
      photos: [],
      archivedPhotoCount,
      photosArchivedAt: normalized.photos.length ? archivedAt : normalized.photosArchivedAt,
      ramsDocuments,
      historicalDataArchivedAt: normalized.historicalDataArchivedAt || archivedAt
    }
  };
}

async function compactHistoricalInstallData() {
  const store = await readStore();
  const cutoffIso = getHistoricalInstallCutoffIso();
  const archivedAt = new Date().toISOString();
  const results = (Array.isArray(store.jobs) ? store.jobs : []).map((job) =>
    compactHistoricalInstallJob(job, cutoffIso, archivedAt)
  );
  const changedResults = results.filter((result) => result.changed);
  if (!changedResults.length) {
    return { changed: false, cutoffIso, jobsCompacted: 0, photosDeleted: 0 };
  }

  await writeStore({ ...store, jobs: results.map((result) => result.job) });
  const photoStorageNames = [...new Set(changedResults.flatMap((result) => result.photoStorageNames))];
  let photosDeleted = 0;
  await Promise.all(photoStorageNames.map(async (storageName) => {
    try {
      await fsp.unlink(path.join(getJobUploadsDir(), storageName));
      photosDeleted += 1;
    } catch (error) {
      if (error?.code !== "ENOENT") console.error(`Could not archive install photo ${storageName}.`, error);
    }
  }));
  console.log("Compacted historical Installation Board data.", {
    cutoffIso,
    jobsCompacted: changedResults.length,
    photosDeleted
  });
  return { changed: true, cutoffIso, jobsCompacted: changedResults.length, photosDeleted };
}

function toPublicJobs(jobs = []) {
  return jobs.map((job) => toPublicJob(job));
}

async function deleteJobPhotoFiles(job) {
  const photos = Array.isArray(job?.photos) ? job.photos : [];
  if (!photos.length) return;
  const uploadDir = getJobUploadsDir();
  await Promise.all(
    photos
      .map((photo) => String(photo?.storageName || "").trim())
      .filter(Boolean)
      .map(async (storageName) => {
        try {
          await fsp.unlink(path.join(uploadDir, storageName));
        } catch (error) {
          if (error?.code !== "ENOENT") {
            console.error(`Could not remove photo file ${storageName}.`, error);
          }
        }
      })
  );
}

async function deleteRamsPdfFiles(job) {
  const documents = Array.isArray(job?.ramsDocuments) ? job.ramsDocuments : [];
  if (!documents.length) return;
  const uploadDir = getRamsUploadsDir();
  await Promise.all(
    documents
      .map((document) => String(document?.pdfStorageName || "").trim())
      .filter(Boolean)
      .map(async (storageName) => {
        try {
          await fsp.unlink(path.join(uploadDir, storageName));
        } catch (error) {
          if (error?.code !== "ENOENT") {
            console.error("Could not delete RAMS PDF.", error);
          }
        }
      })
  );
}

function sanitizeSubcontractorEvent(payload) {
  return {
    id: String(payload?.id || makeId()),
    date: String(payload?.date || "").trim(),
    label: String(payload?.label || "").replace(/\s+/g, " ").trim().slice(0, 120),
    color: String(payload?.color || "production").trim() || "production",
    createdAt: String(payload?.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeStaffHoliday(payload) {
  return {
    id: String(payload.id || makeId()),
    date: String(payload.date || "").trim(),
    person: String(payload.person || "").trim(),
    duration: String(payload.duration || "Full Day").trim(),
    type: String(payload.type || "holiday").trim().toLowerCase() || "holiday",
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeHolidayRequest(payload) {
  const normalizedStatus = String(payload.status || "pending").trim().toLowerCase();
  const status = ["pending", "approved", "rejected"].includes(normalizedStatus) ? normalizedStatus : "pending";
  const normalizedDuration = String(payload.duration || "Full Day").trim();
  const normalizedAction = String(payload.action || "book").trim().toLowerCase();
  const action = ["book", "cancel"].includes(normalizedAction) ? normalizedAction : "book";
  return {
    id: String(payload.id || makeId()),
    person: String(payload.person || "").trim(),
    requestedByUserId: String(payload.requestedByUserId || "").trim(),
    requestedByName: String(payload.requestedByName || "").trim(),
    startDate: String(payload.startDate || "").trim(),
    endDate: String(payload.endDate || payload.startDate || "").trim(),
    duration: normalizedDuration || "Full Day",
    notes: String(payload.notes || "").trim(),
    action,
    targetRequestId: String(payload.targetRequestId || "").trim(),
    status,
    reviewedAt: String(payload.reviewedAt || "").trim(),
    reviewedBy: String(payload.reviewedBy || "").trim(),
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeHolidayAllowance(payload) {
  function toNumber(value) {
    const numeric = Number(value);
    return Number.isFinite(numeric) ? numeric : 0;
  }

  return {
    id: String(payload.id || makeId()),
    yearStart: Number(payload.yearStart || getCurrentHolidayYearStart()),
    person: String(payload.person || "").trim(),
    workDaysPerWeek: toNumber(payload.workDaysPerWeek),
    standardEntitlement: toNumber(payload.standardEntitlement),
    extraServiceDays: toNumber(payload.extraServiceDays),
    birthDate: String(payload.birthDate || "").trim(),
    christmasDays: toNumber(payload.christmasDays),
    bankHolidayDays: toNumber(payload.bankHolidayDays),
    unpaidDaysBooked: toNumber(payload.unpaidDaysBooked),
    createdAt: String(payload.createdAt || new Date().toISOString()),
      updatedAt: new Date().toISOString()
    };
  }

function sanitizeAttendanceTime(value) {
  const raw = String(value || "").trim();
  const match = raw.match(/^(\d{1,2})(?:[:.,\s]?(\d{2}))$/);
  if (!match) return "";
  const hours = Number(match[1]);
  const minutes = Number(match[2]);
  if (!Number.isInteger(hours) || !Number.isInteger(minutes)) return "";
  if (hours < 0 || hours > 23 || minutes < 0 || minutes > 59) return "";
  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

function attendanceTimeToMinutes(value) {
  const normalized = sanitizeAttendanceTime(value);
  if (!normalized) return null;
  const [hours, minutes] = normalized.split(":").map(Number);
  if (!Number.isInteger(hours) || !Number.isInteger(minutes)) return null;
  return hours * 60 + minutes;
}

function formatAttendanceMinutes(minutes) {
  const normalized = Number.isFinite(minutes) ? Math.max(0, Math.round(minutes)) : 0;
  if (!normalized) return "0m";
  const hours = Math.floor(normalized / 60);
  const remainder = normalized % 60;
  if (hours && remainder) return `${hours}h ${String(remainder).padStart(2, "0")}m`;
  if (hours) return `${hours}h`;
  return `${remainder}m`;
}

function formatAttendanceNetMinutes(minutes) {
  const normalized = Number.isFinite(minutes) ? Math.round(minutes) : 0;
  const rounded = roundAttendancePayrollNetMinutes(normalized);
  if (!rounded) return "Balanced";
  return rounded > 0
    ? `Overtime ${formatAttendanceMinutes(rounded)}`
    : `Deduction ${formatAttendanceMinutes(Math.abs(rounded))}`;
}

function formatAttendanceMileagePounds(value) {
  const normalized = Number.isFinite(value) ? Math.max(0, Number(value)) : 0;
  return `£${normalized.toFixed(2)}`;
}

const ATTENDANCE_MORNING_HOLIDAY_END_MINUTES = 12 * 60;
const ATTENDANCE_AFTERNOON_HOLIDAY_START_MINUTES = 12 * 60 + 30;
const ATTENDANCE_OVERTIME_GRACE_MINUTES = 10;
const ATTENDANCE_DEDUCTION_GRACE_MINUTES = 5;

function roundAttendanceVarianceMinutes(minutes) {
  const normalized = Number.isFinite(minutes) ? Math.max(0, Number(minutes)) : 0;
  if (!normalized) return 0;
  return Math.round(normalized / 5) * 5;
}

function roundAttendancePayrollNetMinutes(minutes) {
  const normalized = Number.isFinite(minutes) ? Math.round(minutes) : 0;
  if (!normalized) return 0;
  const sign = normalized < 0 ? -1 : 1;
  const absoluteMinutes = Math.abs(normalized);
  const blockBase = Math.floor(absoluteMinutes / 30) * 30;
  const remainder = absoluteMinutes - blockBase;
  const roundedAbsolute = remainder >= 25 ? blockBase + 30 : blockBase;
  return roundedAbsolute * sign;
}

function applyAttendanceCreditGrace(minutes) {
  const rawMinutes = Number.isFinite(minutes) ? Math.max(0, Number(minutes)) : 0;
  if (rawMinutes < ATTENDANCE_OVERTIME_GRACE_MINUTES) {
    return 0;
  }
  return roundAttendanceVarianceMinutes(rawMinutes);
}

function applyAttendanceDeductionGrace(minutes) {
  const rawMinutes = Number.isFinite(minutes) ? Math.max(0, Number(minutes)) : 0;
  if (rawMinutes < ATTENDANCE_DEDUCTION_GRACE_MINUTES) {
    return 0;
  }
  return roundAttendanceVarianceMinutes(rawMinutes);
}

function sanitizeAttendanceEntry(payload) {
  const source = String(payload.source || "manual").trim().toLowerCase() || "manual";
  const legacyClockIn = sanitizeAttendanceTime(payload.clockIn);
  const legacyClockOut = sanitizeAttendanceTime(payload.clockOut);
  const hasManualClockInKey = Object.prototype.hasOwnProperty.call(payload || {}, "manualClockIn");
  const hasManualClockOutKey = Object.prototype.hasOwnProperty.call(payload || {}, "manualClockOut");
  const hasTimeMotoClockInKey = Object.prototype.hasOwnProperty.call(payload || {}, "timeMotoClockIn");
  const hasTimeMotoClockOutKey = Object.prototype.hasOwnProperty.call(payload || {}, "timeMotoClockOut");
  const rawPunches = Array.isArray(payload.rawPunches || payload.punches)
    ? (payload.rawPunches || payload.punches)
        .map((punch) => sanitizeAttendancePunch(punch))
        .filter((punch) => punch.type && punch.time)
    : [];
  const punchDerived = deriveAttendanceFromPunches(rawPunches);
  const manualClockIn =
    sanitizeAttendanceTime(payload.manualClockIn) ||
    (!("manualClockIn" in (payload || {})) && source === "manual" && !rawPunches.length ? legacyClockIn : "");
  const manualClockOut =
    sanitizeAttendanceTime(payload.manualClockOut) ||
    (!("manualClockOut" in (payload || {})) && source === "manual" && !rawPunches.length ? legacyClockOut : "");
  const timeMotoClockIn =
    sanitizeAttendanceTime(payload.timeMotoClockIn) ||
    (rawPunches.length ? punchDerived.clockIn : "") ||
    (!("timeMotoClockIn" in (payload || {})) && source === "timemoto" ? legacyClockIn : "");
  const timeMotoClockOut =
    sanitizeAttendanceTime(payload.timeMotoClockOut) ||
    (rawPunches.length ? punchDerived.clockOut : "") ||
    (!("timeMotoClockOut" in (payload || {})) && source === "timemoto" ? legacyClockOut : "");
  const breaks = (rawPunches.length ? punchDerived.breaks : Array.isArray(payload.breaks) ? payload.breaks : [])
    .map((entry) => sanitizeAttendanceBreak(entry))
    .filter((entry) => entry.start && entry.end);
  const resolvedClockIn =
    manualClockIn ||
    timeMotoClockIn ||
    (!hasManualClockInKey && !hasTimeMotoClockInKey && source === "manual" ? legacyClockIn : "");
  const resolvedClockOut =
    manualClockOut ||
    timeMotoClockOut ||
    (!hasManualClockOutKey && !hasTimeMotoClockOutKey && source === "manual" ? legacyClockOut : "");
  const resolvedAnomalySummary = resolvedClockIn && resolvedClockOut ? "" : punchDerived.anomalies.join("; ");
  const adminStatus = ["", "absent"].includes(String(payload.adminStatus || "").trim().toLowerCase())
    ? String(payload.adminStatus || "").trim().toLowerCase()
    : "";

  const adminNote = String(payload.adminNote || "").trim().replace(/^note:\s*/i, "");
  const requestedClockIn = sanitizeAttendanceTime(payload.requestedClockIn);
  const requestedClockOut = sanitizeAttendanceTime(payload.requestedClockOut);

  return {
    id: String(payload.id || makeId()),
    person: String(payload.person || "").trim(),
    date: String(payload.date || "").trim(),
    clockIn: resolvedClockIn,
    clockOut: resolvedClockOut,
    manualClockIn,
    manualClockOut,
    timeMotoClockIn,
    timeMotoClockOut,
    rawPunches,
    breaks,
    breakSummary: breaks.map((entry) => `${entry.start}-${entry.end}`).join(", "),
    punchSummary: rawPunches.map((punch) => `${punch.type === "in" ? "In" : "Out"} ${punch.time}`).join(", "),
    anomalySummary: resolvedAnomalySummary,
    source,
    adminStatus,
    adminNote,
    employeeNote: String(payload.employeeNote || "").trim(),
    requestedClockIn,
    requestedClockOut,
    missingNotificationSentAt: String(payload.missingNotificationSentAt || "").trim(),
    missingNotificationResolvedAt: String(payload.missingNotificationResolvedAt || "").trim(),
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeMileageLine(payload) {
  const miles = Number(payload?.miles);
  return {
    id: String(payload?.id || makeId()),
    date: String(payload?.date || "").trim(),
    from: String(payload?.from || "").trim(),
    to: String(payload?.to || "").trim(),
    note: String(payload?.note || "").trim(),
    miles: Number.isFinite(miles) ? Math.max(0, Math.round(miles * 10) / 10) : 0
  };
}

function sanitizeMileageClaim(payload) {
  const lines = Array.isArray(payload?.lines)
    ? payload.lines.map((line) => sanitizeMileageLine(line)).filter((line) => line.from || line.to || line.note || line.miles)
    : [];
  const totalMiles = Math.round(lines.reduce((sum, line) => sum + Number(line.miles || 0), 0) * 10) / 10;
  return {
    id: String(payload?.id || makeId()),
    userId: String(payload?.userId || "").trim(),
    userName: String(payload?.userName || "").trim(),
    monthId: String(payload?.monthId || "").trim(),
    lines,
    totalMiles,
    status: String(payload?.status || "submitted").trim().toLowerCase() || "submitted",
    submittedAt: String(payload?.submittedAt || new Date().toISOString()),
    createdAt: String(payload?.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeDesignBoardSettings(payload = {}) {
  const signOffFollowUpHours = Number(payload.signOffFollowUpHours);
  const dailyApprovalTarget = Number(payload.dailyApprovalTarget);
  const weeklyApprovalTarget = Number(payload.weeklyApprovalTarget);
  const monthlyApprovalTarget = Number(payload.monthlyApprovalTarget);
  return {
    signOffFollowUpHours:
      Number.isFinite(signOffFollowUpHours) && signOffFollowUpHours >= 1 && signOffFollowUpHours <= 720
        ? Math.round(signOffFollowUpHours)
        : 48,
    dailyApprovalTarget: Number.isFinite(dailyApprovalTarget) && dailyApprovalTarget >= 0 ? Math.round(dailyApprovalTarget * 100) / 100 : 2500,
    weeklyApprovalTarget: Number.isFinite(weeklyApprovalTarget) && weeklyApprovalTarget >= 0 ? Math.round(weeklyApprovalTarget * 100) / 100 : 12500,
    monthlyApprovalTarget: Number.isFinite(monthlyApprovalTarget) && monthlyApprovalTarget >= 0 ? Math.round(monthlyApprovalTarget * 100) / 100 : 50000
  };
}

function sanitizeDesignBoardLineItem(payload = {}, index = 0) {
  const rawName = String(payload.name || payload.lineItemName || "").trim();
  const description = String(payload.description || "").trim();
  return {
    id: String(payload.id || `design-item-${index + 1}`),
    name: normalizeDesignBoardItemName(rawName, description, index),
    jobType: String(payload.jobType || payload.category || "").trim(),
    description,
    quantity: String(payload.quantity || "").trim(),
    lineTotal: Number.isFinite(Number(payload.lineTotal)) ? Math.round(Number(payload.lineTotal) * 100) / 100 : 0
  };
}

function isCoreBridgeCategoryCode(value = "") {
  return /^\d{3,5}$/.test(String(value || "").trim());
}

function normalizeDesignBoardItemName(value = "", description = "", index = 0) {
  const raw = String(value || "").trim();
  return raw || `Item ${index + 1}`;
}

function sanitizeDesignBoardCard(payload = {}) {
  const status = String(payload.status || "new").trim().toLowerCase();
  const safeStatus = ["new", "scheduled", "awaiting-sign-off", "amendments", "order-with-salesperson"].includes(status)
    ? status
    : "new";
  const cardType = String(payload.cardType || payload.type || "").trim().toLowerCase() === "task" ? "task" : "job";
  return {
    id: String(payload.id || makeId()),
    cardType,
    coreBridgeOrderId: String(payload.coreBridgeOrderId || "").trim(),
    orderReference: String(payload.orderReference || "").trim() || (cardType === "task" ? "TASK" : ""),
    customerName: String(payload.customerName || "").trim(),
    description: String(payload.description || "").trim(),
    contact: String(payload.contact || "").trim(),
    number: String(payload.number || payload.contactNumber || "").trim(),
    contactEmail: String(payload.contactEmail || payload.email || "").trim(),
    address: String(payload.address || "").trim(),
    siteAddress: String(payload.siteAddress || "").trim(),
    billingAddress: String(payload.billingAddress || "").trim(),
    notes: String(payload.notes || "").trim(),
    designerNote: String(payload.designerNote || "").trim(),
    uploadedByUserId: String(payload.uploadedByUserId || "").trim(),
    uploadedByName: String(payload.uploadedByName || "").trim(),
    uploadedByPhotoDataUrl: String(payload.uploadedByPhotoDataUrl || "").trim(),
    scheduledDate: String(payload.scheduledDate || "").trim(),
    status: safeStatus,
    signOffRequestedAt: String(payload.signOffRequestedAt || "").trim(),
    lastCustomerResponseAt: String(payload.lastCustomerResponseAt || "").trim(),
    lastAmendmentAt: String(payload.lastAmendmentAt || payload.lastCustomerResponseAt || "").trim(),
    lastChasedAt: String(payload.lastChasedAt || "").trim(),
    lastChaseMethod: String(payload.lastChaseMethod || "").trim(),
    jobTotalExVat: Number.isFinite(Number(payload.jobTotalExVat)) ? Math.round(Number(payload.jobTotalExVat) * 100) / 100 : 0,
    isPriority:
      payload.isPriority === true ||
      String(payload.isPriority || "").trim().toLowerCase() === "true" ||
      String(payload.isPriority || "").trim() === "1",
    items: Array.isArray(payload.items) ? payload.items.map((item, index) => sanitizeDesignBoardLineItem(item, index)) : [],
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: String(payload.updatedAt || payload.createdAt || new Date().toISOString())
  };
}

function sanitizeFilteringCard(payload = {}) {
  return {
    ...sanitizeDesignBoardCard({
      ...payload,
      status: "approved"
    }),
    status: "approved",
    approvedAt: String(payload.approvedAt || new Date().toISOString()),
    sourceBoardId: String(payload.sourceBoardId || payload.id || "").trim()
  };
}

function sanitizeDesignBoardState(payload = {}) {
  return {
    cards: Array.isArray(payload.cards) ? payload.cards.map((card) => sanitizeDesignBoardCard(card)) : [],
    settings: sanitizeDesignBoardSettings(payload.settings)
  };
}

function sanitizeFilteringBoardState(payload = {}) {
  return {
    cards: Array.isArray(payload.cards) ? payload.cards.map((card) => sanitizeFilteringCard(card)) : []
  };
}

function sanitizeWipAssignees(payload = []) {
  if (!Array.isArray(payload)) return [];
  return [...new Set(payload.map((value) => String(value || "").trim()).filter(Boolean))].slice(0, 12);
}

function sanitizeWipCard(payload = {}) {
  const extraLanes = Array.isArray(payload.extraLanes)
    ? [...new Set(payload.extraLanes.map((lane) => String(lane || "").trim()).filter(Boolean))]
    : [];
  return {
    id: String(payload.id || makeId()),
    orderNumber: String(payload.orderNumber || "").trim().toUpperCase(),
    orderStatus: String(payload.orderStatus || "").trim(),
    company: String(payload.company || "").trim(),
    description: String(payload.description || "").trim(),
    salesperson: String(payload.salesperson || "").trim(),
    productionLocation: String(payload.productionLocation || "").trim(),
    preTaxTotal: String(payload.preTaxTotal || "").trim(),
    tab: String(payload.tab || "wip").trim().toLowerCase() === "pre-wip" ? "pre-wip" : "wip",
    lane: String(payload.lane || "backlog").trim() || "backlog",
    extraLanes,
    productionAssignees: sanitizeWipAssignees(payload.productionAssignees),
    importedAt: String(payload.importedAt || new Date().toISOString())
  };
}

function sanitizeWipPlacementMemory(payload = {}) {
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) return {};
  return Object.entries(payload).reduce((memory, [rawOrderNumber, rawPlacement]) => {
    const orderNumber = String(rawOrderNumber || "").trim().toUpperCase();
    if (!orderNumber || !rawPlacement || typeof rawPlacement !== "object" || Array.isArray(rawPlacement)) return memory;
    memory[orderNumber] = {
      tab: String(rawPlacement.tab || "wip").trim().toLowerCase() === "pre-wip" ? "pre-wip" : "wip",
      lane: String(rawPlacement.lane || "backlog").trim() || "backlog",
      extraLanes: Array.isArray(rawPlacement.extraLanes)
        ? [...new Set(rawPlacement.extraLanes.map((lane) => String(lane || "").trim()).filter(Boolean))]
        : [],
      productionAssignees: sanitizeWipAssignees(rawPlacement.productionAssignees),
      rememberedAt: String(rawPlacement.rememberedAt || "").trim()
    };
    return memory;
  }, {});
}

function sanitizeWipRemovedOrderNumbers(payload = []) {
  if (!Array.isArray(payload)) return [];
  return [...new Set(payload.map((value) => String(value || "").trim().toUpperCase().replace(/\s+/g, "")).filter(Boolean))];
}

function sanitizeWipDetailMemoryEntry(payload = {}) {
  return {
    orderNumber: String(payload.orderNumber || "").trim().toUpperCase().replace(/\s+/g, ""),
    company: String(payload.company || "").replace(/\s+/g, " ").trim(),
    description: String(payload.description || "").replace(/\s+/g, " ").trim(),
    salesperson: String(payload.salesperson || "").replace(/\s+/g, " ").trim(),
    updatedAt: String(payload.updatedAt || "").trim()
  };
}

function sanitizeWipDetailMemory(payload = {}) {
  const source = payload && typeof payload === "object" && !Array.isArray(payload) ? payload : {};
  const orders = Object.entries(source.orders || {}).reduce((memory, [rawKey, rawEntry]) => {
    const key = String(rawKey || rawEntry?.orderNumber || "").trim().toUpperCase().replace(/\s+/g, "");
    if (!key) return memory;
    const entry = sanitizeWipDetailMemoryEntry({ ...rawEntry, orderNumber: key });
    if (entry.description || entry.salesperson) memory[key] = entry;
    return memory;
  }, {});
  const companies = Object.entries(source.companies || {}).reduce((memory, [rawKey, rawEntry]) => {
    const key = String(rawKey || rawEntry?.company || "").replace(/\s+/g, " ").trim().toLowerCase();
    if (!key) return memory;
    const entry = sanitizeWipDetailMemoryEntry({ ...rawEntry, company: rawEntry?.company || rawKey });
    if (entry.description || entry.salesperson) memory[key] = entry;
    return memory;
  }, {});
  return { orders, companies };
}

function sanitizeWipBoardState(payload = {}) {
  return {
    cards: Array.isArray(payload.cards) ? payload.cards.map((card) => sanitizeWipCard(card)).filter((card) => card.orderNumber) : [],
    placementMemory: sanitizeWipPlacementMemory(payload.placementMemory),
    detailMemory: sanitizeWipDetailMemory(payload.detailMemory),
    previousCards: Array.isArray(payload.previousCards) ? payload.previousCards.map((card) => sanitizeWipCard(card)).filter((card) => card.orderNumber) : [],
    completionReviewCards: Array.isArray(payload.completionReviewCards) ? payload.completionReviewCards.map((card) => sanitizeWipCard(card)).filter((card) => card.orderNumber) : [],
    removedOrderNumbers: sanitizeWipRemovedOrderNumbers(payload.removedOrderNumbers),
    updatedAt: String(payload.updatedAt || "").trim()
  };
}

function isWipEnrichmentPlaceholderDescription(value = "") {
  const text = String(value || "").trim();
  return !text || /^\d+\s+items?$/i.test(text);
}

function normalizeWipEnrichmentReference(value = "") {
  return String(value || "").trim().toUpperCase().replace(/\s+/g, "");
}

function normalizeWipEnrichmentCompany(value = "") {
  return String(value || "").replace(/\s+/g, " ").trim().toLowerCase();
}

function buildStoredWipEnrichmentIndex(store = {}) {
  const detailMemory = sanitizeWipDetailMemory(store?.wipBoard?.detailMemory);
  const candidates = [
    ...Object.values(detailMemory.orders || {}),
    ...Object.values(detailMemory.companies || {}),
    ...(Array.isArray(store?.wipBoard?.cards) ? store.wipBoard.cards : []),
    ...(Array.isArray(store?.wipBoard?.previousCards) ? store.wipBoard.previousCards : []),
    ...(Array.isArray(store?.wipBoard?.completionReviewCards) ? store.wipBoard.completionReviewCards : []),
    ...(Array.isArray(store?.jobs) ? store.jobs : []),
    ...(Array.isArray(store?.designBoard?.cards) ? store.designBoard.cards : []),
    ...(Array.isArray(store?.filteringBoard?.cards) ? store.filteringBoard.cards : [])
  ];
  const byReferenceFamily = new Map();
  const byCompany = new Map();

  candidates.forEach((candidate) => {
    const reference = normalizeWipEnrichmentReference(candidate?.orderNumber || candidate?.orderReference);
    const description = String(candidate?.description || "").replace(/\s+/g, " ").trim();
    const salesperson = String(candidate?.salesperson || "").replace(/\s+/g, " ").trim();
    const company = String(candidate?.company || candidate?.customerName || "").replace(/\s+/g, " ").trim();
    const usableDescription = !isWipEnrichmentPlaceholderDescription(description) ? description : "";
    const usableSalesperson = salesperson && salesperson !== "-" ? salesperson : "";

    if (!usableDescription && !usableSalesperson && !company) return;

    if (reference) {
      const key = getCoreBridgeReferenceFamilyKey(reference);
      const existing = key ? byReferenceFamily.get(key) || {} : {};
      if (key) {
        byReferenceFamily.set(key, {
          orderNumber: existing.orderNumber || reference,
          description: usableDescription || existing.description || "",
          salesperson: usableSalesperson || existing.salesperson || "",
          company: existing.company || company,
          source: "saved portal data"
        });
      }
    }

    const companyKey = normalizeWipEnrichmentCompany(company);
    if (companyKey) {
      const existing = byCompany.get(companyKey) || {};
      byCompany.set(companyKey, {
        orderNumber: existing.orderNumber || reference,
        description: usableDescription || existing.description || "",
        salesperson: usableSalesperson || existing.salesperson || "",
        company,
        source: "saved portal company match"
      });
    }
  });

  return { byReferenceFamily, byCompany };
}

function getStoredWipEnrichment(index, orderNumber = "", company = "") {
  const reference = normalizeWipEnrichmentReference(orderNumber);
  const match = reference ? index.byReferenceFamily.get(getCoreBridgeReferenceFamilyKey(reference)) : null;
  if (match && (match.description || match.salesperson || match.company)) return match;
  const companyMatch = index.byCompany.get(normalizeWipEnrichmentCompany(company));
  if (!companyMatch || (!companyMatch.description && !companyMatch.salesperson && !companyMatch.company)) return null;
  return companyMatch;
}

async function fetchCoreBridgeSalespersonByCompany(company = "") {
  const companyKey = normalizeWipEnrichmentCompany(company);
  if (companyKey.length < 4) return null;

  const payload = await fetchCoreBridgeOrders(company, { fields: true, raw: false }, { includeClosed: true });
  const orders = Array.isArray(payload.orders) ? payload.orders : [];
  const match = orders.find((order) =>
    normalizeWipEnrichmentCompany(order.customerName) === companyKey &&
    String(order.salesperson || "").trim()
  ) || orders.find((order) => String(order.salesperson || "").trim());

  if (!match?.salesperson) return null;
  return {
    salesperson: String(match.salesperson || "").replace(/\s+/g, " ").trim(),
    source: "CoreBridge company search"
  };
}

function sanitizeAttendanceMonthNote(payload) {
  return {
    id: String(payload?.id || makeId()),
    person: String(payload?.person || "").trim(),
    monthId: String(payload?.monthId || "").trim(),
    note: String(payload?.note || "").trim(),
    updatedBy: String(payload?.updatedBy || "").trim(),
    createdAt: String(payload?.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeAttendancePunch(payload) {
  const rawType = String(payload?.type || payload?.clockingType || payload?.action || "").trim().toLowerCase();
  const type = rawType === "out" || rawType === "clock out" ? "out" : rawType === "in" || rawType === "clock in" ? "in" : "";
  const time = sanitizeAttendanceTime(payload?.time || payload?.clockTime || payload?.rawTime);
  return {
    id: String(payload?.id || makeId()),
    type,
    time,
    source: String(payload?.source || "timemoto").trim().toLowerCase() || "timemoto",
    receivedAt: String(payload?.receivedAt || payload?.createdAt || new Date().toISOString())
  };
}

function sanitizeAttendanceBreak(payload) {
  return {
    start: sanitizeAttendanceTime(payload?.start),
    end: sanitizeAttendanceTime(payload?.end)
  };
}

function compareAttendanceTimes(left, right) {
  if (!left || !right) return 0;
  return left.localeCompare(right);
}

function deriveAttendanceFromPunches(punches) {
  const normalized = [...(punches || [])]
    .map((punch) => sanitizeAttendancePunch(punch))
    .filter((punch) => punch.type && punch.time)
    .sort((left, right) => compareAttendanceTimes(left.time, right.time) || String(left.receivedAt).localeCompare(String(right.receivedAt)));

  const breaks = [];
  const anomalies = [];
  let firstIn = "";
  let lastOut = "";
  let activeIn = "";
  let pendingBreakStart = "";

  normalized.forEach((punch) => {
    if (punch.type === "in") {
      if (!firstIn) {
        firstIn = punch.time;
      }
      if (pendingBreakStart && compareAttendanceTimes(pendingBreakStart, punch.time) < 0) {
        breaks.push({ start: pendingBreakStart, end: punch.time });
      } else if (pendingBreakStart) {
        anomalies.push(`Out ${pendingBreakStart} before in ${punch.time}`);
      }
      pendingBreakStart = "";
      activeIn = punch.time;
      return;
    }

    if (!firstIn) {
      lastOut = punch.time;
      anomalies.push(`Out ${punch.time} before first in`);
      return;
    }

    if (!activeIn) {
      lastOut = punch.time;
      pendingBreakStart = punch.time;
      anomalies.push(`Extra out ${punch.time}`);
      return;
    }

    lastOut = punch.time;
    pendingBreakStart = punch.time;
    activeIn = "";
  });

  return {
    clockIn: firstIn,
    clockOut: lastOut,
    breaks,
    anomalies
  };
}

function sanitizeAttendanceWebhookEvent(payload) {
  return {
    id: String(payload?.id || makeId()),
    provider: String(payload?.provider || "timemoto").trim().toLowerCase() || "timemoto",
    eventType: String(payload?.eventType || payload?.type || "unknown").trim(),
    person: String(payload?.person || "").trim(),
    date: String(payload?.date || "").trim(),
    clockIn: sanitizeAttendanceTime(payload?.clockIn),
    clockOut: sanitizeAttendanceTime(payload?.clockOut),
    imported: Boolean(payload?.imported),
    importNote: String(payload?.importNote || "").trim(),
    receivedAt: String(payload?.receivedAt || new Date().toISOString()),
    payload: payload?.payload && typeof payload.payload === "object" ? payload.payload : {}
  };
}

function pickFirstWebhookValue(...values) {
  for (const value of values) {
    if (value === undefined || value === null) continue;
    if (typeof value === "string" && value.trim()) return value.trim();
    if (typeof value === "number" && Number.isFinite(value)) return String(value);
  }
  return "";
}

function getWebhookNestedValue(source, path) {
  const segments = Array.isArray(path) ? path : String(path || "").split(".");
  let current = source;
  for (const segment of segments) {
    if (!current || typeof current !== "object" || !(segment in current)) return undefined;
    current = current[segment];
  }
  return current;
}

function toIsoDateFromDateTimeValue(value) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return raw;
  const normalized = raw.replace(" ", "T");
  const parsed = new Date(normalized);
  if (Number.isNaN(parsed.getTime())) return "";
  return parsed.toISOString().slice(0, 10);
}

function toAttendanceTimeFromDateTimeValue(value) {
  const raw = String(value || "").trim();
  if (!raw) return "";
  const direct = sanitizeAttendanceTime(raw);
  if (direct) return direct;
  const parsed = new Date(raw.replace(" ", "T"));
  if (Number.isNaN(parsed.getTime())) return "";
  return `${String(parsed.getHours()).padStart(2, "0")}:${String(parsed.getMinutes()).padStart(2, "0")}`;
}

function resolveAttendanceWebhookPerson(rawPerson) {
  const raw = String(rawPerson || "").trim();
  if (!raw) return "";
  const holidayMatch = getHolidayStaffEntry(raw);
  if (holidayMatch?.person) return holidayMatch.person;
  const directStaff = HOLIDAY_STAFF.find((entry) => {
    const normalized = raw.toLowerCase();
    return (
      entry.name.toLowerCase() === normalized ||
      entry.person.toLowerCase() === normalized ||
      entry.code.toLowerCase() === normalized
    );
  });
  if (directStaff?.person) return directStaff.person;
  return toHolidayPersonLabel(raw);
}

function getAttendanceActionFromWebhook(payload) {
  const text = [
    payload?.event,
    payload?.type,
    payload?.action,
    payload?.status,
    payload?.direction,
    payload?.clockingType,
    getWebhookNestedValue(payload, "data.event"),
    getWebhookNestedValue(payload, "data.type"),
    getWebhookNestedValue(payload, "data.clockingType"),
    getWebhookNestedValue(payload, "entryType"),
    getWebhookNestedValue(payload, "clockingType")
  ]
    .map((value) => String(value || "").trim().toLowerCase())
    .filter(Boolean)
    .join(" ");

  if (/\b(clock[\s_-]*out|checkout|check[\s_-]*out|out|sign[\s_-]*out)\b/.test(text)) return "out";
  if (/\b(clock[\s_-]*in|checkin|check[\s_-]*in|in|sign[\s_-]*in)\b/.test(text)) return "in";
  return "";
}

function extractAttendanceWebhookFields(payload) {
  const person = resolveAttendanceWebhookPerson(
    pickFirstWebhookValue(
      payload?.person,
      payload?.employeeName,
      payload?.employee,
      payload?.userName,
      payload?.name,
      payload?.userFullName,
      getWebhookNestedValue(payload, "employee.name"),
      getWebhookNestedValue(payload, "employee.fullName"),
      getWebhookNestedValue(payload, "user.name"),
      getWebhookNestedValue(payload, "user.fullName"),
      getWebhookNestedValue(payload, "data.userFullName"),
      getWebhookNestedValue(payload, "data.userFirstName") && getWebhookNestedValue(payload, "data.userLastName")
        ? `${getWebhookNestedValue(payload, "data.userFirstName")} ${getWebhookNestedValue(payload, "data.userLastName")}`
        : "",
      getWebhookNestedValue(payload, "data.employeeName"),
      getWebhookNestedValue(payload, "data.employee.name"),
      getWebhookNestedValue(payload, "data.user.name")
    )
  );

  const dateTimeValue = pickFirstWebhookValue(
    payload?.timestamp,
    payload?.datetime,
    payload?.dateTime,
    payload?.clockingAt,
    payload?.occurredAt,
    payload?.eventDateTime,
    payload?.timeLogged,
    payload?.timeLoggedRounded,
    payload?.timeInserted,
    getWebhookNestedValue(payload, "data.timestamp"),
    getWebhookNestedValue(payload, "data.datetime"),
    getWebhookNestedValue(payload, "data.dateTime"),
    getWebhookNestedValue(payload, "data.clockingAt"),
    getWebhookNestedValue(payload, "data.timeLogged"),
    getWebhookNestedValue(payload, "data.timeLoggedRounded"),
    getWebhookNestedValue(payload, "data.timeInserted"),
    getWebhookNestedValue(payload, "entry.timestamp"),
    getWebhookNestedValue(payload, "entry.datetime")
  );

  const dateValue = pickFirstWebhookValue(
    payload?.date,
    getWebhookNestedValue(payload, "data.date"),
    getWebhookNestedValue(payload, "entry.date"),
    toIsoDateFromDateTimeValue(dateTimeValue)
  );

  const timeValue = pickFirstWebhookValue(
    payload?.time,
    payload?.clockTime,
    getWebhookNestedValue(payload, "data.time"),
    getWebhookNestedValue(payload, "entry.time"),
    toAttendanceTimeFromDateTimeValue(dateTimeValue)
  );

  const explicitClockIn = sanitizeAttendanceTime(
    pickFirstWebhookValue(
      payload?.clockIn,
      getWebhookNestedValue(payload, "data.clockIn"),
      getWebhookNestedValue(payload, "entry.clockIn")
    )
  );
  const explicitClockOut = sanitizeAttendanceTime(
    pickFirstWebhookValue(
      payload?.clockOut,
      getWebhookNestedValue(payload, "data.clockOut"),
      getWebhookNestedValue(payload, "entry.clockOut")
    )
  );

  const action = getAttendanceActionFromWebhook(payload);
  const normalizedDate = isValidIsoDate(dateValue) ? dateValue : "";
  const normalizedTime = sanitizeAttendanceTime(timeValue);

  return {
    person,
    date: normalizedDate,
    action,
    clockIn: explicitClockIn || (action === "in" ? normalizedTime : ""),
    clockOut: explicitClockOut || (action === "out" ? normalizedTime : ""),
    rawTime: normalizedTime
  };
}

function createEmptyMaterialRequestCategoryState() {
  return { sections: [] };
}

function sanitizeMaterialRequestNumber(value, precision = 2) {
  const numeric = Number(value);
  if (!Number.isFinite(numeric)) return 0;
  const factor = 10 ** precision;
  return Math.max(0, Math.round(numeric * factor) / factor);
}

function sanitizeMaterialRequestText(value, maxLength = 240) {
  return String(value || "").replace(/\s+/g, " ").trim().slice(0, maxLength);
}

function sanitizeMaterialRequestMultiline(value, maxLength = 2000) {
  return String(value || "")
    .replace(/\r\n/g, "\n")
    .split("\n")
    .map((line) => line.trimEnd())
    .join("\n")
    .trim()
    .slice(0, maxLength);
}

function sanitizeMaterialRequestPreset(payload) {
  return {
    id: String(payload?.id || makeId()),
    label: sanitizeMaterialRequestText(payload?.label, 120),
    width: sanitizeMaterialRequestNumber(payload?.width),
    height: sanitizeMaterialRequestNumber(payload?.height),
    length: sanitizeMaterialRequestNumber(payload?.length),
    quantity: sanitizeMaterialRequestNumber(payload?.quantity, 0),
    unit: sanitizeMaterialRequestText(payload?.unit, 40)
  };
}

function sanitizeMaterialRequestMaterial(payload) {
  return {
    id: String(payload?.id || makeId()),
    corebridgeId: String(payload?.corebridgeId || payload?.id || "").trim(),
    corebridgeName: sanitizeMaterialRequestText(payload?.corebridgeName || payload?.name, 180),
    corebridgeWidth: sanitizeMaterialRequestNumber(payload?.corebridgeWidth ?? payload?.width),
    corebridgeHeight: sanitizeMaterialRequestNumber(payload?.corebridgeHeight ?? payload?.height ?? payload?.length),
    corebridgeLength: sanitizeMaterialRequestNumber(payload?.corebridgeLength ?? payload?.length),
    corebridgeCostPerSquareMetre: sanitizeMaterialRequestNumber(
      payload?.corebridgeCostPerSquareMetre ?? payload?.costPerSquareMetre ?? payload?.cost
    ),
    lastCoreBridgeRefreshDate: sanitizeMaterialRequestText(payload?.lastCoreBridgeRefreshDate, 32),
    sizeLabel: sanitizeMaterialRequestText(payload?.sizeLabel || payload?.label, 120),
    supplier: sanitizeMaterialRequestText(payload?.supplier, 120),
    email: sanitizeMaterialRequestText(payload?.email, 180),
    stockWidth: sanitizeMaterialRequestNumber(payload?.stockWidth ?? payload?.panelWidth ?? payload?.width),
    stockHeight: sanitizeMaterialRequestNumber(payload?.stockHeight ?? payload?.panelHeight ?? payload?.height ?? payload?.length),
    unit: sanitizeMaterialRequestText(payload?.unit, 40),
    notes: sanitizeMaterialRequestMultiline(payload?.notes, 400)
  };
}

function sanitizeMaterialRequestSection(payload) {
  const title = sanitizeMaterialRequestText(payload?.title, 120);
  return {
    id: String(payload?.id || makeId()),
    title,
    description: sanitizeMaterialRequestText(payload?.description, 180),
      allowBespoke: payload?.allowBespoke !== false,
      sizePresets: Array.isArray(payload?.sizePresets)
        ? payload.sizePresets.map((preset) => sanitizeMaterialRequestPreset(preset)).filter((preset) => preset.label)
        : [],
      materials: Array.isArray(payload?.materials)
        ? payload.materials
            .map((material) => sanitizeMaterialRequestMaterial(material))
            .filter((material) => material.corebridgeName || material.sizeLabel)
        : []
    };
  }

function sanitizeMaterialRequestCatalog(payload) {
  const source = payload && typeof payload === "object" && !Array.isArray(payload) ? payload : {};
  return Object.fromEntries(
    MATERIAL_REQUEST_CATEGORIES.map((category) => {
      const categoryState =
        source[category.id] && typeof source[category.id] === "object" && !Array.isArray(source[category.id])
          ? source[category.id]
          : createEmptyMaterialRequestCategoryState();
      return [
        category.id,
        {
          sections: Array.isArray(categoryState.sections)
            ? categoryState.sections.map((section) => sanitizeMaterialRequestSection(section)).filter((section) => section.title)
            : []
        }
      ];
    })
  );
}

function sanitizeMaterialRequestLine(payload) {
  return {
    id: String(payload?.id || makeId()),
    categoryId: MATERIAL_REQUEST_CATEGORY_IDS.has(String(payload?.categoryId || "").trim())
      ? String(payload.categoryId).trim()
      : "",
      categoryLabel: sanitizeMaterialRequestText(payload?.categoryLabel, 120),
      sectionId: String(payload?.sectionId || "").trim(),
      sectionTitle: sanitizeMaterialRequestText(payload?.sectionTitle, 120),
      materialId: String(payload?.materialId || "").trim(),
      materialName: sanitizeMaterialRequestText(payload?.materialName || payload?.partName, 180),
      partName: sanitizeMaterialRequestText(payload?.partName || payload?.materialName, 180),
      sizeLabel: sanitizeMaterialRequestText(payload?.sizeLabel || payload?.presetLabel, 120),
      supplier: sanitizeMaterialRequestText(payload?.supplier, 120),
      email: sanitizeMaterialRequestText(payload?.email, 180),
      quantity: Math.max(1, sanitizeMaterialRequestNumber(payload?.quantity || 1, 0)),
      requestMode: ["preset", "bespoke", "standard"].includes(String(payload?.requestMode || "").trim().toLowerCase())
        ? String(payload.requestMode).trim().toLowerCase()
        : "standard",
      presetId: String(payload?.presetId || "").trim(),
    presetLabel: sanitizeMaterialRequestText(payload?.presetLabel, 120),
      bespokeWidth: sanitizeMaterialRequestNumber(payload?.bespokeWidth),
      bespokeHeight: sanitizeMaterialRequestNumber(payload?.bespokeHeight),
      bespokeLength: sanitizeMaterialRequestNumber(payload?.bespokeLength),
      sizeSummary: sanitizeMaterialRequestText(payload?.sizeSummary, 180),
      width: sanitizeMaterialRequestNumber(payload?.width ?? payload?.stockWidth),
      height: sanitizeMaterialRequestNumber(payload?.height ?? payload?.stockHeight),
      length: sanitizeMaterialRequestNumber(payload?.length ?? payload?.corebridgeLength),
      costPerSquareMetre: sanitizeMaterialRequestNumber(payload?.costPerSquareMetre ?? payload?.corebridgeCostPerSquareMetre),
      corebridgeCostPerSquareMetre: sanitizeMaterialRequestNumber(payload?.corebridgeCostPerSquareMetre ?? payload?.costPerSquareMetre),
      unit: sanitizeMaterialRequestText(payload?.unit, 40),
      lineTotal: sanitizeMaterialRequestNumber(payload?.lineTotal)
    };
}

function sanitizeMaterialRequest(payload) {
  const lines = Array.isArray(payload?.lines)
    ? payload.lines.map((line) => sanitizeMaterialRequestLine(line)).filter((line) => line.materialName || line.sectionTitle)
    : [];
  return {
    id: String(payload?.id || makeId()),
    userId: String(payload?.userId || "").trim(),
    userName: sanitizeMaterialRequestText(payload?.userName, 120),
    notes: sanitizeMaterialRequestMultiline(payload?.notes, 1200),
    hostNotes: sanitizeMaterialRequestMultiline(payload?.hostNotes, 1200),
    status: ["submitted", "reviewed", "ordered"].includes(String(payload?.status || "").trim().toLowerCase())
      ? String(payload.status).trim().toLowerCase()
      : "submitted",
    lines,
    createdAt: String(payload?.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function getMaterialRequestCategories() {
  return MATERIAL_REQUEST_CATEGORIES.map((category) => ({ ...category }));
}

function buildMaterialRequestPayload(store, currentUser) {
  const catalog = sanitizeMaterialRequestCatalog(store.materialRequestCatalog);
  const requests = (Array.isArray(store.materialRequests) ? store.materialRequests : []).map((entry) =>
    sanitizeMaterialRequest(entry)
  );
  return {
    categories: getMaterialRequestCategories(),
    catalog,
    adminMode: canEditMaterials(currentUser),
    requests: canEditMaterials(currentUser)
      ? requests
      : requests.filter((request) => String(request.userId || "") === String(currentUser?.id || ""))
  };
}

function getMaterialRefreshDate() {
  return new Date().toISOString().slice(0, 10);
}

function normalizeMaterialNameForMatch(value) {
  return String(value || "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim();
}

function selectCoreBridgeMaterialMatch(savedMaterial, materials) {
  const expectedId = String(savedMaterial?.corebridgeId || "").trim();
  const expectedName = normalizeMaterialNameForMatch(savedMaterial?.corebridgeName);
  if (!Array.isArray(materials) || !materials.length) return null;
  if (expectedId) {
    const exactIdMatch = materials.find((entry) => String(entry?.id || "").trim() === expectedId);
    if (exactIdMatch) return exactIdMatch;
  }
  if (expectedName) {
    const exactNameMatch = materials.find((entry) => normalizeMaterialNameForMatch(entry?.name) === expectedName);
    if (exactNameMatch) return exactNameMatch;
    const tokenMatch = materials.find((entry) => normalizeMaterialNameForMatch(entry?.name).includes(expectedName));
    if (tokenMatch) return tokenMatch;
  }
  return materials[0] || null;
}

async function refreshMaterialRequestCatalogIfNeeded(store) {
  const catalog = sanitizeMaterialRequestCatalog(store.materialRequestCatalog);
  const today = getMaterialRefreshDate();
  let changed = false;
  const nextCatalog = {};

  for (const category of MATERIAL_REQUEST_CATEGORIES) {
    const categoryState = catalog[category.id] || createEmptyMaterialRequestCategoryState();
    const nextSections = [];
    for (const section of Array.isArray(categoryState.sections) ? categoryState.sections : []) {
      const nextMaterials = [];
      for (const material of Array.isArray(section.materials) ? section.materials : []) {
        let nextMaterial = sanitizeMaterialRequestMaterial(material);
        if (nextMaterial.corebridgeName && nextMaterial.lastCoreBridgeRefreshDate !== today) {
          try {
            const payload = await fetchCoreBridgeMaterials(nextMaterial.corebridgeName);
            const match = selectCoreBridgeMaterialMatch(nextMaterial, payload.materials || []);
            if (match) {
              nextMaterial = sanitizeMaterialRequestMaterial({
                ...nextMaterial,
                corebridgeId: match.id || nextMaterial.corebridgeId,
                corebridgeName: match.name || nextMaterial.corebridgeName,
                corebridgeWidth: match.width || nextMaterial.corebridgeWidth,
                corebridgeHeight: match.height || nextMaterial.corebridgeHeight,
                corebridgeLength: match.length || nextMaterial.corebridgeLength,
                corebridgeCostPerSquareMetre: match.costPerSquareMetre || nextMaterial.corebridgeCostPerSquareMetre,
                lastCoreBridgeRefreshDate: today
              });
              changed = true;
            }
          } catch (error) {
            console.error("Could not refresh CoreBridge material snapshot.", nextMaterial.corebridgeName, error);
          }
        }
        nextMaterials.push(nextMaterial);
      }
      nextSections.push({
        ...section,
        materials: nextMaterials
      });
    }
    nextCatalog[category.id] = {
      sections: nextSections
    };
  }

  return { catalog: nextCatalog, changed };
}

function buildMileageHistory(claims) {
  const monthGroups = new Map();

  (Array.isArray(claims) ? claims : []).map((claim) => sanitizeMileageClaim(claim)).forEach((claim) => {
    claim.lines.forEach((line) => {
      const lineDate = parseIsoDate(line.date);
      const lineMonthId = lineDate ? toMonthId(getStartOfMonth(lineDate)) : claim.monthId;
      if (!lineMonthId) return;

      const existing = monthGroups.get(lineMonthId) || {
        id: `mileage-${lineMonthId}`,
        monthId: lineMonthId,
        monthLabel: formatMileageMonthLabel(lineMonthId),
        totalMiles: 0,
        lineCount: 0,
        lines: [],
        updatedAt: "",
        submittedAt: ""
      };

      const nextLine = {
        ...line,
        claimMonthId: claim.monthId
      };
      existing.lines.push(nextLine);
      existing.totalMiles = Math.round((existing.totalMiles + Number(line.miles || 0)) * 10) / 10;
      existing.lineCount += 1;
      existing.updatedAt = String(claim.updatedAt || "") > String(existing.updatedAt || "") ? claim.updatedAt : existing.updatedAt;
      existing.submittedAt = String(claim.submittedAt || "") > String(existing.submittedAt || "") ? claim.submittedAt : existing.submittedAt;
      monthGroups.set(lineMonthId, existing);
    });
  });

  return [...monthGroups.values()]
    .map((group) => ({
      ...group,
      lines: group.lines.sort((left, right) => {
        if (left.date !== right.date) return String(right.date || "").localeCompare(String(left.date || ""));
        return String(right.id || "").localeCompare(String(left.id || ""));
      })
    }))
    .sort((left, right) => String(right.monthId || "").localeCompare(String(left.monthId || "")));
}

function getMileageLineMonthId(line, fallbackMonthId = "") {
  const lineDate = parseIsoDate(line?.date);
  return lineDate ? toMonthId(getStartOfMonth(lineDate)) : String(fallbackMonthId || "").trim();
}

function buildMileageAdminOverview(claims, users, monthId) {
  const targetMonthId = parseMonthId(monthId) ? monthId : getCurrentMonthId();
  const mileageUsers = (Array.isArray(users) ? users : [])
    .map((user) => sanitizeUser(user))
    .filter((user) => canAccessMileage(user))
    .filter((user) => String(user.displayName || "").trim().toLowerCase() !== "matt rutlidge")
    .sort((left, right) => String(left.displayName || "").localeCompare(String(right.displayName || "")));

  const claimList = (Array.isArray(claims) ? claims : []).map((claim) => sanitizeMileageClaim(claim));
  const usersWithClaims = new Map(mileageUsers.map((user) => [String(user.id || ""), user]));

  const userRows = [...usersWithClaims.values()]
    .map((user) => {
      const userClaims = claimList.filter((claim) => String(claim.userId || "") === String(user.id || ""));
      const journeys = [];

      userClaims.forEach((claim) => {
        claim.lines.forEach((line) => {
          const lineMonthId = getMileageLineMonthId(line, claim.monthId);
          if (lineMonthId !== targetMonthId) return;
          journeys.push({
            ...line,
            claimMonthId: claim.monthId,
            userId: user.id,
            userName: user.displayName || claim.userName || "Unknown user"
          });
        });
      });

      journeys.sort((left, right) => {
        if (left.date !== right.date) return String(right.date || "").localeCompare(String(left.date || ""));
        return String(right.id || "").localeCompare(String(left.id || ""));
      });

      const totalMiles = Math.round(journeys.reduce((sum, line) => sum + Number(line.miles || 0), 0) * 10) / 10;
      return {
        userId: String(user.id || ""),
        userName: user.displayName || "Unknown user",
        totalMiles,
        lineCount: journeys.length,
        journeys
      };
    })
    .sort((left, right) => {
      if (right.totalMiles !== left.totalMiles) return right.totalMiles - left.totalMiles;
      return String(left.userName || "").localeCompare(String(right.userName || ""));
    });

  return {
    monthId: targetMonthId,
    monthLabel: formatMileageMonthLabel(targetMonthId),
    totalMiles: Math.round(userRows.reduce((sum, user) => sum + Number(user.totalMiles || 0), 0) * 10) / 10,
    lineCount: userRows.reduce((sum, user) => sum + Number(user.lineCount || 0), 0),
    userCount: userRows.length,
    submittedUserCount: userRows.filter((user) => Number(user.lineCount || 0) > 0).length,
    users: userRows
  };
}

function sanitizeHolidayEvent(payload) {
  return {
    id: String(payload.id || makeId()),
    date: String(payload.date || "").trim(),
    title: String(payload.title || "").trim(),
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeNotification(payload) {
  return {
    id: String(payload.id || makeId()),
    userId: String(payload.userId || "").trim(),
    title: String(payload.title || "").trim(),
    message: String(payload.message || "").trim(),
    link: String(payload.link || "").trim(),
    type: String(payload.type || "general").trim().toLowerCase(),
    read: Boolean(payload.read),
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizePushSubscription(payload) {
  const keys = payload?.keys && typeof payload.keys === "object" ? payload.keys : {};
  return {
    id: String(payload?.id || makeId()),
    userId: String(payload?.userId || "").trim(),
    endpoint: String(payload?.endpoint || "").trim(),
    keys: {
      p256dh: String(keys.p256dh || "").trim(),
      auth: String(keys.auth || "").trim()
    },
    userAgent: String(payload?.userAgent || "").trim(),
    createdAt: String(payload?.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString(),
    lastSuccessAt: String(payload?.lastSuccessAt || "").trim(),
    lastErrorAt: String(payload?.lastErrorAt || "").trim(),
    lastError: String(payload?.lastError || "").trim()
  };
}

function createNotification(payload) {
  return sanitizeNotification({
    ...payload,
    read: false
  });
}

function sanitizeInstaller(payload) {
  return {
    id: String(payload.id || makeId()),
    name: String(payload.name || "").trim(),
    company: String(payload.company || "").trim(),
    phone: String(payload.phone || "").trim(),
    email: String(payload.email || "").trim(),
    address: String(payload.address || "").trim(),
    notes: String(payload.notes || "").trim(),
    rating: Number.isFinite(Number(payload.rating)) ? Math.max(0, Math.min(5, Number(payload.rating))) : 0,
    regions: Array.isArray(payload.regions)
      ? payload.regions.map((region) => String(region || "").trim()).filter(Boolean)
      : [],
    tags: Array.isArray(payload.tags)
      ? payload.tags.map((tag) => String(tag || "").trim()).filter(Boolean)
      : [],
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeRequest(payload) {
  return {
    ...sanitizeInstaller(payload),
    createdAt: String(payload.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function isValidIsoDate(isoDate) {
  return /^\d{4}-\d{2}-\d{2}$/.test(isoDate) && Boolean(parseIsoDate(isoDate));
}

function enumerateIsoDates(startDate, endDate) {
  const start = parseIsoDate(startDate);
  const end = parseIsoDate(endDate);
  if (!start || !end || start > end) return [];

  const dates = [];
  let cursor = start;
  while (cursor <= end) {
    dates.push(toIsoDate(cursor));
    cursor = addDays(cursor, 1);
  }
  return dates;
}

function isWeekdayIsoDate(isoDate) {
  const parsed = parseIsoDate(isoDate);
  if (!parsed) return false;
  const day = parsed.getUTCDay();
  return day >= 1 && day <= 5;
}

function isBankHolidayIsoDate(isoDate) {
  const parsed = parseIsoDate(isoDate);
  if (!parsed) return false;
  return getUkBankHolidays(parsed.getUTCFullYear()).some((holiday) => holiday.date === isoDate);
}

function findNearestWorkingIsoDate(isoDate, preferredDirection = 0) {
  const base = parseIsoDate(isoDate);
  if (!base) return "";

  const directionalOffsets =
    preferredDirection < 0
      ? [-1, 1]
      : preferredDirection > 0
        ? [1, -1]
        : [-1, 1];

  for (let distance = 1; distance <= 7; distance += 1) {
    for (const direction of directionalOffsets) {
      const candidate = addDays(base, distance * direction);
      const candidateIso = toIsoDate(candidate);
      if (isWeekdayIsoDate(candidateIso) && !isBankHolidayIsoDate(candidateIso)) {
        return candidateIso;
      }
    }
  }

  return "";
}

function getObservedBirthdayIsoDate(staffEntry, yearStart = getCurrentHolidayYearStart()) {
  const birthDate = String(staffEntry?.birthDate || "").trim();
  if (!birthDate || !/^\d{4}-\d{2}-\d{2}$/.test(birthDate)) return "";
  const [, monthString, dayString] = birthDate.split("-");
  const month = Number(monthString);
  const day = Number(dayString);
  if (!month || !day) return "";

  const occurrenceYear = month >= 2 ? yearStart : yearStart + 1;
  const birthday = new Date(Date.UTC(occurrenceYear, month - 1, day));
  const birthdayIso = toIsoDate(birthday);
  const weekday = birthday.getUTCDay();

  if (weekday === 6) {
    return findNearestWorkingIsoDate(birthdayIso, -1) || birthdayIso;
  }

  if (weekday === 0) {
    return findNearestWorkingIsoDate(birthdayIso, 1) || birthdayIso;
  }

  if (isBankHolidayIsoDate(birthdayIso)) {
    return findNearestWorkingIsoDate(birthdayIso, 0) || birthdayIso;
  }

  return birthdayIso;
}

function buildBirthdayHolidayEntries(allowanceRows = [], yearStart = getCurrentHolidayYearStart()) {
  return allowanceRows.map((allowanceEntry) => {
    const observedDate = getObservedBirthdayIsoDate({ birthDate: allowanceEntry.birthDate }, yearStart);
    if (!observedDate) return null;
    return sanitizeStaffHoliday({
      id: `birthday-${yearStart}-${String(allowanceEntry.code || allowanceEntry.person || "").toLowerCase().replace(/[^a-z0-9]+/g, "-")}`,
      date: observedDate,
      person: allowanceEntry.person,
      duration: "Full Day",
      type: "birthday"
    });
  }).filter(Boolean);
}

function getHolidayType(entry) {
  return String(entry?.type || "holiday").trim().toLowerCase();
}

function isHalfDayHoliday(entry) {
  const duration = String(entry?.duration || "").trim().toLowerCase();
  return duration === "morning" || duration === "afternoon";
}

function buildBaseHolidayAllowanceRows(store, yearStart = getCurrentHolidayYearStart(), holidayStaffList = HOLIDAY_STAFF) {
  return holidayStaffList.map((staffEntry) => {
    const existing = (store.holidayAllowances || []).find(
      (entry) =>
        Number(entry.yearStart || 0) === yearStart &&
        String(entry.person || "").trim().toLowerCase() === staffEntry.person.toLowerCase()
    );

    const normalized = sanitizeHolidayAllowance({
      yearStart,
      person: staffEntry.person,
      birthDate: staffEntry.birthDate || "",
      ...(existing || {})
    });

    return {
      ...normalized,
      code: staffEntry.code,
      fullName: staffEntry.name
    };
  });
}

function getDisplayStaffHolidays(staffHolidays, startIso, endIso, birthdayEntries = []) {
  const startYear = getHolidayYearStartForIsoDate(startIso) || getCurrentHolidayYearStart();
  const endYear = getHolidayYearStartForIsoDate(endIso) || startYear;
  const scopedBirthdayEntries = birthdayEntries.filter((entry) => {
    const yearStart = getHolidayYearStartForIsoDate(entry.date);
    return yearStart >= startYear && yearStart <= endYear;
  });

  const birthdayMap = new Map(
    scopedBirthdayEntries.map((entry) => [
        `${getHolidayStaffIdentityKey(entry.person)}::${entry.date}`,
        entry
      ])
  );

  const normalized = (staffHolidays || [])
    .map((entry) => sanitizeStaffHoliday(entry))
    .filter((entry) => entry.date >= startIso && entry.date <= endIso)
      .map((entry) => {
        const key = `${getHolidayStaffIdentityKey(entry.person)}::${entry.date}`;
        if (birthdayMap.has(key)) {
          return {
            ...entry,
          id: birthdayMap.get(key).id,
          type: "birthday"
        };
      }
      return entry;
    });

  const existingKeys = new Set(
      normalized.map((entry) => `${getHolidayStaffIdentityKey(entry.person)}::${entry.date}`)
  );

  scopedBirthdayEntries.forEach((entry) => {
      const key = `${getHolidayStaffIdentityKey(entry.person)}::${entry.date}`;
      if (!existingKeys.has(key) && entry.date >= startIso && entry.date <= endIso) {
        normalized.push(entry);
      }
  });

  return normalized.sort((left, right) => {
    if (left.date !== right.date) return String(left.date || "").localeCompare(String(right.date || ""));
    return String(left.person || "").localeCompare(String(right.person || ""));
  });
}

function getCurrentHolidayYearStart(today = getTodayInLondon()) {
  const year = today.getUTCFullYear();
  return today.getUTCMonth() >= 1 ? year : year - 1;
}

function getHolidayYearBounds(yearStart = getCurrentHolidayYearStart()) {
  return {
    yearStart,
    start: new Date(Date.UTC(yearStart, 1, 1)),
    end: new Date(Date.UTC(yearStart + 1, 0, 31))
  };
}

function getHolidayYearLabel(yearStart = getCurrentHolidayYearStart()) {
  const endYear = String(yearStart + 1).slice(-2);
  return `${yearStart}-${endYear}`;
}

function getHolidayYearStartForIsoDate(isoDate) {
  const parsed = parseIsoDate(isoDate);
  if (!parsed) return null;
  return parsed.getUTCMonth() >= 1 ? parsed.getUTCFullYear() : parsed.getUTCFullYear() - 1;
}

function getHolidayYearOptions(currentYearStart = getCurrentHolidayYearStart(), yearsAhead = 3) {
  return Array.from({ length: yearsAhead + 1 }, (_, index) => {
    const yearStart = currentYearStart + index;
    return {
      yearStart,
      label: getHolidayYearLabel(yearStart)
    };
  });
}

function calculateHolidayDays(startDate, endDate, duration = "Full Day") {
  const weekdays = enumerateIsoDates(startDate, endDate).filter(isWeekdayIsoDate);
  const factor = duration === "Morning" || duration === "Afternoon" ? 0.5 : 1;
  return weekdays.length * factor;
}

function buildHolidayAllowanceSummaries(store, yearStart = getCurrentHolidayYearStart(), holidayStaffList = HOLIDAY_STAFF) {
  const bounds = getHolidayYearBounds(yearStart);
  const startIso = toIsoDate(bounds.start);
  const endIso = toIsoDate(bounds.end);
  const allowanceRows = buildBaseHolidayAllowanceRows(store, yearStart, holidayStaffList);
  const birthdayEntries = buildBirthdayHolidayEntries(allowanceRows, yearStart);
  const displayHolidays = getDisplayStaffHolidays(store.holidays || [], startIso, endIso, birthdayEntries);
  const approvedCounts = new Map();

  displayHolidays.forEach((holiday) => {
    if (!holiday?.date || holiday.date < startIso || holiday.date > endIso) return;
    if (getHolidayType(holiday) === "birthday") return;
    const person = String(holiday.person || "").trim();
    const current = approvedCounts.get(person) || 0;
    approvedCounts.set(
      person,
      current + (holiday.duration === "Morning" || holiday.duration === "Afternoon" ? 0.5 : 1)
    );
  });

  return allowanceRows.map((normalized) => {
    const prorataAllowance =
      normalized.standardEntitlement +
      normalized.extraServiceDays;
    const bookedDays = approvedCounts.get(normalized.person) || 0;
    const daysLeft =
      prorataAllowance -
      normalized.christmasDays -
      normalized.bankHolidayDays -
      bookedDays;

    return {
      ...normalized,
      observedBirthdayDate: getObservedBirthdayIsoDate({ birthDate: normalized.birthDate }, yearStart),
      prorataAllowance,
      bookedDays,
      daysLeft
    };
  });
}

function broadcast(event, payload) {
  const body = `event: ${event}\ndata: ${JSON.stringify(payload)}\n\n`;
  for (const client of streamClients) {
    client.write(body);
  }
}

async function getBoardPayload(options = {}) {
  const store = await readStore();
  const today = getTodayInLondon();
  const navigation = buildMonthNavigation(today);
  let boardOptions = { today, mode: "rolling" };

  if (options.start && options.end) {
    boardOptions = {
      today,
      mode: "range",
      start: options.start,
      end: options.end
    };
  } else if (options.mode === "month" && options.monthId) {
    const monthDate = parseMonthId(options.monthId);
    if (monthDate) {
      boardOptions = {
        today,
        mode: "month",
        start: getStartOfMonth(monthDate),
        end: getEndOfMonth(monthDate)
      };
    }
  }

  return {
    jobs: store.jobs,
    holidays: store.holidays,
    board: {
      ...buildBoardRowsFromStore(store, boardOptions),
      ...navigation,
      selectedMonth: options.mode === "month" ? options.monthId || "" : ""
    }
  };
}

function getWipBoardContextFromPayload(payload = {}) {
  const installDatesByOrder = {};
  const availabilityByDate = {};

  (Array.isArray(payload.board?.weeks) ? payload.board.weeks : []).forEach((week) => {
    (Array.isArray(week.rows) ? week.rows : []).forEach((row) => {
      const isoDate = String(row?.isoDate || "").trim();
      if (!isoDate) return;

      const entries = [];
      if (row.bankHoliday) {
        entries.push({ id: isoDate + "-bank", type: "bank", label: row.bankHoliday });
      }

      (Array.isArray(row.staffHolidays) ? row.staffHolidays : []).forEach((holiday) => {
        const duration =
          holiday.duration === "Morning" ? " AM" :
            holiday.duration === "Afternoon" ? " PM" :
              "";
        entries.push({
          id: holiday.id || (isoDate + "-" + (holiday.person || "holiday") + "-" + duration),
          type: getHolidayType(holiday) === "birthday" ? "birthday" : "holiday",
          label: (getHolidayStaffCode(holiday.person) || String(holiday.person || "").trim() || "Holiday") + duration
        });
      });

      (Array.isArray(row.holidayEvents) ? row.holidayEvents : []).forEach((event) => {
        entries.push({
          id: event.id || (isoDate + "-" + (event.title || "event")),
          type: "event",
          label: event.title || "Holiday note"
        });
      });

      if (entries.length) availabilityByDate[isoDate] = entries;

      (Array.isArray(row.jobs) ? row.jobs : []).forEach((job) => {
        const reference = String(job?.orderReference || "").trim().toUpperCase().replace(/\s+/g, "");
        if (!reference) return;
        if (!installDatesByOrder[reference]) installDatesByOrder[reference] = [];
        if (!installDatesByOrder[reference].includes(isoDate)) installDatesByOrder[reference].push(isoDate);
      });
    });
  });

  Object.values(installDatesByOrder).forEach((dates) => dates.sort());
  return { installDatesByOrder, availabilityByDate };
}

async function getHolidayPayload(forUser, yearStart = getCurrentHolidayYearStart()) {
  const store = await readStore();
  const usersStore = await readUsersStore();
  const holidayStaffList = buildHolidayStaffList(usersStore.users || [], store.holidayAllowances || []);
  const currentPerson = getHolidayStaffPersonForUser(forUser, holidayStaffList);
  const bounds = getHolidayYearBounds(yearStart);
  const startIso = toIsoDate(bounds.start);
  const endIso = toIsoDate(bounds.end);
  const visibleRequests = canEditHolidays(forUser)
    ? (store.holidayRequests || [])
    : (store.holidayRequests || []).filter(
        (request) =>
          String(request.requestedByUserId || "") === String(forUser?.id || "") ||
          String(request.person || "").trim().toLowerCase() === String(currentPerson || "").toLowerCase()
      );

  const requestsInYear = visibleRequests.filter((request) => {
    const requestStart = String(request.startDate || "");
    const requestEnd = String(request.endDate || request.startDate || "");
    return requestStart <= endIso && requestEnd >= startIso;
  });
  const yearRequests = requestsInYear.filter((request) => {
    const requestStatus = String(request.status || "pending").trim().toLowerCase();
    return canEditHolidays(forUser) ? requestStatus === "pending" : requestStatus === "pending";
  });
  const approvedHolidayRequests = canEditHolidays(forUser)
    ? []
    : requestsInYear.filter((request) => {
        const requestStatus = String(request.status || "pending").trim().toLowerCase();
        const requestAction = String(request.action || "book").trim().toLowerCase();
        return requestStatus === "approved" && requestAction === "book";
      });

  const yearHolidays = (store.holidays || []).filter((holiday) => {
    const holidayDate = String(holiday.date || "");
    return holidayDate >= startIso && holidayDate <= endIso;
  });
  const birthdayEntries = buildBirthdayHolidayEntries(buildBaseHolidayAllowanceRows(store, yearStart, holidayStaffList), yearStart);
  const displayYearHolidays = getDisplayStaffHolidays(store.holidays || [], startIso, endIso, birthdayEntries);

  const allowanceRows = buildHolidayAllowanceSummaries(store, yearStart, holidayStaffList).filter((entry) =>
    canEditHolidays(forUser)
      ? true
      : String(entry.person || "").trim().toLowerCase() === String(currentPerson || "").toLowerCase()
  );

    return {
      holidays: displayYearHolidays,
      holidayRequests: yearRequests,
      approvedHolidayRequests,
      holidayStaff: holidayStaffList,
      holidayAllowances: allowanceRows,
      holidayEvents: (store.holidayEvents || []).filter((event) => {
        const eventDate = String(event.date || "");
        return eventDate >= startIso && eventDate <= endIso;
      }),
      holidayYearStart: yearStart,
      currentHolidayYearStart: getCurrentHolidayYearStart(),
      holidayYearLabel: getHolidayYearLabel(yearStart),
    holidayYearOptions: getHolidayYearOptions(getCurrentHolidayYearStart())
  };
}

function parseMonthId(value) {
  const match = String(value || "").trim().match(/^(\d{4})-(\d{2})$/);
  if (!match) return null;
  const year = Number(match[1]);
  const month = Number(match[2]);
  if (!year || !month || month < 1 || month > 12) return null;
  return new Date(Date.UTC(year, month - 1, 1));
}

function toMonthId(date) {
  return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}`;
}

function getAttendanceMonthBounds(monthId = "") {
  const target = parseMonthId(monthId) || getStartOfMonth(getTodayInLondon());
  return {
    monthId: toMonthId(target),
    start: getStartOfMonth(target),
    end: getEndOfMonth(target)
  };
}

function getAttendanceDisplayLabel(entry, bankHolidayLabel) {
  if (entry) {
    const type = getHolidayType(entry);
    if (type === "birthday") return "Birthday";
    if (type === "unpaid" || type === "unpaid-holiday" || type === "unpaid holiday") return "Unpaid holiday";
    if (type === "absence" || type === "absent") return "Absence";
    if (isHalfDayHoliday(entry)) return "";
    return "Holiday";
  }
  if (bankHolidayLabel) return bankHolidayLabel;
  return "";
}

function getAttendanceHalfDayLabel(entry) {
  if (!entry || !isHalfDayHoliday(entry)) return "";
  const type = getHolidayType(entry);
  if (type === "birthday") return "";
  const duration = String(entry.duration || "").trim();
  return `${duration} holiday`;
}

function getWeekdayKeyFromIso(isoDate) {
  const parsed = parseIsoDate(isoDate);
  const day = parsed?.getUTCDay();
  return ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"][day] || "";
}

function getAttendanceLinkForUser(user, date = "") {
  const basePath = "/attendance";
  if (!date) return basePath;
  const params = new URLSearchParams({ date: String(date) });
  return `${basePath}?${params.toString()}`;
}

function syncAttendanceMissingNotification(store, users, attendanceEntry) {
  const personKey = getHolidayStaffIdentityKey(attendanceEntry.person);
  const matchingUser = (users || []).find((user) => {
    if (!canAccessAttendance(sanitizeUser(user))) return false;
    return getHolidayStaffIdentityKey(getHolidayStaffPerson(user.displayName) || user.displayName) === personKey;
  });
  if (!matchingUser) return;

  store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
  const existingNotification = store.notifications.find((notification) =>
    String(notification.type || "") === "attendance-missing" &&
    String(notification.userId || "") === String(matchingUser.id || "") &&
    String(notification.link || "") === getAttendanceLinkForUser(matchingUser, attendanceEntry.date)
  );

  const hasMissingClock = shouldFlagAttendanceMissingClock(attendanceEntry);

  if (hasMissingClock) {
    const title = "Missing clocking data";
    const message = `${attendanceEntry.person} has missing attendance data on ${formatBoardNotificationDate(attendanceEntry.date)}. Please add a note to explain it.`;
    if (existingNotification) {
      existingNotification.read = false;
      existingNotification.title = title;
      existingNotification.message = message;
      existingNotification.updatedAt = new Date().toISOString();
      return;
    }
    store.notifications.unshift(
      createNotification({
        userId: matchingUser.id,
        type: "attendance-missing",
        title,
        message,
        link: getAttendanceLinkForUser(matchingUser, attendanceEntry.date)
      })
    );
    return;
  }

  if (existingNotification) {
    existingNotification.read = true;
    existingNotification.updatedAt = new Date().toISOString();
  }
}

function notifyAttendanceAdminAction(store, users, attendanceEntry, actorName, options = {}) {
  const personKey = getHolidayStaffIdentityKey(attendanceEntry.person);
  const matchingUser = (users || []).find((user) => {
    if (!canAccessAttendance(sanitizeUser(user))) return false;
    return getHolidayStaffIdentityKey(getHolidayStaffPerson(user.displayName) || user.displayName) === personKey;
  });
  if (!matchingUser?.id) return;

  const dateLabel = formatBoardNotificationDate(attendanceEntry.date);
  const note = String(attendanceEntry.adminNote || "").trim();
  const actor = actorName || "A manager";
  let title = "Attendance updated";
  let message = `${actor} updated your attendance on ${dateLabel}.`;

  if (attendanceEntry.adminStatus === "absent") {
    title = "Attendance marked absent";
    message = `${actor} marked you absent on ${dateLabel}.`;
  } else if (options.manualOverride) {
    title = "Attendance updated manually";
    message = `${actor} updated your attendance manually on ${dateLabel}.`;
  }

  if (note) {
    message += ` Note: ${note}`;
  }

  store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
  store.notifications.unshift(
    createNotification({
      userId: matchingUser.id,
      type: "attendance-update",
      title,
      message,
      link: getAttendanceLinkForUser(matchingUser, attendanceEntry.date)
    })
  );
}

async function getAttendancePayload(forUser, monthId = "") {
  const store = await readStore();
  const usersStore = await readUsersStore();
  const holidayStaffList = buildHolidayStaffList(usersStore.users || [], store.holidayAllowances || []);
  const { monthId: resolvedMonthId, start, end } = getAttendanceMonthBounds(monthId);
  const startIso = toIsoDate(start);
  const endIso = toIsoDate(end);
  const todayIso = toIsoDate(getTodayInLondon());
  const displayHolidays = getDisplayStaffHolidays(
    store.holidays || [],
    startIso,
    endIso,
    buildBirthdayEntriesForRange(store, startIso, endIso)
  );
  const holidayByKey = new Map(
    displayHolidays.map((entry) => [`${getHolidayStaffIdentityKey(entry.person)}::${entry.date}`, entry])
  );
  const bankHolidayMap = getHolidayMap(start, end);
  const attendanceEntries = (store.attendanceEntries || []).map((entry) => sanitizeAttendanceEntry(entry));
  const attendanceMonthNotes = (store.attendanceMonthNotes || []).map((entry) => sanitizeAttendanceMonthNote(entry));
  const entryByKey = new Map(
    attendanceEntries
      .filter((entry) => entry.date >= startIso && entry.date <= endIso)
      .map((entry) => [`${getHolidayStaffIdentityKey(entry.person)}::${entry.date}`, entry])
  );
  const monthNotesByPersonKey = new Map(
    attendanceMonthNotes
      .filter((entry) => String(entry.monthId || "") === resolvedMonthId)
      .map((entry) => [getHolidayStaffIdentityKey(entry.person), entry])
  );

  const attendanceUsers = (usersStore.users || [])
    .map((user) => sanitizeUser(user))
    .filter((user) => canAccessAttendance(user));

  const attendanceUserByPersonKey = new Map(
    attendanceUsers.map((user) => [
      getHolidayStaffIdentityKey(getHolidayStaffPerson(user.displayName) || user.displayName),
      user
    ])
  );

  const staffEntries = holidayStaffList.filter((staffEntry) =>
    attendanceUsers.some(
      (user) => getHolidayStaffIdentityKey(getHolidayStaffPerson(user.displayName) || user.displayName) === getHolidayStaffIdentityKey(staffEntry.person)
    )
  );

  const currentPersonKey = getHolidayStaffIdentityKey(getHolidayStaffPerson(forUser?.displayName) || forUser?.displayName);
  const visibleStaff = canEditAttendance(forUser)
    ? staffEntries
    : staffEntries.filter((entry) => getHolidayStaffIdentityKey(entry.person) === currentPersonKey);
  const filteredVisibleStaff = visibleStaff.filter((entry) => {
    const user = attendanceUserByPersonKey.get(getHolidayStaffIdentityKey(entry.person));
    const mode = String(user?.attendanceProfile?.mode || "required").trim().toLowerCase();
    return mode !== "exempt";
  });

  const attendanceSummaryByPersonKey = new Map(
    filteredVisibleStaff.map((entry) => {
      const identityKey = getHolidayStaffIdentityKey(entry.person);
      return [
        identityKey,
        {
          person: entry.person,
          code: entry.code,
          fullName: entry.fullName || entry.name || entry.person,
          earlyStartMinutes: 0,
          lateFinishMinutes: 0,
          lateStartMinutes: 0,
          earlyFinishMinutes: 0,
          sickDays: 0,
          mileagePounds: 0,
          monthNote: ""
        }
      ];
    })
  );

  const mileageClaims = (store.mileageClaims || []).map((claim) => sanitizeMileageClaim(claim));
  const mileagePoundsByPersonKey = new Map();
  filteredVisibleStaff.forEach((entry) => {
    const personKey = getHolidayStaffIdentityKey(entry.person);
    const user = attendanceUserByPersonKey.get(personKey);
    if (!user?.id) {
      mileagePoundsByPersonKey.set(personKey, 0);
      return;
    }
    const totalMiles = mileageClaims
      .filter((claim) => String(claim.userId || "") === String(user.id || ""))
      .reduce((sum, claim) => {
        const claimMiles = (claim.lines || []).reduce((lineSum, line) => {
          const lineMonthId = getMileageLineMonthId(line, claim.monthId);
          if (lineMonthId !== resolvedMonthId) return lineSum;
          return lineSum + Number(line.miles || 0);
        }, 0);
        return sum + claimMiles;
      }, 0);
    mileagePoundsByPersonKey.set(personKey, Math.round(totalMiles * 55) / 100);
  });

  const rows = enumerateIsoDates(startIso, endIso).map((isoDate) => {
    const parsed = parseIsoDate(isoDate);
    const weekday = parsed?.getUTCDay() ?? 0;
    const isWeekend = weekday === 0 || weekday === 6;
    const bankHolidayLabel = bankHolidayMap.get(isoDate) || "";
    return {
      isoDate,
      dateLabel: formatBoardNotificationDate(isoDate),
      weekdayLabel: parsed
        ? parsed.toLocaleDateString("en-GB", { weekday: "short", timeZone: TIME_ZONE })
        : "",
      isToday: isoDate === todayIso,
      cells: filteredVisibleStaff.map((staffEntry) => {
        const personKey = getHolidayStaffIdentityKey(staffEntry.person);
        const key = `${personKey}::${isoDate}`;
        const holidayEntry = holidayByKey.get(key);
        const attendanceEntry = entryByKey.get(key) || null;
        const user = attendanceUserByPersonKey.get(personKey);
        const attendanceProfile = user?.attendanceProfile || { mode: "required", contractedHours: {} };
        const attendanceMode = String(attendanceProfile.mode || "required").trim().toLowerCase();
        const weekdayKey = getWeekdayKeyFromIso(isoDate);
        const contractedHours = attendanceProfile.contractedHours?.[weekdayKey] || { in: "", out: "", off: false };
        let displayLabel = getAttendanceDisplayLabel(holidayEntry, bankHolidayLabel);
        const halfDayHolidayLabel = getAttendanceHalfDayLabel(holidayEntry);
        const isHalfDayEntry = Boolean(holidayEntry && isHalfDayHoliday(holidayEntry));
        const isFullDayHoliday = Boolean(holidayEntry) && !isHalfDayEntry;
        const isWorkingDay = !displayLabel && !isWeekend;
        const isContractedOff = Boolean(contractedHours.off) && isWorkingDay;
        const usesContractedHours =
          attendanceMode === "fixed" &&
          isWorkingDay &&
          !isContractedOff &&
          contractedHours.in &&
          contractedHours.out;
        if (isContractedOff) {
          displayLabel = "Off";
        }
        if (usesContractedHours) {
          displayLabel = "";
        }
        if (!displayLabel && attendanceEntry?.adminStatus === "absent") {
          displayLabel = "Absent";
        }
        const hasMissingClock = Boolean(attendanceEntry && shouldFlagAttendanceMissingClock(attendanceEntry, todayIso));
        const canAdminEdit = !isFullDayHoliday && !bankHolidayLabel && !isWeekend && !isContractedOff;
        const contractedClockInMinutes = attendanceTimeToMinutes(contractedHours.in);
        const contractedClockOutMinutes = attendanceTimeToMinutes(contractedHours.out);
        const actualClockInMinutes = attendanceTimeToMinutes(attendanceEntry?.clockIn || "");
        const actualClockOutMinutes = attendanceTimeToMinutes(attendanceEntry?.clockOut || "");
        let expectedClockInMinutes = contractedClockInMinutes;
        let expectedClockOutMinutes = contractedClockOutMinutes;
        const halfDayDuration = String(holidayEntry?.duration || "").trim().toLowerCase();
        if (halfDayDuration === "morning") {
          expectedClockInMinutes = ATTENDANCE_AFTERNOON_HOLIDAY_START_MINUTES;
        } else if (halfDayDuration === "afternoon") {
          expectedClockOutMinutes =
            contractedClockOutMinutes !== null
              ? Math.min(contractedClockOutMinutes, ATTENDANCE_MORNING_HOLIDAY_END_MINUTES)
              : ATTENDANCE_MORNING_HOLIDAY_END_MINUTES;
        }
        const shouldMeasureVariance =
          !isWeekend &&
          !bankHolidayLabel &&
          !isContractedOff &&
          attendanceEntry?.adminStatus !== "absent" &&
          attendanceMode !== "exempt" &&
          isoDate < todayIso &&
          expectedClockInMinutes !== null &&
          expectedClockOutMinutes !== null;
        let earlyStartMinutes = 0;
        let lateFinishMinutes = 0;
        let lateStartMinutes = 0;
        let earlyFinishMinutes = 0;
        if (shouldMeasureVariance && actualClockInMinutes !== null) {
          if (actualClockInMinutes <= expectedClockInMinutes) {
            earlyStartMinutes += expectedClockInMinutes - actualClockInMinutes;
          } else {
            lateStartMinutes += actualClockInMinutes - expectedClockInMinutes;
          }
        }
        if (shouldMeasureVariance && actualClockOutMinutes !== null) {
          if (actualClockOutMinutes >= expectedClockOutMinutes) {
            lateFinishMinutes += actualClockOutMinutes - expectedClockOutMinutes;
          } else {
            earlyFinishMinutes += expectedClockOutMinutes - actualClockOutMinutes;
          }
        }
        const adjustedEarlyStartMinutes = applyAttendanceCreditGrace(earlyStartMinutes);
        const adjustedLateFinishMinutes = applyAttendanceCreditGrace(lateFinishMinutes);
        const adjustedLateStartMinutes = applyAttendanceDeductionGrace(lateStartMinutes);
        const adjustedEarlyFinishMinutes = applyAttendanceDeductionGrace(earlyFinishMinutes);
        const clockInStatus =
          adjustedEarlyStartMinutes > 0
            ? "positive"
            : adjustedLateStartMinutes > 0
              ? "negative"
              : "neutral";
        const clockOutStatus =
          adjustedLateFinishMinutes > 0
            ? "positive"
            : adjustedEarlyFinishMinutes > 0
              ? "negative"
              : "neutral";
        const summaryEntry = attendanceSummaryByPersonKey.get(personKey);
        if (summaryEntry) {
          if (attendanceEntry?.adminStatus === "absent") {
            summaryEntry.sickDays += 1;
          }
          summaryEntry.earlyStartMinutes += adjustedEarlyStartMinutes;
          summaryEntry.lateFinishMinutes += adjustedLateFinishMinutes;
          summaryEntry.lateStartMinutes += adjustedLateStartMinutes;
          summaryEntry.earlyFinishMinutes += adjustedEarlyFinishMinutes;
        }

        return {
          person: staffEntry.person,
          code: staffEntry.code,
          fullName: staffEntry.fullName || staffEntry.name || staffEntry.person,
          attendanceMode,
          displayLabel: displayLabel || (isWeekend ? "Weekend" : ""),
          halfDayHolidayLabel,
          isHoliday: Boolean(displayLabel),
          isWeekend,
          isWorkingDay,
          clockIn: attendanceEntry?.clockIn || (usesContractedHours ? contractedHours.in : ""),
          clockOut: attendanceEntry?.clockOut || (usesContractedHours ? contractedHours.out : ""),
          breakSummary: attendanceEntry?.breakSummary || "",
          punchSummary: attendanceEntry?.punchSummary || "",
          anomalySummary: attendanceEntry?.anomalySummary || "",
          adminNote: attendanceEntry?.adminNote || "",
          adminStatus: attendanceEntry?.adminStatus || "",
          employeeNote: attendanceEntry?.employeeNote || "",
          requestedClockIn: attendanceEntry?.requestedClockIn || "",
          requestedClockOut: attendanceEntry?.requestedClockOut || "",
          hasMissingClock: usesContractedHours || isContractedOff || attendanceEntry?.adminStatus === "absent" ? false : hasMissingClock,
          entryId: attendanceEntry?.id || "",
          canAdminEdit,
          canEditClockIn: canAdminEdit,
          canEditClockOut: canAdminEdit,
          clockInStatus,
          clockOutStatus,
          earlyStartMinutes: adjustedEarlyStartMinutes,
          lateFinishMinutes: adjustedLateFinishMinutes,
          lateStartMinutes: adjustedLateStartMinutes,
          earlyFinishMinutes: adjustedEarlyFinishMinutes,
          canExplain:
            !usesContractedHours &&
            !isContractedOff &&
            !canEditAttendance(forUser) &&
            getHolidayStaffIdentityKey(staffEntry.person) === currentPersonKey &&
            hasMissingClock
        };
      })
    };
  });

  const missingEntries = rows
    .flatMap((row) => row.cells.map((cell) => ({ ...cell, isoDate: row.isoDate, dateLabel: row.dateLabel })))
    .filter((cell) => cell.canExplain);

  return {
    monthId: resolvedMonthId,
    monthLabel: start.toLocaleDateString("en-GB", { month: "long", year: "numeric", timeZone: TIME_ZONE }),
    today: todayIso,
    staff: filteredVisibleStaff.map((entry) => ({
      person: entry.person,
      code: entry.code,
      fullName: entry.fullName || entry.name || entry.person,
      attendanceMode:
        attendanceUserByPersonKey.get(getHolidayStaffIdentityKey(entry.person))?.attendanceProfile?.mode || "required"
    })),
    rows,
    attendanceSummary: filteredVisibleStaff.map((entry) => {
      const summaryEntry =
        attendanceSummaryByPersonKey.get(getHolidayStaffIdentityKey(entry.person)) ||
        {
          person: entry.person,
          code: entry.code,
          fullName: entry.fullName || entry.name || entry.person,
          earlyStartMinutes: 0,
          lateFinishMinutes: 0,
          lateStartMinutes: 0,
          earlyFinishMinutes: 0,
          sickDays: 0,
          mileagePounds: 0,
          monthNote: ""
        };
      const creditMinutes =
        summaryEntry.earlyStartMinutes +
        summaryEntry.lateFinishMinutes;
      const deductionMinutes =
        summaryEntry.lateStartMinutes +
        summaryEntry.earlyFinishMinutes;
      const netMinutes = creditMinutes - deductionMinutes;
      const payrollNetMinutes = roundAttendancePayrollNetMinutes(netMinutes);
      const personKey = getHolidayStaffIdentityKey(entry.person);
      const mileagePounds = Number(mileagePoundsByPersonKey.get(personKey) || 0);
      const monthNote = String(monthNotesByPersonKey.get(personKey)?.note || "");
      return {
        ...summaryEntry,
        creditMinutes,
        deductionMinutes,
        netMinutes,
        payrollNetMinutes,
        mileagePounds,
        monthNote,
        earlyStartLabel: formatAttendanceMinutes(summaryEntry.earlyStartMinutes),
        lateFinishLabel: formatAttendanceMinutes(summaryEntry.lateFinishMinutes),
        lateStartLabel: formatAttendanceMinutes(summaryEntry.lateStartMinutes),
        earlyFinishLabel: formatAttendanceMinutes(summaryEntry.earlyFinishMinutes),
        creditLabel: formatAttendanceMinutes(creditMinutes),
        deductionLabel: formatAttendanceMinutes(deductionMinutes),
        netLabel: formatAttendanceNetMinutes(netMinutes),
        sickDaysLabel: String(summaryEntry.sickDays || 0),
        mileageLabel: formatAttendanceMileagePounds(mileagePounds)
      };
    }),
    adminMode: canEditAttendance(forUser),
    missingEntries
  };
}

function getCoreBridgeConfig() {
  return {
    baseUrl: String(process.env.COREBRIDGE_BASE_URL || DEFAULT_COREBRIDGE_BASE_URL).trim(),
    token: String(process.env.COREBRIDGE_TOKEN || process.env.COREBRIDGE_AUTH_TOKEN || "").trim(),
    subscriptionKey: String(
      process.env.COREBRIDGE_SUBSCRIPTION_KEY || process.env.COREBRIDGE_OCP_KEY || ""
    ).trim(),
    orderPath: String(process.env.COREBRIDGE_ORDER_PATH || process.env.COREBRIDGE_ENDPOINT_PATH || DEFAULT_COREBRIDGE_ORDER_PATH).trim(),
    estimatePath: String(process.env.COREBRIDGE_ESTIMATE_PATH || DEFAULT_COREBRIDGE_ESTIMATE_PATH).trim(),
    invoicePath: String(process.env.COREBRIDGE_INVOICE_PATH || DEFAULT_COREBRIDGE_INVOICE_PATH).trim(),
    materialPath: String(process.env.COREBRIDGE_MATERIAL_PATH || DEFAULT_COREBRIDGE_MATERIAL_PATH).trim(),
    apiVersion: String(process.env.COREBRIDGE_API_VERSION || "v3.0").trim()
  };
}

function hasAttendanceMissingClock(attendanceEntry) {
  return Boolean(
    (attendanceEntry.clockIn && !attendanceEntry.clockOut) ||
    (!attendanceEntry.clockIn && attendanceEntry.clockOut)
  );
}

function shouldFlagAttendanceMissingClock(attendanceEntry, todayIso = toIsoDate(getTodayInLondon())) {
  if (!attendanceEntry || !hasAttendanceMissingClock(attendanceEntry)) {
    return false;
  }
  const entryDate = String(attendanceEntry.date || "");
  if (!entryDate || !isValidIsoDate(entryDate)) {
    return false;
  }
  return entryDate < String(todayIso || "");
}

function buildCoreBridgeCollectionUrl(config, pathValue, params = {}) {
  const normalizedBase = config.baseUrl.endsWith("/") ? config.baseUrl : `${config.baseUrl}/`;
  const normalizedPath = String(pathValue || config.orderPath).startsWith("/") ? String(pathValue || config.orderPath).slice(1) : String(pathValue || config.orderPath);
  const url = new URL(normalizedPath, normalizedBase);

  url.searchParams.set("apiversion", config.apiVersion);

  for (const [key, value] of Object.entries(params)) {
    if (value !== undefined && value !== null && value !== "") {
      url.searchParams.set(key, String(value));
    }
  }

  return url.toString();
}

function buildCoreBridgeOrderUrl(config, params = {}) {
  return buildCoreBridgeCollectionUrl(config, config.orderPath, params);
}

function buildCoreBridgeEstimateUrl(config, params = {}) {
  return buildCoreBridgeCollectionUrl(config, config.estimatePath, params);
}

function buildCoreBridgeInvoiceUrl(config, params = {}) {
  return buildCoreBridgeCollectionUrl(config, config.invoicePath, params);
}

function getCoreBridgeMaterialPathVariants(config) {
  return [
    "/api/materialpart",
    "/api/materialpart/simplelist",
    "/api/materialcategory/simplelist",
    "/core/api/materialpart",
    "/core/api/materialpart/simplelist",
    "/core/api/materialpart/simplelist/categoryandid",
    "/core/api/materialpart/simplelist/byvariable",
    config.materialPath,
    "/core/api/materials",
    "/core/api/material/simplelist",
    "/core/api/materialsimplelist",
    "/core/api/component",
    "/core/api/component/simplelist",
    "/core/api/components",
    "/core/api/components/simplelist"
  ]
    .map((value) => String(value || "").trim())
    .filter(Boolean)
    .filter((value, index, items) => items.indexOf(value) === index);
}

function getCoreBridgeLineItemCategoryPathVariants() {
  return [
    "/core/api/lineitemcategory/simplelist",
    "/core/api/orderitemcategory/simplelist",
    "/core/api/estimateitemcategory/simplelist",
    "/core/api/itemcategory/simplelist",
    "/core/api/category/simplelist",
    "/api/lineitemcategory/simplelist",
    "/api/orderitemcategory/simplelist",
    "/api/estimateitemcategory/simplelist",
    "/api/itemcategory/simplelist",
    "/api/category/simplelist"
  ];
}

function getCoreBridgeExplorerCatalog(config = getCoreBridgeConfig()) {
  return [
    { id: "order-search", category: "Jobs", name: "Order search", description: "Order collection filtered by job reference.", strategy: "collection", entity: "order", paths: [config.orderPath] },
    { id: "order-detail", category: "Jobs", name: "Order full detail", description: "Complete order record including full nested levels.", strategy: "detail", entity: "order", paths: [config.orderPath] },
    { id: "estimate-search", category: "Jobs", name: "Estimate search", description: "Estimate collection filtered by job reference.", strategy: "collection", entity: "estimate", paths: [config.estimatePath] },
    { id: "estimate-detail", category: "Jobs", name: "Estimate full detail", description: "Complete estimate record including full nested levels.", strategy: "detail", entity: "estimate", paths: [config.estimatePath] },
    { id: "invoice-search", category: "Jobs", name: "Invoice search", description: "Invoice collection filtered by job reference.", strategy: "collection", entity: "invoice", paths: [config.invoicePath] },
    { id: "invoice-detail", category: "Jobs", name: "Invoice full detail", description: "Complete invoice record including full nested levels.", strategy: "detail", entity: "invoice", paths: [config.invoicePath] },
    { id: "order-items", category: "Line Items", name: "Order items", description: "Line-item subresource attached to an order.", strategy: "subresource", entity: "order", suffix: "orderitem", paths: [`${config.orderPath}/{id}/orderitem`] },
    { id: "estimate-items", category: "Line Items", name: "Estimate items", description: "Line-item subresource attached to an estimate.", strategy: "subresource", entity: "estimate", suffix: "estimateitem", paths: [`${config.estimatePath}/{id}/estimateitem`] },
    { id: "invoice-items", category: "Line Items", name: "Invoice items", description: "Line-item subresource attached to an invoice.", strategy: "subresource", entity: "invoice", suffix: "invoiceitem", paths: [`${config.invoicePath}/{id}/invoiceitem`] },
    { id: "order-destinations", category: "Destinations & Contacts", name: "Order destinations", description: "Destination and contact records attached to an order.", strategy: "subresource", entity: "order", suffix: "orderdestination", paths: [`${config.orderPath}/{id}/orderdestination`] },
    { id: "works-orders", category: "Production", name: "Works orders", description: "Known works-order and production-order API variants.", strategy: "variant-collection", entity: "order", paths: getCoreBridgeWorksOrderPathVariants() },
    { id: "works-order-materials", category: "Production", name: "Works-order materials", description: "Known material subresources beneath a works order.", strategy: "works-materials", entity: "order", paths: ["{worksOrderPath}/{id}/materialpart", "{worksOrderPath}/{id}/material", "{worksOrderPath}/{id}/materials"] },
    { id: "materials", category: "Materials", name: "Materials and components", description: "Known material, material-part and component API variants.", strategy: "variant-search", paths: getCoreBridgeMaterialPathVariants(config) },
    { id: "line-item-categories", category: "Reference Data", name: "Line-item categories", description: "Known category simple-list API variants.", strategy: "variant-search", paths: getCoreBridgeLineItemCategoryPathVariants() }
  ].map(({ strategy, entity, suffix, ...publicEntry }) => publicEntry);
}

function getCoreBridgeExplorerDefinition(apiId, config = getCoreBridgeConfig()) {
  const definitions = [
    { id: "order-search", strategy: "collection", entity: "order", paths: [config.orderPath] },
    { id: "order-detail", strategy: "detail", entity: "order", paths: [config.orderPath] },
    { id: "estimate-search", strategy: "collection", entity: "estimate", paths: [config.estimatePath] },
    { id: "estimate-detail", strategy: "detail", entity: "estimate", paths: [config.estimatePath] },
    { id: "invoice-search", strategy: "collection", entity: "invoice", paths: [config.invoicePath] },
    { id: "invoice-detail", strategy: "detail", entity: "invoice", paths: [config.invoicePath] },
    { id: "order-items", strategy: "subresource", entity: "order", suffix: "orderitem", paths: [config.orderPath] },
    { id: "estimate-items", strategy: "subresource", entity: "estimate", suffix: "estimateitem", paths: [config.estimatePath] },
    { id: "invoice-items", strategy: "subresource", entity: "invoice", suffix: "invoiceitem", paths: [config.invoicePath] },
    { id: "order-destinations", strategy: "subresource", entity: "order", suffix: "orderdestination", paths: [config.orderPath] },
    { id: "works-orders", strategy: "variant-collection", entity: "order", paths: getCoreBridgeWorksOrderPathVariants() },
    { id: "works-order-materials", strategy: "works-materials", entity: "order", paths: getCoreBridgeWorksOrderPathVariants() },
    { id: "materials", strategy: "variant-search", paths: getCoreBridgeMaterialPathVariants(config) },
    { id: "line-item-categories", strategy: "variant-search", paths: getCoreBridgeLineItemCategoryPathVariants() }
  ];
  return definitions.find((entry) => entry.id === String(apiId || "")) || null;
}

async function fetchCoreBridgeExplorerUrl(config, url) {
  const startedAt = Date.now();
  const response = await fetch(url, {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });
  const rawBody = await response.text();
  let body = rawBody;
  try {
    body = JSON.parse(rawBody);
  } catch {
    // Keeping a non-JSON response visible is useful when identifying an invalid API.
  }
  return {
    ok: response.ok,
    status: response.status,
    durationMs: Date.now() - startedAt,
    url,
    contentType: String(response.headers.get("content-type") || ""),
    body
  };
}

async function fetchCoreBridgeJsonUrl(config, url) {
  const startedAt = Date.now();
  const response = await fetch(url, {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });
  let body = null;
  try {
    body = await response.json();
  } catch {
    // Operational callers can fall back cleanly when an endpoint returns HTML or invalid JSON.
  }
  return {
    ok: response.ok && body !== null,
    status: response.status,
    durationMs: Date.now() - startedAt,
    url,
    contentType: String(response.headers.get("content-type") || ""),
    body
  };
}

function getCoreBridgeExplorerEntityPath(config, entity) {
  if (entity === "estimate") return config.estimatePath;
  if (entity === "invoice") return config.invoicePath;
  return config.orderPath;
}

function getCoreBridgeExplorerReference(reference, entity) {
  const family = getCoreBridgeReferenceFamily(reference);
  const prefix = entity === "estimate" ? "EST" : entity === "invoice" ? "INV" : "ORD";
  return family.find((candidate) => String(candidate).toUpperCase().startsWith(prefix)) || String(reference || "").trim();
}

async function resolveCoreBridgeExplorerEntity(config, entity, reference) {
  const variants = getCoreBridgeReferenceVariants(getCoreBridgeExplorerReference(reference, entity));
  for (const formattednumber of variants.length ? variants : [reference]) {
    const url = buildCoreBridgeCollectionUrl(config, getCoreBridgeExplorerEntityPath(config, entity), {
      take: 20,
      sortBy: "-modifiedDT",
      formattednumber
    });
    const result = await fetchCoreBridgeExplorerUrl(config, url);
    if (!result.ok || typeof result.body !== "object") continue;
    const records = extractCoreBridgeRecords(result.body);
    const record = records.find((candidate) => {
      const normalized = normalizeCoreBridgeOrder(candidate, 0);
      return getCoreBridgeReferenceFamilyKey(normalized.orderReference) === getCoreBridgeReferenceFamilyKey(reference);
    }) || records[0];
    if (record) {
      const id = String(record.ID || record.Id || record.id || "").trim();
      if (id) return { id, record, lookup: result };
    }
  }
  throw new Error(`Could not resolve a ${entity} id for ${reference}.`);
}

async function runCoreBridgeExplorerQuery(apiId, reference) {
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    const error = new Error("CoreBridge is not configured yet.");
    error.statusCode = 503;
    throw error;
  }
  const definition = getCoreBridgeExplorerDefinition(apiId, config);
  if (!definition) {
    const error = new Error("Choose a valid CoreBridge API.");
    error.statusCode = 400;
    throw error;
  }
  const query = String(reference || "").trim();
  if (!query) {
    const error = new Error("Enter a job reference or search value.");
    error.statusCode = 400;
    throw error;
  }

  const attempts = [];
  const run = async (url) => {
    const result = await fetchCoreBridgeExplorerUrl(config, url);
    attempts.push({ url: result.url, status: result.status, durationMs: result.durationMs, ok: result.ok });
    return result;
  };

  if (definition.strategy === "collection") {
    const formattednumber = getCoreBridgeExplorerReference(query, definition.entity);
    return { apiId, reference: query, attempts, result: await run(buildCoreBridgeCollectionUrl(config, definition.paths[0], {
      take: 200, sortBy: "-modifiedDT", companylevel: "full", contactlevel: "full", notelevel: "full", destinationlevel: "full", itemlevel: "full", formattednumber
    })) };
  }

  if (definition.strategy === "detail" || definition.strategy === "subresource") {
    const resolved = await resolveCoreBridgeExplorerEntity(config, definition.entity, query);
    attempts.push({ url: resolved.lookup.url, status: resolved.lookup.status, durationMs: resolved.lookup.durationMs, ok: resolved.lookup.ok, purpose: "Resolve record id" });
    const url = definition.strategy === "detail"
      ? buildCoreBridgeDetailUrl(config, definition.paths[0], resolved.id)
      : buildCoreBridgeCollectionUrl(config, `${definition.paths[0]}/${resolved.id}/${definition.suffix}`, { contactlevel: "full", itemlevel: "full" });
    return { apiId, reference: query, resolvedId: resolved.id, attempts, result: await run(url) };
  }

  if (definition.strategy === "variant-search" || definition.strategy === "variant-collection") {
    const formattednumber = getCoreBridgeExplorerReference(query, definition.entity);
    for (const pathValue of definition.paths) {
      const result = await run(buildCoreBridgeCollectionUrl(config, pathValue, definition.strategy === "variant-search"
        ? { take: 200, search: query }
        : { take: 200, sortBy: "-modifiedDT", formattednumber }));
      if (result.ok) return { apiId, reference: query, attempts, result };
    }
  }

  if (definition.strategy === "works-materials") {
    const formattednumber = getCoreBridgeExplorerReference(query, "order");
    for (const pathValue of definition.paths) {
      const worksResult = await run(buildCoreBridgeCollectionUrl(config, pathValue, { take: 200, formattednumber }));
      if (!worksResult.ok || typeof worksResult.body !== "object") continue;
      const workRecord = extractCoreBridgeWorksOrderRecords(worksResult.body)[0];
      const workId = String(workRecord?.ID || workRecord?.Id || workRecord?.id || "").trim();
      if (!workId) continue;
      for (const suffix of ["materialpart", "material", "materials"]) {
        const result = await run(buildCoreBridgeCollectionUrl(config, `${pathValue}/${workId}/${suffix}`, { take: 500 }));
        if (result.ok) return { apiId, reference: query, resolvedId: workId, attempts, result };
      }
    }
  }

  return { apiId, reference: query, attempts, result: null };
}

function buildCoreBridgeMaterialRequestPlans(config, pathValue, query = "", take = 200) {
  const baseParams = [
    { take },
    { take, sortBy: "name" }
  ];
  const searchParams = query
    ? [
        { take, search: query },
        { take, q: query },
        { take, name: query },
        { take, keyword: query },
        { take, type: "material", search: query },
        { take, componentType: "material", search: query },
        { take, sortBy: "name", search: query },
        { take, sortBy: "name", q: query },
        { take, sortBy: "name", name: query },
        { take, sortBy: "name", keyword: query },
        { take, sortBy: "name", type: "material", search: query },
        { take, sortBy: "name", componentType: "material", search: query }
      ]
    : [];
  return [...searchParams, ...baseParams]
    .map((params) => buildCoreBridgeCollectionUrl(config, pathValue, params))
    .filter((value, index, items) => items.indexOf(value) === index);
}

function buildCoreBridgeDetailUrl(config, pathValue, orderId) {
  const normalizedBase = config.baseUrl.endsWith("/") ? config.baseUrl : `${config.baseUrl}/`;
  const normalizedPath = String(pathValue || config.orderPath).startsWith("/") ? String(pathValue || config.orderPath).slice(1) : String(pathValue || config.orderPath);
  const detailPath = `${normalizedPath}/${orderId}`;
  const url = new URL(detailPath, normalizedBase);

  url.searchParams.set("apiversion", config.apiVersion);
  url.searchParams.set("companylevel", "full");
  url.searchParams.set("contactlevel", "full");
  url.searchParams.set("notelevel", "full");
  url.searchParams.set("destinationlevel", "full");
  url.searchParams.set("itemlevel", "full");

  return url.toString();
}

function buildCoreBridgeOrderDetailUrl(config, orderId) {
  return buildCoreBridgeDetailUrl(config, config.orderPath, orderId);
}

function buildCoreBridgeEstimateDetailUrl(config, orderId) {
  return buildCoreBridgeDetailUrl(config, config.estimatePath, orderId);
}

function buildCoreBridgeInvoiceDetailUrl(config, invoiceId) {
  return buildCoreBridgeDetailUrl(config, config.invoicePath, invoiceId);
}

function buildCoreBridgeOrderDestinationsUrl(config, orderId) {
  const normalizedBase = config.baseUrl.endsWith("/") ? config.baseUrl : `${config.baseUrl}/`;
  const normalizedPath = config.orderPath.startsWith("/") ? config.orderPath.slice(1) : config.orderPath;
  const detailPath = `${normalizedPath}/${orderId}/orderdestination`;
  const url = new URL(detailPath, normalizedBase);

  url.searchParams.set("apiversion", config.apiVersion);
  url.searchParams.set("contactlevel", "full");

  return url.toString();
}

function buildCoreBridgeDestinationDetailUrl(config, destinationId) {
  const normalizedBase = config.baseUrl.endsWith("/") ? config.baseUrl : `${config.baseUrl}/`;
  const normalizedPath = config.orderPath.startsWith("/") ? config.orderPath.slice(1) : config.orderPath;
  const destinationPath = normalizedPath.replace(/order\/?$/i, `destination/${destinationId}`);
  const url = new URL(destinationPath, normalizedBase);

  url.searchParams.set("apiversion", config.apiVersion);
  url.searchParams.set("contactlevel", "full");

  return url.toString();
}

function flattenRecord(record, prefix = "", bucket = {}) {
  if (!record || typeof record !== "object") return bucket;

  for (const [key, value] of Object.entries(record)) {
    const nextPrefix = prefix ? `${prefix}.${key}` : key;
    const normalizedPrefix = nextPrefix.toLowerCase();

    if (Array.isArray(value)) {
      const joined = value
        .map((item) => (typeof item === "string" || typeof item === "number" ? String(item).trim() : ""))
        .filter(Boolean)
        .join(", ");
      if (joined) {
        bucket[normalizedPrefix] = joined;
        if (!(key.toLowerCase() in bucket)) {
          bucket[key.toLowerCase()] = joined;
        }
      }
      value.forEach((item, index) => {
        if (item && typeof item === "object") {
          flattenRecord(item, `${nextPrefix}.${index}`, bucket);
        }
      });
      continue;
    }

    if (value && typeof value === "object") {
      flattenRecord(value, nextPrefix, bucket);
      continue;
    }

    if (value !== undefined && value !== null) {
      const stringValue = String(value).trim();
      if (stringValue) {
        bucket[normalizedPrefix] = stringValue;
        if (!(key.toLowerCase() in bucket)) {
          bucket[key.toLowerCase()] = stringValue;
        }
      }
    }
  }

  return bucket;
}

function pickFirst(flatRecord, aliases) {
  for (const alias of aliases) {
    const value = flatRecord[alias.toLowerCase()];
    if (value) return value;
  }
  return "";
}

function looksLikePhone(value) {
  const normalized = String(value || "").trim();
  if (!normalized) return false;
  if (/^\d{4}-\d{2}-\d{2}t\d{2}:\d{2}:\d{2}/i.test(normalized)) return false;
  if (normalized.includes(":")) return false;
  if (/[A-Za-z]{3,}/.test(normalized)) return false;
  if (!/^[\d\s+().\-\/&]+$/.test(normalized)) return false;

  const digits = normalized.replace(/\D/g, "");
  return digits.length >= 7;
}

function pickFirstPhone(flatRecord, aliases) {
  for (const alias of aliases) {
    const value = flatRecord[alias.toLowerCase()];
    if (value && looksLikePhone(value)) return value;
  }
  return "";
}

function pickMatchingValue(flatRecord, matcher) {
  for (const [key, value] of Object.entries(flatRecord)) {
    if (matcher(key, value)) {
      return value;
    }
  }
  return "";
}

function isGenericCoreBridgeDescription(value) {
  const normalized = String(value || "").trim().toLowerCase();
  if (!normalized) return true;

  return [
    "courier",
    "delivery",
    "install",
    "installation",
    "survey",
    "labor",
    "labour",
    "work sheet labor",
    "worksheet labor",
    "work sheet labour",
    "worksheet labour"
  ].includes(normalized);
}

function pickBestCoreBridgeDescription(flatRecord) {
  const aliases = [
    "se_estimatedescription",
    "estimate.descriptiontext",
    "orderdescription",
    "order.description",
    "transactionheaderdata.description",
    "header.description",
    "estimatedescription",
    "estimate.description",
    "estimateheader.description",
    "estimateheader.displayname",
    "projectdescription",
    "projectname",
    "jobdescription",
    "title",
    "summary",
    "subject",
    "displayname",
    "headerdescription",
    "transactiondescription",
    "destinations.0.displayname",
    "simpledestinations.0.displayname",
    "items.0.displayname",
    "items.0.description",
    "items.0.invoicetext",
    "description",
    "items.0.name",
    "name"
  ];

  let fallback = "";
  for (const alias of aliases) {
    const value = flatRecord[alias.toLowerCase()];
    if (!value) continue;
    if (!isGenericCoreBridgeDescription(value)) return value;
    if (!fallback) fallback = value;
  }

  const scanned = pickMatchingValue(flatRecord, (key, value) => {
    const normalizedKey = String(key || "").toLowerCase();
    if (
      normalizedKey.includes("company") ||
      normalizedKey.includes("contact") ||
      normalizedKey.includes("locator") ||
      normalizedKey.includes("status") ||
      normalizedKey.includes("type")
    ) {
      return false;
    }

    if (
      normalizedKey.includes("description") ||
      normalizedKey.includes("displayname") ||
      normalizedKey.includes("title") ||
      normalizedKey.includes("summary") ||
      normalizedKey.includes("subject") ||
      normalizedKey.includes("project") ||
      normalizedKey.includes("name")
    ) {
      return !isGenericCoreBridgeDescription(value) && String(value).trim().length > 6;
    }

    return false;
  });

  return scanned || fallback;
}

function pickBestCoreBridgeSalesperson(flatRecord) {
  const direct = pickFirst(flatRecord, [
    "salesperson.displayname",
    "salesperson.fullname",
    "salesperson.name",
    "salesperson.firstname",
    "salesperson",
    "salespersonname",
    "salespersonfullname",
    "salespersonfirstname",
    "salespersonfirst",
    "salesperson.fullname",
    "salesperson.display",
    "salespersonlabel",
    "salesrep.displayname",
    "salesrep.fullname",
    "salesrep.name",
    "salesrep.firstname",
    "salesrepfullname",
    "salesrepname",
    "salesrepresentative.displayname",
    "salesrepresentative.fullname",
    "salesrepresentative.name",
    "salesrepresentative.firstname",
    "salesrepresentativefullname",
    "salesrepresentativename",
    "assignedsalesperson.displayname",
    "assignedsalesperson.fullname",
    "assignedsalesperson.name",
    "assignedsalesperson.firstname",
    "assignedsalespersonfullname",
    "estimate.salesperson.displayname",
    "estimate.salesperson.name",
    "order.salesperson.displayname",
    "order.salesperson.name",
    "employee.displayname",
    "employee.fullname",
    "employee.name",
    "createdby.displayname",
    "createdby.fullname",
    "createdby.name",
    "enteredby.displayname",
    "enteredby.fullname",
    "enteredby.name",
    "accountmanager.displayname",
    "accountmanager.fullname",
    "accountmanager.name",
    "rep.displayname",
    "rep.fullname",
    "rep.name",
    "rep.firstname"
  ]);
  if (direct) return direct;

  return pickMatchingValue(flatRecord, (key, value) => {
    const normalizedKey = String(key || "").toLowerCase();
    const normalizedValue = String(value || "").trim();
    if (!normalizedValue) return false;
    if (looksLikeEmail(normalizedValue) || looksLikePhone(normalizedValue)) return false;
    if (/\d{4}-\d{2}-\d{2}/.test(normalizedValue)) return false;
    if (/(email|phone|mobile|telephone|date|status|total|amount|price|tax)/i.test(normalizedKey)) return false;
    return normalizedKey.includes("sales") && /(person|rep|representative|user|name|employee)/i.test(normalizedKey);
  });
}

function pickBestCoreBridgePhone(flatRecord) {
  const contactRoleLocatorPhone = pickMatchingValue(flatRecord, (key, value) => {
    const normalizedKey = String(key || "").toLowerCase();
    if (!normalizedKey.includes("contactroles.0") || !normalizedKey.endsWith(".locator")) return false;
    if (!looksLikePhone(value)) return false;

    const baseKey = normalizedKey.slice(0, -".locator".length);
    const subType =
      flatRecord[`${baseKey}.locatorsubtypenavigation.name`] ||
      flatRecord[`${baseKey}.locatortypenavigation.name`] ||
      flatRecord[`${baseKey}.locatorsubtype`] ||
      flatRecord[`${baseKey}.locatortype`] ||
      "";

    return /phone|mobile|tel|cell/i.test(String(subType));
  });

  if (contactRoleLocatorPhone) return contactRoleLocatorPhone;

  const directPhone = pickFirstPhone(flatRecord, [
    "phone",
    "telephone",
    "mobilenumber",
    "contactphone",
    "contactnumber",
    "company.phone",
    "company.telephone",
    "contactroles.0.phone",
    "contactroles.0.contactphone",
    "contactroles.0.ordercontactrolelocators.0.locator"
  ]);

  if (directPhone) return directPhone;

  return pickMatchingValue(flatRecord, (key, value) => {
    const normalizedKey = String(key || "").toLowerCase();
    if (!looksLikePhone(value)) return false;
    return (
      normalizedKey.includes("phone") ||
      normalizedKey.includes("telephone") ||
      normalizedKey.includes("mobile") ||
      normalizedKey.includes("locator")
    );
  });
}

function buildAddressFromAliases(flatRecord, aliasesByLine) {
  return aliasesByLine
    .map((aliases) => pickFirst(flatRecord, aliases))
    .filter(Boolean)
    .join(", ");
}

function getCoreBridgeRoles(record) {
  if (Array.isArray(record?.ContactRoles)) return record.ContactRoles;
  if (Array.isArray(record?.OrderContactRoles)) return record.OrderContactRoles;
  return [];
}

function listFlatContactRoleIndexes(flatRecord) {
  const indexes = new Set();
  for (const key of Object.keys(flatRecord || {})) {
    const match = key.match(/^(?:contactroles|ordercontactroles)\.(\d+)\./);
    if (match) {
      indexes.add(Number(match[1]));
    }
  }
  return Array.from(indexes).sort((left, right) => left - right);
}

function listFlatRoleLocatorIndexes(flatRecord, rolePrefix, roleIndex) {
  const indexes = new Set();
  const pattern = new RegExp(`^${rolePrefix}\\.${roleIndex}\\.ordercontactrolelocators\\.(\\d+)\\.`);

  for (const key of Object.keys(flatRecord || {})) {
    const match = key.match(pattern);
    if (match) {
      indexes.add(Number(match[1]));
    }
  }

  return Array.from(indexes).sort((left, right) => left - right);
}

function buildFlatContactRoleAddress(flatRecord, rolePrefix, roleIndex) {
  const locatorIndexes = listFlatRoleLocatorIndexes(flatRecord, rolePrefix, roleIndex);

  for (const locatorIndex of locatorIndexes) {
    const locatorType = String(
      flatRecord[`${rolePrefix}.${roleIndex}.ordercontactrolelocators.${locatorIndex}.locatortype`] || ""
    ).trim();
    if (locatorType !== "1") continue;

    const address = buildAddressFromAliases(flatRecord, [
      [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.${locatorIndex}.metadata.street1`],
      [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.${locatorIndex}.metadata.street2`],
      [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.${locatorIndex}.metadata.city`],
      [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.${locatorIndex}.metadata.state`],
      [
        `${rolePrefix}.${roleIndex}.ordercontactrolelocators.${locatorIndex}.metadata.postalcode`,
        `${rolePrefix}.${roleIndex}.ordercontactrolelocators.${locatorIndex}.metadata.postcode`
      ]
    ]);

    if (address) return address;
  }

  return buildAddressFromAliases(flatRecord, [
    [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.0.metadata.street1`],
    [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.0.metadata.street2`],
    [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.0.metadata.city`],
    [`${rolePrefix}.${roleIndex}.ordercontactrolelocators.0.metadata.state`],
    [
      `${rolePrefix}.${roleIndex}.ordercontactrolelocators.0.metadata.postalcode`,
      `${rolePrefix}.${roleIndex}.ordercontactrolelocators.0.metadata.postcode`
    ]
  ]);
}

function pickDestinationAddressFromFlat(flatRecord) {
  const indexes = listFlatContactRoleIndexes(flatRecord);
  const rolePrefixes = ["contactroles", "ordercontactroles"];

  for (const rolePrefix of rolePrefixes) {
    for (const index of indexes) {
      const roleType = String(flatRecord[`${rolePrefix}.${index}.roletype`] || "").toLowerCase();
      const destinationId = String(flatRecord[`${rolePrefix}.${index}.destinationid`] || "").trim();
      const address = buildFlatContactRoleAddress(flatRecord, rolePrefix, index);
      if (roleType === "shipto" && destinationId && address) {
        return address;
      }
    }
  }

  for (const rolePrefix of rolePrefixes) {
    for (const index of indexes) {
      const destinationId = String(flatRecord[`${rolePrefix}.${index}.destinationid`] || "").trim();
      const address = buildFlatContactRoleAddress(flatRecord, rolePrefix, index);
      if (destinationId && address) {
        return address;
      }
    }
  }

  return "";
}

function pickPreferredCoreBridgeContactRole(record) {
  const roles = getCoreBridgeRoles(record);
  if (!roles.length) return null;

  return (
    roles.find((role) => String(role?.RoleType || "").toLowerCase() === "shipto") ||
    roles.find((role) => role?.DestinationID) ||
    roles[0]
  );
}

function pickDestinationCoreBridgeRole(record) {
  const roles = getCoreBridgeRoles(record);
  if (!roles.length) return null;

  const hasAddressMetadata = (role) =>
    Array.isArray(role?.OrderContactRoleLocators) &&
    role.OrderContactRoleLocators.some((locator) => {
      if (Number(locator?.LocatorType) !== 1) return false;
      const metadata = locator?.MetaData || locator?.MetaDataObject || locator?.metadata || {};
      return Boolean(
        String(
          metadata?.Street1 ||
            metadata?.street1 ||
            metadata?.Street2 ||
            metadata?.street2 ||
            metadata?.City ||
            metadata?.city ||
            metadata?.State ||
            metadata?.state ||
            metadata?.PostalCode ||
            metadata?.postalcode ||
            metadata?.Postcode ||
            metadata?.postcode ||
            ""
        ).trim()
      );
    });

  return (
    roles.find(
      (role) =>
        role?.DestinationID &&
        String(role?.RoleType || "").toLowerCase() === "shipto" &&
        hasAddressMetadata(role)
    ) ||
    roles.find((role) => role?.DestinationID && hasAddressMetadata(role)) ||
    null
  );
}

function pickRoleLocator(role, locatorType) {
  const locators = Array.isArray(role?.OrderContactRoleLocators) ? role.OrderContactRoleLocators : [];
  return locators.find((locator) => Number(locator?.LocatorType) === locatorType) || null;
}

function buildAddressFromRole(role) {
  const addressLocator = pickRoleLocator(role, 1);
  const metadata = addressLocator?.MetaData || addressLocator?.MetaDataObject || addressLocator?.metadata || {};

  const parts = [
    metadata.Street1 || metadata.street1 || "",
    metadata.Street2 || metadata.street2 || "",
    metadata.City || metadata.city || "",
    metadata.State || metadata.state || "",
    metadata.PostalCode || metadata.postalcode || metadata.Postcode || metadata.postcode || ""
  ]
    .map((value) => String(value || "").trim())
    .filter(Boolean);

  if (parts.length) return parts.join(", ");
  return String(addressLocator?.Locator || "").trim();
}

function buildPhoneFromRole(role) {
  const phoneLocator = pickRoleLocator(role, 2);
  const locatorValue = String(phoneLocator?.Locator || "").trim();
  if (looksLikePhone(locatorValue)) return locatorValue;

  const locators = Array.isArray(role?.OrderContactRoleLocators) ? role.OrderContactRoleLocators : [];
  for (const locator of locators) {
    const metadata = locator?.MetaData || locator?.MetaDataObject || locator?.metadata || {};
    const metadataPhone = String(
      metadata?.BusinessPhone ||
        metadata?.businessPhone ||
        metadata?.businessphone ||
        metadata?.Phone ||
        metadata?.phone ||
        metadata?.Telephone ||
        metadata?.telephone ||
        metadata?.Mobile ||
        metadata?.mobile ||
        ""
    ).trim();
    if (looksLikePhone(metadataPhone)) return metadataPhone;
  }

  return "";
}

function buildEmailFromRole(role) {
  if (!role) return "";

  const directRoleEmail = String(
    role?.Email ||
      role?.email ||
      role?.ContactEmail ||
      role?.contactEmail ||
      role?.CustomerEmail ||
      role?.customerEmail ||
      ""
  ).trim();
  if (looksLikeEmail(directRoleEmail)) return directRoleEmail;

  const locators = Array.isArray(role?.OrderContactRoleLocators) ? role.OrderContactRoleLocators : [];
  for (const locator of locators) {
    const locatorValue = String(locator?.Locator || "").trim();
    if (looksLikeEmail(locatorValue)) return locatorValue;

    const metadata = locator?.MetaData || locator?.MetaDataObject || locator?.metadata || {};
    const metadataEmail = String(
      metadata?.Email ||
        metadata?.email ||
        metadata?.EmailAddress ||
        metadata?.emailAddress ||
        metadata?.emailaddress ||
        metadata?.BusinessEmail ||
        metadata?.businessEmail ||
        metadata?.businessemail ||
        metadata?.PrimaryEmail ||
        metadata?.primaryEmail ||
        metadata?.primaryemail ||
        metadata?.CustomerEmail ||
        metadata?.customerEmail ||
        metadata?.customeremail ||
        ""
    ).trim();
    if (looksLikeEmail(metadataEmail)) return metadataEmail;
  }

  return "";
}

function buildDestinationAddressFromRole(role) {
  const locators = Array.isArray(role?.OrderContactRoleLocators) ? role.OrderContactRoleLocators : [];
  const addressLocator = locators.find((locator) => Number(locator?.LocatorType) === 1) || null;
  if (!addressLocator) return "";

  const metadata = addressLocator?.MetaData || addressLocator?.MetaDataObject || addressLocator?.metadata || {};
  const parts = [
    metadata?.Street1 || metadata?.street1 || "",
    metadata?.Street2 || metadata?.street2 || "",
    metadata?.City || metadata?.city || "",
    metadata?.State || metadata?.state || "",
    metadata?.PostalCode || metadata?.postalcode || metadata?.Postcode || metadata?.postcode || ""
  ]
    .map((value) => String(value || "").trim())
    .filter(Boolean);

  return parts.join(", ");
}

function pickBestCoreBridgeAddress(flatRecord) {
  const destinationAddress = buildAddressFromAliases(flatRecord, [
    [
      "contactroles.0.ordercontactrolelocators.0.metadata.street1",
      "ordercontactroles.0.ordercontactrolelocators.0.metadata.street1"
    ],
    [
      "contactroles.0.ordercontactrolelocators.0.metadata.street2",
      "ordercontactroles.0.ordercontactrolelocators.0.metadata.street2"
    ],
    [
      "contactroles.0.ordercontactrolelocators.0.metadata.city",
      "ordercontactroles.0.ordercontactrolelocators.0.metadata.city"
    ],
    [
      "contactroles.0.ordercontactrolelocators.0.metadata.state",
      "ordercontactroles.0.ordercontactrolelocators.0.metadata.state"
    ],
    [
      "contactroles.0.ordercontactrolelocators.0.metadata.postalcode",
      "ordercontactroles.0.ordercontactrolelocators.0.metadata.postcode",
      "ordercontactroles.0.ordercontactrolelocators.0.metadata.postalcode",
      "ordercontactroles.0.ordercontactrolelocators.0.metadata.postcode"
    ],
    [
      "destinations.0.toaddress",
      "destinations.0.shiptoaddress",
      "destinations.0.address1",
      "destinations.0.toaddress1",
      "destinations.0.shiptoaddress1",
      "shiptoaddress1",
      "toaddress1"
    ],
    [
      "destinations.0.address2",
      "destinations.0.toaddress2",
      "destinations.0.shiptoaddress2",
      "shiptoaddress2",
      "toaddress2"
    ],
    [
      "destinations.0.address3",
      "destinations.0.toaddress3",
      "destinations.0.shiptoaddress3",
      "shiptoaddress3",
      "toaddress3"
    ],
    [
      "destinations.0.city",
      "destinations.0.tocity",
      "destinations.0.shiptocity",
      "shiptocity",
      "tocity"
    ],
    [
      "destinations.0.county",
      "destinations.0.state",
      "destinations.0.tocounty",
      "destinations.0.shiptocounty",
      "shiptocounty",
      "tocounty"
    ],
    [
      "destinations.0.postcode",
      "destinations.0.postalcode",
      "destinations.0.shiptopostcode",
      "destinations.0.topostcode",
      "shiptopostcode",
      "topostcode"
    ]
  ]);

  if (destinationAddress) return destinationAddress;

  const orderLevelAddress = buildAddressFromAliases(flatRecord, [
    ["shiptoaddress1", "toaddress1", "address1", "address.line1", "siteaddress1"],
    ["shiptoaddress2", "toaddress2", "address2", "address.line2", "siteaddress2"],
    ["shiptoaddress3", "toaddress3", "address3", "address.line3", "siteaddress3"],
    ["shiptocity", "tocity", "city", "address.city", "town", "sitecity"],
    ["shiptocounty", "tocounty", "county", "address.county", "state", "sitestate"],
    ["shiptopostcode", "topostcode", "postcode", "postalcode", "zip", "address.postcode", "sitepostcode"]
  ]);

  if (orderLevelAddress) return orderLevelAddress;

  return pickFirst(flatRecord, [
    "destinations.0.toaddress",
    "destinations.0.shiptoaddress",
    "shiptoaddress",
    "toaddress",
    "address",
    "siteaddress"
  ]);
}

function getCoreBridgeBillingAddress(record) {
  if (!record || typeof record !== "object") return "";

  const flat = flattenRecord(record);
  const roles = getCoreBridgeRoles(record);
  const preferredRole = pickPreferredCoreBridgeContactRole(record);
  const billingRole =
    roles.find((role) => /bill|invoice|account/i.test(String(role?.RoleType || "")) && buildAddressFromRole(role)) ||
    (preferredRole && !/shipto/i.test(String(preferredRole?.RoleType || "")) && buildAddressFromRole(preferredRole) ? preferredRole : null);

  const roleAddress = billingRole ? buildAddressFromRole(billingRole) : "";
  if (roleAddress) return roleAddress;

  const companyAddress = buildAddressFromAliases(flat, [
    ["company.location.street1", "company.address1", "company.street1", "billtoaddress1", "invoiceaddress1"],
    ["company.location.street2", "company.address2", "company.street2", "billtoaddress2", "invoiceaddress2"],
    ["company.location.street3", "company.address3", "company.street3", "billtoaddress3", "invoiceaddress3"],
    ["company.location.city", "company.city", "billtocity", "invoicecity"],
    ["company.location.state", "company.location.county", "company.state", "company.county", "billtocounty", "invoicecounty"],
    ["company.location.postalcode", "company.location.postcode", "company.postalcode", "company.postcode", "billtopostcode", "invoicepostcode"]
  ]);

  if (companyAddress) return companyAddress;

  return pickFirst(flat, [
    "company.location.formattedaddress",
    "company.formattedaddress",
    "billingaddress",
    "billtoaddress",
    "invoiceaddress"
  ]);
}

function looksLikeEmail(value = "") {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(value || "").trim());
}

function extractEmailAddress(value = "") {
  const trimmed = String(value || "").trim();
  if (looksLikeEmail(trimmed)) return trimmed;
  const match = trimmed.match(/<([^<>@\s]+@[^<>@\s]+)>/);
  return looksLikeEmail(match?.[1] || "") ? String(match[1]).trim() : "";
}

function sanitizeCreditApplicationText(value, maxLength = 400) {
  return String(value || "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .replace(/[^\S\n]+/g, " ")
    .trim()
    .slice(0, maxLength);
}

function sanitizeCreditApplicationMultiLine(value, maxLength = 1200) {
  return String(value || "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .split("\n")
    .map((line) => line.replace(/\s+/g, " ").trim())
    .filter((line, index, list) => line || (index > 0 && list[index - 1]))
    .join("\n")
    .trim()
    .slice(0, maxLength);
}

function sanitizeCreditReference(payload = {}) {
  return {
    tradingName: sanitizeCreditApplicationText(payload.tradingName, 180),
    address: sanitizeCreditApplicationMultiLine(payload.address, 800),
    postCode: sanitizeCreditApplicationText(payload.postCode, 40),
    email: sanitizeCreditApplicationText(payload.email, 180)
  };
}

function sanitizeCreditApplicationPayload(payload = {}) {
  return {
    companyName: sanitizeCreditApplicationText(payload.companyName, 180),
    tradingName: sanitizeCreditApplicationText(payload.tradingName, 180),
    address: sanitizeCreditApplicationMultiLine(payload.address, 1200),
    postCode: sanitizeCreditApplicationText(payload.postCode, 40),
    telephone: sanitizeCreditApplicationText(payload.telephone, 60),
    companyRegNo: sanitizeCreditApplicationText(payload.companyRegNo, 80),
    vatNo: sanitizeCreditApplicationText(payload.vatNo, 80),
    contactName: sanitizeCreditApplicationText(payload.contactName, 140),
    email: sanitizeCreditApplicationText(payload.email, 180),
    references: Array.isArray(payload.references)
      ? payload.references.slice(0, 2).map((entry) => sanitizeCreditReference(entry))
      : [],
    declarationName: sanitizeCreditApplicationText(payload.declarationName, 140),
    position: sanitizeCreditApplicationText(payload.position, 120),
    signatureName: sanitizeCreditApplicationText(payload.signatureName, 140),
    acceptedCancellationNotice:
      payload.acceptedCancellationNotice === true ||
      String(payload.acceptedCancellationNotice || "").trim().toLowerCase() === "true" ||
      String(payload.acceptedCancellationNotice || "").trim() === "1",
    submittedAt: new Date().toISOString()
  };
}

function validateCreditApplication(application) {
  const missing = [];
  if (!application.tradingName) missing.push("Trading name");
  if (!application.address) missing.push("Address");
  if (!application.postCode) missing.push("Post code");
  if (!application.telephone) missing.push("Telephone");
  if (!application.contactName) missing.push("Contact name");
  if (!application.email || !looksLikeEmail(application.email)) missing.push("Valid email");
  if (!application.declarationName) missing.push("Declaration name");
  if (!application.position) missing.push("Position");
  if (!application.signatureName) missing.push("Signature");
  if (!application.acceptedCancellationNotice) missing.push("Cancellation notice acceptance");
  return missing;
}

function buildCreditApplicationPdf(application) {
  const references = Array.isArray(application.references) ? application.references : [];
  const lines = [
    { text: "Company details", bold: true, size: 12, gap: 4 },
    `Company name: ${sanitizePdfLine(application.companyName || application.tradingName)}`,
    `Trading name: ${sanitizePdfLine(application.tradingName)}`,
    `Address: ${sanitizePdfLine(application.address.replace(/\n+/g, ", "))}`,
    `Post code: ${sanitizePdfLine(application.postCode)}`,
    `Telephone: ${sanitizePdfLine(application.telephone)}`,
    `Company reg no: ${sanitizePdfLine(application.companyRegNo)}`,
    `VAT no: ${sanitizePdfLine(application.vatNo)}`,
    `Contact name: ${sanitizePdfLine(application.contactName)}`,
    `Email: ${sanitizePdfLine(application.email)}`,
    "__GAP__",
    { text: "Trade references", bold: true, size: 12, gap: 4 }
  ];

  references.forEach((reference, index) => {
    lines.push({ text: `Reference ${index + 1}`, bold: true, gap: 2 });
    lines.push(`Trading name: ${sanitizePdfLine(reference.tradingName)}`);
    lines.push(`Address: ${sanitizePdfLine(String(reference.address || "").replace(/\n+/g, ", "))}`);
    lines.push(`Post code: ${sanitizePdfLine(reference.postCode)}`);
    lines.push(`Email: ${sanitizePdfLine(reference.email)}`);
    lines.push("__GAP__");
  });

  lines.push(
    { text: "Declaration", bold: true, size: 12, gap: 4 },
    "We make this application to open a credit account on the understanding that payment terms are made within 30 days of invoice date.",
    `Name: ${sanitizePdfLine(application.declarationName)}`,
    `Position: ${sanitizePdfLine(application.position)}`,
    `Signed: ${sanitizePdfLine(application.signatureName)}`,
    `Accepted cancellation fee notice: ${application.acceptedCancellationNotice ? "Yes" : "No"}`,
    `Submitted: ${formatDateTimeForPdf(application.submittedAt)}`
  );

  return buildSimpleTextPdf(`Credit Application - ${application.tradingName || application.companyName || "Customer"}`, lines);
}

function getCreditApplicationTransportConfig() {
  const host = String(process.env.SMTP_HOST || "").trim();
  const user = String(process.env.SMTP_USER || "").trim();
  const pass = String(process.env.SMTP_PASS || "").trim();
  if (!host || !user || !pass) return null;
  const port = Number(process.env.SMTP_PORT || 587);
  const secure = String(process.env.SMTP_SECURE || "").trim()
    ? /^(1|true|yes)$/i.test(String(process.env.SMTP_SECURE || "").trim())
    : port === 465;
  return {
    host,
    port,
    secure,
    auth: { user, pass }
  };
}

function getCreditApplicationFromAddress() {
  const configured = String(process.env.SMTP_FROM || "").trim();
  if (configured) return configured;
  return `SX Portal <${String(process.env.SMTP_USER || "").trim() || CREDIT_APPLICATION_TO}>`;
}

function pickBestCoreBridgeEmail(flatRecord) {
  const contactRoleLocatorEmail = pickMatchingValue(flatRecord, (key, value) => {
    const normalizedKey = String(key || "").toLowerCase();
    if (!/(contactroles|ordercontactroles)\.\d+/.test(normalizedKey)) return false;
    if (!looksLikeEmail(value)) return false;
    if (!normalizedKey.endsWith(".locator")) return normalizedKey.includes("email");

    const baseKey = normalizedKey.slice(0, -".locator".length);
    const subType =
      flatRecord[`${baseKey}.locatorsubtypenavigation.name`] ||
      flatRecord[`${baseKey}.locatortypenavigation.name`] ||
      flatRecord[`${baseKey}.locatorsubtype`] ||
      flatRecord[`${baseKey}.locatortype`] ||
      "";

    return /email|e-mail|mail/i.test(String(subType));
  });

  if (contactRoleLocatorEmail) return contactRoleLocatorEmail;

  const directEmail = pickFirst(flatRecord, [
    "email",
    "contactemail",
    "contact.email",
    "customer.email",
    "company.email",
    "companyemail",
    "contactroles.0.email",
    "ordercontactroles.0.email",
    "contactroles.0.contactemail",
    "ordercontactroles.0.contactemail",
    "contactroles.0.ordercontactrolelocators.0.locator",
    "ordercontactroles.0.ordercontactrolelocators.0.locator",
    "primaryemail",
    "customeremail",
    "contactpersonemail",
    "billingemail",
    "invoiceemail"
  ]);

  if (looksLikeEmail(directEmail)) return String(directEmail).trim();

  return pickMatchingValue(flatRecord, (key, value) => {
    const normalizedKey = String(key || "").toLowerCase();
    if (!looksLikeEmail(value)) return false;
    return normalizedKey.includes("email") || normalizedKey.includes("mail");
  });
}

function normalizeCoreBridgeOrder(record, index) {
  const flat = flattenRecord(record);
  const preferredRole = pickPreferredCoreBridgeContactRole(record);
  const destinationRole = pickDestinationCoreBridgeRole(record);
  const directDescription = String(
    record?.SE_EstimateDescription ||
    record?.EstimateDescription ||
    record?.OrderDescription ||
    record?.Description ||
    ""
  ).trim();
  const orderDestinationAddress = getOrderDestinationAddressFromOrderRecord(record);
  const orderDestinationPhone = getOrderDestinationPhoneFromOrderRecord(record);
  const destinationRoleAddress =
    buildAddressFromRole(destinationRole) ||
    pickDestinationAddressFromFlat(flat);
  const billingAddress = getCoreBridgeBillingAddress(record);
  const preferredRolePhone = buildPhoneFromRole(preferredRole);
  const preferredRoleEmail = buildEmailFromRole(preferredRole);
  const directRolePhone = pickFirstPhone(flat, [
    "contactroles.0.ordercontactrolelocators.1.locator",
    "ordercontactroles.0.ordercontactrolelocators.1.locator",
    "contactroles.0.ordercontactrolelocators.0.metadata.businessphone",
    "ordercontactroles.0.ordercontactrolelocators.0.metadata.businessphone"
  ]);

  const normalized = {
    id: pickFirst(flat, ["id", "invoiceid", "orderid", "estimateid", "jobid", "salesorderid"]) || `corebridge-${index}`,
    orderReference: pickFirst(flat, [
      "formattednumber",
      "invoicenumber",
      "ordernumber",
      "estimatenumber",
      "orderreference",
      "reference",
      "jobnumber",
      "documentnumber",
      "salesordernumber"
    ]),
    customerName: pickFirst(flat, [
      "company.displayname",
      "company.name",
      "company.companyname",
      "company.businessname",
      "company.primaryname",
      "company.longname",
      "company.legalname",
      "customer.displayname",
      "customer.name",
      "customer.companyname",
      "contactcompany",
      "customername",
      "customer",
      "companyname",
      "company",
      "accountname",
      "clientname",
      "name"
    ]),
    description: directDescription || pickBestCoreBridgeDescription(flat),
    contact: String(preferredRole?.ContactName || "").trim() || pickFirst(flat, [
      "contactroles.0.contactname",
      "ordercontactroles.0.contactname",
      "estimatecontactname",
      "estimatecontact",
      "ordercontactname",
      "ordercontact",
      "contact",
      "contactname",
      "primarycontact",
      "contactperson",
      "customercontact"
    ]),
    email:
      preferredRoleEmail ||
      pickBestCoreBridgeEmail(flat) ||
      String(
        record?.Email ||
          record?.ContactEmail ||
          record?.CustomerEmail ||
          record?.Company?.Email ||
          ""
      ).trim(),
    number: orderDestinationPhone || preferredRolePhone || directRolePhone,
    address: orderDestinationAddress || destinationRoleAddress || billingAddress,
    billingAddress: billingAddress || "",
    siteAddress: orderDestinationAddress || destinationRoleAddress || "",
    notes: pickFirst(flat, [
      "notes.0.note",
      "note",
      "notes",
      "internalnotes",
      "comments",
      "specialinstructions",
      "instructions"
    ]),
    salesperson: pickBestCoreBridgeSalesperson(flat),
    status: pickFirst(flat, ["enumorderorderstatus.name", "status", "orderstatus", "jobstatus"]),
    jobTotalExVat: Number(pickFirst(flat, [
      "pricepretax",
      "pretax",
      "pretaxtotal",
      "pre-tax",
      "taxexclusive",
      "nettotal",
      "subtotalafterdiscount",
      "subtotallessdiscount",
      "subtotal"
    ]) || 0)
  };

  return normalized;
}

function buildCoreBridgeDebugFields(record) {
  const flat = flattenRecord(record);
  return Object.entries(flat)
    .sort(([leftKey], [rightKey]) => leftKey.localeCompare(rightKey))
    .map(([key, value]) => ({
      key,
      value
    }));
}

function getCoreBridgeDestinationAddressFromRecord(record) {
  if (!record || typeof record !== "object") return "";

  const roles = getCoreBridgeRoles(record);
  const directRoleAddress =
    roles.find((role) => String(role?.RoleType || "").toLowerCase() === "shipto" && buildAddressFromRole(role)) ||
    roles.find((role) => buildAddressFromRole(role)) ||
    null;
  if (directRoleAddress) {
    return buildAddressFromRole(directRoleAddress);
  }

  const flat = flattenRecord(record);
  const objectRoleAddress = buildAddressFromRole(pickDestinationCoreBridgeRole(record));
  if (objectRoleAddress) return objectRoleAddress;
  const flatRoleAddress = pickDestinationAddressFromFlat(flat);
  if (flatRoleAddress) return flatRoleAddress;

  return buildAddressFromAliases(flat, [
    ["toaddress", "shiptoaddress", "address1"],
    ["toaddress2", "shiptoaddress2", "address2"],
    ["tocity", "shiptocity", "city"],
    ["tocounty", "shiptocounty", "state", "county"],
    ["topostcode", "shiptopostcode", "postcode", "postalcode"]
  ]);
}

function pickBestCoreBridgeDestinationRecord(records) {
  if (!Array.isArray(records) || !records.length) return null;

  const recordHasShipToAddress = (record) => {
    const roles = getCoreBridgeRoles(record);
    return roles.some(
      (role) =>
        String(role?.RoleType || "").toLowerCase() === "shipto" &&
        Boolean(buildAddressFromRole(role))
    );
  };

  const recordHasAnyAddress = (record) => Boolean(getCoreBridgeDestinationAddressFromRecord(record));

  return (
    records.find((record) => recordHasShipToAddress(record)) ||
    records.find((record) => record?.IsDefault && recordHasAnyAddress(record)) ||
    records.find((record) => {
      const roles = getCoreBridgeRoles(record);
      return roles.some((role) => String(role?.RoleType || "").toLowerCase() === "shipto");
    }) ||
    records.find((record) => recordHasAnyAddress(record)) ||
    records.find((record) => record?.IsDefault) ||
    records[0]
  );
}

function getCoreBridgeDebugOptions(includeDebug = false) {
  if (includeDebug && typeof includeDebug === "object") {
    return {
      fields: includeDebug.fields !== false,
      raw: includeDebug.raw === true
    };
  }
  return {
    fields: Boolean(includeDebug),
    raw: Boolean(includeDebug)
  };
}

function addCoreBridgeDebugData(normalized, record, includeDebug = false) {
  const debug = getCoreBridgeDebugOptions(includeDebug);
  if (debug.fields) {
    normalized.debugFields = buildCoreBridgeDebugFields(record);
  }
  if (debug.raw) {
    normalized.debugRaw = JSON.stringify(record, null, 2);
  }
}

function pickBestOrderDestinationRecord(record) {
  const destinations = Array.isArray(record?.Destinations) ? record.Destinations : [];
  if (!destinations.length) return null;

  return pickBestCoreBridgeDestinationRecord(destinations);
}

function getOrderDestinationAddressFromOrderRecord(record) {
  const destinationRecord = pickBestOrderDestinationRecord(record);
  if (!destinationRecord) return "";
  return getCoreBridgeDestinationAddressFromRecord(destinationRecord);
}

function getCoreBridgeDestinationPhoneFromRecord(record) {
  if (!record || typeof record !== "object") return "";

  const roles = getCoreBridgeRoles(record);
  const matchingRole =
    roles.find((role) => String(role?.RoleType || "").toLowerCase() === "shipto" && buildPhoneFromRole(role)) ||
    roles.find((role) => buildPhoneFromRole(role)) ||
    null;

  if (matchingRole) {
    return buildPhoneFromRole(matchingRole);
  }

  const flat = flattenRecord(record);
  return pickFirstPhone(flat, [
    "contactroles.0.ordercontactrolelocators.1.locator",
    "ordercontactroles.0.ordercontactrolelocators.1.locator",
    "contactroles.0.ordercontactrolelocators.0.metadata.businessphone",
    "ordercontactroles.0.ordercontactrolelocators.0.metadata.businessphone",
    "businessphone",
    "phone",
    "telephone",
    "mobile"
  ]);
}

function getOrderDestinationPhoneFromOrderRecord(record) {
  const destinationRecord = pickBestOrderDestinationRecord(record);
  if (!destinationRecord) return "";
  return getCoreBridgeDestinationPhoneFromRecord(destinationRecord);
}

function pickDestinationLookupId(record) {
  if (!record || typeof record !== "object") return "";

  return String(
    record?.DestinationID ??
      record?.destinationId ??
      record?.ID ??
      record?.id ??
      record?.OrderDestinationID ??
      record?.orderDestinationId ??
      ""
  ).trim();
}

function looksLikeCoreBridgeOrderRecord(record, orderId) {
  if (!record || typeof record !== "object" || Array.isArray(record)) return false;
  const numericOrderId = Number(orderId);
  const recordId = Number(record.ID ?? record.id ?? record.OrderID ?? record.orderId);
  if (!Number.isFinite(recordId) || recordId !== numericOrderId) return false;

  return Boolean(
    record.FormattedNumber ||
    record.formattedNumber ||
    Array.isArray(record.ContactRoles) ||
    Array.isArray(record.contactRoles) ||
    record.CompanyID !== undefined ||
    record.companyId !== undefined ||
    record.TransactionType !== undefined ||
    record.transactionType !== undefined
  );
}

function extractCoreBridgeDetailRecord(payload, orderId) {
  if (looksLikeCoreBridgeOrderRecord(payload, orderId)) return payload;

  const directCandidates = [
    payload?.data,
    payload?.order,
    payload?.result,
    payload?.item,
    payload?.value
  ];

  for (const candidate of directCandidates) {
    if (looksLikeCoreBridgeOrderRecord(candidate, orderId)) return candidate;
  }

  const queue = [payload];
  const visited = new Set();

  while (queue.length) {
    const current = queue.shift();
    if (!current || typeof current !== "object") continue;
    if (visited.has(current)) continue;
    visited.add(current);

    if (looksLikeCoreBridgeOrderRecord(current, orderId)) {
      return current;
    }

    if (Array.isArray(current)) {
      for (const item of current) {
        if (item && typeof item === "object") {
          queue.push(item);
        }
      }
      continue;
    }

    for (const value of Object.values(current)) {
      if (value && typeof value === "object") {
        queue.push(value);
      }
    }
  }

  return payload;
}

async function fetchCoreBridgeOrderDetail(config, orderId, includeDebug = false) {
  const response = await fetchWithTimeout(buildCoreBridgeOrderDetailUrl(config, orderId), {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });

  if (!response.ok) {
    throw new Error(`Detail lookup failed for ${orderId} (${response.status})`);
  }

  const contentType = String(response.headers.get("content-type") || "");
  if (contentType.includes("text/html")) {
    throw new Error(`Detail lookup returned HTML for ${orderId}`);
  }
  const body = await response.json();
  const record = extractCoreBridgeDetailRecord(body, orderId);
  const normalized = normalizeCoreBridgeOrder(record, 0);
  normalized._detailFetched = true;
  normalized._detailOrderId = orderId;

  addCoreBridgeDebugData(normalized, record, includeDebug);

  return normalized;
}

async function fetchCoreBridgeEstimateDetail(config, orderId, includeDebug = false) {
  const response = await fetchWithTimeout(buildCoreBridgeEstimateDetailUrl(config, orderId), {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });

  if (!response.ok) {
    throw new Error(`Estimate detail lookup failed for ${orderId} (${response.status})`);
  }

  const contentType = String(response.headers.get("content-type") || "");
  if (contentType.includes("text/html")) {
    throw new Error(`Estimate detail lookup returned HTML for ${orderId}`);
  }
  const body = await response.json();
  const record = extractCoreBridgeDetailRecord(body, orderId);
  const normalized = normalizeCoreBridgeOrder(record, 0);
  normalized._detailFetched = true;
  normalized._detailOrderId = orderId;
  normalized._detailEntity = "estimate";

  addCoreBridgeDebugData(normalized, record, includeDebug);

  return normalized;
}

async function fetchCoreBridgeInvoiceDetail(config, invoiceId, includeDebug = false) {
  const response = await fetchWithTimeout(buildCoreBridgeInvoiceDetailUrl(config, invoiceId), {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });

  if (!response.ok) {
    throw new Error(`Invoice detail lookup failed for ${invoiceId} (${response.status})`);
  }

  const contentType = String(response.headers.get("content-type") || "");
  if (contentType.includes("text/html")) {
    throw new Error(`Invoice detail lookup returned HTML for ${invoiceId}`);
  }
  const body = await response.json();
  const record = extractCoreBridgeDetailRecord(body, invoiceId);
  const normalized = normalizeCoreBridgeOrder(record, 0);
  normalized._detailFetched = true;
  normalized._detailOrderId = invoiceId;
  normalized._detailEntity = "invoice";

  addCoreBridgeDebugData(normalized, record, includeDebug);

  return normalized;
}

async function fetchCoreBridgeOrderDestinationAddress(config, orderId) {
  const response = await fetchWithTimeout(buildCoreBridgeOrderDestinationsUrl(config, orderId), {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });

  if (!response.ok) {
    throw new Error(`Destination lookup failed for ${orderId} (${response.status})`);
  }

  const contentType = String(response.headers.get("content-type") || "");
  const rawBody = await response.text();
  if (contentType.includes("text/html") || /^\s*</.test(rawBody)) {
    throw new Error(`Destination lookup returned HTML for ${orderId}`);
  }

  const body = JSON.parse(rawBody);
  const records = extractCoreBridgeDestinationRecords(body);
  const destinationRecord = pickBestCoreBridgeDestinationRecord(records);
  const inlineAddress = getCoreBridgeDestinationAddressFromRecord(destinationRecord);

  const destinationLookupId = pickDestinationLookupId(destinationRecord);
  if (!destinationLookupId) return inlineAddress;

  const detailResponse = await fetchWithTimeout(buildCoreBridgeDestinationDetailUrl(config, destinationLookupId), {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });

  if (!detailResponse.ok) {
    throw new Error(`Destination detail lookup failed for ${destinationLookupId} (${detailResponse.status})`);
  }

  const detailContentType = String(detailResponse.headers.get("content-type") || "");
  const detailRawBody = await detailResponse.text();
  if (detailContentType.includes("text/html") || /^\s*</.test(detailRawBody)) {
    throw new Error(`Destination detail lookup returned HTML for ${destinationLookupId}`);
  }

  const detailBody = JSON.parse(detailRawBody);
  const detailRecords = extractCoreBridgeDestinationRecords(detailBody);
  const detailRecord = detailRecords[0] || detailBody;
  return getCoreBridgeDestinationAddressFromRecord(detailRecord) || inlineAddress;
}

async function fetchCoreBridgeOrderDestinationDebug(config, orderId) {
  const destinationUrl = buildCoreBridgeOrderDestinationsUrl(config, orderId);
  const result = {
    orderId: String(orderId),
    destinationUrl,
    destinationRecords: [],
    chosenDestinationRecord: null,
    inlineAddress: "",
    destinationLookupId: "",
    destinationDetailUrl: "",
    destinationDetailRecord: null,
    destinationDetailAddress: "",
    errors: []
  };

  try {
    const response = await fetch(destinationUrl, {
      headers: {
        Authorization: `Bearer ${config.token}`,
        "Ocp-Apim-Subscription-Key": config.subscriptionKey,
        Accept: "application/json"
      }
    });

    result.destinationStatus = response.status;
    const contentType = String(response.headers.get("content-type") || "");
    const rawBody = await response.text();
    result.destinationBodyPreview = rawBody.slice(0, 4000);

    if (!response.ok) {
      result.errors.push(`Destination lookup failed (${response.status})`);
      return result;
    }

    if (contentType.includes("text/html") || /^\s*</.test(rawBody)) {
      result.errors.push("Destination lookup returned HTML");
      return result;
    }

    const body = JSON.parse(rawBody);
    const records = extractCoreBridgeDestinationRecords(body);
    result.destinationRecords = records.map((record) => ({
      id: pickDestinationLookupId(record),
      destinationId: String(record?.DestinationID ?? record?.destinationId ?? ""),
      destinationNumber: String(record?.DestinationNumber ?? record?.destinationNumber ?? ""),
      isDefault: Boolean(record?.IsDefault),
      inlineAddress: getCoreBridgeDestinationAddressFromRecord(record)
    }));

    const chosenRecord = pickBestCoreBridgeDestinationRecord(records);
    result.chosenDestinationRecord = chosenRecord
      ? {
          id: pickDestinationLookupId(chosenRecord),
          destinationId: String(chosenRecord?.DestinationID ?? chosenRecord?.destinationId ?? ""),
          destinationNumber: String(chosenRecord?.DestinationNumber ?? chosenRecord?.destinationNumber ?? ""),
          isDefault: Boolean(chosenRecord?.IsDefault)
        }
      : null;

    result.inlineAddress = getCoreBridgeDestinationAddressFromRecord(chosenRecord);
    const destinationLookupId = pickDestinationLookupId(chosenRecord);
    result.destinationLookupId = destinationLookupId;

    if (!destinationLookupId) {
      result.errors.push("No destination lookup id found");
      return result;
    }

    const destinationDetailUrl = buildCoreBridgeDestinationDetailUrl(config, destinationLookupId);
    result.destinationDetailUrl = destinationDetailUrl;
    const detailResponse = await fetch(destinationDetailUrl, {
      headers: {
        Authorization: `Bearer ${config.token}`,
        "Ocp-Apim-Subscription-Key": config.subscriptionKey,
        Accept: "application/json"
      }
    });

    result.destinationDetailStatus = detailResponse.status;
    const detailContentType = String(detailResponse.headers.get("content-type") || "");
    const detailRawBody = await detailResponse.text();
    result.destinationDetailBodyPreview = detailRawBody.slice(0, 4000);

    if (!detailResponse.ok) {
      result.errors.push(`Destination detail lookup failed (${detailResponse.status})`);
      return result;
    }

    if (detailContentType.includes("text/html") || /^\s*</.test(detailRawBody)) {
      result.errors.push("Destination detail lookup returned HTML");
      return result;
    }

    const detailBody = JSON.parse(detailRawBody);
    const detailRecords = extractCoreBridgeDestinationRecords(detailBody);
    const detailRecord = detailRecords[0] || detailBody;
    result.destinationDetailRecord = {
      id: pickDestinationLookupId(detailRecord),
      destinationId: String(detailRecord?.DestinationID ?? detailRecord?.destinationId ?? ""),
      destinationNumber: String(detailRecord?.DestinationNumber ?? detailRecord?.destinationNumber ?? "")
    };
    result.destinationDetailAddress = getCoreBridgeDestinationAddressFromRecord(detailRecord);
    return result;
  } catch (error) {
    result.errors.push(error.message || "Unknown destination debug error");
    return result;
  }
}

function extractCoreBridgeRecords(payload) {
  if (Array.isArray(payload)) return payload;
  if (!payload || typeof payload !== "object") return [];

  const directCandidates = [
    payload.data,
    payload.items,
    payload.results,
    payload.records,
    payload.orders,
    payload.value,
    payload.rows
  ];

  for (const candidate of directCandidates) {
    if (Array.isArray(candidate)) return candidate;
  }

  if (payload.data && typeof payload.data === "object") {
    for (const nested of [payload.data.items, payload.data.results, payload.data.records, payload.data.orders, payload.data.rows]) {
      if (Array.isArray(nested)) return nested;
    }
  }

  return [];
}

function looksLikeCoreBridgeDestinationRecord(record) {
  if (!record || typeof record !== "object" || Array.isArray(record)) return false;

  return Boolean(
    record.DestinationID !== undefined ||
    record.destinationId !== undefined ||
    record.DestinationNumber ||
    record.destinationNumber ||
    Array.isArray(record.ContactRoles) ||
    Array.isArray(record.OrderContactRoles) ||
    Array.isArray(record.OrderDestinationItems)
  );
}

function extractCoreBridgeDestinationRecords(payload) {
  if (Array.isArray(payload)) {
    return payload.filter((item) => looksLikeCoreBridgeDestinationRecord(item));
  }

  if (!payload || typeof payload !== "object") return [];

  if (looksLikeCoreBridgeDestinationRecord(payload)) {
    return [payload];
  }

  const directCandidates = [
    payload.data,
    payload.destination,
    payload.destinations,
    payload.result,
    payload.item,
    payload.value,
    payload.rows
  ];

  for (const candidate of directCandidates) {
    if (Array.isArray(candidate)) {
      const matches = candidate.filter((item) => looksLikeCoreBridgeDestinationRecord(item));
      if (matches.length) return matches;
    } else if (looksLikeCoreBridgeDestinationRecord(candidate)) {
      return [candidate];
    }
  }

  return [];
}

function filterCoreBridgeOrders(orders, searchTerm = "", options = {}) {
  const normalizedSearch = String(searchTerm || "").trim().toLowerCase();
  const includeClosed = options.includeClosed === true;
  const filteredByStatus = includeClosed
    ? orders
    : orders.filter((order) => {
        const status = String(order.status || "").toLowerCase();
        return !status || !["closed", "cancelled", "canceled", "complete", "completed", "invoiced"].includes(status);
      });

  if (!normalizedSearch) {
    return filteredByStatus.slice(0, 100);
  }

  return filteredByStatus.filter((order) =>
    [
      order.orderReference,
      order.customerName,
      order.description,
      order.contact,
      order.number,
      order.address,
      order.notes,
      order.status
    ]
      .join(" ")
      .toLowerCase()
      .includes(normalizedSearch)
  );
}

function isCoreBridgeWipStatus(value = "") {
  const key = String(value || "").trim().toLowerCase().replace(/[^a-z0-9]+/g, "");
  return key === "wip" || key === "prewip" || key === "built" || key === "invoicing";
}

function pickCoreBridgeWipStatus(record, fallbackStatus = "") {
  const candidates = Object.entries(flattenRecord(record))
    .filter(([key, value]) => /status/i.test(String(key || "")) && isCoreBridgeWipStatus(value))
    .map(([key, value]) => {
      const normalizedKey = String(key || "").toLowerCase().replace(/[^a-z0-9]+/g, "");
      let score = 0;
      if (normalizedKey.includes("wipstatus")) score += 400;
      if (normalizedKey.includes("productionstatus")) score += 300;
      if (normalizedKey.includes("orderstatus")) score += 200;
      if (normalizedKey.endsWith("status") || normalizedKey.includes("statusname")) score += 100;
      return { value: String(value || "").trim(), score };
    })
    .sort((left, right) => right.score - left.score);
  return candidates[0]?.value || (isCoreBridgeWipStatus(fallbackStatus) ? String(fallbackStatus).trim() : "");
}

function pickCoreBridgeOrderStatusResponse(payload) {
  if (typeof payload === "string" && isCoreBridgeWipStatus(payload)) return payload.trim();
  if (!payload || typeof payload !== "object") return "";
  const preferred = pickCoreBridgeWipStatus(payload);
  if (preferred) return preferred;
  const match = Object.values(flattenRecord(payload)).find((value) => isCoreBridgeWipStatus(value));
  return match ? String(match).trim() : "";
}

function pickCoreBridgeOrderStatusId(record) {
  const flat = flattenRecord(record);
  const value = pickFirst(flat, [
    "orderstatusid",
    "statusid",
    "enumorderorderstatus.id",
    "orderstatus.id"
  ]);
  if (value === "" || value === null || value === undefined) return null;
  const numericValue = Number(value);
  return Number.isInteger(numericValue) && numericValue >= 0 ? numericValue : null;
}

function getCoreBridgeWipStatusFromId(value) {
  const statusId = Number(value);
  return Number.isInteger(statusId) ? COREBRIDGE_WIP_STATUS_BY_ID.get(statusId) || "" : "";
}

function normalizeCoreBridgeWipOrder(record, index = 0) {
  const order = normalizeCoreBridgeOrder(record, index);
  const flat = flattenRecord(record);
  const wipStatus = pickCoreBridgeWipStatus(record, order.status);
  return {
    _coreBridgeId: String(order.id || "").trim(),
    orderNumber: String(order.orderReference || "").trim().toUpperCase().replace(/\s+/g, ""),
    orderStatus: wipStatus,
    company: String(order.customerName || "").replace(/\s+/g, " ").trim(),
    description: String(order.description || "").replace(/\s+/g, " ").trim(),
    salesperson: String(order.salesperson || "").replace(/\s+/g, " ").trim(),
    productionLocation: pickFirst(flat, [
      "productionlocation.name",
      "productionlocation",
      "productionbranch.name",
      "productionbranch",
      "branch.name",
      "branch",
      "location.name",
      "location"
    ]),
    preTaxTotal: Number.isFinite(Number(order.jobTotalExVat)) ? Number(order.jobTotalExVat) : 0
  };
}

async function fillCoreBridgeOrderStatuses(config, rows = []) {
  const targets = rows.filter((row) => row._coreBridgeId && !isCoreBridgeWipStatus(row.orderStatus));
  if (!targets.length) return { checkedCount: 0, timedOut: false };
  const deadline = Date.now() + 18000;
  let cursor = 0;
  let checkedCount = 0;

  async function checkNextStatus() {
    while (cursor < targets.length && Date.now() < deadline) {
      const row = targets[cursor];
      cursor += 1;
      try {
        const statusUrl = buildCoreBridgeCollectionUrl(config, `${config.orderPath}/${encodeURIComponent(row._coreBridgeId)}/Status`);
        const remainingMs = Math.max(1000, Math.min(5000, deadline - Date.now()));
        const response = await fetchWithTimeout(statusUrl, {
          headers: {
            Authorization: `Bearer ${config.token}`,
            "Ocp-Apim-Subscription-Key": config.subscriptionKey,
            Accept: "application/json"
          }
        }, remainingMs);
        if (!response.ok) continue;
        const body = await response.json();
        const status = pickCoreBridgeOrderStatusResponse(body);
        if (status) row.orderStatus = status;
      } catch (error) {
        // Individual status failures must not prevent the remaining orders being checked.
      } finally {
        checkedCount += 1;
      }
    }
  }

  await Promise.all(Array.from({ length: Math.min(20, targets.length) }, checkNextStatus));
  return { checkedCount, timedOut: cursor < targets.length };
}

async function discoverCoreBridgeWipStatusIds(config, records = []) {
  return new Map(COREBRIDGE_WIP_STATUS_BY_ID);
}

async function fetchCoreBridgeOrdersByStatus(config, statusId, statusName) {
  const pageSize = 500;
  const rows = [];
  for (let skip = 0; skip < 5000; skip += pageSize) {
    const url = buildCoreBridgeOrderUrl(config, {
      statusid: statusId,
      take: pageSize,
      skip,
      sortBy: "id",
      companylevel: "full",
      contactlevel: "full",
      employeelevel: "full",
      destinationlevel: "full"
    });
    const response = await fetchWithTimeout(url, {
      headers: {
        Authorization: `Bearer ${config.token}`,
        "Ocp-Apim-Subscription-Key": config.subscriptionKey,
        Accept: "application/json"
      }
    });
    if (!response.ok) {
      throw new Error(`Status ${statusId} lookup failed (${response.status})`);
    }
    const page = extractCoreBridgeRecords(await response.json());
    page.forEach((record, index) => {
      const normalized = normalizeCoreBridgeWipOrder(record, skip + index);
      normalized.orderStatus = statusName;
      rows.push(normalized);
    });
    if (page.length < pageSize) break;
  }
  return rows;
}

function findCoreBridgeInvoicedDate(record) {
  const flatRecord = flattenRecord(record);
  const directInvoiceDate = pickFirst(flatRecord, [
    "invoiceddt",
    "invoiceddate",
    "invoicedatetime",
    "keydates.invoiceddt",
    "keydates.invoiceddate",
    "keydate.invoiceddt",
    "keydate.invoiceddate"
  ]) || pickMatchingValue(flatRecord, (key, value) => {
    const normalizedKey = String(key || "").toLowerCase();
    return normalizedKey.includes("invoic") && /(date|dt|time)/.test(normalizedKey) && Number.isFinite(Date.parse(String(value || "")));
  });
  const parsedDirectInvoiceDate = Date.parse(String(directInvoiceDate || ""));
  if (Number.isFinite(parsedDirectInvoiceDate)) return new Date(parsedDirectInvoiceDate).toISOString();

  const candidates = [];
  const visit = (value, path = "") => {
    if (!value || typeof value !== "object") return;
    if (Array.isArray(value)) {
      value.forEach((item, index) => visit(item, `${path}.${index}`));
      return;
    }
    const flatObject = Object.fromEntries(Object.entries(value).map(([key, item]) => [String(key).toLowerCase(), item]));
    const statusId = Number(flatObject.orderstatusid ?? flatObject.statusid);
    const statusName = String(flatObject.name ?? flatObject.statusname ?? flatObject.displayname ?? flatObject.keydatetype ?? "");
    const isInvoiceEvent = statusId === 25 || /invoiced/.test(statusName.toLowerCase()) || /invoic/.test(path.toLowerCase());
    if (isInvoiceEvent) {
      ["invoiceddt", "invoiceddate", "invoicedatetime", "keydt", "orderstatusstartdt", "startdt", "modifieddt", "datetime", "date", "value"]
        .forEach((key) => {
          const parsed = Date.parse(String(flatObject[key] || ""));
          if (Number.isFinite(parsed)) candidates.push(new Date(parsed).toISOString());
        });
    }
    Object.entries(value).forEach(([key, item]) => visit(item, path ? `${path}.${key}` : key));
  };
  visit(record);
  return candidates.sort()[0] || "";
}

function findCoreBridgeInvoiceRecordDate(record) {
  const flat = flattenRecord(record);
  const value = pickFirst(flat, [
    "invoiceddt",
    "invoiceddate",
    "invoicedatetime",
    "invoicedt",
    "invoicedate",
    "invoice.datetime",
    "invoice.date",
    "transactiondt",
    "transactiondate",
    "createddt",
    "createddate"
  ]);
  const parsed = Date.parse(String(value || ""));
  return Number.isFinite(parsed) ? new Date(parsed).toISOString() : "";
}

function getCoreBridgeInvoicePreTaxTotal(record) {
  const flat = flattenRecord(record);
  return Number(pickFirst(flat, [
    "pricepretax",
    "pretax",
    "pretaxtotal",
    "taxexclusive",
    "nettotal",
    "subtotalafterdiscount",
    "subtotallessdiscount",
    "subtotal"
  ]) || 0);
}

function isVoidedCoreBridgeInvoice(record) {
  const flat = flattenRecord(record);
  return Boolean(
    pickFirst(flat, ["voideddt", "voideddate", "cancelleddt", "canceleddt"]) ||
    /void|cancel/i.test(String(pickFirst(flat, ["status", "status.name", "invoicestatus", "invoicestatus.name"]) || ""))
  );
}

async function fetchCoreBridgeInvoiceRecordsForMonth(config, monthStart, nextMonthStart) {
  const recordsById = new Map();
  const pageSize = 500;
  for (let skip = 0; skip < 10000; skip += pageSize) {
    const url = buildCoreBridgeInvoiceUrl(config, {
      take: pageSize,
      skip,
      sortBy: "-id"
    });
    const response = await fetchWithTimeout(url, {
      headers: {
        Authorization: `Bearer ${config.token}`,
        "Ocp-Apim-Subscription-Key": config.subscriptionKey,
        Accept: "application/json"
      }
    });
    if (!response.ok) throw new Error(`CoreBridge invoice lookup failed (${response.status})`);
    const page = extractCoreBridgeRecords(await response.json());
    page.forEach((record, index) => {
      const flat = flattenRecord(record);
      const id = pickFirst(flat, ["id", "invoiceid", "formattednumber", "invoicenumber"]) || `${skip + index}`;
      recordsById.set(String(id), record);
    });
    if (page.length < pageSize) break;
  }

  return [...recordsById.values()].filter((record) => {
    const invoiceDate = findCoreBridgeInvoiceRecordDate(record);
    return !isVoidedCoreBridgeInvoice(record) && invoiceDate >= monthStart && invoiceDate < nextMonthStart;
  });
}

async function fetchCoreBridgeOrdersInvoicedDuringMonth(config, monthStart, nextMonthStart) {
  const recordsById = new Map();
  const pageSize = 500;
  for (let skip = 0; skip < 5000; skip += pageSize) {
    const url = buildCoreBridgeOrderUrl(config, {
      take: pageSize,
      skip,
      sortBy: "-modifiedDT",
      orderstatusloglevel: "full",
      keydatelevel: "full"
    });
    const response = await fetchWithTimeout(url, {
      headers: {
        Authorization: `Bearer ${config.token}`,
        "Ocp-Apim-Subscription-Key": config.subscriptionKey,
        Accept: "application/json"
      }
    });
    if (!response.ok) throw new Error(`CoreBridge order history lookup failed (${response.status})`);
    const page = extractCoreBridgeRecords(await response.json());
    page.forEach((record, index) => {
      const id = normalizeCoreBridgeOrder(record, skip + index).id;
      recordsById.set(String(id), record);
    });
    if (page.length < pageSize) break;

    const pageModifiedDates = page
      .map((record) => {
        const flat = flattenRecord(record);
        const parsed = Date.parse(String(pickFirst(flat, ["modifieddt", "modifieddate", "updateddt", "updateddate"]) || ""));
        return Number.isFinite(parsed) ? new Date(parsed).toISOString() : "";
      })
      .filter(Boolean);
    if (pageModifiedDates.length === page.length && pageModifiedDates.every((date) => date < monthStart)) break;
  }

  return [...recordsById.values()].filter((record) => {
    const invoicedDate = findCoreBridgeInvoicedDate(record);
    return invoicedDate && invoicedDate >= monthStart && invoicedDate < nextMonthStart;
  });
}

async function fetchCoreBridgeMonthlyInvoicedTotal(monthValue = "") {
  const month = /^\d{4}-\d{2}$/.test(String(monthValue || ""))
    ? String(monthValue)
    : new Intl.DateTimeFormat("en-CA", { timeZone: "Europe/London", year: "numeric", month: "2-digit" })
        .format(new Date())
        .slice(0, 7);
  const monthStart = `${month}-01T00:00:00.000Z`;
  const nextMonthDate = new Date(`${month}-01T00:00:00.000Z`);
  nextMonthDate.setUTCMonth(nextMonthDate.getUTCMonth() + 1);
  const nextMonthStart = nextMonthDate.toISOString();
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    const error = new Error("CoreBridge is not configured yet.");
    error.statusCode = 503;
    throw error;
  }

  const recordsById = new Map();
  const pageSize = 500;
  for (const statusId of COREBRIDGE_INVOICED_STATUS_IDS) {
    for (let skip = 0; skip < 5000; skip += pageSize) {
      const url = buildCoreBridgeOrderUrl(config, {
        statusid: statusId,
        take: pageSize,
        skip,
        sortBy: "-modifiedDT",
        orderstatusloglevel: "full",
        keydatelevel: "full"
      });
      const response = await fetchWithTimeout(url, {
        headers: {
          Authorization: `Bearer ${config.token}`,
          "Ocp-Apim-Subscription-Key": config.subscriptionKey,
          Accept: "application/json"
        }
      });
      if (!response.ok) throw new Error(`CoreBridge invoiced status ${statusId} lookup failed (${response.status})`);
      const page = extractCoreBridgeRecords(await response.json());
      page.forEach((record, index) => {
        const id = normalizeCoreBridgeOrder(record, skip + index).id;
        recordsById.set(String(id), record);
      });
      if (page.length < pageSize) break;
      const pageModifiedDates = page.map((record) => {
        const flat = flattenRecord(record);
        const parsed = Date.parse(String(pickFirst(flat, ["modifieddt", "modifieddate", "updateddt", "updateddate"]) || ""));
        return Number.isFinite(parsed) ? new Date(parsed).toISOString() : "";
      });
      if (pageModifiedDates.every((date) => date && date < monthStart)) break;
    }
  }

  const invoiced = [...recordsById.values()].filter((record) => {
    const flat = flattenRecord(record);
    const invoicedDate = findCoreBridgeInvoicedDate(record) || pickFirst(flat, ["orderstatusstartdt", "statusstartdt"]);
    return invoicedDate && invoicedDate >= monthStart && invoicedDate < nextMonthStart;
  });
  const total = invoiced.reduce((sum, record) => sum + Number(normalizeCoreBridgeOrder(record, 0).jobTotalExVat || 0), 0);
  return {
    month,
    count: invoiced.length,
    total: Math.round(total * 100) / 100,
    source: "invoiced-order-statuses"
  };
}

async function fetchCoreBridgeWipOrders() {
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    const error = new Error("CoreBridge is not configured yet.");
    error.statusCode = 503;
    throw error;
  }

  const statusIds = await discoverCoreBridgeWipStatusIds(config);
  const startedAt = Date.now();
  try {
    const statusRows = (await Promise.all(
      [...statusIds.entries()].map(async ([statusId, statusName]) => {
        const statusStartedAt = Date.now();
        const rows = await fetchCoreBridgeOrdersByStatus(config, statusId, statusName);
        console.log("CoreBridge WIP status fetched.", JSON.stringify({
          statusId,
          statusName,
          count: rows.length,
          durationMs: Date.now() - statusStartedAt
        }));
        return rows;
      })
    )).flat();
    const rows = statusRows
      .filter((row) => /^(ORD|ORDS)-/i.test(row.orderNumber))
      .map(({ _coreBridgeId, ...row }) => row);
    console.log("CoreBridge WIP sync fetched.", JSON.stringify({
      count: rows.length,
      durationMs: Date.now() - startedAt
    }));
    return {
      rows,
      inspectedCount: statusRows.length,
      recognizedStatusCount: statusRows.length,
      statusCheckedCount: statusIds.size,
      statusLookupTimedOut: false,
      statusIds: Object.fromEntries(statusIds),
      strategy: "status-filter"
    };
  } catch (error) {
    const rateLimited = /\b429\b/.test(String(error?.message || ""));
    const syncError = new Error(rateLimited
      ? "CoreBridge is temporarily rate limiting WIP sync. Please wait one minute and try again."
      : `CoreBridge WIP sync failed: ${error.message || "Request failed"}`);
    syncError.statusCode = rateLimited ? 429 : 502;
    throw syncError;
  }
}

function getCoreBridgeWipSnapshotFile() {
  return path.join(path.dirname(getDataFile()), "corebridge-wip-snapshot.json");
}

function sanitizeCoreBridgeWipSnapshot(value = {}) {
  return {
    rows: Array.isArray(value.rows) ? value.rows.map((row) => ({
      orderNumber: String(row?.orderNumber || "").trim(),
      orderStatus: String(row?.orderStatus || "").trim(),
      company: String(row?.company || "").trim(),
      description: String(row?.description || "").trim(),
      salesperson: String(row?.salesperson || "").trim(),
      productionLocation: String(row?.productionLocation || "").trim(),
      preTaxTotal: Number(row?.preTaxTotal || 0)
    })).filter((row) => /^(ORD|ORDS)-/i.test(row.orderNumber)) : [],
    syncedAt: String(value.syncedAt || "").trim()
  };
}

async function readCoreBridgeWipSnapshot() {
  if (coreBridgeWipSnapshotCache) return coreBridgeWipSnapshotCache;
  try {
    coreBridgeWipSnapshotCache = sanitizeCoreBridgeWipSnapshot(
      JSON.parse(await fsp.readFile(getCoreBridgeWipSnapshotFile(), "utf8"))
    );
  } catch {
    coreBridgeWipSnapshotCache = { rows: [], syncedAt: "" };
  }
  return coreBridgeWipSnapshotCache;
}

async function writeCoreBridgeWipSnapshot(snapshot) {
  const file = getCoreBridgeWipSnapshotFile();
  const temporaryFile = `${file}.${process.pid}.tmp`;
  const sanitized = sanitizeCoreBridgeWipSnapshot(snapshot);
  await fsp.mkdir(path.dirname(file), { recursive: true });
  await fsp.writeFile(temporaryFile, `${JSON.stringify(sanitized, null, 2)}\n`, "utf8");
  await fsp.rename(temporaryFile, file);
  coreBridgeWipSnapshotCache = sanitized;
  return sanitized;
}

function refreshCoreBridgeWipSnapshot() {
  if (coreBridgeWipRefreshPromise) return coreBridgeWipRefreshPromise;
  coreBridgeWipRefreshPromise = fetchCoreBridgeWipOrders()
    .then((result) => writeCoreBridgeWipSnapshot({ rows: result.rows, syncedAt: new Date().toISOString() }))
    .catch((error) => {
      console.error("Could not refresh cached CoreBridge WIP snapshot.", error.message || error);
      return null;
    })
    .finally(() => {
      coreBridgeWipRefreshPromise = null;
    });
  return coreBridgeWipRefreshPromise;
}

function buildCoreBridgeWipRowsFromBoard(board = {}) {
  return sanitizeWipBoardState(board).cards
    .filter((card) => card.lane !== "completed")
    .map((card) => ({
      orderNumber: card.orderNumber,
      orderStatus: card.tab === "pre-wip" ? "Pre-WIP" : "WIP",
      company: card.company,
      description: card.description,
      salesperson: card.salesperson,
      productionLocation: card.productionLocation,
      preTaxTotal: Number(card.preTaxTotal || 0)
    }));
}

function getCoreBridgeReferenceVariants(reference = "") {
  const trimmed = String(reference || "").trim();
  return trimmed ? [trimmed] : [];
}

function parseCoreBridgeReference(reference = "") {
  const trimmed = String(reference || "").trim();
  const match = trimmed.match(/^(EST|ORD|INV)(S?)-(.+)$/i);
  if (!match) return null;
  return {
    type: match[1].toUpperCase(),
    isSouthport: Boolean(match[2]),
    suffix: match[3]
  };
}

function getCoreBridgeReferenceFamily(reference = "") {
  const trimmed = String(reference || "").trim();
  const parsed = parseCoreBridgeReference(trimmed);
  if (!parsed) return getCoreBridgeReferenceVariants(trimmed);
  const siteSuffix = parsed.isSouthport ? "S" : "";
  return ["INV", "ORD", "EST"].map((type) => `${type}${siteSuffix}-${parsed.suffix}`);
}

function getCoreBridgeReferenceFamilyKey(reference = "") {
  const trimmed = String(reference || "").trim();
  if (!trimmed) return "";
  const parsed = parseCoreBridgeReference(trimmed);
  if (!parsed) return `reference:${trimmed.toLowerCase()}`;
  return `corebridge:${parsed.isSouthport ? "southport" : "main"}:${parsed.suffix.toLowerCase()}`;
}

function formatCoreBridgeModifiedOnOrAfter(value) {
  if (!value) return "";
  const date = value instanceof Date ? value : new Date(String(value));
  if (Number.isNaN(date.getTime())) return "";
  return date.toISOString().replace(/\.(\d{3})Z$/, (_match, millis) => `.${millis}0000Z`);
}

async function fetchCoreBridgeOrders(searchTerm = "", includeDebug = false, options = {}) {
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    const error = new Error("CoreBridge is not configured yet.");
    error.statusCode = 503;
    throw error;
  }

  const attempts = [];
  const normalizedSearch = String(searchTerm || "").trim();
  const looksLikeFormattedNumber = /[a-z]{2,5}-?\d+/i.test(normalizedSearch);
  const formattedSearchVariants = looksLikeFormattedNumber ? getCoreBridgeReferenceVariants(normalizedSearch) : [normalizedSearch];
  const looksLikeEstimateReference = formattedSearchVariants.some((value) => /^ests?-/i.test(value));
  const looksLikeInvoiceReference = formattedSearchVariants.some((value) => /^invs?-/i.test(value));
  const collectionTake = looksLikeFormattedNumber ? 10 : 100;
  const collectionModifiedOnOrAfter = looksLikeFormattedNumber
    ? ""
    : formatCoreBridgeModifiedOnOrAfter(options.modifiedOnOrAfterDate);
  const requestPlans = formattedSearchVariants.flatMap((formattedNumber) => [
    ...(looksLikeInvoiceReference
      ? [
          {
            label: `invoice-detailed:${formattedNumber}`,
            entity: "invoice",
            url: buildCoreBridgeInvoiceUrl(config, {
              take: collectionTake,
              sortBy: "-modifiedDT",
              companylevel: "full",
              contactlevel: "full",
              destinationlevel: "full",
              modifiedOnOrAfterDate: collectionModifiedOnOrAfter,
              formattednumber: looksLikeFormattedNumber ? formattedNumber : ""
            })
          },
          {
            label: `invoice-basic:${formattedNumber}`,
            entity: "invoice",
            url: buildCoreBridgeInvoiceUrl(config, {
              take: collectionTake,
              sortBy: "-modifiedDT",
              modifiedOnOrAfterDate: collectionModifiedOnOrAfter,
              formattednumber: looksLikeFormattedNumber ? formattedNumber : ""
            })
          }
        ]
      : []),
    ...(looksLikeEstimateReference
      ? [
          {
            label: `estimate-detailed:${formattedNumber}`,
            entity: "estimate",
            url: buildCoreBridgeEstimateUrl(config, {
              take: collectionTake,
              sortBy: "-modifiedDT",
              companylevel: "full",
              contactlevel: "full",
              destinationlevel: "full",
              modifiedOnOrAfterDate: collectionModifiedOnOrAfter,
              formattednumber: looksLikeFormattedNumber ? formattedNumber : ""
            })
          },
          {
            label: `estimate-basic:${formattedNumber}`,
            entity: "estimate",
            url: buildCoreBridgeEstimateUrl(config, {
              take: collectionTake,
              sortBy: "-modifiedDT",
              modifiedOnOrAfterDate: collectionModifiedOnOrAfter,
              formattednumber: looksLikeFormattedNumber ? formattedNumber : ""
            })
          }
        ]
      : []),
    {
      label: `detailed:${formattedNumber}`,
      entity: "order",
      url: buildCoreBridgeOrderUrl(config, {
        take: collectionTake,
        sortBy: "-modifiedDT",
        companylevel: "full",
        contactlevel: "full",
        destinationlevel: "full",
        modifiedOnOrAfterDate: collectionModifiedOnOrAfter,
        formattednumber: looksLikeFormattedNumber ? formattedNumber : ""
      })
    },
    {
      label: `basic:${formattedNumber}`,
      entity: "order",
      url: buildCoreBridgeOrderUrl(config, {
        take: collectionTake,
        sortBy: "-modifiedDT",
        modifiedOnOrAfterDate: collectionModifiedOnOrAfter,
        formattednumber: looksLikeFormattedNumber ? formattedNumber : ""
      })
    }
  ]).sort((left, right) => {
    const leftIsDetailed = left.label.includes("-detailed:") || left.label.startsWith("detailed:");
    const rightIsDetailed = right.label.includes("-detailed:") || right.label.startsWith("detailed:");
    return Number(leftIsDetailed) - Number(rightIsDetailed);
  });

  for (const plan of requestPlans) {
    try {
      const response = await fetchWithTimeout(plan.url, {
        headers: {
          Authorization: `Bearer ${config.token}`,
          "Ocp-Apim-Subscription-Key": config.subscriptionKey,
          Accept: "application/json"
        }
      });

      if (!response.ok) {
        attempts.push(`${response.status} ${plan.url}`);
        continue;
      }

      const contentType = String(response.headers.get("content-type") || "");
      if (contentType.includes("text/html")) {
        attempts.push(`HTML ${plan.url}`);
        continue;
      }

      let body;
      try {
        body = await response.json();
      } catch (error) {
        attempts.push(`NONJSON ${plan.url}`);
        continue;
      }

      const records = extractCoreBridgeRecords(body);
      let orders = filterCoreBridgeOrders(
        records.map((record, index) => {
          const normalized = normalizeCoreBridgeOrder(record, index);
          addCoreBridgeDebugData(normalized, record, includeDebug);
          return normalized;
        }),
        normalizedSearch,
        options
      ).filter((order) => order.orderReference || order.customerName);

      if (looksLikeFormattedNumber && formattedSearchVariants.length) {
        const variantSet = new Set(formattedSearchVariants.map((value) => value.toLowerCase()));
        const exactMatches = orders.filter((order) => variantSet.has(String(order.orderReference || "").trim().toLowerCase()));
        if (exactMatches.length) {
          orders = exactMatches;
        }
      }

      if (looksLikeFormattedNumber && orders.length) {
          orders = await Promise.all(
          orders.slice(0, 1).map(async (order) => {
            if (!order.id) return order;

            try {
              const detailedOrder = plan.entity === "estimate"
                ? await fetchCoreBridgeEstimateDetail(config, order.id, includeDebug)
                : plan.entity === "invoice"
                  ? await fetchCoreBridgeInvoiceDetail(config, order.id, includeDebug)
                  : await fetchCoreBridgeOrderDetail(config, order.id, includeDebug);
              if (plan.entity === "order") {
                try {
                  const destinationAddress = await fetchCoreBridgeOrderDestinationAddress(config, order.id);
                  if (destinationAddress) {
                    detailedOrder.address = destinationAddress;
                  }
                } catch (destinationError) {
                  attempts.push(`DESTINATION ${order.id} ${destinationError.message}`);
                }
              }
              return {
                ...order,
                ...detailedOrder,
                _detailFetched: true,
                _detailOrderId: order.id,
                _detailEntity: plan.entity
              };
            } catch (error) {
              attempts.push(`DETAIL ${order.id} ${error.message}`);
              return {
                ...order,
                _detailFetched: false,
                _detailError: error.message,
                _detailOrderId: order.id
              };
            }
          })
        );
      }

      if (orders.length || !normalizedSearch) {
        return {
          orders,
          sourceUrl: plan.url
        };
      }
    } catch (error) {
      attempts.push(`ERR ${plan.url} ${error.message}`);
    }
  }

  const error = new Error(`CoreBridge lookup failed. Tried: ${attempts.join(" | ") || "no endpoints"}`);
  error.statusCode = 502;
  throw error;
}

function normalizeCoreBridgeMaterial(record, index = 0) {
  const flat = flattenRecord(record);
  const name = pickFirst(flat, [
    "name",
    "materialpartname",
    "materialname",
    "description",
    "formattedname"
  ]);
  const supplier = pickFirst(flat, [
    "supplier",
    "suppliername",
    "vendor",
    "vendorname",
    "manufacturer"
  ]);
  const width = Number(
    pickFirst(flat, [
      "width",
      "_widthvalue",
      "widthvalue",
      "materialwidth",
      "metadata.width",
      "dimensions.width"
    ])
  );
  const height = Number(
    pickFirst(flat, [
      "height",
      "_heightvalue",
      "heightvalue",
      "materialheight",
      "metadata.height",
      "dimensions.height",
      "sheetheight"
    ])
  );
  const length = Number(
    pickFirst(flat, [
      "length",
      "_lengthvalue",
      "lengthvalue",
      "materiallength",
      "metadata.length",
      "dimensions.length",
      "rolllength",
      "totallength"
    ])
  );
  const costPerSquareMetre = Number(
    pickFirst(flat, [
      "estimatingcost",
      "costpersquaremetre",
      "costperm2",
      "sqmcost",
      "sqmprice",
      "cost",
      "unitcost"
    ])
  );
  const totalLength = Number(
    pickFirst(flat, [
      "totallength",
      "rolllength",
      "length"
    ])
  );
  return {
    id: String(record?.ID || record?.Id || record?.id || `material-${index + 1}`),
    name: sanitizeMaterialRequestText(name, 180),
    supplier: sanitizeMaterialRequestText(supplier, 120),
    width: Number.isFinite(width) ? width : 0,
    height: Number.isFinite(height) ? height : Number.isFinite(length) ? length : 0,
    length: Number.isFinite(length) ? length : 0,
    costPerSquareMetre: Number.isFinite(costPerSquareMetre) ? costPerSquareMetre : 0,
    totalLength: Number.isFinite(totalLength) ? totalLength : Number.isFinite(length) ? length : 0,
    unit: "mm",
    raw: record
  };
}

function normalizeCoreBridgeLineItemCategory(record, index = 0) {
  const flat = flattenRecord(record);
  const id = String(
    pickFirst(flat, [
      "id",
      "categoryid",
      "lineitemcategoryid",
      "orderitemcategoryid",
      "estimateitemcategoryid",
      "itemcategoryid",
      "enumcategory.id",
      "category.id"
    ]) || record?.ID || record?.Id || record?.id || ""
  ).trim();
  const name = String(
    pickFirst(flat, [
      "name",
      "categoryname",
      "lineitemcategoryname",
      "orderitemcategoryname",
      "estimateitemcategoryname",
      "itemcategoryname",
      "displayname",
      "label",
      "description",
      "enumcategory.name",
      "category.name"
    ]) || record?.Name || record?.name || ""
  ).trim();
  return {
    id,
    name,
    raw: record
  };
}

async function fetchCoreBridgeLineItemCategoryNames(categoryIds = []) {
  const requestedIds = [...new Set(categoryIds.map((id) => String(id || "").trim()).filter(Boolean))];
  const result = new Map();
  const missingIds = requestedIds.filter((id) => {
    if (coreBridgeLineItemCategoryCache.has(id)) {
      const cachedName = coreBridgeLineItemCategoryCache.get(id);
      if (cachedName) result.set(id, cachedName);
      return false;
    }
    return true;
  });
  if (!missingIds.length) return result;

  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) return result;

  const paths = getCoreBridgeLineItemCategoryPathVariants();
  const requestPlans = paths.flatMap((pathValue) => [
    buildCoreBridgeCollectionUrl(config, pathValue, { take: 500, sortBy: "name" }),
    ...missingIds.flatMap((id) => [
      buildCoreBridgeCollectionUrl(config, pathValue, { take: 50, id }),
      buildCoreBridgeCollectionUrl(config, pathValue, { take: 50, categoryId: id }),
      buildCoreBridgeCollectionUrl(config, pathValue, { take: 50, search: id })
    ])
  ]).filter((value, index, items) => items.indexOf(value) === index);

  for (const requestUrl of requestPlans) {
    try {
      const response = await fetch(requestUrl, {
        headers: {
          Authorization: `Bearer ${config.token}`,
          "Ocp-Apim-Subscription-Key": config.subscriptionKey,
          Accept: "application/json"
        }
      });
      if (!response.ok) continue;
      const rawBody = await response.text();
      let body;
      try {
        body = JSON.parse(rawBody);
      } catch (error) {
        continue;
      }
      extractCoreBridgeRecords(body)
        .map((record, index) => normalizeCoreBridgeLineItemCategory(record, index))
        .forEach((category) => {
          if (!category.id || !category.name || !missingIds.includes(String(category.id))) return;
          coreBridgeLineItemCategoryCache.set(String(category.id), category.name);
          result.set(String(category.id), category.name);
        });
      if (missingIds.every((id) => result.has(id))) break;
    } catch (error) {
      // Category names are helpful but should never block pulling a design card.
    }
  }

  missingIds.forEach((id) => {
    if (!result.has(id)) coreBridgeLineItemCategoryCache.set(id, "");
  });
  return result;
}

async function fetchCoreBridgeMaterials(searchTerm = "") {
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    const error = new Error("CoreBridge is not configured yet.");
    error.statusCode = 503;
    throw error;
  }

  const attempts = [];
  const query = String(searchTerm || "").trim();
  const materialPaths = getCoreBridgeMaterialPathVariants(config);
  const requestPlans = materialPaths.flatMap((pathValue) =>
    buildCoreBridgeMaterialRequestPlans(config, pathValue, query, 200)
  );

  const filterMaterials = (materials) => {
    if (!query) return materials;
    const queryLower = query.toLowerCase();
    const queryTokens = queryLower.split(/[^a-z0-9]+/i).filter(Boolean);
    return materials.filter((material) => {
      const haystack = `${material.name} ${material.supplier}`.toLowerCase();
      if (haystack.includes(queryLower)) return true;
      return queryTokens.every((token) => haystack.includes(token));
    });
  };

  for (const requestUrl of requestPlans) {
    try {
      const response = await fetch(requestUrl, {
        headers: {
          Authorization: `Bearer ${config.token}`,
          "Ocp-Apim-Subscription-Key": config.subscriptionKey,
          Accept: "application/json"
        }
      });
      if (!response.ok) {
        attempts.push(`${response.status} ${requestUrl}`);
        continue;
      }
      const rawBody = await response.text();
      let body;
      try {
        body = JSON.parse(rawBody);
      } catch (error) {
        attempts.push(`NONJSON ${requestUrl}`);
        continue;
      }
      let materials = extractCoreBridgeRecords(body)
        .map((record, index) => normalizeCoreBridgeMaterial(record, index))
        .filter((material) => material.name);
      materials = filterMaterials(materials);
      if (materials.length) {
        return {
          materials: materials.slice(0, 100),
          sourceUrl: requestUrl
        };
      }
      attempts.push(`EMPTY ${requestUrl}`);
    } catch (error) {
      attempts.push(`ERR ${requestUrl} ${error.message}`);
    }
  }

  try {
    for (const pathValue of materialPaths) {
      const fallbackCandidates = buildCoreBridgeMaterialRequestPlans(config, pathValue, "", 500);

      for (const fallbackUrl of fallbackCandidates) {
        const response = await fetch(fallbackUrl, {
          headers: {
            Authorization: `Bearer ${config.token}`,
            "Ocp-Apim-Subscription-Key": config.subscriptionKey,
            Accept: "application/json"
          }
        });
        if (!response.ok) {
          attempts.push(`${response.status} ${fallbackUrl}`);
          continue;
        }
        const rawBody = await response.text();
        const body = JSON.parse(rawBody);
        const materials = filterMaterials(
          extractCoreBridgeRecords(body)
            .map((record, index) => normalizeCoreBridgeMaterial(record, index))
            .filter((material) => material.name)
        );
        if (materials.length) {
          return {
            materials: materials.slice(0, 100),
            sourceUrl: fallbackUrl
          };
        }
        attempts.push(`EMPTY ${fallbackUrl}`);
      }
    }
  } catch (error) {
    attempts.push(`ERR fallback ${error.message}`);
  }

  const error = new Error(`CoreBridge material lookup failed. Tried: ${attempts.join(" | ") || "no endpoints"}`);
  error.statusCode = 502;
  throw error;
}

async function debugCoreBridgeMaterialPath(pathValue, searchTerm = "") {
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    const error = new Error("CoreBridge is not configured yet.");
    error.statusCode = 503;
    throw error;
  }

  const normalizedPath = String(pathValue || "").trim();
  const query = String(searchTerm || "").trim();
  if (!normalizedPath) {
    return { attempts: [], normalizedRecords: [] };
  }

  const requestPlans = [
    ...buildCoreBridgeMaterialRequestPlans(config, normalizedPath, query, 50)
  ];

  const attempts = [];
  let normalizedRecords = [];

  for (const requestUrl of requestPlans) {
    try {
      const response = await fetch(requestUrl, {
        headers: {
          Authorization: `Bearer ${config.token}`,
          "Ocp-Apim-Subscription-Key": config.subscriptionKey,
          Accept: "application/json"
        }
      });
      const rawBody = await response.text();
      let body = null;
      let parseError = "";
      if (rawBody) {
        try {
          body = JSON.parse(rawBody);
        } catch (error) {
          parseError = error.message || "Could not parse JSON.";
        }
      }
      const records = body ? extractCoreBridgeRecords(body) : [];
      if (!normalizedRecords.length && records.length) {
        normalizedRecords = records
          .map((record, index) => normalizeCoreBridgeMaterial(record, index))
          .filter((material) => material.name)
          .slice(0, 10);
      }
      attempts.push({
        url: requestUrl,
        status: response.status,
        ok: response.ok,
        parseError,
        recordCount: records.length,
        bodyPreview: rawBody.slice(0, 600)
      });
    } catch (error) {
      attempts.push({
        url: requestUrl,
        status: 0,
        ok: false,
        parseError: error.message || "Request failed.",
        recordCount: 0,
        bodyPreview: ""
      });
    }
  }

  return {
    attempts,
    normalizedRecords
  };
}

function sanitizeSocialToneVoice(voice = {}) {
  const examples = Array.isArray(voice.examples)
    ? voice.examples
        .map((example) => ({
          reference: String(example?.reference || "").replace(/\s+/g, " ").trim().slice(0, 80),
          post: String(example?.post || "").replace(/\u0000/g, "").trim().slice(0, 8000)
        }))
        .filter((example) => example.reference && example.post)
        .slice(0, 250)
    : [];
  return {
    id: String(voice.id || makeId()),
    name: String(voice.name || "LinkedIn").replace(/\s+/g, " ").trim().slice(0, 80) || "LinkedIn",
    fileName: String(voice.fileName || "").replace(/\s+/g, " ").trim().slice(0, 160),
    content: String(voice.content || "").replace(/\u0000/g, "").trim().slice(0, 100000),
    supportingText: String(voice.supportingText || "").replace(/\u0000/g, "").trim().slice(0, 30000),
    toneImage: /^data:image\/png;base64,[a-z0-9+/=]+$/i.test(String(voice.toneImage || "").trim())
      ? String(voice.toneImage || "").trim().slice(0, 2500000)
      : "",
    examples,
    createdAt: String(voice.createdAt || new Date().toISOString()),
    seeded: voice.seeded === true
  };
}

function sanitizeSocialPostSuggestion(entry = {}) {
  return {
    id: String(entry.id || makeId()),
    userId: String(entry.userId || "").trim(),
    jobId: String(entry.jobId || "").trim(),
    orderReference: String(entry.orderReference || "").replace(/\s+/g, " ").trim().slice(0, 80),
    customerName: String(entry.customerName || "").replace(/\s+/g, " ").trim().slice(0, 160),
    toneVoiceId: String(entry.toneVoiceId || "").trim(),
    toneVoiceName: String(entry.toneVoiceName || "").replace(/\s+/g, " ").trim().slice(0, 120),
    post: String(entry.post || "").replace(/\u0000/g, "").trim().slice(0, 30000),
    source: String(entry.source || "template").trim().toLowerCase(),
    warning: String(entry.warning || "").trim().slice(0, 1000),
    createdAt: String(entry.createdAt || new Date().toISOString()),
    updatedAt: new Date().toISOString()
  };
}

function sanitizeSocialPostQueueEntry(entry = {}) {
  const scheduledDate = new Date(entry.scheduledFor || entry.createdAt || new Date().toISOString());
  const createdDate = new Date(entry.createdAt || new Date().toISOString());
  return {
    id: String(entry.id || makeId()),
    userId: String(entry.userId || "").trim(),
    jobId: String(entry.jobId || "").trim(),
    orderReference: String(entry.orderReference || "").replace(/\s+/g, " ").trim().slice(0, 80),
    actorName: String(entry.actorName || "").replace(/\s+/g, " ").trim().slice(0, 160),
    toneVoiceId: String(entry.toneVoiceId || "").trim(),
    toneVoiceName: String(entry.toneVoiceName || "").replace(/\s+/g, " ").trim().slice(0, 120),
    scheduledFor: Number.isNaN(scheduledDate.getTime()) ? new Date().toISOString() : scheduledDate.toISOString(),
    createdAt: Number.isNaN(createdDate.getTime()) ? new Date().toISOString() : createdDate.toISOString(),
    attemptCount: Math.max(0, Number(entry.attemptCount) || 0),
    lastError: String(entry.lastError || "").trim().slice(0, 1000)
  };
}

function decodeXmlEntities(value = "") {
  return String(value)
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lsquo;/gi, "'")
    .replace(/&rsquo;/gi, "'")
    .replace(/&ldquo;/gi, '"')
    .replace(/&rdquo;/gi, '"')
    .replace(/&ndash;/gi, "-")
    .replace(/&mdash;/gi, "-")
    .replace(/&hellip;/gi, "...")
    .replace(/&#160;/g, " ")
    .replace(/&#8216;/g, "'")
    .replace(/&#8217;/g, "'")
    .replace(/&#8220;/g, '"')
    .replace(/&#8221;/g, '"')
    .replace(/&#xA0;/gi, " ");
}

function readZipEntries(buffer) {
  const entries = new Map();
  const eocdSignature = 0x06054b50;
  let eocdOffset = -1;
  for (let index = buffer.length - 22; index >= Math.max(0, buffer.length - 70000); index -= 1) {
    if (buffer.readUInt32LE(index) === eocdSignature) {
      eocdOffset = index;
      break;
    }
  }
  if (eocdOffset < 0) return entries;

  const entryCount = buffer.readUInt16LE(eocdOffset + 10);
  const centralDirectoryOffset = buffer.readUInt32LE(eocdOffset + 16);
  let offset = centralDirectoryOffset;
  for (let index = 0; index < entryCount; index += 1) {
    if (buffer.readUInt32LE(offset) !== 0x02014b50) break;
    const method = buffer.readUInt16LE(offset + 10);
    const compressedSize = buffer.readUInt32LE(offset + 20);
    const fileNameLength = buffer.readUInt16LE(offset + 28);
    const extraLength = buffer.readUInt16LE(offset + 30);
    const commentLength = buffer.readUInt16LE(offset + 32);
    const localHeaderOffset = buffer.readUInt32LE(offset + 42);
    const fileName = buffer.slice(offset + 46, offset + 46 + fileNameLength).toString("utf8");
    const localFileNameLength = buffer.readUInt16LE(localHeaderOffset + 26);
    const localExtraLength = buffer.readUInt16LE(localHeaderOffset + 28);
    const dataStart = localHeaderOffset + 30 + localFileNameLength + localExtraLength;
    const compressed = buffer.slice(dataStart, dataStart + compressedSize);
    try {
      entries.set(fileName, method === 8 ? zlib.inflateRawSync(compressed) : compressed);
    } catch (error) {
      entries.set(fileName, Buffer.alloc(0));
    }
    offset += 46 + fileNameLength + extraLength + commentLength;
  }
  return entries;
}

function parseXlsxToneData(buffer) {
  const entries = readZipEntries(buffer);
  if (!entries.size) return { content: "", examples: [] };
  const sharedXml = entries.get("xl/sharedStrings.xml")?.toString("utf8") || "";
  const sharedStrings = [...sharedXml.matchAll(/<si\b[\s\S]*?<\/si>/g)].map((match) =>
    decodeXmlEntities(
      [...match[0].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)]
        .map((textMatch) => textMatch[1].replace(/<[^>]+>/g, ""))
        .join("")
    )
  );

  const sheetTexts = [];
  const examples = [];
  for (const [fileName, content] of entries.entries()) {
    if (!/^xl\/worksheets\/sheet\d+\.xml$/i.test(fileName)) continue;
    const xml = content.toString("utf8");
    const rows = [...xml.matchAll(/<row\b[\s\S]*?<\/row>/g)].map((rowMatch) => {
      const cellsByColumn = {};
      [...rowMatch[0].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/g)].forEach((cellMatch) => {
        const attrs = cellMatch[1] || "";
        const body = cellMatch[2] || "";
        const ref = attrs.match(/\br="([A-Z]+)\d+"/i)?.[1]?.toUpperCase() || "";
        const value = body.match(/<v>([\s\S]*?)<\/v>/)?.[1] || body.match(/<t[^>]*>([\s\S]*?)<\/t>/)?.[1] || "";
        const decoded = /\bt="s"/.test(attrs)
          ? sharedStrings[Number(value)] || ""
          : decodeXmlEntities(value.replace(/<[^>]+>/g, ""));
        if (ref && decoded) cellsByColumn[ref] = decoded.trim();
      });
      const reference = String(cellsByColumn.A || "").trim();
      const post = String(cellsByColumn.B || "").trim();
      if (/^(ord|inv)-?\d+/i.test(reference) && post.length > 30) {
        examples.push({ reference, post });
      }
      const cells = Object.keys(cellsByColumn)
        .sort()
        .map((key) => cellsByColumn[key])
        .filter(Boolean);
      return cells.filter(Boolean).join(" | ");
    });
    sheetTexts.push(rows.filter(Boolean).join("\n"));
  }
  return {
    content: sheetTexts.join("\n\n").replace(/\s+\|/g, " |").trim(),
    examples
  };
}

function parseXlsxText(buffer) {
  return parseXlsxToneData(buffer).content;
}

function parseToneVoiceUpload({ name, fileName, dataUrl, text, supportingText }) {
  const rawName = String(name || "").trim();
  const rawFileName = String(fileName || "").trim();
  let content = String(text || "").trim();

  if (!content && dataUrl) {
    const [meta, base64 = ""] = String(dataUrl).split(",");
    const buffer = Buffer.from(base64, "base64");
    const lowerName = rawFileName.toLowerCase();
    if (lowerName.endsWith(".xlsx") || meta.includes("spreadsheetml")) {
      const parsed = parseXlsxToneData(buffer);
      content = parsed.content;
      return sanitizeSocialToneVoice({
        name: rawName || rawFileName.replace(/\.[^.]+$/, "") || "LinkedIn tone",
        fileName: rawFileName,
        content,
        supportingText,
        examples: parsed.examples
      });
    } else {
      content = buffer.toString("utf8");
    }
  }

  return sanitizeSocialToneVoice({
    name: rawName || rawFileName.replace(/\.[^.]+$/, "") || "LinkedIn tone",
    fileName: rawFileName,
    content,
    supportingText,
    examples: []
  });
}

let defaultSocialToneVoiceCache = null;

function getDefaultSocialToneVoice() {
  if (defaultSocialToneVoiceCache) return defaultSocialToneVoiceCache;

  try {
    if (fs.existsSync(DEFAULT_SOCIAL_TONE_FILE)) {
      const parsed = parseXlsxToneData(fs.readFileSync(DEFAULT_SOCIAL_TONE_FILE));
      defaultSocialToneVoiceCache = sanitizeSocialToneVoice({
        id: "matt-rutlidge-default",
        name: "Matt Rutlidge",
        fileName: "Tone of Voice - Linkedin - Corebridge.xlsx",
        content: parsed.content,
        supportingText: "",
        toneImage: "",
        examples: parsed.examples,
        createdAt: "2026-04-22T00:00:00.000Z",
        seeded: true
      });
      return defaultSocialToneVoiceCache;
    }
  } catch (error) {
    console.error("Could not load the default Social Post tone workbook.", error.message);
  }

  defaultSocialToneVoiceCache = sanitizeSocialToneVoice({
    id: "matt-rutlidge-default",
    name: "Matt Rutlidge",
    fileName: "",
    content: "Friendly, practical LinkedIn posts for completed signage work. Use natural hooks, short paragraphs, occasional emojis and plain language.",
    supportingText: "",
    toneImage: "",
    examples: [],
    createdAt: "2026-04-22T00:00:00.000Z",
    seeded: true
  });
  return defaultSocialToneVoiceCache;
}

function getSocialPostVoices(store = {}) {
  const deletedIds = new Set(
    (Array.isArray(store.socialPostDeletedToneVoiceIds) ? store.socialPostDeletedToneVoiceIds : [])
      .map((id) => String(id || ""))
      .filter(Boolean)
  );
  const savedVoices = (Array.isArray(store.socialPostToneVoices) ? store.socialPostToneVoices : []).map(sanitizeSocialToneVoice);
  const hasMattVoice = savedVoices.some(
    (voice) => String(voice.id) === "matt-rutlidge-default" || voice.name.toLowerCase() === "matt rutlidge"
  );
  const voices = hasMattVoice ? savedVoices : [getDefaultSocialToneVoice(), ...savedVoices];
  return voices.filter((voice) => !deletedIds.has(String(voice.id)));
}

function normalizePersonName(value = "") {
  return String(value || "")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function getRandomArrayItem(items = []) {
  if (!Array.isArray(items) || !items.length) return null;
  return items[Math.floor(Math.random() * items.length)] || items[0] || null;
}

function pickSocialPostVoiceForUser(user, voices = []) {
  const safeVoices = Array.isArray(voices) ? voices : [];
  if (!safeVoices.length) return null;
  const displayName = normalizePersonName(user?.displayName || "");
  if (displayName) {
    const exactMatch = safeVoices.find((voice) => normalizePersonName(voice.name) === displayName);
    if (exactMatch) return exactMatch;
    const partialMatch = safeVoices.find((voice) => {
      const voiceName = normalizePersonName(voice.name);
      return voiceName && (voiceName.includes(displayName) || displayName.includes(voiceName));
    });
    if (partialMatch) return partialMatch;
  }
  return getRandomArrayItem(safeVoices);
}

function getSocialPostToneSummary(voice) {
  const text = String(voice?.content || "").replace(/\s+/g, " ").trim();
  return text.slice(0, 20000);
}

function getSocialPostToneTraits(voice) {
  return String(voice?.supportingText || "").replace(/\s+/g, " ").trim().slice(0, 12000);
}

function getSocialPostTransformationExamples(voice) {
  return (Array.isArray(voice?.examples) ? voice.examples : [])
    .map((example) => ({
      reference: example.reference,
      finishedPost: String(example.post || "").slice(0, 4000)
    }))
    .slice(0, 40);
}

function classifySocialCustomer(customerName = "") {
  const name = String(customerName || "").toLowerCase();
  if (/\b(council|borough|district council|county council|city council|parish council|local authority)\b/i.test(name)) {
    return { type: "council", label: "council", avoid: ["business", "company", "brand"] };
  }
  if (/\b(leisure|leisure trust|leisure centre|sports centre|community centre)\b/i.test(name)) {
    return { type: "leisure organisation", label: "leisure organisation", avoid: ["business", "company"] };
  }
  if (/\b(school|academy|college|university|nursery)\b/i.test(name)) {
    return { type: "education", label: "school or education provider", avoid: ["business", "company"] };
  }
  if (/\b(nhs|hospital|health|medical centre|surgery|clinic)\b/i.test(name)) {
    return { type: "healthcare", label: "healthcare organisation", avoid: ["business", "company"] };
  }
  if (/\b(charity|foundation|trust|community interest|cic|association)\b/i.test(name)) {
    return { type: "charity or trust", label: "organisation", avoid: ["business", "company"] };
  }
  if (/\b(ltd|limited|plc|llp|group|services|solutions|studio|agency|retail|restaurant|bar|cafe|shop)\b/i.test(name)) {
    return { type: "business", label: "business", avoid: [] };
  }
  return { type: "organisation", label: "organisation", avoid: ["company"] };
}

function getSocialPostAiStatus() {
  const apiKey = String(process.env.OPENAI_API_KEY || "").trim();
  return {
    configured: Boolean(apiKey),
    model: String(process.env.SOCIAL_POST_AI_MODEL || "gpt-4o-mini").trim(),
    keyLength: apiKey ? apiKey.length : 0
  };
}

const SOCIAL_POST_DESCRIPTION_FINGERPRINTS = [
  "5500mm (w) x 650mm (h) x 85mm (d) 3mm Folded Aluminium Composite Sign Tray"
];

function isUsefulSocialText(value = "") {
  const text = String(value || "").replace(/\s+/g, " ").trim();
  if (text.length < 12) return false;
  if (/^(vat|tax|sales tax|discount|subtotal|total|balance|paid|installation|delivery|courier|0|none|n\/a)$/i.test(text)) return false;
  if (/^[\d\s.,$-]+$/.test(text)) return false;
  if (/^\d+\s*:\s*(vat|tax)$/i.test(text)) return false;
  return /[a-z]{4,}/i.test(text);
}

function matchesKnownSocialDescription(value = "") {
  const normalized = String(value || "").replace(/\s+/g, " ").trim().toLowerCase();
  return SOCIAL_POST_DESCRIPTION_FINGERPRINTS.some((fingerprint) =>
    normalized.includes(String(fingerprint || "").replace(/\s+/g, " ").trim().toLowerCase())
  );
}

function isSocialDescriptionKey(key = "") {
  const lowerKey = String(key || "").toLowerCase();
  if (/(vat|tax|price|cost|amount|total|subtotal|balance|locator|phone|email|postcode|zip)/i.test(lowerKey)) return false;
  return (
    lowerKey.includes("customerdescription") ||
    lowerKey.includes("descriptiontext") ||
    lowerKey.includes("orderdescription") ||
    lowerKey.includes("estimatedescription") ||
    lowerKey.includes("productdescription") ||
    lowerKey.includes("lineitemdescription") ||
    lowerKey.includes("itemdescription") ||
    lowerKey.includes("description") ||
    lowerKey.includes("specification") ||
    lowerKey.includes("notes") ||
    lowerKey.includes("memo") ||
    lowerKey.includes("product")
  );
}

function isSocialTechnicalKey(key = "") {
  const lowerKey = String(key || "").toLowerCase();
  if (/(vat|tax|price|cost|amount|total|subtotal|balance|locator|phone|email|postcode|zip)/i.test(lowerKey)) return false;
  return /(works?order|workorder|production|material|substrate|vinyl|film|colour|color|ink|print|laminat|finish|method|spec|size|height|width|dimension|precolou?r|pre-colou?r|metamark|contra|reflective|dibond|acm|foamex|foam pvc|aluminium|acrylic|polycarbonate|manifestation|graphic|panel|sign)/i.test(lowerKey);
}

function isSocialTechnicalText(value = "") {
  const text = normalizeSocialText(value);
  if (!isUsefulSocialText(text)) return false;
  if (/(vat|tax|subtotal|balance|invoice|payment)/i.test(text)) return false;
  return /(metamark|pre-?colou?r(?:ed)? vinyl|contra-?vision|reflective|one[- ]way|perforated|laminat|polymeric|monomeric|cast vinyl|wrap film|foam pvc|foamex|dibond|acm|aluminium composite|acrylic|polycarbonate|mm\b|colour\(s\)|printed vinyl|cut vinyl|plotter|digital print|vehicle livery|window graphic)/i.test(text);
}

function normalizeSocialText(value = "") {
  return decodeXmlEntities(value)
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/p>/gi, "\n")
    .replace(/<[^>]+>/g, " ")
    .replace(/\u00a0/g, " ")
    .replace(/\r/g, "")
    .replace(/[ \t]+/g, " ")
    .replace(/\n\s+/g, "\n")
    .trim();
}

function getSocialDescriptionCandidates(order = {}) {
  const fields = Array.isArray(order.debugFields) ? order.debugFields : [];
  const candidates = [];
  const pushCandidate = (source, value, key = "") => {
    const text = normalizeSocialText(value);
    if (!isUsefulSocialText(text)) return;
    if (candidates.some((candidate) => candidate.text.toLowerCase() === text.toLowerCase())) return;
    candidates.push({ source, key, text, score: scoreSocialDescription(key, text) });
  };

  pushCandidate("normalized order.description", order.description, "order.description");
  fields.forEach((field) => {
    const key = String(field.key || "");
    const value = field.value;
    if (isSocialDescriptionKey(key) || matchesKnownSocialDescription(value)) {
      pushCandidate("Corebridge field", value, key);
    }
  });

  return candidates
    .sort((left, right) => right.score - left.score)
    .slice(0, 20);
}

function scoreSocialDescription(key = "", text = "") {
  const lowerKey = String(key || "").toLowerCase();
  const lowerText = String(text || "").toLowerCase();
  let score = Math.min(String(text || "").length, 900) / 30;
  if (lowerKey.includes("customerdescription")) score += 35;
  if (lowerKey.includes("itemdescription") || lowerKey.includes("lineitemdescription")) score += 25;
  if (lowerKey.includes("description")) score += 20;
  if (lowerKey.includes("orderdestinationitem")) score += 15;
  if (lowerKey.includes("productdescription") || lowerKey.includes("estimatedescription")) score += 12;
  if (/(mm|aluminium|acrylic|vinyl|graphics|installed|illumina|led|tray|wall|floor|fascia|sign)/i.test(text)) score += 20;
  if (/(stonework|external|internal|folded|printed|raised|opal|returns|fret cut)/i.test(text)) score += 12;
  if (matchesKnownSocialDescription(text)) score += 200;
  if (lowerText.includes("vat") || lowerText.includes("tax")) score -= 55;
  if (lowerText.length < 30) score -= 15;
  return score;
}

function extractSocialOrderItems(order = {}) {
  const fields = Array.isArray(order.debugFields) ? order.debugFields : [];
  const groups = new Map();
  fields.forEach((field) => {
    const key = String(field.key || "").toLowerCase();
    const value = normalizeSocialText(field.value);
    const match = key.match(/(?:items?|orderdestinationitems?|estimateitems?|lineitems?)\.(\d+)\.(.+)$/i);
    if (!match) return;
    const group = groups.get(match[1]) || {};
    const leaf = match[2];
    const numericValue = Number(String(value || "").replace(/[^\d.-]/g, ""));
    if (/(vat|tax|subtotal|balance)/i.test(key)) return;
    if (leaf.includes("category") && !/vat|tax/i.test(value)) group.category = value;
    if ((leaf.includes("description") || leaf.includes("customerdescription")) && isUsefulSocialText(value)) group.description = value;
    if (!group.description && (leaf.includes("name") || leaf.includes("title") || leaf.includes("product")) && value.length > 22) group.description = value;
    if (leaf.includes("quantity")) group.quantity = value;
    if (Number.isFinite(numericValue) && numericValue > 0) {
      if (/(price|amount|total|extended|lineprice|linetotal|sell|revenue)/i.test(leaf)) {
        group.value = Math.max(Number(group.value || 0), numericValue);
      }
      if (leaf.includes("quantity")) group.quantityValue = numericValue;
    }
    groups.set(match[1], group);
  });

  const items = [...groups.values()]
    .filter((item) => isUsefulSocialText(item.description) || (isUsefulSocialText(item.category) && !/vat|tax/i.test(item.category)))
    .map((item) => ({
      ...item,
      category: /vat|tax/i.test(item.category || "") ? "" : item.category,
      description: item.description || item.category || "",
      value: Number(item.value || 0),
      quantityValue: Number(item.quantityValue || String(item.quantity || "").replace(/[^\d.-]/g, "") || 0)
    }))
    .slice(0, 12);
  if (items.length) return items;
  const candidates = getSocialDescriptionCandidates(order);
  return candidates.slice(0, 3).map((candidate) => ({ category: "", description: candidate.text, quantity: "" }));
}

function getSocialLineItemBriefs(items = []) {
  const rankedItems = items
    .map((item, index) => ({ ...item, originalIndex: index }))
    .sort((left, right) => {
      const leftText = `${left.category || ""} ${left.description || ""}`.toLowerCase();
      const rightText = `${right.category || ""} ${right.description || ""}`.toLowerCase();
      const leftAdmin = /(delivery|courier|install|installation|attend site|survey|artwork|setup labour|bought in)/i.test(leftText) ? 1 : 0;
      const rightAdmin = /(delivery|courier|install|installation|attend site|survey|artwork|setup labour|bought in)/i.test(rightText) ? 1 : 0;
      if (leftAdmin !== rightAdmin) return leftAdmin - rightAdmin;
      if (Number(right.value || 0) !== Number(left.value || 0)) return Number(right.value || 0) - Number(left.value || 0);
      if (Number(right.quantityValue || 0) !== Number(left.quantityValue || 0)) return Number(right.quantityValue || 0) - Number(left.quantityValue || 0);
      return left.originalIndex - right.originalIndex;
    });
  return rankedItems.map((item, index) => {
    const description = cleanSocialPostSpec(item.description || "");
    const category = cleanSocialPostSpec(item.category || "");
    const combined = `${category} ${description}`.toLowerCase();
    let focusScore = Math.min(description.length / 80, 6);
    if (/(fascia|sign tray|illuminat|led|wall|floor|window|wrap|plinth|prize wheel|display|graphics|acrylic|aluminium)/i.test(combined)) focusScore += 3;
    if (/(delivery|install|installation|attend site|survey|artwork|setup labour|bought in)/i.test(combined)) focusScore -= 2;
    return {
      itemNumber: index + 1,
      originalItemNumber: item.originalIndex + 1,
      category: item.category || "",
      quantity: item.quantity || "",
      quantityValue: Number(item.quantityValue || 0),
      estimatedValue: Number(item.value || 0),
      description,
      suggestedTreatment: focusScore >= 4 ? "feature or mention separately" : "skim, group lightly or omit if it makes the post too long"
    };
  });
}

function extractDescriptionPullLines(order = {}) {
  const fields = Array.isArray(order.debugFields) ? order.debugFields : [];
  const groups = new Map();

  function scoreDescriptionField(leaf, value) {
    let score = 0;
    if (/customerdescription/i.test(leaf)) score += 80;
    if (/customer.description/i.test(leaf)) score += 70;
    if (/descriptiontext/i.test(leaf)) score += 45;
    if (/lineitemdescription|itemdescription|productdescription/i.test(leaf)) score += 30;
    if (/description/i.test(leaf)) score += 15;
    if (/notes|memo/i.test(leaf)) score += 5;
    if (/<\/?[a-z][\s\S]*>/i.test(String(value || ""))) score += 4;
    score += Math.min(String(value || "").length, 1600) / 1600;
    return score;
  }

  function scoreNameField(leaf) {
    return scoreCoreBridgeLineItemNameField(leaf);
  }

  function scoreQuantityField(leaf) {
    if (/^quantity$/i.test(leaf)) return 60;
    if (/lineitemquantity|itemquantity|orderedquantity/i.test(leaf)) return 45;
    if (/qty/i.test(leaf)) return 35;
    return 0;
  }

  fields.forEach((field) => {
    const key = String(field.key || "");
    const lowerKey = key.toLowerCase();
    const value = normalizeSocialText(field.value);
    const match = matchCoreBridgeLineItemField(lowerKey);
    if (!match || !value) return;

    const group = groups.get(match.indexKey) || {
      index: match.index,
      name: "",
      nameScore: -1,
      quantity: "",
      quantityScore: -1,
      description: "",
      descriptionScore: -1
    };
    const leaf = match.leaf;

    if (
      /(customerdescription|descriptiontext|lineitemdescription|itemdescription|productdescription|description|notes|memo)/i.test(leaf) &&
      isUsefulSocialText(value)
    ) {
      const nextScore = scoreDescriptionField(leaf, field.value);
      if (nextScore > group.descriptionScore) {
        group.description = value;
        group.descriptionScore = nextScore;
      }
    }

    const nameFieldScore = scoreNameField(leaf);
    if (
      nameFieldScore > 0 &&
      !/(category|vat|tax|price|cost|amount|total|subtotal|balance)/i.test(leaf)
    ) {
      const nextScore = nameFieldScore;
      if (nextScore > group.nameScore && !isCoreBridgeCategoryCode(value) && !isGenericProFormaName(value)) {
        group.name = value;
        group.nameScore = nextScore;
      }
    }

    if (/(quantity|qty)/i.test(leaf)) {
      const nextScore = scoreQuantityField(leaf);
      if (nextScore > group.quantityScore) {
        group.quantity = value;
        group.quantityScore = nextScore;
      }
    }

    groups.set(match.indexKey, group);
  });

  const lines = [...groups.values()]
    .filter((group) => isUsefulSocialText(group.description))
    .sort((left, right) => left.index - right.index)
    .map((group) => ({
      lineItemName: group.name || `Line Item ${group.index + 1}`,
      quantity: group.quantity || "",
      customerDescription: group.description
    }));

  if (lines.length) return lines;

  return getSocialDescriptionCandidates(order).slice(0, 8).map((candidate, index) => ({
    lineItemName: candidate.key || `Description ${index + 1}`,
    quantity: "",
    customerDescription: candidate.text
  }));
}

function formatDescriptionPullText(payload = {}) {
  const heading = `${payload.customerName || "Unknown Customer"} - ${payload.orderReference || ""}`.trim();
  const sections = (payload.lines || []).map((line) =>
    [
      line.quantity ? `Qty: ${line.quantity}` : "",
      `${line.lineItemName || "-"}`,
      `${line.customerDescription || "-"}`
    ]
      .filter(Boolean)
      .join("\n")
  );
  return [heading, "", ...sections].join("\n\n").trim();
}

function parseMoneyValue(value) {
  const numeric = Number(String(value ?? "").replace(/[^\d.-]/g, ""));
  return Number.isFinite(numeric) ? numeric : 0;
}

function inspectProFormaMoneyValue(value) {
  const raw = String(value ?? "").trim();
  if (!raw || /^(true|false|null|undefined|n\/a)$/i.test(raw)) return null;
  const normalized = raw.replace(/,/g, "").replace(/[\u00A3\s]/gu, "");
  if (!/^-?\d+(?:\.\d+)?$/.test(normalized)) return null;
  const amount = Number(normalized);
  if (!Number.isFinite(amount)) return null;
  return {
    amount,
    raw,
    integerOnly: /^-?\d+$/.test(normalized),
    hasCurrency: raw.includes("\u00A3"),
    hasDecimals: /[\.,]\d{2,}\b/.test(raw),
    hasFormatting: /[\u00A3,]/u.test(raw) || /\.\d+\b/.test(raw)
  };
}

function getProFormaMoneyConfidence(meta, key = "") {
  const text = String(key || "");
  let score = 0;
  if (meta.hasCurrency) score += 24;
  if (meta.hasDecimals) score += 20;
  if (meta.hasFormatting) score += 8;
  if (meta.integerOnly && Math.abs(meta.amount) >= 1000) score -= 38;
  if (meta.integerOnly && Math.abs(meta.amount) >= 10000) score -= 28;
  if (/(price|amount|total|subtotal|vat|tax|balance|discount|paid|due|sell)/i.test(text)) score += 10;
  if (/(id|code|account|class|type|number|locator|sequence|sort|status|quantity|qty|version)/i.test(text)) score -= 60;
  return score;
}

function shouldAcceptProFormaMoneyValue(meta, key = "") {
  if (!meta || !Number.isFinite(meta.amount) || meta.amount === 0) return false;
  const text = String(key || "");
  if (/(id|code|account|class|type|number|locator|sequence|sort|status|version)/i.test(text)) return false;
  if (meta.hasCurrency || meta.hasDecimals) return true;
  if (!meta.integerOnly) return true;
  return /(unitprice|priceperitem|sellprice|sellunit|lineitemprice|priceeach|itemtotal|linetotal|extendedprice|extendedamount|lineprice|lineamount|subtotal|pretax|pre-tax|taxexclusive|nettotal|vatamount|vattotal|taxtotal|taxamount|grandtotal|ordertotal|invoiceamount|totalpaid|amountpaid|balancedue|amountdue|discountamount|discounttotal)/i.test(text);
}

function scoreProFormaUnitPriceField(leaf) {
  if (/^orderitem\.priceunitpretax$/i.test(leaf)) return 340;
  if (/^orderitem\.pricepretaxtaxable$/i.test(leaf)) return 315;
  if (/^orderitem\.pricepretax$/i.test(leaf)) return 310;
  if (/^orderitem\.pricecomponent$/i.test(leaf)) return 250;
  if (/^orderitem\.sellpriceperitem$/i.test(leaf)) return 320;
  if (/^orderitem\.priceperitem$/i.test(leaf)) return 300;
  if (/^orderitem\.priceprediscount$/i.test(leaf)) return 18;
  if (/^orderitem\.components\.0\.sellpriceperitem$/i.test(leaf)) return 260;
  if (/^orderitem\.components\.0\.priceperitem$/i.test(leaf)) return 220;
  if (/pricewithallchildren/i.test(leaf)) return 130;
  if (/sellingprice/i.test(leaf)) return 110;
  if (/unitprice|priceperitem|sellprice|sellunit/i.test(leaf)) return 80;
  if (/lineitemprice|priceeach/i.test(leaf)) return 70;
  if (/pricecomputed|pricepretax|priceunitpretax|taxinfo.*price/i.test(leaf)) return 42;
  if (/^price$/i.test(leaf)) return 50;
  return 0;
}

function scoreProFormaLineTotalField(leaf) {
  if (/^orderitem\.priceunitpretax$/i.test(leaf)) return 26;
  if (/^orderitem\.priceprediscount$/i.test(leaf)) return 320;
  if (/^orderitem\.pricepretaxtaxable$/i.test(leaf)) return 300;
  if (/^orderitem\.pricepretax$/i.test(leaf)) return 290;
  if (/^orderitem\.pricecomponent$/i.test(leaf)) return 240;
  if (/^orderitem\.sellpriceperitem$/i.test(leaf)) return 24;
  if (/^orderitem\.priceperitem$/i.test(leaf)) return 20;
  if (/^orderitem\.components\.0\.sellpriceperitem$/i.test(leaf)) return 12;
  if (/^orderitem\.components\.0\.priceperitem$/i.test(leaf)) return 10;
  if (/pricewithallchildren/i.test(leaf)) return 132;
  if (/sellingprice/i.test(leaf)) return 112;
  if (/pricetotal/i.test(leaf)) return 108;
  if (/itemtotal/i.test(leaf)) return 95;
  if (/linetotal|extended|extendedprice|extendedamount|lineprice|lineamount/i.test(leaf)) return 90;
  if (/pricecomputed|pricepretax|priceunitpretax|taxinfo.*price/i.test(leaf)) return 38;
  if (/total|amount|sell|revenue|price/i.test(leaf)) return 40;
  return 0;
}

function scoreProFormaRawMoneyField(leaf = "") {
  let score = 0;
  if (/^orderitem\.priceunitpretax$/i.test(leaf)) score += 350;
  if (/^orderitem\.priceprediscount$/i.test(leaf)) score += 360;
  if (/^orderitem\.pricepretaxtaxable$/i.test(leaf)) score += 340;
  if (/^orderitem\.pricepretax$/i.test(leaf)) score += 332;
  if (/^orderitem\.pricecomponent$/i.test(leaf)) score += 280;
  if (/^orderitem\.sellpriceperitem$/i.test(leaf)) score += 340;
  if (/^orderitem\.priceperitem$/i.test(leaf)) score += 320;
  if (/^orderitem\.components\.0\.sellpriceperitem$/i.test(leaf)) score += 320;
  if (/^orderitem\.components\.0\.priceperitem$/i.test(leaf)) score += 260;
  if (/pricewithallchildren/i.test(leaf)) score += 150;
  else if (/pricetotal/i.test(leaf)) score += 122;
  else if (/(pre.?discount|post.?discount|sellingprice|sellprice|unitprice|priceperitem|itemtotal|linetotal|extendedamount|extendedprice|lineamount|lineprice)/i.test(leaf)) score += 90;
  else if (/(price|amount|total|sell|revenue)/i.test(leaf)) score += 48;
  if (/(components?|childcomponents?)\./i.test(leaf)) score += 12;
  if (/assemblydatajson/i.test(leaf)) score -= 8;
  if (/(machine|labou?r|labor|material|perimeter|area|sheet|time|minutes?|hours?)/i.test(leaf)) score -= 28;
  if (/(pricecomputed|taxinfo.*price)/i.test(leaf)) score -= 18;
  else if (/(pricepretax)/i.test(leaf) && !/^orderitem\.priceunitpretax$/i.test(leaf)) score -= 18;
  if (/(discounttable|markuptable|minimumprice|partcost|sourcedgoods)/i.test(leaf)) score -= 40;
  return score;
}

function isPreferredProFormaSellLeaf(leaf = "") {
  return /^orderitem\.sellpriceperitem$/i.test(String(leaf || "").trim())
    || /^orderitem\.priceunitpretax$/i.test(String(leaf || "").trim())
    || /^orderitem\.priceperitem$/i.test(String(leaf || "").trim())
    || /^orderitem\.priceprediscount$/i.test(String(leaf || "").trim())
    || /^orderitem\.pricepretaxtaxable$/i.test(String(leaf || "").trim())
    || /^orderitem\.pricepretax$/i.test(String(leaf || "").trim())
    || /^orderitem\.pricecomponent$/i.test(String(leaf || "").trim())
    || /^orderitem\.components\.0\.sellpriceperitem$/i.test(String(leaf || "").trim())
    || /^components\.0\.sellpriceperitem$/i.test(String(leaf || "").trim())
    || /^orderitem\.components\.0\.priceperitem$/i.test(String(leaf || "").trim())
    || /^components\.0\.priceperitem$/i.test(String(leaf || "").trim());
}

function isGenericProFormaName(value = "") {
  const text = String(value || "").trim();
  if (!text) return true;
  return /^(item\s*\d+|line item\s*\d+|panel with vinyl print to surface\.?|stand-?offs?,? screw covers?,? hanging kits? ?&? holes?|category|graphics)$/i.test(text);
}

function normalizeCoreBridgeFieldName(value = "") {
  return String(value || "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function normalizeCoreBridgeScoredFieldName(value = "") {
  let compact = normalizeCoreBridgeFieldName(value);
  let changed = true;
  while (changed) {
    changed = false;
    for (const suffix of ["displayvalue", "displaytext", "value", "text", "label"]) {
      if (compact.endsWith(suffix) && compact.length > suffix.length) {
        compact = compact.slice(0, -suffix.length);
        changed = true;
        break;
      }
    }
  }
  return compact;
}

function scoreCoreBridgeLineItemNameField(leaf = "") {
  const compact = normalizeCoreBridgeScoredFieldName(leaf);
  if (compact.includes("lineitemname")) return 180;
  if (compact.includes("orderitemname")) return 150;
  if (compact.includes("itemname")) return 135;
  if (compact.includes("productname")) return 100;
  if (compact.endsWith("name")) return 45;
  if (compact.endsWith("title")) return 35;
  return 0;
}

function scoreCoreBridgeLineItemCategoryField(leaf = "", value = "") {
  const compact = normalizeCoreBridgeScoredFieldName(leaf);
  const text = String(value || "").trim();
  let score = 0;
  if (compact.includes("categoryname")) score = 180;
  else if (compact.includes("categoriesname")) score = 180;
  else if (compact.includes("lineitemcategory")) score = 155;
  else if (compact.includes("orderitemcategory")) score = 145;
  else if (compact.includes("itemcategory")) score = 135;
  else if (compact.endsWith("category")) score = 115;
  else if (compact.endsWith("categories")) score = 115;
  else if (compact.includes("category") || compact.includes("categories")) score = 70;
  if (isCoreBridgeCategoryCode(text)) score -= 80;
  return score;
}

function matchCoreBridgeLineItemField(key = "") {
  const parts = String(key || "").toLowerCase().split(".").filter(Boolean);
  for (let anchorIndex = 0; anchorIndex < parts.length; anchorIndex += 1) {
    const anchor = normalizeCoreBridgeFieldName(parts[anchorIndex]);
    const isItemAnchor = ["item", "items", "lineitem", "lineitems", "estimateitem", "estimateitems", "orderitem", "orderitems", "orderdestinationitem", "orderdestinationitems"].some((suffix) =>
      anchor === suffix || anchor.endsWith(suffix)
    );
    if (!isItemAnchor) continue;
    const itemIndex = parts.findIndex((part, index) => index > anchorIndex && /^\d+$/.test(part));
    if (itemIndex === -1 || itemIndex >= parts.length - 1) continue;
    return {
      indexKey: parts[itemIndex],
      index: Number(parts[itemIndex]),
      leaf: parts.slice(itemIndex + 1).join(".")
    };
  }
  return null;
}

function getCoreBridgeFieldParentKey(key = "") {
  const parts = String(key || "").toLowerCase().split(".").filter(Boolean);
  if (parts.length <= 1) return "";
  return parts.slice(0, -1).join(".");
}

function buildCoreBridgeCategoryNameLookup(fields = []) {
  const groups = new Map();

  fields.forEach((field) => {
    const key = String(field.key || "").toLowerCase();
    const value = normalizeSocialText(field.value);
    if (!key.includes("categor") || !value) return;

    const compactKey = normalizeCoreBridgeScoredFieldName(key);
    const parentKey = getCoreBridgeFieldParentKey(key);
    if (!parentKey) return;

    const group = groups.get(parentKey) || { id: "", name: "", nameScore: -1 };
    if (/(?:category)?id$/.test(compactKey) && isCoreBridgeCategoryCode(value)) {
      group.id = value;
    }

    const nameScore = scoreCoreBridgeLineItemCategoryField(key, value);
    if (nameScore > group.nameScore && !isCoreBridgeCategoryCode(value)) {
      group.name = value;
      group.nameScore = nameScore;
    }

    groups.set(parentKey, group);
  });

  const lookup = new Map();
  groups.forEach((group) => {
    if (group.id && group.name) lookup.set(String(group.id), group.name);
  });
  return lookup;
}

function isGenericProFormaDescription(value = "") {
  const text = String(value || "").trim();
  if (!text) return true;
  if (/^cm$/i.test(text)) return true;
  if (text.length <= 3 && /^[A-Z0-9]+$/.test(text)) return true;
  return false;
}

function shouldIgnoreProFormaMoneyField(leaf = "") {
  const text = String(leaf || "").trim();
  if (/^orderitem\.priceunitpretax$/i.test(text)) return false;
  if (/^orderitem\.priceprediscount$/i.test(text)) return false;
  if (/^orderitem\.pricepretaxtaxable$/i.test(text)) return false;
  if (/^orderitem\.pricepretax$/i.test(text)) return false;
  if (/^orderitem\.pricecomponent$/i.test(text)) return false;
  return /(cost|margin|markup|discounttable|discountamount|discounttotal|discount|markuptable|partcost|setup fee|sourcedgoods|minimumprice|expenseaccount|incomeaccount|id$|classtype|account|locator|version|sequence)/i.test(text);
}

function extractProFormaAssemblyMoneyCandidates(value, leaf = "") {
  const raw = String(value || "").trim();
  if (!raw.startsWith("{")) return [];

  try {
    const parsed = JSON.parse(raw);
    const results = [];

    function visit(node, pathParts = []) {
      if (Array.isArray(node)) {
        node.forEach((entry, index) => visit(entry, [...pathParts, String(index)]));
        return;
      }
      if (!node || typeof node !== "object") return;

      Object.entries(node).forEach(([key, next]) => {
        const nextPath = [...pathParts, key];
        if (next && typeof next === "object" && Object.prototype.hasOwnProperty.call(next, "Value")) {
          const fullKey = leaf + "." + nextPath.join(".") + ".Value";
          const moneyMeta = inspectProFormaMoneyValue(next.Value);
          if (moneyMeta && shouldAcceptProFormaMoneyValue(moneyMeta, fullKey) && !shouldIgnoreProFormaMoneyField(fullKey)) {
            results.push({ key: fullKey, amount: moneyMeta.amount, meta: moneyMeta });
          }
        }
        visit(next, nextPath);
      });
    }

    visit(parsed);
    return results;
  } catch (error) {
    return [];
  }
}

function extractCoreBridgeMediaAssets(order = {}) {
  const fields = Array.isArray(order.debugFields) ? order.debugFields : [];
  const assets = [];

  fields.forEach((field) => {
    const key = String(field.key || "");
    const value = String(field.value || "").trim();
    if (!value) return;

    const looksLikeFile = /\.(png|jpg|jpeg|svg|webp|pdf)(\?|$)/i.test(value);
    const looksLikeUrl = /^https?:\/\//i.test(value);
    const fileishKey = /(file|document|attachment|asset|image|media|artwork|logo|accredit)/i.test(key);
    if (!(looksLikeFile || (looksLikeUrl && fileishKey))) return;

    assets.push({
      key,
      url: value,
      type: /\.(pdf)(\?|$)/i.test(value) ? "pdf" : "image"
    });
  });

  return assets
    .filter((asset, index, array) => array.findIndex((entry) => entry.url === asset.url) === index)
    .sort((left, right) => {
      const leftScore = /(accredit|nhs|dementia|constructionline|chas|pasma|ipaf|fespa)/i.test(left.key + " " + left.url) ? 2 : 0;
      const rightScore = /(accredit|nhs|dementia|constructionline|chas|pasma|ipaf|fespa)/i.test(right.key + " " + right.url) ? 2 : 0;
      return rightScore - leftScore;
    })
    .slice(0, 20);
}

function getProFormaTargetSubtotal(order = {}) {
  const totals = extractProFormaTotals(order, 0, 0);
  const reconstructedSubtotal = Math.round(((Number(totals.preTaxTotal) || 0) + (Number(totals.discountAmount) || 0)) * 100) / 100;
  return Number(Math.max(Number(totals.subtotal) || 0, reconstructedSubtotal || 0, Number(totals.preTaxTotal) || 0));
}

function extractProFormaTotals(order = {}, subtotal = 0, vatRate = 20) {
  const fields = Array.isArray(order.debugFields) ? order.debugFields : [];
  const totals = {
    subtotal: 0,
    subtotalScore: -1,
    discountAmount: 0,
    discountScore: -1,
    preTaxTotal: 0,
    preTaxScore: -1,
    vatAmount: 0,
    vatScore: -1,
    total: 0,
    totalScore: -1,
    totalPaid: 0,
    totalPaidScore: -1,
    balanceDue: 0,
    balanceDueScore: -1
  };

  fields.forEach((field) => {
    const key = String(field.key || "").toLowerCase();
    if (/(?:items?|orderdestinationitems?|estimateitems?|lineitems?|components?|childcomponents?)\./i.test(key)) return;
    const moneyMeta = inspectProFormaMoneyValue(field.value);
    if (!moneyMeta || !shouldAcceptProFormaMoneyValue(moneyMeta, key)) return;
    const value = moneyMeta.amount;

    if (/(orderdiscount|discountamount|discounttotal|discount)/i.test(key)) {
      const score = /orderdiscount/i.test(key) ? 95 : 70;
      if (score > totals.discountScore) {
        totals.discountAmount = Math.abs(value);
        totals.discountScore = score;
      }
      return;
    }

    if (value < 0) return;

    if (/(pretax|pre-tax|taxexclusive|nettotal|subtotalafterdiscount|subtotallessdiscount)/i.test(key)) {
      const score = /pretax|pre-tax/i.test(key) ? 95 : 75;
      if (score > totals.preTaxScore) {
        totals.preTaxTotal = value;
        totals.preTaxScore = score;
      }
      return;
    }

    if (/(subtotal|sub total)/i.test(key) && !/(pretax|pre-tax|afterdiscount|lessdiscount)/i.test(key)) {
      const score = /^subtotal$/i.test(key.split(".").slice(-1)[0] || "") ? 95 : 70;
      if (score > totals.subtotalScore) {
        totals.subtotal = value;
        totals.subtotalScore = score;
      }
      return;
    }

    if (/(vatamount|vattotal|taxtotal|taxamount|sales tax)/i.test(key)) {
      const score = /vatamount|vattotal/i.test(key) ? 95 : 80;
      if (score > totals.vatScore) {
        totals.vatAmount = value;
        totals.vatScore = score;
      }
      return;
    }

    if (/(totalpaid|amountpaid|paidtotal|paymentreceived|paymentsreceived)/i.test(key)) {
      const score = /totalpaid|amountpaid/i.test(key) ? 95 : 80;
      if (score > totals.totalPaidScore) {
        totals.totalPaid = value;
        totals.totalPaidScore = score;
      }
      return;
    }

    if (/(balancedue|amountdue|outstanding|balance)/i.test(key) && !/(openingbalance|balancebroughtforward)/i.test(key)) {
      const score = /balancedue|amountdue/i.test(key) ? 95 : 70;
      if (score > totals.balanceDueScore) {
        totals.balanceDue = value;
        totals.balanceDueScore = score;
      }
      return;
    }

    if (/(grandtotal|ordertotal|invoiceamount|total)/i.test(key) && !/(subtotal|vat|tax|paid|balance|discount|pretax|pre-tax)/i.test(key)) {
      const score = /grandtotal|ordertotal/i.test(key) ? 95 : 60;
      if (score > totals.totalScore) {
        totals.total = value;
        totals.totalScore = score;
      }
    }
  });

  const resolvedSubtotal = totals.subtotalScore >= 0 ? totals.subtotal : subtotal;
  const derivedDiscount = resolvedSubtotal > 0 && totals.preTaxScore >= 0
    ? Math.max(Math.round((resolvedSubtotal - totals.preTaxTotal) * 100) / 100, 0)
    : 0;
  const explicitDiscount = totals.discountScore >= 0 ? totals.discountAmount : 0;
  const discountCapBase = Math.max(resolvedSubtotal, totals.preTaxTotal, totals.total, 0);
  const sanitizedExplicitDiscount = explicitDiscount > 0 && (discountCapBase <= 0 || explicitDiscount <= discountCapBase + 0.02)
    ? explicitDiscount
    : 0;
  const resolvedDiscount = resolvedSubtotal > 0 && totals.preTaxScore >= 0
    ? derivedDiscount
    : sanitizedExplicitDiscount;
  const explicitGrossLessVat = totals.totalScore >= 0 && totals.vatScore >= 0
    ? Math.max(Math.round((totals.total - totals.vatAmount) * 100) / 100, 0)
    : 0;
  const explicitGrossAtRate = totals.totalScore >= 0 && Number(vatRate) > 0
    ? Math.max(Math.round((totals.total / (1 + (Number(vatRate) / 100))) * 100) / 100, 0)
    : 0;
  const resolvedPreTax = totals.preTaxScore >= 0
    ? totals.preTaxTotal
    : resolvedSubtotal > 0
      ? Math.max(Math.round((resolvedSubtotal - resolvedDiscount) * 100) / 100, 0)
      : explicitGrossLessVat || explicitGrossAtRate;
  const resolvedVat = totals.vatScore >= 0 ? totals.vatAmount : Math.round(resolvedPreTax * (vatRate / 100) * 100) / 100;
  const resolvedTotal = totals.totalScore >= 0 ? totals.total : Math.round((resolvedPreTax + resolvedVat) * 100) / 100;
  const resolvedTotalPaid = totals.totalPaidScore >= 0 ? totals.totalPaid : 0;
  const resolvedBalanceDue = totals.balanceDueScore >= 0 ? totals.balanceDue : Math.max(Math.round((resolvedTotal - resolvedTotalPaid) * 100) / 100, 0);

  return {
    subtotal: resolvedSubtotal,
    discountAmount: resolvedDiscount,
    preTaxTotal: resolvedPreTax,
    vatAmount: resolvedVat,
    total: resolvedTotal,
    totalPaid: resolvedTotalPaid,
    balanceDue: resolvedBalanceDue
  };
}

function resolveCoreBridgeJobTotalExVat(order = {}, fallbackSubtotal = 0) {
  const totals = extractProFormaTotals(order, fallbackSubtotal, pickProFormaVatRate(order));
  const directValue = Number(order.jobTotalExVat || order.preTaxTotal || order.subtotal || 0);
  const candidates = [
    totals.preTaxTotal,
    totals.subtotal,
    fallbackSubtotal,
    directValue,
    totals.total && totals.vatAmount ? totals.total - totals.vatAmount : 0,
    totals.total && Number(pickProFormaVatRate(order)) > 0 ? totals.total / (1 + (Number(pickProFormaVatRate(order)) / 100)) : 0
  ];
  const value = candidates.find((candidate) => Number.isFinite(Number(candidate)) && Number(candidate) > 0);
  return value ? Math.round(Number(value) * 100) / 100 : 0;
}

function extractProFormaLineItems(order = {}) {
  const fields = Array.isArray(order.debugFields) ? order.debugFields : [];
  const groups = new Map();
  const targetSubtotal = getProFormaTargetSubtotal(order);
  const categoryNameById = buildCoreBridgeCategoryNameLookup(fields);

  fields.forEach((field) => {
    const key = String(field.key || "");
    const lowerKey = key.toLowerCase();
    const match = matchCoreBridgeLineItemField(lowerKey);
    if (!match) return;
    const leaf = match.leaf;

    const index = match.index;
    const textValue = normalizeSocialText(field.value);
    const group = groups.get(match.indexKey) || {
      index,
      name: "",
      nameScore: -1,
      category: "",
      categoryId: "",
      categoryScore: -1,
      quantity: "",
      quantityScore: -1,
      description: "",
      descriptionScore: -1,
      unitPrice: 0,
      unitPriceScore: -1,
      lineTotal: 0,
      lineTotalScore: -1,
      moneyCandidates: [],
      rawMoneyFields: [],
      directSellCandidate: null,
      directSellAmount: 0,
      directSellLeaf: "",
      directSellScore: -1
    };

    if (/assemblydatajson/i.test(leaf)) {
      const assemblyCandidates = extractProFormaAssemblyMoneyCandidates(field.value, leaf);
      assemblyCandidates.forEach((candidate) => {
        const moneyConfidence = getProFormaMoneyConfidence(candidate.meta, candidate.key);
        let unitPriceScore = scoreProFormaUnitPriceField(candidate.key) + moneyConfidence + 14;
        let lineTotalScore = scoreProFormaLineTotalField(candidate.key) + moneyConfidence + 10;
        if (/prediscount|pre.?discount|postdiscount/i.test(candidate.key)) {
          unitPriceScore += 20;
          lineTotalScore += 20;
        }
        if (/price\.value|price$/i.test(candidate.key)) unitPriceScore += 24;
        if (/itemtotal|linetotal|extendedprice|extendedamount/i.test(candidate.key)) lineTotalScore += 28;
        if (unitPriceScore > group.unitPriceScore) {
          group.unitPrice = candidate.amount;
          group.unitPriceScore = unitPriceScore;
        }
        if (lineTotalScore > group.lineTotalScore) {
          group.lineTotal = candidate.amount;
          group.lineTotalScore = lineTotalScore;
        }
        const candidateScore = Math.max(unitPriceScore, lineTotalScore);
      if (candidateScore > 0) {
        group.moneyCandidates.push({
          rawValue: candidate.amount,
            raw: candidate.meta.raw,
            unitPrice: unitPriceScore > 0 ? candidate.amount : 0,
            lineTotal: lineTotalScore > 0 ? candidate.amount : 0,
            score: candidateScore,
            leaf: candidate.key
          });
        }
      if (isPreferredProFormaSellLeaf(candidate.key)) {
          const preferredScore = candidateScore + 500;
          if (preferredScore > group.directSellScore) {
            group.directSellAmount = candidate.amount;
            group.directSellLeaf = candidate.key;
            group.directSellScore = preferredScore;
          }
        }
      });
      groups.set(match.indexKey, group);
      return;
    }

    const isNestedComponentField = /(^|\.)(components?|childcomponents?)\./i.test(leaf);

    const nameFieldScore = scoreCoreBridgeLineItemNameField(leaf);
    if (
      nameFieldScore > 0 &&
      !/(category|vat|tax|price|cost|amount|total|subtotal|balance)/i.test(leaf)
      && !isNestedComponentField
    ) {
      const nextScore = nameFieldScore;
      if (textValue && nextScore > group.nameScore && !isCoreBridgeCategoryCode(textValue) && !isGenericProFormaName(textValue)) {
        group.name = textValue;
        group.nameScore = nextScore;
      }
    }

    if (
      !group.name &&
      /(lineitemdescription|itemdescription|productdescription|^orderitem\.description$)/i.test(leaf) &&
      textValue &&
      textValue.length <= 90 &&
      !isGenericProFormaDescription(textValue) &&
      !isGenericProFormaName(textValue) &&
      !isCoreBridgeCategoryCode(textValue) &&
      !isNestedComponentField
    ) {
      group.name = textValue;
      group.nameScore = 30;
    }

    const categoryFieldScore = scoreCoreBridgeLineItemCategoryField(leaf, textValue);
    if (categoryFieldScore > 0 && textValue && isCoreBridgeCategoryCode(textValue)) {
      group.categoryId = textValue;
    } else if (categoryFieldScore > 0 && textValue) {
      const nextScore = categoryFieldScore;
      if (nextScore > group.categoryScore) {
        group.category = textValue;
        group.categoryScore = nextScore;
      }
    }

    if (
      /(customerdescription|descriptiontext|lineitemdescription|itemdescription|productdescription|description|notes|memo)/i.test(leaf) &&
      textValue
      && !isGenericProFormaDescription(textValue)
      && !isNestedComponentField
    ) {
      const nextScore =
        /^orderitem\.description$/i.test(leaf) ? 110 :
        /customerdescription/i.test(leaf) ? 90 :
        /descriptiontext/i.test(leaf) ? 70 :
        /lineitemdescription|itemdescription|productdescription/i.test(leaf) ? 55 : 25;
      if (nextScore > group.descriptionScore) {
        group.description = textValue;
        group.descriptionScore = nextScore;
      }
    }

    if (/(quantity|qty)/i.test(leaf)) {
      const nextScore = /^quantity$/i.test(leaf) ? 60 : 35;
      if (textValue && nextScore > group.quantityScore) {
        group.quantity = textValue;
        group.quantityScore = nextScore;
      }
    }

    const moneyMeta = inspectProFormaMoneyValue(field.value);
    if (moneyMeta && shouldAcceptProFormaMoneyValue(moneyMeta, leaf) && !shouldIgnoreProFormaMoneyField(leaf)) {
      const moneyValue = moneyMeta.amount;
      const moneyConfidence = getProFormaMoneyConfidence(moneyMeta, leaf);
      let unitPriceScore = scoreProFormaUnitPriceField(leaf) + moneyConfidence;
      let lineTotalScore = scoreProFormaLineTotalField(leaf) + moneyConfidence;
      if (/pricewithallchildren/i.test(leaf)) {
        unitPriceScore += 24;
        lineTotalScore += 30;
      }
      if (/pricetotal/i.test(leaf)) {
        lineTotalScore += 18;
      }
      if (/(pricecomputed|taxinfo.*price)/i.test(leaf)) {
        unitPriceScore -= 16;
        lineTotalScore -= 16;
      } else if (/(pricepretax)/i.test(leaf) && !/^orderitem\.priceunitpretax$/i.test(leaf)) {
        unitPriceScore -= 16;
        lineTotalScore -= 16;
      }
      if (unitPriceScore > group.unitPriceScore) {
        group.unitPrice = moneyValue;
        group.unitPriceScore = unitPriceScore;
      }

      if (lineTotalScore > group.lineTotalScore) {
        group.lineTotal = moneyValue;
        group.lineTotalScore = lineTotalScore;
      }

      const candidateScore = Math.max(unitPriceScore, lineTotalScore);
      if (candidateScore > 0) {
        group.moneyCandidates.push({
          rawValue: moneyValue,
          raw: moneyMeta.raw,
          unitPrice: unitPriceScore > 0 ? moneyValue : 0,
          lineTotal: lineTotalScore > 0 ? moneyValue : 0,
          score: candidateScore,
          leaf
        });
      }
      if (isPreferredProFormaSellLeaf(leaf)) {
        const preferredScore = candidateScore + 500;
        if (preferredScore > group.directSellScore) {
          group.directSellAmount = moneyValue;
          group.directSellLeaf = leaf;
          group.directSellScore = preferredScore;
        }
      }

      const rawScore = scoreProFormaRawMoneyField(leaf) + moneyConfidence;
      group.rawMoneyFields.push({
        leaf,
        raw: moneyMeta.raw,
        amount: moneyValue,
        score: rawScore
      });
    }

    groups.set(match.indexKey, group);
  });

  const preparedGroups = [...groups.values()]
    .filter((group) => group.name || group.description || group.lineTotal > 0)
    .sort((left, right) => left.index - right.index)
    .map((group) => {
      const quantityValue = Math.max(parseMoneyValue(group.quantity) || 0, 0);
      const normalizedQuantity = quantityValue > 0 ? quantityValue : 1;
      const normalizedLineTotal = group.lineTotal > 0
        ? group.lineTotal
        : group.unitPrice > 0
          ? group.unitPrice * normalizedQuantity
          : 0;
      const normalizedUnitPrice = group.unitPrice > 0
        ? group.unitPrice
        : normalizedLineTotal > 0 && normalizedQuantity > 0
          ? normalizedLineTotal / normalizedQuantity
          : 0;

      const candidates = group.moneyCandidates
        .map((candidate) => {
          const candidateLineTotal = candidate.lineTotal > 0
            ? candidate.lineTotal
            : candidate.unitPrice > 0
              ? candidate.unitPrice * normalizedQuantity
              : 0;
          const candidateUnitPrice = candidate.unitPrice > 0
            ? candidate.unitPrice
            : candidateLineTotal > 0 && normalizedQuantity > 0
              ? candidateLineTotal / normalizedQuantity
              : 0;
          return {
            lineTotal: Math.round(candidateLineTotal * 100) / 100,
            unitPrice: Math.round(candidateUnitPrice * 100) / 100,
            score: candidate.score,
            leaf: candidate.leaf
          };
        })
        .filter((candidate) => candidate.lineTotal > 0)
        .reduce((unique, candidate) => {
          const key = candidate.lineTotal.toFixed(2) + '|' + candidate.unitPrice.toFixed(2);
          const existing = unique.get(key);
          if (!existing || candidate.score > existing.score) unique.set(key, candidate);
          return unique;
        }, new Map());

      const normalizedCandidates = [...candidates.values()]
        .sort((left, right) => {
          if (right.score !== left.score) return right.score - left.score;
          return left.lineTotal - right.lineTotal;
        })
        .slice(0, 8);

      const directSellLeaf = String(group.directSellLeaf || "").trim();
      const directSellActsAsLineTotal = /^(?:orderitem\.(?:priceprediscount|pricepretax|pricepretaxtaxable|pricecomponent)|orderitem\.(?:sellpriceperitem|priceperitem)|orderitem\.components\.0\.(?:sellpriceperitem|priceperitem)|components\.0\.(?:sellpriceperitem|priceperitem))$/i.test(directSellLeaf);
      const directSellNeedsUnitDerive = /^(?:orderitem\.(?:priceprediscount|pricepretax|pricepretaxtaxable|pricecomponent))$/i.test(directSellLeaf);
      const directSellActsAsUnitPrice = /^orderitem\.priceunitpretax$/i.test(directSellLeaf);
      const preferredSellCandidate = group.directSellAmount > 0
        ? {
            lineTotal: directSellActsAsUnitPrice
              ? Math.round((group.directSellAmount * normalizedQuantity) * 100) / 100
              : directSellActsAsLineTotal
              ? Math.round(group.directSellAmount * 100) / 100
              : Math.round((group.directSellAmount * normalizedQuantity) * 100) / 100,
            unitPrice: directSellActsAsUnitPrice
              ? Math.round(group.directSellAmount * 100) / 100
              : directSellNeedsUnitDerive
              ? Math.round((group.directSellAmount / normalizedQuantity) * 100) / 100
              : Math.round(group.directSellAmount * 100) / 100,
            score: group.directSellScore,
            leaf: group.directSellLeaf
          }
        : group.directSellCandidate
        || normalizedCandidates.find((candidate) => isPreferredProFormaSellLeaf(candidate.leaf))
        || normalizedCandidates.find((candidate) => /(?:^|\.)(?:components?|childcomponents?)\.\d+\.pricewithallchildren$/i.test(candidate.leaf))
        || null;

      const rawMoneyFields = [...group.rawMoneyFields]
        .sort((left, right) => {
          if (right.score !== left.score) return right.score - left.score;
          return right.amount - left.amount;
        })
        .reduce((unique, candidate) => {
          const key = candidate.leaf + "|" + candidate.amount.toFixed(2);
          if (!unique.has(key)) unique.set(key, candidate);
          return unique;
        }, new Map());

      if (!normalizedCandidates.some((candidate) => Math.abs(candidate.lineTotal - normalizedLineTotal) < 0.005)) {
        normalizedCandidates.push({
          lineTotal: Math.round(normalizedLineTotal * 100) / 100,
          unitPrice: Math.round(normalizedUnitPrice * 100) / 100,
          score: 1,
          leaf: 'fallback'
        });
      }

      return {
        group,
        id: 'pro-forma-line-' + (group.index + 1),
        sortIndex: group.index,
        name: !isGenericProFormaName(group.name) ? group.name : (group.description || group.name || ('Line Item ' + (group.index + 1))),
        category: group.category || categoryNameById.get(String(group.categoryId || "")) || "",
        categoryId: String(group.categoryId || "").trim(),
        description: group.description || '',
        quantity: String(group.quantity || normalizedQuantity || 1),
        normalizedQuantity,
        unitPrice: Math.round(normalizedUnitPrice * 100) / 100,
        lineTotal: Math.round(normalizedLineTotal * 100) / 100,
        candidates: normalizedCandidates,
        rawMoneyFields: [...rawMoneyFields.values()].slice(0, 18),
        preferredSellCandidate
      };
    });

  let bestSelection = null;

  if (!bestSelection && targetSubtotal > 0 && preparedGroups.length && preparedGroups.length <= 8) {
    const tolerance = 0.02;
    const search = (index, runningTotal, runningScore, picks) => {
      if (index >= preparedGroups.length) {
        const diff = Math.abs(runningTotal - targetSubtotal);
        if (
          !bestSelection ||
          diff < bestSelection.diff - tolerance ||
          (Math.abs(diff - bestSelection.diff) <= tolerance && runningScore > bestSelection.score)
        ) {
          bestSelection = { diff, score: runningScore, picks: [...picks] };
        }
        return;
      }

      const item = preparedGroups[index];
      for (const candidate of item.candidates) {
        search(
          index + 1,
          Math.round((runningTotal + candidate.lineTotal) * 100) / 100,
          runningScore + candidate.score,
          [...picks, candidate]
        );
      }
    };
    search(0, 0, 0, []);
  }

  return preparedGroups.map((item, index) => {
    const direct = item.preferredSellCandidate;
    const chosen = bestSelection?.picks?.[index];
    const finalUnitPrice = direct?.unitPrice ?? chosen?.unitPrice ?? item.unitPrice;
    const finalLineTotal = direct?.lineTotal ?? chosen?.lineTotal ?? item.lineTotal;
    return {
      id: item.id,
      sortIndex: item.sortIndex,
      name: item.name,
      category: item.category || "",
      categoryId: item.categoryId || "",
      description: item.description,
      quantity: item.quantity,
      unitPrice: finalUnitPrice,
      lineTotal: finalLineTotal,
      chosenSource: direct?.leaf || chosen?.leaf || 'fallback',
      candidates: item.candidates,
      rawMoneyFields: item.rawMoneyFields
    };
  });
}

function pickProFormaVatRate(order = {}) {
  const fields = Array.isArray(order.debugFields) ? order.debugFields : [];
  for (const field of fields) {
    const key = String(field.key || "").toLowerCase();
    const value = String(field.value || "");
    if (/vat|tax/.test(key)) {
      const percentMatch = value.match(/(\d+(?:\.\d+)?)\s*%/);
      if (percentMatch) {
        const parsed = Number(percentMatch[1]);
        if (Number.isFinite(parsed)) return parsed;
      }
    }
  }
  return 20;
}

function buildProFormaPayload(order = {}) {
  const lineItems = extractProFormaLineItems(order);
  const rawSubtotal = Math.round(lineItems.reduce((sum, item) => sum + Number(item.lineTotal || 0), 0) * 100) / 100;
  const vatRate = pickProFormaVatRate(order);
  const reference = String(order.orderReference || "");
  const totals = extractProFormaTotals(order, rawSubtotal, vatRate);

  return {
    orderReference: reference,
    customerName: order.customerName || "",
    contact: order.contact || "",
    contactEmail: order.email || order.contactEmail || "",
    number: order.number || "",
    address: order.address || order.billingAddress || "",
    billingAddress: order.billingAddress || order.address || "",
    siteAddress: order.siteAddress || "",
    headline: "Pro Forma Invoice",
    description: order.description || "",
    lineItems,
    subtotal: totals.subtotal,
    discountAmount: totals.discountAmount,
    preTaxTotal: totals.preTaxTotal,
    vatRate,
    vatAmount: totals.vatAmount,
    total: totals.total,
    totalPaid: totals.totalPaid,
    balanceDue: totals.balanceDue,
    brandingAssets: extractCoreBridgeMediaAssets(order),
    termsHeading: "Payment terms",
    termsText: "Payment due before production / installation unless agreed otherwise.",
    referenceLabel: "Reference"
  };
}

async function buildDesignBoardItems(order = {}) {
  const proFormaLines = extractProFormaLineItems(order);
  const descriptionLines = extractDescriptionPullLines(order);
  const lines = proFormaLines.length ? proFormaLines : descriptionLines;
  const categoryIds = lines
    .filter((line) => !String(line.category || line.jobType || "").trim())
    .map((line) => line.categoryId)
    .filter(Boolean);
  const categoryNameById = await fetchCoreBridgeLineItemCategoryNames(categoryIds);
  return lines.map((line, index) => {
    const rawName = String(line.name || line.lineItemName || "").trim();
    const description = String(line.description || line.customerDescription || "").trim();
    const name = normalizeDesignBoardItemName(rawName, description, index);
    const categoryName = String(line.jobType || line.category || categoryNameById.get(String(line.categoryId || "")) || "").trim();
    return {
      id: `design-item-${index + 1}`,
      name,
      jobType: categoryName,
      description,
      quantity: String(line.quantity || "").trim(),
      lineTotal: Number.isFinite(Number(line.lineTotal)) ? Math.round(Number(line.lineTotal) * 100) / 100 : 0
    };
  });
}

async function buildDesignBoardCardFromOrder(order = {}) {
  const lineItems = extractProFormaLineItems(order);
  const rawSubtotal = Math.round(lineItems.reduce((sum, item) => sum + Number(item.lineTotal || 0), 0) * 100) / 100;
  return sanitizeDesignBoardCard({
    coreBridgeOrderId: order.id || "",
    orderReference: order.orderReference || "",
    customerName: order.customerName || "",
    description: order.description || "",
    contact: order.contact || "",
    number: order.number || "",
    contactEmail: order.email || order.contactEmail || "",
    address: order.address || order.billingAddress || "",
    siteAddress: order.siteAddress || "",
    billingAddress: order.billingAddress || order.address || "",
    notes: order.notes || "",
    items: await buildDesignBoardItems(order),
    jobTotalExVat: resolveCoreBridgeJobTotalExVat(order, rawSubtotal),
    status: "new"
  });
}

async function fetchDesignBoardOrderByReference(orderReference = "") {
  const lookupReferences = [...new Set(
    getCoreBridgeReferenceFamily(orderReference).flatMap((reference) => getCoreBridgeReferenceVariants(reference))
  )];
  const lookupAttempts = [];
  let lookup = null;
  let order = null;

  for (const reference of lookupReferences) {
    try {
      const candidateLookup = await fetchCoreBridgeOrders(reference, { fields: true, raw: false }, { includeClosed: true });
      const expectedReferences = new Set(getCoreBridgeReferenceFamily(orderReference).map((value) => value.toLowerCase()));
      const candidateOrder = (candidateLookup.orders || []).find((entry) =>
        expectedReferences.has(String(entry?.orderReference || "").trim().toLowerCase())
      );
      lookupAttempts.push({ reference, found: Boolean(candidateOrder), sourceUrl: candidateLookup.sourceUrl || "" });
      if (candidateOrder) {
        lookup = candidateLookup;
        order = candidateOrder;
        break;
      }
    } catch (lookupError) {
      lookupAttempts.push({ reference, found: false, error: lookupError.message || "Lookup failed" });
    }
  }

  return {
    lookup,
    order,
    lookupAttempts
  };
}

function extractProductionSize(value = "") {
  const text = normalizeSocialText(value);
  if (!text) return "";
  const matches = text.match(/\b\d+(?:\.\d+)?\s*(?:mm|cm|m)?\s*(?:x|×)\s*\d+(?:\.\d+)?\s*(?:mm|cm|m)(?:\s*(?:x|×)\s*\d+(?:\.\d+)?\s*(?:mm|cm|m))?/gi);
  return matches ? [...new Set(matches.map((match) => match.replace(/\s+/g, " ").trim()))].join(", ") : "";
}

function getCoreBridgeWorksOrderPathVariants() {
  return [
    "/core/api/workorder",
    "/core/api/worksorder",
    "/core/api/productionorder",
    "/api/workorder",
    "/api/worksorder",
    "/api/productionorder"
  ];
}

function extractCoreBridgeWorksOrderRecords(payload) {
  const records = extractCoreBridgeRecords(payload);
  if (records.length) return records;
  if (!payload || typeof payload !== "object") return [];
  if (
    !Array.isArray(payload) &&
    (payload.ID || payload.Id || payload.id) &&
    Object.keys(payload).some((key) => /workorder|worksorder|productionorder|materialpart/i.test(key))
  ) {
    return [payload];
  }
  for (const candidate of [
    payload.workOrders,
    payload.worksOrders,
    payload.workorders,
    payload.productionOrders,
    payload.productionorders,
    payload.data?.workOrders,
    payload.data?.worksOrders,
    payload.data?.productionOrders
  ]) {
    if (Array.isArray(candidate)) return candidate;
  }
  return [];
}

function extractCoreBridgeWorksOrderDetail(payload, worksOrderId) {
  if (!payload || typeof payload !== "object") return null;
  const candidates = [
    payload,
    payload.data,
    payload.workOrder,
    payload.worksOrder,
    payload.productionOrder,
    payload.result,
    payload.item,
    payload.value
  ];
  return candidates.find((candidate) => {
    if (!candidate || typeof candidate !== "object" || Array.isArray(candidate)) return false;
    const id = String(candidate.ID || candidate.Id || candidate.id || "");
    return id === String(worksOrderId || "") || Object.keys(candidate).some((key) => /workorder|worksorder|productionorder|materialpart/i.test(key));
  }) || null;
}

function extractCoreBridgeWorksOrderMaterialRecords(payload) {
  const records = extractCoreBridgeRecords(payload);
  if (records.length) return records;
  if (!payload || typeof payload !== "object") return [];
  for (const candidate of [
    payload.materials,
    payload.materialParts,
    payload.materialparts,
    payload.workOrderMaterials,
    payload.workordermaterials,
    payload.data?.materials,
    payload.data?.materialParts,
    payload.data?.workOrderMaterials
  ]) {
    if (Array.isArray(candidate)) return candidate;
  }
  return [];
}

function matchCoreBridgeWorksOrderMaterialField(key = "") {
  const parts = String(key || "").toLowerCase().split(".").filter(Boolean);
  for (let anchorIndex = parts.length - 1; anchorIndex >= 0; anchorIndex -= 1) {
    const anchor = normalizeCoreBridgeFieldName(parts[anchorIndex]);
    if (!/(workordermaterial|worksordermaterial|materialpart|materialusage|allocatedmaterial|productionmaterial|materials|components)/i.test(anchor)) continue;
    const itemIndex = parts.findIndex((part, index) => index > anchorIndex && /^\d+$/.test(part));
    if (itemIndex === -1 || itemIndex >= parts.length - 1) continue;
    return {
      indexKey: `${parts.slice(0, itemIndex).join(".")}:${parts[itemIndex]}`,
      index: Number(parts[itemIndex]),
      leaf: parts.slice(itemIndex + 1).join(".")
    };
  }
  return null;
}

function extractWorksOrderMaterialLines(worksOrders = []) {
  const fields = worksOrders.flatMap((worksOrder) => Array.isArray(worksOrder?.debugFields) ? worksOrder.debugFields : []);
  const groups = new Map();

  fields.forEach((field) => {
    const match = matchCoreBridgeWorksOrderMaterialField(field.key);
    const value = normalizeSocialText(field.value);
    if (!match || !value) return;
    const group = groups.get(match.indexKey) || {
      index: match.index,
      name: "",
      nameScore: -1,
      quantity: "",
      unit: "",
      width: "",
      height: "",
      length: "",
      workOrder: ""
    };
    const leaf = match.leaf;
    let nameScore = 0;
    if (/(materialpartname|materialname|partname)/i.test(leaf)) nameScore = 200;
    else if (/(formattedname|displayname)/i.test(leaf)) nameScore = 150;
    else if (/(name|description)/i.test(leaf)) nameScore = 80;
    if (nameScore > group.nameScore && !/^\d+$/.test(value)) {
      group.name = value;
      group.nameScore = nameScore;
    }
    if (/(quantity|requiredquantity|allocatedquantity|qty)/i.test(leaf) && !group.quantity) group.quantity = value;
    if (/(unitname|unitofmeasure|uom|unit)$/i.test(leaf) && !group.unit) group.unit = value;
    if (/(width|materialwidth)/i.test(leaf) && !group.width) group.width = value;
    if (/(height|materialheight)/i.test(leaf) && !group.height) group.height = value;
    if (/(length|materiallength)/i.test(leaf) && !group.length) group.length = value;
    if (/(workordernumber|worksordernumber|formattednumber)/i.test(leaf) && !group.workOrder) group.workOrder = value;
    groups.set(match.indexKey, group);
  });

  return [...groups.values()]
    .filter((group) => group.name)
    .sort((left, right) => left.index - right.index)
    .map((group, index) => {
      const dimensions = [group.width, group.height, group.length].filter(Boolean);
      return {
        id: `material-line-${index + 1}`,
        lineItemName: group.workOrder || `Works order material ${index + 1}`,
        quantity: group.quantity || "",
        unit: group.unit || "",
        size: extractProductionSize(`${group.name} ${dimensions.join(" x ")}`) || dimensions.join(" x "),
        material: group.name,
        specification: ""
      };
    });
}

async function fetchCoreBridgeWorksOrders(order = {}, orderReference = "") {
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    const error = new Error("CoreBridge is not configured yet.");
    error.statusCode = 503;
    throw error;
  }
  const attempts = [];
  const orderId = String(order?.id || order?._detailOrderId || "").trim();
  const reference = String(order?.orderReference || orderReference || "").trim();
  const params = [
    { take: 100, orderId, itemlevel: "full", materiallevel: "full" },
    { take: 100, orderid: orderId, itemlevel: "full", materiallevel: "full" },
    { take: 100, formattednumber: reference, itemlevel: "full", materiallevel: "full" },
    { take: 100, ordernumber: reference, itemlevel: "full", materiallevel: "full" }
  ].filter((entry) => entry.orderId || entry.orderid || entry.formattednumber || entry.ordernumber);

  const requestPlans = getCoreBridgeWorksOrderPathVariants().flatMap((pathValue) => [
    ...params.map((query) => ({ pathValue, requestUrl: buildCoreBridgeCollectionUrl(config, pathValue, query) })),
    ...(orderId
      ? [
          { pathValue, requestUrl: buildCoreBridgeDetailUrl(config, `${pathValue}/byorderid`, orderId) },
          { pathValue, requestUrl: buildCoreBridgeDetailUrl(config, `${config.orderPath}/${orderId}`, pathValue.split("/").filter(Boolean).pop()) }
        ]
      : [])
  ]);

  for (const { pathValue, requestUrl } of requestPlans) {
      try {
        const response = await fetch(requestUrl, {
          headers: {
            Authorization: `Bearer ${config.token}`,
            "Ocp-Apim-Subscription-Key": config.subscriptionKey,
            Accept: "application/json"
          }
        });
        if (!response.ok) {
          attempts.push(`${response.status} ${pathValue}`);
          continue;
        }
        const rawBody = await response.text();
        const records = extractCoreBridgeWorksOrderRecords(JSON.parse(rawBody));
        if (!records.length) {
          attempts.push(`EMPTY ${pathValue}`);
          continue;
        }
        const detailedRecords = await Promise.all(records.slice(0, 50).map(async (record) => {
          const id = String(record?.ID || record?.Id || record?.id || "").trim();
          if (!id) return record;
          try {
            const detailUrl = new URL(buildCoreBridgeDetailUrl(config, pathValue, id));
            detailUrl.searchParams.set("materiallevel", "full");
            detailUrl.searchParams.set("componentlevel", "full");
            const detailResponse = await fetch(detailUrl.toString(), {
              headers: {
                Authorization: `Bearer ${config.token}`,
                "Ocp-Apim-Subscription-Key": config.subscriptionKey,
                Accept: "application/json"
              }
            });
            if (!detailResponse.ok) return record;
            const detailBody = JSON.parse(await detailResponse.text());
            const detailRecord = extractCoreBridgeWorksOrderDetail(detailBody, id) || record;
            const materialRecords = [];
            for (const childPath of ["material", "materials", "materialpart", "materialparts", "workordermaterial"]) {
              try {
                const childResponse = await fetch(buildCoreBridgeDetailUrl(config, `${pathValue}/${id}`, childPath), {
                  headers: {
                    Authorization: `Bearer ${config.token}`,
                    "Ocp-Apim-Subscription-Key": config.subscriptionKey,
                    Accept: "application/json"
                  }
                });
                if (!childResponse.ok) continue;
                materialRecords.push(...extractCoreBridgeWorksOrderMaterialRecords(JSON.parse(await childResponse.text())));
              } catch (error) {
                // Material subresources vary between CoreBridge installations.
              }
            }
            return materialRecords.length ? { ...detailRecord, WorkOrderMaterials: materialRecords } : detailRecord;
          } catch (error) {
            return record;
          }
        }));
        return {
          worksOrders: detailedRecords.map((record) => ({
            id: String(record?.ID || record?.Id || record?.id || ""),
            debugFields: buildCoreBridgeDebugFields(record)
          })),
          sourcePath: pathValue,
          attempts
        };
      } catch (error) {
        attempts.push(`ERR ${pathValue} ${error.message}`);
      }
  }
  return { worksOrders: [], sourcePath: "", attempts };
}

async function fetchProductionOrderByReference(orderReference = "") {
  const attempts = [];
  const references = getCoreBridgeReferenceFamily(orderReference);
  const preferredReferences = [
    ...references.filter((reference) => /^ORD/i.test(reference)),
    ...references.filter((reference) => /^EST/i.test(reference))
  ];
  for (const reference of preferredReferences) {
    try {
      const lookup = await fetchCoreBridgeOrders(reference, { fields: true, raw: false }, { includeClosed: true });
      const order = (lookup.orders || []).find((entry) =>
        String(entry.orderReference || "").trim().toLowerCase() === reference.toLowerCase()
      ) || lookup.orders?.[0];
      attempts.push({ reference, found: Boolean(order) });
      if (order) return { order, attempts };
    } catch (error) {
      attempts.push({ reference, found: false, error: error.message || "Lookup failed" });
    }
  }
  return { order: null, attempts };
}

function getCaseInsensitiveValue(record, names = []) {
  if (!record || typeof record !== "object") return undefined;
  const lookup = new Map(Object.keys(record).map((key) => [key.toLowerCase(), key]));
  for (const name of names) {
    const key = lookup.get(String(name).toLowerCase());
    if (key !== undefined) return record[key];
  }
  return undefined;
}

function parseCoreBridgeAssemblyJson(value) {
  if (!value) return null;
  if (typeof value === "object") return value;
  try {
    return JSON.parse(String(value));
  } catch {
    return null;
  }
}

function getCoreBridgeArray(record, names = []) {
  const value = getCaseInsensitiveValue(record, names);
  if (Array.isArray(value)) return value;
  const parsed = parseCoreBridgeAssemblyJson(value);
  return Array.isArray(parsed) ? parsed : [];
}

function getCoreBridgeText(record, names = []) {
  const value = getCaseInsensitiveValue(record, names);
  if (value === undefined || value === null) return "";
  if (typeof value === "object") {
    return getCoreBridgeText(value, ["Name", "DisplayName", "Description", "Value"]);
  }
  return String(value).trim();
}

function getCoreBridgeNumber(record, names = []) {
  const value = getCaseInsensitiveValue(record, names);
  const number = Number(value);
  return Number.isFinite(number) ? number : 0;
}

function formatJobMaterialNumber(value, maximumFractionDigits = 5) {
  const number = Number(value);
  if (!Number.isFinite(number)) return "";
  return number.toLocaleString("en-GB", { maximumFractionDigits });
}

function formatJobMaterialDimension(value, fallbackUnit = "mm") {
  const text = String(value ?? "").trim();
  if (!text) return "";
  if (/[a-z]/i.test(text)) return text;
  const number = Number(text);
  return Number.isFinite(number) ? `${formatJobMaterialNumber(number, 2)}${fallbackUnit}` : text;
}

function getJobMaterialSize(record, stock = false) {
  const prefix = stock ? ["Stock", "Material", "Roll", "Sheet"] : ["Finished", "Item", ""];
  const read = (dimension) => {
    const names = prefix.flatMap((part) => [
      `${part}${dimension}`,
      `${part}${dimension}MM`,
      `${part}${dimension}Mm`
    ]);
    return getCoreBridgeText(record, names);
  };
  const width = read("Width");
  const height = read("Height");
  const length = read("Length");
  const dimensions = [width, height || length].filter(Boolean).map((value) => formatJobMaterialDimension(value));
  if (dimensions.length >= 2) return dimensions.join(" x ");
  const explicit = getCoreBridgeText(record, stock
    ? ["StockSize", "MaterialSize", "RollSize", "SheetSize"]
    : ["FinishedSize", "ItemSize", "Size"]);
  if (explicit) return explicit;
  return stock ? "" : extractProductionSize(getCoreBridgeText(record, ["Description", "CustomerDescription", "Specification"]));
}

function formatJobMaterialUsageUnit(value) {
  const unit = String(value || "").trim();
  const normalized = unit.toLowerCase().replace(/[\s_-]+/g, "");
  if (["sqm", "m2", "squaremeter", "squaremeters", "squaremetre", "squaremetres"].includes(normalized)) return "m²";
  if (["sqft", "ft2", "squarefoot", "squarefeet"].includes(normalized)) return "ft²";
  if (["linearmetre", "linearmetres", "lm"].includes(normalized)) return "linear m";
  return unit;
}

function classifyJobMaterialComponent(record) {
  const source = [
    getCoreBridgeText(record, ["ComponentType", "Type", "VariableName", "CategoryName", "Category"]),
    getCoreBridgeText(record, ["Name", "ComponentName", "MaterialName", "PartName"])
  ].join(" ").toLowerCase();
  if (/(labour|labor|employee|installer|operator|time)/.test(source)) return "Labour";
  if (/(service|delivery|design|artwork|survey)/.test(source)) return "Service";
  if (/(fixing|screw|bolt|nut|washer|bracket|adhesive|tape|clip|rivet)/.test(source)) return "Fixing";
  if (/(laminate|vinyl|material|substrate|panel|sheet|roll|ink|paint|magnet)/.test(source)) return "Material";
  return "Component";
}

function normalizeJobMaterialDurationUnit(unit = "", fallbackKey = "") {
  const source = `${String(unit || "").trim()} ${String(fallbackKey || "").trim()}`.toLowerCase();
  if (!source) return "";
  if (/(^|\\W)(minute|minutes|min|mins)(\\W|$)/.test(source)) return "minutes";
  if (/(^|\\W)(hour|hours|hr|hrs)(\\W|$)/.test(source)) return "hours";
  if (/(^|\\W)(second|seconds|sec|secs)(\\W|$)/.test(source)) return "seconds";
  return "";
}

function convertJobMaterialDurationToHours(value, unit = "") {
  const numeric = Number(value || 0);
  if (!Number.isFinite(numeric) || numeric <= 0) return 0;
  switch (normalizeJobMaterialDurationUnit(unit)) {
    case "seconds":
      return numeric / 3600;
    case "minutes":
      return numeric / 60;
    case "hours":
      return numeric;
    default:
      return numeric;
  }
}

function extractJobMaterialDuration(record, kind, usage, usageUnit) {
  const numericFields = [
    { key: "Time", unitKey: "TimeUnit", fallbackUnit: "hours" },
    { key: "Duration", unitKey: "DurationUnit", fallbackUnit: "hours" },
    { key: "Minutes", unitKey: "TimeUnit", fallbackUnit: "minutes" },
    { key: "LabourMinutes", unitKey: "TimeUnit", fallbackUnit: "minutes" },
    { key: "LaborMinutes", unitKey: "TimeUnit", fallbackUnit: "minutes" }
  ];
  for (const field of numericFields) {
    const value = getCoreBridgeNumber(record, [field.key]);
    if (!(value > 0)) continue;
    const unit = getCoreBridgeText(record, [field.unitKey]) || field.fallbackUnit;
    const normalizedUnit = normalizeJobMaterialDurationUnit(unit, field.key) || normalizeJobMaterialDurationUnit(field.fallbackUnit);
    return {
      displayValue: value,
      displayUnit: normalizedUnit || field.fallbackUnit,
      productionHours: convertJobMaterialDurationToHours(value, normalizedUnit || field.fallbackUnit)
    };
  }
  if (kind === "Labour" || kind === "Service") {
    const inferredUnit = normalizeJobMaterialDurationUnit(usageUnit);
    if (usage > 0 && inferredUnit) {
      return {
        displayValue: usage,
        displayUnit: inferredUnit,
        productionHours: convertJobMaterialDurationToHours(usage, inferredUnit)
      };
    }
  }
  return { displayValue: 0, displayUnit: "", productionHours: 0 };
}

function extractJobMaterialComponent(record, context, index) {
  const componentType = getCoreBridgeText(record, ["ComponentTypeName", "ComponentType", "TypeName", "Type"]);
  const variableName = getCoreBridgeText(record, ["VariableName", "Variable", "RoleName"]);
  const name = getCoreBridgeText(record, ["MaterialName", "Material", "MaterialPart", "PartName", "ComponentName", "Name", "DisplayName", "Description"]) || `Component ${index + 1}`;
  const kind = classifyJobMaterialComponent(record);
  const usage = getCoreBridgeNumber(record, ["TotalQuantity", "MaterialUsage", "Usage", "ConsumedQuantity", "TotalUsage"]);
  const usageUnit = getCoreBridgeText(record, ["TotalQuantityUnit", "MaterialUsageUnit", "UsageUnit", "UnitName", "UnitOfMeasure", "UOM", "Unit"]);
  const componentQuantity = getCoreBridgeNumber(record, ["QuantityRequired", "RequiredQuantity", "ComponentQuantity", "Quantity", "Qty"]);
  const employees = getCoreBridgeNumber(record, ["NumberOfEmployees", "EmployeeCount", "Employees", "People"]);
  const duration = extractJobMaterialDuration(record, kind, usage, usageUnit);
  const time = duration.displayValue;
  const timeUnit = duration.displayUnit;
  const isConsumptionMaterial = kind === "Material" && usage > 0;
  return {
    id: String(getCaseInsensitiveValue(record, ["ID", "Id", "id"]) || `${context.itemIndex}-${index}-${name}`),
    rawName: name,
    name,
    kind,
    componentType,
    variableName,
    requirement: kind === "Labour" || kind === "Service"
      ? (componentQuantity > 0 ? `${formatJobMaterialNumber(componentQuantity, 2)} off` : "")
      : `${formatJobMaterialNumber(componentQuantity > 0 && !isConsumptionMaterial ? componentQuantity : context.itemQuantity || 1, 2)} off`,
    finishedSize: getJobMaterialSize(record, false) || context.finishedSize,
    stockSize: getJobMaterialSize(record, true),
    materialUsage: isConsumptionMaterial ? `${formatJobMaterialNumber(usage)}${usageUnit ? ` ${formatJobMaterialUsageUnit(usageUnit)}` : ""}` : "",
    labour: time || employees
      ? `${time ? `${formatJobMaterialNumber(time, 2)} ${timeUnit}` : ""}${time && employees ? " · " : ""}${employees ? `${formatJobMaterialNumber(employees, 2)} employee${employees === 1 ? "" : "s"}` : ""}`
      : "",
    productionHours: kind === "Labour" || kind === "Service" ? duration.productionHours : 0,
    notes: getCoreBridgeText(record, ["Notes", "Note", "Specification"])
  };
}

function collectJobMaterialComponents(item, itemIndex) {
  const itemQuantity = getCoreBridgeNumber(item, ["Quantity", "Qty", "ItemQuantity", "TotalItemQuantity"]) || 1;
  const itemAssembly = parseCoreBridgeAssemblyJson(getCaseInsensitiveValue(item, ["AssemblyDataJSON", "AssemblyDataJson", "AssemblyData"]));
  const finishedSize = getJobMaterialSize(item, false) || getJobMaterialSize(itemAssembly, false);
  const collected = [];
  const seen = new Set();

  const visit = (record) => {
    if (!record || typeof record !== "object") return;
    const assembly = parseCoreBridgeAssemblyJson(getCaseInsensitiveValue(record, ["AssemblyDataJSON", "AssemblyDataJson", "AssemblyData"]));
    const children = [
      ...(Array.isArray(assembly) ? assembly : []),
      ...getCoreBridgeArray(record, ["Components", "components"]),
      ...getCoreBridgeArray(record, ["ChildComponents", "childComponents"]),
      ...getCoreBridgeArray(assembly, ["Components", "components"]),
      ...getCoreBridgeArray(assembly, ["ChildComponents", "childComponents"])
    ];
    children.forEach((child) => {
      const fingerprint = JSON.stringify(child);
      if (!seen.has(fingerprint)) {
        seen.add(fingerprint);
        collected.push(extractJobMaterialComponent(child, { itemIndex, itemQuantity, finishedSize }, collected.length));
        visit(child);
      }
    });
    if (assembly && assembly !== record) visit(assembly);
  };
  visit(item);
  return collected;
}

function findCoreBridgeJobItems(record) {
  if (!record || typeof record !== "object") return [];
  const direct = getCoreBridgeArray(record, ["Items", "OrderItems", "EstimateItems", "LineItems"]);
  if (direct.length) return direct;
  for (const value of Object.values(record)) {
    if (!value || typeof value !== "object" || Array.isArray(value)) continue;
    const nested = findCoreBridgeJobItems(value);
    if (nested.length) return nested;
  }
  return [];
}

function buildJobMaterialsFromOrder(order) {
  const raw = order?._assemblyRaw || parseCoreBridgeAssemblyJson(order?.debugRaw) || order;
  return findCoreBridgeJobItems(raw).map((item, index) => {
    const quantity = getCoreBridgeNumber(item, ["Quantity", "Qty", "ItemQuantity", "TotalItemQuantity"]) || 1;
    return {
      id: String(getCaseInsensitiveValue(item, ["ID", "Id", "id"]) || `item-${index + 1}`),
      lineItemName: getCoreBridgeText(item, ["LineItemName", "ItemName", "Name", "Description"]) || `Item ${index + 1}`,
      description: getCoreBridgeText(item, ["CustomerDescription", "Description", "Specification", "Notes"]),
      quantity,
      quantityLabel: `${formatJobMaterialNumber(quantity, 2)} off`,
      categoryName: getCoreBridgeText(item, ["CategoryName", "Category", "LineItemCategoryName", "ItemCategoryName"]),
      finishedSize: getJobMaterialSize(item, false),
      components: collectJobMaterialComponents(item, index),
      sourceFields: buildCoreBridgeDebugFields(item)
        .filter((field) => /(description|material|component|assembly|quantity|size|width|height|time|labour|labor|service|fixing)/i.test(String(field.key || "")))
        .slice(0, 160)
    };
  });
}

function cleanProductionMaterialName(value = "") {
  return String(value || "")
    .replace(/\s+\d+(?:\.\d+)?\s*(?:mm|cm|m)?\s*x\s*\d+(?:\.\d+)?\s*(?:mm|cm|m)?(?:\s*x\s*\d+(?:\.\d+)?\s*(?:mm|cm|m)?)?\s*$/i, "")
    .trim();
}

function extractJobMaterialDimensions(value = "") {
  const source = String(value || "").replace(/,/g, " ").trim();
  if (!source) return null;
  const match = source.match(/(\d+(?:\.\d+)?)\s*(?:mm)?\s*x\s*(\d+(?:\.\d+)?)(?:\s*(?:mm))?/i);
  if (!match) return null;
  const width = Number(match[1]);
  const height = Number(match[2]);
  if (!(width > 0) || !(height > 0)) return null;
  return { width, height, label: `${formatJobMaterialNumber(width)}mm x ${formatJobMaterialNumber(height)}mm` };
}

function extractJobMaterialStockSize(component) {
  return extractJobMaterialDimensions(component?.stockSize)
    || extractJobMaterialDimensions(component?.rawName)
    || extractJobMaterialDimensions(component?.name);
}

function inferJobMaterialPlannerType(component, cleanedName = "") {
  const source = [
    cleanedName,
    component?.componentType,
    component?.variableName,
    component?.stockSize,
    component?.rawName,
    component?.materialUsage
  ].filter(Boolean).join(" ").toLowerCase();
  if (/(vinyl|laminate|wrap|banner|fabric|print film|window film|frost|etch|metamark|mactac)/.test(source)) return "roll";
  if (/(panel|board|sheet|foam|dibond|acm|magnet|correx|bubble board|rigid)/.test(source)) return "sheet";
  return "other";
}

function isUsefulProductionMaterial(component) {
  if (!component || !["Material", "Fixing"].includes(component.kind)) return false;
  const name = String(component.name || "").trim();
  if (!name) return false;
  return !/^(?:\d+\.\s*)?(?:vinyl\s*:\s*printed|printed vinyl sx|lamination sx|laminator sx|layout|material|component|panel:\s*uv print.*|uv print.*|collection|courier|setup fee|production labour|machine time detail|jfx\d+.*|jv\d+.*)$/i.test(name);
}

function formatProductionDuration(hoursValue) {
  const productionHours = Number(hoursValue || 0);
  const roundedMinutes = Math.max(0, Math.round(productionHours * 60));
  const hours = Math.floor(roundedMinutes / 60);
  const minutes = roundedMinutes % 60;
  return {
    productionHours: Math.round(productionHours * 100) / 100,
    productionMinutes: roundedMinutes,
    productionTimeLabel: [
      hours ? `${hours} hr${hours === 1 ? "" : "s"}` : "",
      minutes ? `${minutes} min${minutes === 1 ? "" : "s"}` : ""
    ].filter(Boolean).join(" ") || "0 mins"
  };
}

function buildCompactJobMaterialItems(items = []) {
  return items.map((item) => {
    const materialNames = [];
    const seenNames = new Set();
    const plannerMaterials = [];
    (item.components || []).filter(isUsefulProductionMaterial).forEach((component) => {
      const name = cleanProductionMaterialName(component.name);
      const key = name.toLowerCase();
      if (!name || seenNames.has(key)) return;
      seenNames.add(key);
      materialNames.push(name);
      const stockSize = extractJobMaterialStockSize(component);
      plannerMaterials.push({
        id: `${item.id}-${plannerMaterials.length + 1}`,
        name,
        type: inferJobMaterialPlannerType(component, name),
        quantity: Number(item.quantity || 1) || 1,
        quantityLabel: String(item.quantityLabel || "").replace(/\s+off$/i, "no."),
        finishedSize: item.finishedSize || component.finishedSize || "",
        stockSize: stockSize?.label || "",
        stockWidth: stockSize?.width || 0,
        stockHeight: stockSize?.height || 0,
        usage: component.materialUsage || "",
        lineItemName: item.lineItemName || "",
        categoryName: item.categoryName || ""
      });
    });
    const productionHours = (item.components || []).reduce((total, component) => {
      const hours = Number(component.productionHours || 0);
      return total + (Number.isFinite(hours) ? hours : 0);
    }, 0);
    return {
      id: item.id,
      lineItemName: item.lineItemName,
      quantityLabel: String(item.quantityLabel || "").replace(/\s+off$/i, "no."),
      finishedSize: item.finishedSize,
      materials: materialNames,
      plannerMaterials,
      ...formatProductionDuration(productionHours)
    };
  });
}

function extractJsonObjectFromAi(value = "") {
  const text = String(value || "").trim().replace(/^```(?:json)?\s*/i, "").replace(/\s*```$/i, "");
  try {
    return JSON.parse(text);
  } catch {
    const start = text.indexOf("{");
    const end = text.lastIndexOf("}");
    if (start >= 0 && end > start) {
      try {
        return JSON.parse(text.slice(start, end + 1));
      } catch {
        return null;
      }
    }
    return null;
  }
}

function sanitizeAiJobMaterialItems(payload, fallbackItems = []) {
  const aiItems = Array.isArray(payload?.items) ? payload.items : [];
  return fallbackItems.map((fallback, index) => {
    const aiItem = aiItems[index] || {};
    const materials = Array.isArray(aiItem.materials)
      ? aiItem.materials.map((value) => cleanProductionMaterialName(String(value || "").replace(/\s+/g, " ").trim())).filter(Boolean).slice(0, 20)
      : fallback.materials;
    return {
      ...fallback,
      title: String(aiItem.title || fallback.lineItemName || `Item ${index + 1}`).replace(/\s+/g, " ").trim().slice(0, 180),
      quantityLabel: String(aiItem.quantity || fallback.quantityLabel || "").replace(/\s+/g, " ").trim().slice(0, 60),
      finishedSize: String(aiItem.finishedSize || fallback.finishedSize || "").replace(/\s+/g, " ").trim().slice(0, 100),
      overview: String(aiItem.overview || "").replace(/\s+/g, " ").trim().slice(0, 500),
      materials: materials.length ? [...new Set(materials)] : fallback.materials
    };
  });
}

async function generateAiJobMaterialsSummary(order, detailedItems, fallbackItems) {
  const apiKey = String(process.env.OPENAI_API_KEY || "").trim();
  if (!apiKey) {
    return { items: fallbackItems, source: "rules", warning: "AI is not configured." };
  }
  const compactFields = (fields = [], limit = 160) => (Array.isArray(fields) ? fields : []).slice(0, limit).map((field) => ({
    key: String(field?.key || "").slice(0, 300),
    value: String(field?.value ?? "").replace(/\s+/g, " ").trim().slice(0, 800)
  })).filter((field) => field.key && field.value);
  const evidence = {
    orderReference: order?.orderReference || "",
    customerName: order?.customerName || "",
    orderDescription: order?.description || "",
    orderSourceFields: compactFields((Array.isArray(order?.debugFields) ? order.debugFields : [])
      .filter((field) => /(description|material|component|assembly|quantity|size|width|height|time|labour|labor|service|fixing)/i.test(String(field.key || ""))), 200),
    items: detailedItems.slice(0, 30).map((item) => ({
      lineItemName: item.lineItemName,
      description: item.description,
      categoryName: item.categoryName,
      quantity: item.quantity,
      finishedSize: item.finishedSize,
      sourceFields: compactFields(item.sourceFields, 40),
      components: (item.components || []).slice(0, 60).map((component) => ({
        name: component.name,
        kind: component.kind,
        componentType: component.componentType,
        variableName: component.variableName,
        requirement: component.requirement,
        finishedSize: component.finishedSize,
        stockSize: component.stockSize,
        materialUsage: component.materialUsage,
        labour: component.labour,
        notes: component.notes
      }))
    }))
  };
  const evidenceJson = JSON.stringify(evidence);
  if (evidenceJson.length > 120000) {
    return { items: fallbackItems, source: "rules", warning: "AI summary skipped because the CoreBridge evidence was too large." };
  }
  const prompt = [
    "Create a concise production overview for each signage line item using only the supplied CoreBridge evidence.",
    "The result is for production staff, not a customer and not a technical API report.",
    "For every line item:",
    "- Preserve the customer/job quantity and finished item size.",
    "- Write one short overview explaining what is being made.",
    "- List only actual physical materials, laminates, vinyls, substrates, fixings and service parts production needs.",
    "- Use specific material names found anywhere in the nested component evidence.",
    "- Exclude machines, printers, laminators, layout, setup, generic wrappers and labour rows from materials.",
    "- Do not invent materials, quantities, dimensions or processes.",
    "- Keep separate line items separate and retain their original order.",
    "Return JSON only in this exact shape:",
    '{"items":[{"title":"short useful item name","quantity":"2no.","finishedSize":"600mm x 400mm","overview":"one concise sentence","materials":["5mm Bubble Board"]}]}',
    "",
    evidenceJson
  ].join("\n");
  try {
    const response = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${apiKey}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        model: String(process.env.JOB_MATERIALS_AI_MODEL || process.env.SOCIAL_POST_AI_MODEL || "gpt-4o-mini").trim(),
        messages: [
          { role: "system", content: "You are a careful UK signage production planner. You summarise messy Bill of Materials evidence without inventing facts." },
          { role: "user", content: prompt }
        ],
        temperature: 0.15,
        response_format: { type: "json_object" }
      })
    });
    const payload = await response.json();
    const parsed = extractJsonObjectFromAi(payload?.choices?.[0]?.message?.content);
    if (!response.ok || !parsed) throw new Error(payload?.error?.message || "AI returned an invalid materials summary.");
    return { items: sanitizeAiJobMaterialItems(parsed, fallbackItems), source: "ai", warning: "" };
  } catch (error) {
    return { items: fallbackItems, source: "rules", warning: error.message || "AI materials summary failed." };
  }
}

async function fetchCoreBridgeJobAssemblyDetail(order) {
  const config = getCoreBridgeConfig();
  const id = String(order?.id || order?._detailOrderId || "").trim();
  if (!id) return order;
  const entity = String(order?._detailEntity || "").toLowerCase();
  const pathValue = entity === "estimate" ? config.estimatePath : config.orderPath;
  const url = new URL(buildCoreBridgeDetailUrl(config, pathValue, id));
  url.searchParams.set("componentlevel", "full");
  url.searchParams.set("childcomponentlevel", "full");
  url.searchParams.set("assemblylevel", "full");
  url.searchParams.set("materiallevel", "full");
  const result = await fetchCoreBridgeJsonUrl(config, url.toString());
  if (!result.ok || typeof result.body !== "object") return order;
  const raw = extractCoreBridgeDetailRecord(result.body, id) || result.body;
  return { ...order, _assemblyRaw: raw };
}

async function buildMorningMeetingMaterialsPayload(store) {
  const meeting = buildMorningMeetingPayload(store);
  const approvedJobs = meeting.approvedYesterday;
  const jobs = [];
  for (const card of approvedJobs) {
    try {
      const { order, attempts } = await fetchProductionOrderByReference(card.orderReference);
      const assemblyOrder = order ? await fetchCoreBridgeJobAssemblyDetail(order) : null;
      const detailedItems = assemblyOrder ? buildJobMaterialsFromOrder(assemblyOrder) : [];
      const fallbackItems = buildCompactJobMaterialItems(detailedItems);
      const aiSummary = assemblyOrder
        ? await generateAiJobMaterialsSummary(assemblyOrder, detailedItems, fallbackItems)
        : { items: fallbackItems, source: "rules", warning: "" };
      const items = aiSummary.items.map((item) => ({
        ...item,
        plannerMaterials: (Array.isArray(item?.plannerMaterials) ? item.plannerMaterials : []).map((material) => ({
          ...material,
          jobReference: card.orderReference,
          customerName: card.customerName,
          lineItemTitle: item.title || item.lineItemName || ""
        }))
      }));
      const usefulItemCount = items.filter((item) => item.materials.length || item.overview).length;
      const productionTime = formatProductionDuration(items.reduce((total, item) => total + Number(item.productionHours || 0), 0));
      jobs.push({
        id: card.id,
        orderReference: card.orderReference,
        customerName: card.customerName,
        description: card.description,
        items,
        ...productionTime,
        source: usefulItemCount ? (aiSummary.source === "ai" ? "AI-organised CoreBridge details" : "CoreBridge item assemblies") : "No production details found",
        aiWarning: aiSummary.warning,
        lookupError: usefulItemCount
          ? ""
          : `No components were returned from Items → Components → ChildComponents → AssemblyDataJSON. ${attempts.map((attempt) => attempt.error).filter(Boolean).slice(0, 4).join(" ")}`
      });
    } catch (error) {
      jobs.push({
        id: card.id,
        orderReference: card.orderReference,
        customerName: card.customerName,
        description: card.description,
        items: [],
        source: "No assembly components found",
        lookupError: error.message || "CoreBridge lookup failed."
      });
    }
  }
  return {
    generatedAt: new Date().toISOString(),
    approvedDate: meeting.yesterdayIso,
    jobs
  };
}

const attemptedInstallationValueReferences = new Map();
let installationValueBackfillInFlight = false;

function createFetchTimeoutSignal(timeoutMs = 12000) {
  const safeTimeout = Math.max(1000, Number(timeoutMs) || 12000);
  if (typeof AbortSignal !== "undefined" && typeof AbortSignal.timeout === "function") {
    return AbortSignal.timeout(safeTimeout);
  }
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), safeTimeout);
  if (typeof timer.unref === "function") timer.unref();
  return controller.signal;
}

function fetchWithTimeoutRaw(url, options = {}, timeoutMs = 12000) {
  return fetch(url, {
    ...options,
    signal: options.signal || createFetchTimeoutSignal(timeoutMs)
  });
}

function isCoreBridgeApiUrl(url) {
  try {
    return new URL(String(url || "")).hostname.toLowerCase().includes("corebridge");
  } catch {
    return false;
  }
}

function getRetryAfterMs(response) {
  const value = String(response?.headers?.get?.("retry-after") || "").trim();
  if (!value) return 60 * 1000;
  const seconds = Number(value);
  if (Number.isFinite(seconds)) return Math.max(1000, seconds * 1000);
  const retryDate = Date.parse(value);
  return Number.isFinite(retryDate) ? Math.max(1000, retryDate - Date.now()) : 60 * 1000;
}

async function waitForCoreBridgeAllowance() {
  while (true) {
    const now = Date.now();
    coreBridgeRequestTimes = coreBridgeRequestTimes.filter((timestamp) => now - timestamp < 60 * 1000);
    const rollingWindowWait = coreBridgeRequestTimes.length >= 10
      ? Math.max(0, coreBridgeRequestTimes[0] + 60 * 1000 - now)
      : 0;
    const waitMs = Math.max(0, coreBridgeBlockedUntil - now, rollingWindowWait);
    if (!waitMs) return;
    await new Promise((resolve) => setTimeout(resolve, waitMs));
  }
}

function fetchWithTimeout(url, options = {}, timeoutMs = 12000) {
  if (!isCoreBridgeApiUrl(url)) return fetchWithTimeoutRaw(url, options, timeoutMs);

  const run = async () => {
    for (let attempt = 0; attempt < 3; attempt += 1) {
      await waitForCoreBridgeAllowance();
      const response = await fetchWithTimeoutRaw(url, options, timeoutMs);
      coreBridgeRequestTimes.push(Date.now());
      if (response.status !== 429 || attempt === 2) return response;
      coreBridgeBlockedUntil = Date.now() + getRetryAfterMs(response);
    }
    throw new Error("CoreBridge request retry failed.");
  };

  const request = coreBridgeFetchQueue.then(run, run);
  coreBridgeFetchQueue = request.then(() => undefined, () => undefined);
  return request;
}

async function backfillInstallationJobValues(store, options = {}) {
  const startedAt = Date.now();
  const maxDurationMs = Math.max(3000, Math.min(20000, Number(options.maxDurationMs || 12000)));
  const batchLimit = Math.max(1, Math.min(4, Number(options.limit || 2)));
  const jobs = Array.isArray(store?.jobs) ? store.jobs : [];
  const resolvedValues = new Map();
  const linkedValues = new Map();
  const linkedCards = [
    ...(Array.isArray(store?.designBoard?.cards) ? store.designBoard.cards : []),
    ...(Array.isArray(store?.filteringBoard?.cards) ? store.filteringBoard.cards : [])
  ];
  linkedCards.forEach((card) => {
    const value = Number(card?.jobTotalExVat || 0);
    if (!Number.isFinite(value) || value <= 0) return;
    const reference = String(card?.orderReference || "").trim().toLowerCase();
    if (reference) linkedValues.set(reference, value);
  });

  const selectedMonth = options.mode === "month" ? String(options.monthId || "") : "";
  const selectedStart = options.start instanceof Date ? toIsoDate(options.start) : String(options.start || "");
  const selectedEnd = options.end instanceof Date ? toIsoDate(options.end) : String(options.end || "");
  const currentMonthId = toMonthId(getStartOfMonth(getTodayInLondon()));
  const previousMonthId = toMonthId(addMonths(getTodayInLondon(), -1));
  const isSelectedJob = (job) => {
    const date = String(job?.date || "");
    if (selectedMonth) return date.startsWith(`${selectedMonth}-`);
    return Boolean(selectedStart && selectedEnd && date >= selectedStart && date <= selectedEnd);
  };
  const getJobPriority = (job) => {
    const monthId = String(job?.date || "").slice(0, 7);
    if (monthId === currentMonthId) return 0;
    if (monthId === previousMonthId) return 1;
    if (isSelectedJob(job)) return 2;
    return 3;
  };
  const unresolvedReferences = [...new Set(
    [...jobs]
      .sort((left, right) => {
        const priorityDifference = getJobPriority(left) - getJobPriority(right);
        return priorityDifference || String(right?.date || "").localeCompare(String(left?.date || ""));
      })
      .filter((job) => String(job?.orderReference || "").trim() && Number(job?.jobTotalExVat || 0) <= 0)
      .map((job) => String(job.orderReference).trim())
  )]
    .filter((reference) => !resolvedValues.has(reference.toLowerCase()))
    .filter((reference) => {
      const attemptedAt = attemptedInstallationValueReferences.get(reference.toLowerCase()) || 0;
      return Date.now() - attemptedAt > 1000 * 60 * 2;
    });
  const batchReferences = unresolvedReferences.slice(0, batchLimit);

  for (const reference of batchReferences) {
    if (Date.now() - startedAt > maxDurationMs) break;
    attemptedInstallationValueReferences.set(reference.toLowerCase(), Date.now());
    try {
      const lookupReferences = getCoreBridgeReferenceFamily(reference);
      let value = 0;
      for (const lookupReference of lookupReferences) {
        if (Date.now() - startedAt > maxDurationMs) break;
        const result = await fetchDesignBoardOrderByReference(lookupReference);
        if (!result.order) continue;
        const lineItems = extractProFormaLineItems(result.order);
        const rawSubtotal = Math.round(lineItems.reduce((sum, item) => sum + Number(item.lineTotal || 0), 0) * 100) / 100;
        const candidateValue = resolveCoreBridgeJobTotalExVat(result.order, rawSubtotal);
        if (!Number.isFinite(candidateValue) || candidateValue <= 0) continue;
        value = Math.round(candidateValue * 100) / 100;
        break;
      }
      if (!value) {
        value = lookupReferences
          .map((candidate) => linkedValues.get(candidate.toLowerCase()) || 0)
          .find((candidate) => candidate > 0) || 0;
      }
      if (!Number.isFinite(value) || value <= 0) continue;
      getCoreBridgeReferenceFamily(reference).forEach((candidate) => {
        resolvedValues.set(candidate.toLowerCase(), value);
      });
    } catch (error) {
      console.error(`Could not backfill Installation Board value for ${reference}.`, error.message || error);
    }
  }

  const hasMore = unresolvedReferences.length > batchReferences.length || Date.now() - startedAt > maxDurationMs;
  if (!resolvedValues.size) return { changed: false, hasMore };
  const latestStore = await readStore();
  let changed = false;
  latestStore.jobs.forEach((job) => {
    const reference = String(job?.orderReference || "").trim().toLowerCase();
    const value = getCoreBridgeReferenceFamily(reference)
      .map((candidate) => resolvedValues.get(candidate.toLowerCase()) || 0)
      .find((candidate) => candidate > 0) || 0;
    if (reference && Number(job?.jobTotalExVat || 0) <= 0 && value > 0) {
      job.jobTotalExVat = value;
      changed = true;
    }
  });
  if (!changed) return { changed: false, hasMore };
  await writeStore(latestStore);
  return { changed: true, hasMore, processed: batchReferences.length };
}

function needsDesignBoardCoreBridgeRefresh(card = {}) {
  if (card.cardType === "task") return false;
  if (!String(card.orderReference || "").trim()) return false;
  if (!Number(card.jobTotalExVat || 0)) return true;
  const items = Array.isArray(card.items) ? card.items : [];
  if (!items.length) return true;
  return items.some((item) => !Number(item.lineTotal || 0) || !String(item.jobType || "").trim());
}

async function refreshDesignBoardCardDetails(card = {}) {
  const { order } = await fetchDesignBoardOrderByReference(card.orderReference);
  if (!order) return sanitizeDesignBoardCard(card);
  const refreshed = await buildDesignBoardCardFromOrder(order);
  return sanitizeDesignBoardCard({
    ...card,
    customerName: card.customerName || refreshed.customerName,
    description: card.description || refreshed.description,
    contact: card.contact || refreshed.contact,
    number: card.number || refreshed.number,
    contactEmail: card.contactEmail || refreshed.contactEmail,
    address: card.address || refreshed.address,
    siteAddress: card.siteAddress || refreshed.siteAddress,
    billingAddress: card.billingAddress || refreshed.billingAddress,
    notes: card.notes || refreshed.notes,
    items: refreshed.items,
    jobTotalExVat: refreshed.jobTotalExVat,
    updatedAt: card.updatedAt || card.createdAt || new Date().toISOString()
  });
}

async function repullDesignBoardCard(card = {}) {
  const { order } = await fetchDesignBoardOrderByReference(card.orderReference);
  if (!order) {
    const error = new Error(`No CoreBridge order found for ${card.orderReference || "that card"}.`);
    error.statusCode = 404;
    throw error;
  }
  const refreshed = await buildDesignBoardCardFromOrder(order);
  return sanitizeDesignBoardCard({
    ...refreshed,
    id: card.id,
    createdAt: card.createdAt || refreshed.createdAt || new Date().toISOString(),
    uploadedByUserId: card.uploadedByUserId || "",
    uploadedByName: card.uploadedByName || "",
    uploadedByPhotoDataUrl: card.uploadedByPhotoDataUrl || "",
    scheduledDate: card.scheduledDate || "",
    status: card.status || refreshed.status || "new",
    signOffRequestedAt: card.signOffRequestedAt || "",
    lastCustomerResponseAt: card.lastCustomerResponseAt || "",
    lastAmendmentAt: card.lastAmendmentAt || "",
    lastChasedAt: card.lastChasedAt || "",
    lastChaseMethod: card.lastChaseMethod || "",
    designerNote: card.designerNote || "",
    isPriority: card.isPriority || false,
    updatedAt: new Date().toISOString()
  });
}

function getDesignBoardApprovedIso(card = {}) {
  const approvedDate = new Date(card.approvedAt || "");
  return Number.isFinite(approvedDate.getTime()) ? toIsoDate(approvedDate) : "";
}

async function backfillDesignBoardDetails(store, options = {}) {
  const state = sanitizeDesignBoardState(store.designBoard);
  const filteringState = sanitizeFilteringBoardState(store.filteringBoard);
  const limit = Math.max(1, Math.min(12, Number(options.limit || 6)));
  const today = getDesignBoardTodayIso();
  const todayDate = parseIsoDate(today);
  const weekday = todayDate?.getUTCDay() || 0;
  const weekStart = toIsoDate(addDays(todayDate, -(weekday === 0 ? 6 : weekday - 1)));
  const getMissingValuePriority = (card) => (getDesignBoardCardNetValue(card) > 0 ? 1 : 0);
  const indexes = state.cards
    .map((card, index) => ({ card, index }))
    .filter(({ card }) => needsDesignBoardCoreBridgeRefresh(card))
    .sort((left, right) =>
      getMissingValuePriority(left.card) - getMissingValuePriority(right.card) ||
      String(right.card.updatedAt || right.card.createdAt || "").localeCompare(String(left.card.updatedAt || left.card.createdAt || ""))
    )
    .slice(0, limit);
  const filteringIndexes = filteringState.cards
    .map((card, index) => ({ card, index }))
    .filter(({ card }) => needsDesignBoardCoreBridgeRefresh(card))
    .sort((left, right) => {
      const leftIso = getDesignBoardApprovedIso(left.card);
      const rightIso = getDesignBoardApprovedIso(right.card);
      const leftToday = leftIso === today ? 0 : 1;
      const rightToday = rightIso === today ? 0 : 1;
      const leftThisWeek = leftIso >= weekStart && leftIso <= today ? 0 : 1;
      const rightThisWeek = rightIso >= weekStart && rightIso <= today ? 0 : 1;
      return (
        getMissingValuePriority(left.card) - getMissingValuePriority(right.card) ||
        leftToday - rightToday ||
        leftThisWeek - rightThisWeek ||
        String(right.card.approvedAt || right.card.updatedAt || "").localeCompare(String(left.card.approvedAt || left.card.updatedAt || ""))
      );
    })
    .slice(0, Math.max(0, limit - indexes.length));

  if (!indexes.length && !filteringIndexes.length) return store;

  let changed = false;
  for (const { card, index } of indexes) {
    try {
      const refreshed = await refreshDesignBoardCardDetails(card);
      if (JSON.stringify(refreshed.items) !== JSON.stringify(card.items) || Number(refreshed.jobTotalExVat || 0) !== Number(card.jobTotalExVat || 0)) {
        state.cards[index] = refreshed;
        changed = true;
      }
    } catch (error) {
      console.error(`Could not refresh Design Board card ${card.orderReference}.`, error.message || error);
    }
  }
  for (const { card, index } of filteringIndexes) {
    try {
      const refreshed = await refreshDesignBoardCardDetails(card);
      if (JSON.stringify(refreshed.items) !== JSON.stringify(card.items) || Number(refreshed.jobTotalExVat || 0) !== Number(card.jobTotalExVat || 0)) {
        filteringState.cards[index] = sanitizeFilteringCard({
          ...card,
          ...refreshed,
          approvedAt: card.approvedAt,
          sourceBoardId: card.sourceBoardId
        });
        changed = true;
      }
    } catch (error) {
      console.error(`Could not refresh Filtering card ${card.orderReference}.`, error.message || error);
    }
  }

  if (!changed) return store;
  store.designBoard = state;
  store.filteringBoard = filteringState;
  return writeStore(store);
}

function getDesignBoardTodayIso() {
  return toIsoDate(getTodayInLondon());
}

function buildRollingDesignDays(todayIso = "") {
  const start = parseIsoDate(todayIso) || parseIsoDate(getDesignBoardTodayIso()) || new Date();
  return Array.from({ length: 7 }, (_, index) => {
    const date = addDays(start, index);
    const isoDate = toIsoDate(date);
    return {
      key: `day-${isoDate}`,
      isoDate,
      label: new Intl.DateTimeFormat("en-GB", {
        weekday: "short",
        day: "numeric",
        month: "short",
        timeZone: TIME_ZONE
      }).format(date)
    };
  });
}

function isPastDesignDate(isoDate = "", todayIso = "") {
  return Boolean(isoDate && todayIso && isoDate < todayIso);
}

function getDesignBoardCardNetValue(card = {}) {
  const storedValue = Number(card.jobTotalExVat || 0);
  if (Number.isFinite(storedValue) && storedValue > 0) return Math.round(storedValue * 100) / 100;
  if (!Array.isArray(card.items)) return 0;
  const itemTotal = Math.round(card.items.reduce((sum, item) => sum + Number(item.lineTotal || 0), 0) * 100) / 100;
  return Number.isFinite(itemTotal) && itemTotal > 0 ? itemTotal : 0;
}

function buildDesignBoardApprovalSummary(filteringCards = [], settings = {}) {
  const today = getDesignBoardTodayIso();
  const todayDate = parseIsoDate(today);
  const weekday = todayDate?.getUTCDay() || 0;
  const weekStart = toIsoDate(addDays(todayDate, -(weekday === 0 ? 6 : weekday - 1)));
  const monthStart = `${today.slice(0, 7)}-01`;
  const totals = { today: 0, week: 0, month: 0 };

  filteringCards.forEach((card) => {
    const approvedDate = new Date(card.approvedAt || "");
    if (!Number.isFinite(approvedDate.getTime())) return;
    const approvedIso = toIsoDate(approvedDate);
    if (!approvedIso) return;
    const value = getDesignBoardCardNetValue(card);
    if (approvedIso === today) totals.today += value;
    if (approvedIso >= weekStart && approvedIso <= today) totals.week += value;
    if (approvedIso >= monthStart && approvedIso <= today) totals.month += value;
  });

  return {
    today: Math.round(totals.today * 100) / 100,
    week: Math.round(totals.week * 100) / 100,
    month: Math.round(totals.month * 100) / 100,
    targets: {
      today: Number(settings.dailyApprovalTarget || 0),
      week: Number(settings.weeklyApprovalTarget || 0),
      month: Number(settings.monthlyApprovalTarget || 0)
    }
  };
}

function buildDesignBoardPayload(store) {
  const state = sanitizeDesignBoardState(store.designBoard);
  const filteringState = sanitizeFilteringBoardState(store.filteringBoard);
  const today = getDesignBoardTodayIso();
  const days = buildRollingDesignDays(today);
  const dayKeys = new Set(days.map((day) => day.isoDate));
  const signOffHours = Number(state.settings.signOffFollowUpHours || 48);
  const now = Date.now();

  const lanes = {
    newOrders: [],
    unallocated: [],
    awaitingSignOff: [],
    orderWithSalesperson: [],
    days: Object.fromEntries(days.map((day) => [day.isoDate, []]))
  };

  const cards = state.cards.map((card) => {
    const scheduledDate = String(card.scheduledDate || "").trim();
    const activityBaseAt = String(
      card.lastChasedAt ||
      card.lastAmendmentAt ||
      card.lastCustomerResponseAt ||
      card.signOffRequestedAt ||
      card.updatedAt ||
      card.createdAt ||
      ""
    ).trim();
    const activityBaseMs = activityBaseAt ? new Date(activityBaseAt).getTime() : 0;
    const cardNetValue = getDesignBoardCardNetValue(card);
    const overdue = card.status !== "approved"
      && Number.isFinite(activityBaseMs)
      && activityBaseMs > 0
      && now - activityBaseMs > signOffHours * 60 * 60 * 1000;

    const nextCard = {
      ...card,
      isAmendments: card.status === "amendments",
      isAwaitingSignOff: card.status === "awaiting-sign-off",
      isOverdue: overdue,
      signOffAgeBaseAt: activityBaseAt,
      jobTotalExVat: cardNetValue
    };

    if (card.status === "awaiting-sign-off") {
      lanes.awaitingSignOff.push(nextCard);
      return nextCard;
    }
    if (card.status === "order-with-salesperson") {
      lanes.orderWithSalesperson.push(nextCard);
      return nextCard;
    }
    if (!scheduledDate && card.status === "new") {
      lanes.newOrders.push(nextCard);
      return nextCard;
    }
    if (!scheduledDate || isPastDesignDate(scheduledDate, today) || !dayKeys.has(scheduledDate)) {
      lanes.unallocated.push(nextCard);
      return nextCard;
    }
    lanes.days[scheduledDate].push(nextCard);
    return nextCard;
  });

  Object.values(lanes.days).forEach((column) => column.sort((left, right) =>
    String(left.updatedAt || left.createdAt || "").localeCompare(String(right.updatedAt || right.createdAt || ""))
  ));
  lanes.newOrders.sort((left, right) => String(left.createdAt || "").localeCompare(String(right.createdAt || "")));
  lanes.unallocated.sort((left, right) => String(left.updatedAt || left.createdAt || "").localeCompare(String(right.updatedAt || right.createdAt || "")));
  lanes.awaitingSignOff.sort((left, right) => String(left.signOffRequestedAt || left.updatedAt || "").localeCompare(String(right.signOffRequestedAt || right.updatedAt || "")));
  lanes.orderWithSalesperson.sort((left, right) => String(left.updatedAt || left.createdAt || "").localeCompare(String(right.updatedAt || right.createdAt || "")));

  return {
    today,
    days,
    settings: state.settings,
    approvalSummary: buildDesignBoardApprovalSummary(filteringState.cards, state.settings),
    lanes,
    cards
  };
}

function buildSocialPostBrief(order, voice) {
  const descriptionCandidates = getSocialDescriptionCandidates(order);
  const items = extractSocialOrderItems(order);
  const lineItems = getSocialLineItemBriefs(items);
  const mainDescription = descriptionCandidates[0]?.text || order.description || items[0]?.description || "";
  const jobEvidence = getSocialJobEvidence(order, items, descriptionCandidates);
  const customerClassification = classifySocialCustomer(order.customerName);
  const sourceFields = (Array.isArray(order.debugFields) ? order.debugFields : [])
    .filter((field) => isSocialDescriptionKey(field.key) || /(?:items?|orderdestinationitems?|estimateitems?|lineitems?)\.\d+/i.test(String(field.key || "")))
    .map((field) => ({ key: field.key, value: normalizeSocialText(field.value).slice(0, 1000) }))
    .filter((field) => field.value)
    .slice(0, 80);
  const technicalSourceFields = (Array.isArray(order.debugFields) ? order.debugFields : [])
    .filter((field) => {
      const key = String(field.key || "");
      return isSocialTechnicalKey(key) || isSocialTechnicalText(field.value) || /(?:works?order|workorder|materials?|production|items?|orderdestinationitems?|estimateitems?|lineitems?)\.\d+/i.test(key);
    })
    .map((field) => ({ key: field.key, value: normalizeSocialText(field.value).slice(0, 1200) }))
    .filter((field) => field.value)
    .slice(0, 120);
  const exactDescriptionMatches = (Array.isArray(order.debugFields) ? order.debugFields : [])
    .filter((field) => matchesKnownSocialDescription(field.value))
    .map((field) => ({ key: field.key, value: normalizeSocialText(field.value).slice(0, 1500) }));
  return {
    orderReference: order.orderReference || "",
    customerName: order.customerName || "",
    customerClassification,
    primaryDescription: mainDescription,
    description: mainDescription,
    descriptionCandidates,
    ...jobEvidence,
    address: order.address || "",
    contact: order.contact || "",
    items,
    lineItemCount: items.length,
    lineItems,
    sourceFields,
    technicalSourceFields,
    toneName: voice?.name || "LinkedIn",
    toneSummary: getSocialPostToneSummary(voice),
    toneTraits: getSocialPostToneTraits(voice),
    transformationExamples: getSocialPostTransformationExamples(voice),
    debug: {
      chosenDescription: mainDescription,
      customerClassification,
      descriptionCandidates,
      itemCandidates: items,
      lineItems,
      exactDescriptionMatches,
      jobEvidence,
      sourceFields,
      technicalSourceFields,
      toneName: voice?.name || "Matt Rutlidge",
      toneExcerpt: getSocialPostToneSummary(voice).slice(0, 3000),
      transformationExamples: getSocialPostTransformationExamples(voice).slice(0, 8),
      sourceFieldCount: Array.isArray(order.debugFields) ? order.debugFields.length : 0
    }
  };
}

function getSocialLookupReferences(reference = "") {
  return getCoreBridgeReferenceFamily(reference);
}

async function fetchSocialPostOrderByReference(orderReference = "") {
  const lookupReferences = getSocialLookupReferences(orderReference);
  const lookupAttempts = [];
  let lookup = null;
  let order = null;

  for (const reference of lookupReferences) {
    try {
      const candidateLookup = await fetchCoreBridgeOrders(reference, { fields: true, raw: false }, { includeClosed: true });
      const candidateOrder = (candidateLookup.orders || [])[0];
      lookupAttempts.push({ reference, found: Boolean(candidateOrder), sourceUrl: candidateLookup.sourceUrl || "" });
      if (candidateOrder) {
        lookup = candidateLookup;
        order = candidateOrder;
        break;
      }
    } catch (lookupError) {
      lookupAttempts.push({ reference, found: false, error: lookupError.message || "Lookup failed" });
    }
  }

  return {
    lookup,
    order,
    lookupAttempts
  };
}

async function queueAutoSocialSuggestionsForCompletedJob({ store, users, job, actorName = "" }) {
  if (!job?.id || !String(job.orderReference || "").trim()) return 0;
  const voices = getSocialPostVoices(store);
  if (!voices.length) return 0;

  const recipients = (Array.isArray(users) ? users : []).filter((user) => canAccessSocialPost(user));
  if (!recipients.length) return 0;

  store.socialPostQueue = Array.isArray(store.socialPostQueue) ? store.socialPostQueue.map(sanitizeSocialPostQueueEntry) : [];
  const existingQueue = store.socialPostQueue.filter((entry) => entry.jobId !== String(job.id || ""));
  const now = Date.now();
  const lastScheduledAt = existingQueue.reduce((latest, entry) => {
    const scheduled = new Date(entry.scheduledFor).getTime();
    return Number.isFinite(scheduled) ? Math.max(latest, scheduled) : latest;
  }, now);
  const queueStart = Math.max(now, lastScheduledAt);
  const staggerWindowMs = 15 * 60 * 1000;
  const delayMs = recipients.length > 1 ? Math.max(30000, Math.floor(staggerWindowMs / recipients.length)) : 0;
  const nextEntries = [];

  recipients.forEach((user, index) => {
    const voice = pickSocialPostVoiceForUser(user, voices) || voices[0];
    if (!voice) return;
    nextEntries.push(
      sanitizeSocialPostQueueEntry({
        userId: user.id,
        jobId: job.id,
        orderReference: job.orderReference,
        actorName,
        toneVoiceId: voice.id,
        toneVoiceName: voice.name,
        scheduledFor: new Date(queueStart + delayMs * index).toISOString(),
        createdAt: new Date().toISOString(),
        attemptCount: 0,
        lastError: ""
      })
    );
  });

  store.socialPostQueue = [...existingQueue, ...nextEntries];
  return nextEntries.length;
}

async function processQueuedSocialPostEntry(store, entry) {
  const usersStore = await readUsersStore();
  const user = (Array.isArray(usersStore.users) ? usersStore.users : []).find(
    (candidate) => String(candidate?.id || "") === String(entry.userId || "")
  );
  if (!user || !canAccessSocialPost(user)) {
    return { status: "skipped" };
  }

  const voices = getSocialPostVoices(store);
  const voice = voices.find((candidate) => String(candidate.id || "") === String(entry.toneVoiceId || "")) ||
    pickSocialPostVoiceForUser(user, voices) ||
    voices[0];
  if (!voice) {
    return { status: "skipped" };
  }

  const { lookup, order, lookupAttempts } = await fetchSocialPostOrderByReference(entry.orderReference);
  if (!order || !lookup) {
    throw new Error(`Could not fetch CoreBridge order for ${entry.orderReference}.`);
  }

  const liveJob = (Array.isArray(store.jobs) ? store.jobs : []).find(
    (job) => String(job?.id || "") === String(entry.jobId || "")
  );
  const publicJob = liveJob ? toPublicJob(liveJob) : toPublicJob({
    id: entry.jobId,
    orderReference: entry.orderReference,
    customerName: order.customerName || ""
  });
  const photoCount = Array.isArray(publicJob.photos) ? publicJob.photos.length : 0;
  const photoSummary = photoCount === 1 ? "1 photo attached" : `${photoCount} photos attached`;
  store.socialPostSuggestions = Array.isArray(store.socialPostSuggestions) ? store.socialPostSuggestions : [];
  store.notifications = Array.isArray(store.notifications) ? store.notifications : [];

  const brief = buildSocialPostBrief(order, voice);
  brief.lookupAttempts = lookupAttempts;
  brief.debug.lookupAttempts = lookupAttempts;
  brief.debug.selectedVoice = {
    id: voice.id,
    name: voice.name,
    fileName: voice.fileName,
    contentLength: voice.content.length,
    supportingTextLength: voice.supportingText.length,
    exampleCount: voice.examples.length,
    isFallback: false,
    autoGeneratedForUser: String(user.displayName || "").trim()
  };

  const generated = await generateSocialPostWithAi(brief);
  const suggestion = sanitizeSocialPostSuggestion({
    userId: user.id,
    jobId: publicJob.id,
    orderReference: publicJob.orderReference,
    customerName: publicJob.customerName,
    toneVoiceId: voice.id,
    toneVoiceName: voice.name,
    post: generated.post,
    source: generated.source,
    warning: generated.warning || ""
  });

  store.socialPostSuggestions = [
    suggestion,
    ...store.socialPostSuggestions.filter(
      (candidate) => !(String(candidate.userId || "") === String(user.id || "") && String(candidate.jobId || "") === String(publicJob.id || ""))
    )
  ].slice(0, 500);

  store.notifications.unshift(
    createNotification({
      userId: user.id,
      type: "social-post",
      title: "Suggested social post ready",
      link: `/social-post?suggestion=${encodeURIComponent(suggestion.id)}`,
      message: `${getJobNotificationSummary(publicJob)} was completed by ${entry.actorName || "a user"}. ${photoSummary}. A suggested post in ${voice.name}'s tone is ready.`
    })
  );

  return { status: "processed" };
}

async function processSocialPostQueue() {
  if (socialPostQueueProcessing) return;
  socialPostQueueProcessing = true;
  try {
    const store = await readStore();
    const queue = Array.isArray(store.socialPostQueue) ? store.socialPostQueue.map(sanitizeSocialPostQueueEntry) : [];
    if (!queue.length) return;

    const now = Date.now();
    const nextEntry = queue.find((entry) => {
      const scheduled = new Date(entry.scheduledFor).getTime();
      return Number.isFinite(scheduled) && scheduled <= now;
    });
    if (!nextEntry) return;

    store.socialPostQueue = queue.filter((entry) => String(entry.id || "") !== String(nextEntry.id || ""));

    try {
      logMemoryDiagnostics("social-post-queue:start", {
        queueLength: queue.length,
        jobId: nextEntry.jobId,
        orderReference: nextEntry.orderReference
      }, true);
      await processQueuedSocialPostEntry(store, nextEntry);
      logMemoryDiagnostics("social-post-queue:finish", {
        queueLength: queue.length,
        jobId: nextEntry.jobId,
        orderReference: nextEntry.orderReference
      }, true);
    } catch (error) {
      const attemptCount = Math.max(0, Number(nextEntry.attemptCount) || 0) + 1;
      if (attemptCount < 3) {
        store.socialPostQueue.push(
          sanitizeSocialPostQueueEntry({
            ...nextEntry,
            attemptCount,
            lastError: error.message || "Unknown social post generation error.",
            scheduledFor: new Date(Date.now() + attemptCount * 5 * 60 * 1000).toISOString()
          })
        );
      } else {
        console.error("Could not generate queued social post suggestion.", error);
      }
    }

    await writeStore(store);
  } catch (error) {
    console.error("Could not process social post queue.", error);
  } finally {
    socialPostQueueProcessing = false;
  }
}

function getCoreBridgeSyncConfig() {
  const clamp = (value, min, max) => Math.max(min, Math.min(max, value));
  // On by default. Only an explicit off value disables it, so a non-technical
  // owner gets incremental syncing with zero configuration.
  const flag = String(process.env.COREBRIDGE_SYNC_ENABLED ?? "").trim().toLowerCase();
  const explicitlyDisabled = flag === "0" || flag === "false" || flag === "no" || flag === "off";
  return {
    enabled: !explicitlyDisabled,
    intervalMs: clamp(Number(process.env.COREBRIDGE_SYNC_INTERVAL_MS) || 5 * 60 * 1000, 30 * 1000, 60 * 60 * 1000),
    overlapMs: clamp(Number(process.env.COREBRIDGE_SYNC_OVERLAP_MS) || 2 * 60 * 1000, 0, 60 * 60 * 1000),
    fullResyncMs: clamp(Number(process.env.COREBRIDGE_SYNC_FULL_RESYNC_MS) || 24 * 60 * 60 * 1000, 60 * 60 * 1000, 7 * 24 * 60 * 60 * 1000),
    take: clamp(Number(process.env.COREBRIDGE_SYNC_TAKE) || 100, 1, 200)
  };
}

async function fetchCoreBridgeOrderSyncPage(config, modifiedOnOrAfterDate, take) {
  const url = buildCoreBridgeOrderUrl(config, {
    take,
    sortBy: "-modifiedDT",
    companylevel: "full",
    contactlevel: "full",
    destinationlevel: "full",
    modifiedOnOrAfterDate: formatCoreBridgeModifiedOnOrAfter(modifiedOnOrAfterDate)
  });
  const response = await fetchWithTimeout(url, {
    headers: {
      Authorization: `Bearer ${config.token}`,
      "Ocp-Apim-Subscription-Key": config.subscriptionKey,
      Accept: "application/json"
    }
  });
  if (!response.ok) {
    throw new Error(`CoreBridge sync returned HTTP ${response.status}.`);
  }
  const body = await response.json();
  return extractCoreBridgeRecords(body)
    .map((record, index) => normalizeCoreBridgeOrder(record, index))
    .filter((order) => order.orderReference || order.customerName);
}

function mergeCoreBridgeRecentOrders(orders, syncType, maxSize = 500) {
  const nowIso = new Date().toISOString();
  if (syncType === "full") {
    coreBridgeRecentOrdersCache = { orders: orders.slice(0, maxSize), updatedAt: nowIso, lastSyncType: "full" };
    return;
  }
  const byId = new Map(coreBridgeRecentOrdersCache.orders.map((order) => [String(order.id), order]));
  for (const order of orders) {
    byId.set(String(order.id), order);
  }
  coreBridgeRecentOrdersCache = { orders: [...byId.values()].slice(0, maxSize), updatedAt: nowIso, lastSyncType: "incremental" };
}

async function runCoreBridgeIncrementalSync({ force = false } = {}) {
  const syncConfig = getCoreBridgeSyncConfig();
  const config = getCoreBridgeConfig();
  if (!config.token || !config.subscriptionKey) {
    return { ok: false, skipped: "not-configured" };
  }
  // Never let a new poll start before the previous one has returned.
  if (coreBridgeSyncRunning) {
    return { ok: false, skipped: "in-flight" };
  }

  coreBridgeSyncRunning = true;
  const runStartedAt = Date.now();
  try {
    const store = await readStore();
    const syncState = sanitizeCoreBridgeSyncState(store.coreBridgeSync);
    const lastFullResyncMs = syncState.lastFullResyncAt ? new Date(syncState.lastFullResyncAt).getTime() : 0;
    const needsFullResync =
      force ||
      !syncState.lastOrderModifiedDT ||
      !Number.isFinite(lastFullResyncMs) ||
      lastFullResyncMs <= 0 ||
      runStartedAt - lastFullResyncMs >= syncConfig.fullResyncMs;

    // Incremental: rewind the cursor by the overlap window so an edit made during the
    // previous poll (or under minor clock skew) is re-seen rather than skipped.
    let modifiedOnOrAfterDate = "";
    if (!needsFullResync) {
      const cursorMs = new Date(syncState.lastOrderModifiedDT).getTime();
      if (Number.isFinite(cursorMs)) {
        modifiedOnOrAfterDate = new Date(cursorMs - syncConfig.overlapMs).toISOString();
      }
    }

    const orders = await fetchCoreBridgeOrderSyncPage(config, modifiedOnOrAfterDate, syncConfig.take);
    mergeCoreBridgeRecentOrders(orders, needsFullResync ? "full" : "incremental");

    // Advance the cursor to the poll's START time (not completion), so records modified while
    // the poll was in flight are picked up next time. Re-read to avoid clobbering concurrent writes.
    const nextStore = await readStore();
    const previousSync = sanitizeCoreBridgeSyncState(nextStore.coreBridgeSync);
    const runStartedIso = new Date(runStartedAt).toISOString();
    nextStore.coreBridgeSync = sanitizeCoreBridgeSyncState({
      lastOrderModifiedDT: runStartedIso,
      lastFullResyncAt: needsFullResync ? runStartedIso : previousSync.lastFullResyncAt,
      updatedAt: new Date().toISOString()
    });
    await writeStore(nextStore);

    return {
      ok: true,
      type: needsFullResync ? "full" : "incremental",
      count: orders.length,
      modifiedOnOrAfterDate: modifiedOnOrAfterDate || null,
      cursor: nextStore.coreBridgeSync
    };
  } catch (error) {
    // Leave the cursor untouched on failure so the next run retries the same window.
    console.error("CoreBridge incremental sync failed.", error.message || error);
    return { ok: false, error: error.message || String(error) };
  } finally {
    coreBridgeSyncRunning = false;
  }
}

function ensureCoreBridgeSyncWorker() {
  const syncConfig = getCoreBridgeSyncConfig();
  if (!syncConfig.enabled || coreBridgeSyncInterval) return;
  coreBridgeSyncInterval = setInterval(() => {
    runCoreBridgeIncrementalSync().catch((error) => {
      console.error("CoreBridge incremental sync tick failed.", error.message || error);
    });
  }, syncConfig.intervalMs);
  if (typeof coreBridgeSyncInterval.unref === "function") {
    coreBridgeSyncInterval.unref();
  }
  setTimeout(() => {
    runCoreBridgeIncrementalSync().catch((error) => {
      console.error("CoreBridge incremental sync (initial) failed.", error.message || error);
    });
  }, 5000);
}

function ensureSocialPostQueueWorker() {
  if (socialPostQueueInterval) return;
  socialPostQueueInterval = setInterval(() => {
    processSocialPostQueue().catch((error) => {
      console.error("Could not process queued social posts.", error);
    });
  }, 30000);
  if (typeof socialPostQueueInterval.unref === "function") {
    socialPostQueueInterval.unref();
  }
  setTimeout(() => {
    processSocialPostQueue().catch((error) => {
      console.error("Could not process queued social posts.", error);
    });
  }, 2000);
}

function warmCoreBridgeMonthlyInvoiceCache() {
  const month = new Intl.DateTimeFormat("en-CA", { timeZone: "Europe/London", year: "numeric", month: "2-digit" })
    .format(new Date())
    .slice(0, 7);
  if (coreBridgeMonthlyInvoiceRequests.has(month)) return;
  const requestPromise = fetchCoreBridgeMonthlyInvoicedTotal(month)
    .then((value) => {
      coreBridgeMonthlyInvoiceCache.set(month, { value, expiresAt: Date.now() + 5 * 60 * 1000 });
      console.log("CoreBridge monthly invoice cache warmed.", JSON.stringify(value));
      return value;
    })
    .catch((error) => {
      console.warn("CoreBridge monthly invoice cache warm failed.", error.message || error);
      return null;
    })
    .finally(() => coreBridgeMonthlyInvoiceRequests.delete(month));
  coreBridgeMonthlyInvoiceRequests.set(month, requestPromise);
}

function cleanSocialPostSpec(value = "") {
  return normalizeSocialText(value)
    .replace(/\b\d{2,5}\s*mm\b/gi, "")
    .replace(/\b\d+(?:\.\d+)?\s*(?:mm|m)\b/gi, "")
    .replace(/\([^)]*\)/g, " ")
    .replace(/\b\d+mm\b/gi, "")
    .replace(/\b3mm\b/gi, "")
    .replace(/\b5mm\b/gi, "")
    .replace(/\s*[xX]\s*/g, " ")
    .replace(/\s+/g, " ")
    .replace(/\s+([,.])/g, "$1")
    .trim();
}

function getSocialPostFeaturePhrases(brief) {
  const text = [brief.primaryDescription, brief.description, ...(brief.items || []).map((item) => item.description)]
    .filter(Boolean)
    .map(cleanSocialPostSpec)
    .join(" ")
    .toLowerCase();
  const features = [];
  if (/poster kit|poster holder|cable poster/.test(text)) {
    features.push("clean cable poster display kits");
  }
  if (/fascia|sign tray|tray|fret cut|push through|opal|illuminat|led/.test(text)) {
    features.push("a digitally printed, stencil-cut illuminated fascia sign");
  }
  if (/window|birch|plywood|3d|dimensional|layer/.test(text)) {
    features.push("layered window-box graphics with dimensional details");
  }
  if (/wall|floor|wrap|ceiling/.test(text)) {
    features.push("wall, ceiling or interior graphic wraps");
  }
  if (brief.hasInstallEvidence && /install|site|stonework|external/.test(text)) {
    features.push("careful external installation on site");
  }
  return [...new Set(features)].slice(0, 4);
}

function getSocialJobEvidence(order = {}, items = [], descriptionCandidates = []) {
  const combined = [
    order.description,
    ...(items || []).map((item) => item.description),
    ...(descriptionCandidates || []).map((candidate) => candidate.text)
  ].filter(Boolean).join(" ").toLowerCase();
  const hasInstallEvidence = /\b(install|installed|installation|fit|fitted|attend site|on site|site visit)\b/i.test(combined);
  const hasDeliveryOnlyEvidence = /\b(delivery|deliver|courier|collection|supplied only|supply only)\b/i.test(combined) && !hasInstallEvidence;
  return {
    hasInstallEvidence,
    hasDeliveryOnlyEvidence,
    evidenceSummary: hasInstallEvidence
      ? "Corebridge includes installation or site attendance wording."
      : hasDeliveryOnlyEvidence
        ? "Corebridge suggests this is supply/delivery rather than installation."
        : "Corebridge does not clearly say installation happened."
  };
}

function sanitizeGeneratedSocialPost(post = "") {
  let text = normalizeSocialText(post)
    .replace(/\bexciting news\b[!,.:\s]*/i, "")
    .replace(/\bpizzazz\b/gi, "impact")
    .replace(/\bjazz(?:ed)?\s+up\b/gi, "made stand out")
    .replace(/\btalk about a glow up!?/gi, "it made a proper difference")
    .replace(/#[A-Za-z0-9_]+/g, "")
    .replace(/[\u2010-\u2015]/g, "-")
    .replace(/[ \t]{2,}/g, " ")
    .replace(/\n[ \t]+/g, "\n")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
  if (!text) return text;
  if (/^we'?re thrilled\b/i.test(text)) {
    text = text.replace(/^we'?re thrilled[^.\n]*[.\n]*/i, "Want to get noticed?\n\n");
  }
  return text
    .split(/\n{2,}|\n(?=\S)/)
    .map((paragraph) => paragraph.replace(/\s+/g, " ").trim())
    .filter(Boolean)
    .join("\n\n");
}

function generateFallbackSocialPost(brief) {
  const customer = brief.customerName || "a client";
  const features = getSocialPostFeaturePhrases(brief);
  const featureSentence = features.length
    ? `For ${customer}, we helped with ${features.join(", ")}.`
    : `For ${customer}, we helped turn a detailed signage brief into something bold, polished and built to be noticed.`;
  return [
    "Want to get noticed? Start with signage people actually stop and look at.",
    "",
    "In a world full of safe choices, the brands that stand out are usually the ones brave enough to show a bit of personality.",
    "",
    featureSentence,
    "",
    "The Corebridge spec might be full of materials, fixings and production detail, but the end result is much simpler: impact, visibility and a finish that feels properly considered.",
    "",
    "At Signs Express (Central Lancashire) & Signs Express (Southport), we bring bold ideas to life.",
    "",
    "Ready to be the business people talk about? Let's make it happen."
  ].join("\n");
}

async function generateSocialPostWithAi(brief) {
  const aiStatus = getSocialPostAiStatus();
  const apiKey = String(process.env.OPENAI_API_KEY || "").trim();
  if (!apiKey) {
    return {
      post: sanitizeGeneratedSocialPost(generateFallbackSocialPost(brief)),
      source: "template",
      warning: "OPENAI_API_KEY is not configured, so this used the local fallback rather than reading the tone file with AI.",
      aiStatus
    };
  }

  const model = aiStatus.model;
  const selectedToneName = String(brief.toneName || "the selected person").trim() || "the selected person";
  const toneTraits = String(brief.toneTraits || "").trim();
  const toneSummary = String(brief.toneSummary || "").trim();
  const transformationExamples = Array.isArray(brief.transformationExamples) ? brief.transformationExamples : [];
  const changeItUp = brief.changeItUp === true;
  const previousPost = String(brief.previousPost || "").trim().slice(0, 3000);
  const lengthMode = ["short", "normal", "long"].includes(String(brief.postLength || "").toLowerCase())
    ? String(brief.postLength).toLowerCase()
    : "normal";
  const targetWords = lengthMode === "short" ? 50 : lengthMode === "long" ? 150 : 100;
  const topicSteer = String(brief.postTopic || "").replace(/\s+/g, " ").trim().slice(0, 500);
  const technicalMode = brief.technicalPost === true;
  const pairedExampleText = transformationExamples.length
    ? transformationExamples.map((example, index) => [
        `Example ${index + 1}`,
        `Reference: ${example.reference || "Unknown"}`,
        `Finished post: ${example.finishedPost || ""}`
      ].join("\n")).join("\n\n")
    : "No paired before/after examples are available for this tone. Use the supporting traits and existing posts instead.";
  const styleSource = [
    `SELECTED TONE OF VOICE: ${selectedToneName}`,
    "",
    "STYLE SOURCE PRIORITY:",
    "1. Supporting traits are the explicit personality, rhythm and writing rules. Follow them closely.",
    "2. Paired examples show exact before/after transformations where available.",
    "3. Existing posts show the writer's natural rhythm, phrasing, humour, paragraph shape and emoji habits.",
    "",
    "SUPPORTING TRAITS:",
    toneTraits || "No supporting traits supplied.",
    "",
    "PAIRED EXAMPLES:",
    pairedExampleText,
    "",
    "EXISTING POSTS / TONE DOCUMENT:",
    toneSummary || "No historic posts supplied."
  ].join("\n");
  const prompt = [
    `Write one LinkedIn post for Signs Express Central Lancashire & Southport in ${selectedToneName}'s style.`,
    "AUTHOR IDENTITY: The post is always written by Signs Express Central Lancashire & Southport. Use we/our/us for Signs Express only. Never write as if the customer is speaking, and never make the customer's mission sound like our mission.",
    "CUSTOMER ROLE: The customer is the client/project recipient. Mention them as the organisation we helped, supplied, delivered to or installed for. Do not open with 'At [customer], we're...' unless the sentence clearly means the job was physically at their site.",
    "Do not default to Matt Rutlidge's style unless Matt Rutlidge is the selected tone of voice.",
    "If there are no paired examples, you must still infer the voice from the supporting traits and existing posts.",
    `Target length: ${targetWords} words. Stay close to this length.`,
    topicSteer ? `Post topic: ${topicSteer}. Treat this as a thinking lens, not a phrase to wedge in. Work out how the product, material, customer, use case or visual result genuinely relates to this topic, then build the post around that useful connection while keeping the CoreBridge job as the proof point.` : "",
    technicalMode ? "Technical mode is on. Be more technically minded. If the customer description is light, inspect technicalSourceFields, sourceFields, lineItems, works-order wording and material/product fields for useful clues such as vinyl type, film, colours, size, substrate or product names. Use those clues to explain why the material or production choice is useful in plain English. You may use general product knowledge for common materials, but do not invent exact specs that are not in the data." : "",
    changeItUp ? "CHANGE IT UP MODE: This is a regeneration. Write from a noticeably different angle, with a different opening hook, different sentence rhythm and different emphasis from the previous attempt." : "",
    previousPost ? `PREVIOUS ATTEMPT TO AVOID COPYING:\n${previousPost}` : "",
    "",
    styleSource,
    "",
    "IMPORTANT TRANSFORMATION:",
    "- The Corebridge data is raw production language. Do not repeat it as a specification list.",
    "- Read primaryDescription, descriptionCandidates, items and lineItems to understand what was supplied, produced or installed.",
    "- lineItems are pre-ranked. They prioritise non-admin product items first, then highest estimated value, then highest quantity. Treat earlier lineItems as more important.",
    "- Treat each entry in lineItems as a separate quotation line unless the wording explicitly says one item is physically part of another.",
    "- Do not blend two separate line items into one invented product. For example, if one line is a prize wheel and another line is a plinth, describe them as separate pieces of the same project, not as a prize wheel wrapped around a plinth.",
    "- Decide what deserves space in the post. Feature the highest-value non-delivery/non-installation/non-courier item first. If values are similar or missing, feature the highest-quantity product item. Treat the rest as secondary and sometimes omit them completely.",
    "- Ignore installation, delivery and courier line items when deciding the main subject, unless there are no product lines or the install itself is genuinely the story.",
    "- If a post topic is supplied, do not just mention the topic at the start and end. Think about the real bridge between the signage and the topic: a practical benefit, seasonal problem, customer story, buying lesson, material advantage or moment where the finished sign matters.",
    "- Example topic logic: if the job is reflective vehicle graphics and the topic is winter, connect reflective detail to darker nights, safer visibility and a tradesperson's van acting like a mobile office that still gets noticed after dark.",
    "- If the supplied topic does not naturally fit, make a light intelligent connection or ignore the topic rather than forcing a clumsy paragraph.",
    "- The tone file may contain spreadsheet rows where column A is a Corebridge job reference and column B is Matt's finished LinkedIn post for that exact job.",
    "- Treat the supporting traits above as the explicit personality and writing rules for the chosen person. Use them alongside the examples and existing posts, not instead of them.",
    "- Read transformationExamples as paired before/after training examples. For each row, mentally ask: what did the selected writer take from the Corebridge job, what did they ignore, what did they simplify, what did they fluff up, and what hook style did they use?",
    "- Find repeatable patterns across all transformationExamples, then apply those patterns to the new Corebridge job.",
    "- Read the existing posts as additional historic LinkedIn examples. Infer the structure, rhythm, emoji use, hooks, line breaks, calls to action and level of technical simplification.",
    "- Before writing, internally build a style map from the supporting traits, existing posts and paired examples: hook formulas, joke patterns, self-deprecating lines, playful misdirection, favourite emojis, emoji count, emoji placement, sentence length, paragraph length and sign-off habits.",
    "- Move much closer to the selected person's actual mannerisms than generic marketing copy. The post should feel like that person wrote it, not like a corporate template.",
    "- Vocabulary rule: use words, phrases and sentence shapes that the selected person actually uses in the supporting traits, paired examples and existing posts. Do not introduce polished marketing language that does not sound like them.",
    "- Exception to the vocabulary rule: if a post topic is supplied, or Technical mode is on, you may use the specific topic/technical vocabulary needed to explain that subject clearly, but keep the surrounding voice in the selected person's style.",
    "- If the tone source clearly supports dry humour, playful comparisons or rhetorical questions, use that kind of hook. If it does not, follow the selected writer's own hook style instead.",
    "- Use the tone source to infer which emojis the selected person likes and where they normally sit. Match the usual emoji density from the tone file rather than adding random emojis.",
    "- Do not over-polish the humour. It should feel human, specific and natural to the selected writer, not corporate.",
    "- Avoid generic AI marketing phrases including pizzazz, jazzed up, glow up, game changer, elevate your brand, stunning solution and proud to announce.",
    "- Check customerClassification before describing the customer. Do not call a council, leisure trust, school, charity, NHS or public sector organisation a business or company. Use organisation, council, venue, team, site or facility instead.",
    "- Learn hook style from the examples. Do not start with generic AI phrases like Exciting news, We are thrilled, We are delighted, In today's fast-paced world, or Transform your space.",
    "- Vary the hook. Do not repeat the same catchphrase or opener every time, even if it appears often in the tone file. Repeated catchphrases can be used occasionally, but not as the default.",
    "- If a specific opener has been used in the previous attempt, do not use that opener again. Find a new angle instead: visual impact, customer problem, production challenge, funny observation, finished result, team effort or practical benefit.",
    "- Turn overcomplicated production wording into a natural post about impact, branding, visibility, design and the finished result.",
    "- Use a hook, short paragraphs, light emoji use where it fits, and a conversational call to action.",
    "- Mention the customer/project if available. Mention designer credit if the source data or tone examples clearly support it, otherwise do not invent names.",
    "- Check the opening line before returning it. It must be clear that Signs Express Central Lancashire & Southport is speaking, not the customer.",
    "- Do not say 'we are on a mission' about the customer. If you mention a customer mission, phrase it as their goal or their organisation's purpose, separate from our role.",
    "- It is fine to mention simplified product phrases such as illuminated fascia sign, window graphics, wall wraps or layered displays.",
    "- Only say installed, installation or on site if hasInstallEvidence is true. If hasDeliveryOnlyEvidence is true, treat it as supplied or delivered.",
    technicalMode
      ? "- Technical mode may include useful dimensions, colour/material names or product names when they help explain the benefit. Still avoid VAT/tax/price/admin lines, HTML entities and list-style quoting."
      : "- Do not include raw dimensions, material thicknesses, internal installation caveats, VAT/tax/price/admin lines, HTML entities, or a list of every Corebridge line item.",
    "- Put a blank line between paragraphs so it is easy to read on LinkedIn.",
    "- Keep it LinkedIn-ready and flowing naturally, not like a quote summary.",
    "- Do not include hashtags.",
    "",
    JSON.stringify(brief, null, 2)
  ].join("\n");

  try {
    const response = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: {
        Authorization: `Bearer ${apiKey}`,
        "Content-Type": "application/json"
      },
      body: JSON.stringify({
        model,
        messages: [
          { role: "system", content: "You are a senior LinkedIn copywriter for a UK signage company. You convert technical signage job descriptions into warm, bold, human social posts in the selected person's proven tone of voice. The selected voice may not be Matt Rutlidge." },
          { role: "user", content: prompt }
        ],
        temperature: changeItUp ? 1.02 : 0.88,
        presence_penalty: changeItUp ? 0.45 : 0.2,
        frequency_penalty: changeItUp ? 0.55 : 0.25
      })
    });
    const payload = await response.json();
    const post = payload?.choices?.[0]?.message?.content?.trim();
    if (!response.ok || !post) throw new Error(payload?.error?.message || "AI generation failed.");
    return { post: sanitizeGeneratedSocialPost(post), source: "ai", aiStatus };
  } catch (error) {
    return { post: sanitizeGeneratedSocialPost(generateFallbackSocialPost(brief)), source: "template", warning: error.message, aiStatus };
  }
}

function createServer() {
  ensureStoreFile();
  ensureInstallersFile();
  ensureRequestsFile();
  ensureUsersFile();
  ensureMemoryMonitor();
  ensureCoreBridgeSyncWorker();
  bootstrapPasswordsFromEnv()
    .then((result) => {
      if (result.updated) {
        console.log(`Bootstrapped passwords for ${result.updated} users.`);
      }
    })
    .catch((error) => {
      console.error("Could not bootstrap auth passwords.", error.message);
    });
  const app = express();

  app.use(compression({ threshold: 1024 }));

  app.use((request, response, next) => {
    const host = String(request.headers.host || "").toLowerCase();
    if (host === "sxpreston.com") {
      response.redirect(301, `https://www.sxpreston.com${request.originalUrl || request.url || "/"}`);
      return;
    }
    next();
  });

  app.use((request, response, next) => {
    const shouldTrack = request.path.startsWith("/api");
    if (!shouldTrack) {
      next();
      return;
    }

    const startedAt = Date.now();
    const startMemory = getMemoryDiagnostics();
    response.on("finish", () => {
      const endMemory = getMemoryDiagnostics();
      const rssDeltaMb = endMemory.rssMb - startMemory.rssMb;
      const heapDeltaMb = endMemory.heapUsedMb - startMemory.heapUsedMb;
      const durationMs = Date.now() - startedAt;
      if (endMemory.rssMb >= 700 || Math.abs(rssDeltaMb) >= 80 || durationMs >= 5000 || response.statusCode >= 500) {
        console.log("[memory] request", JSON.stringify({
          method: request.method,
          path: request.originalUrl || request.path,
          status: response.statusCode,
          durationMs,
          rssDeltaMb,
          heapDeltaMb,
          ...endMemory
        }));
      }
    });
    next();
  });

  app.use((request, response, next) => {
    response.setHeader("X-Robots-Tag", "noindex, nofollow, noarchive, nosnippet");
    next();
  });
  app.use(cors());
  app.use("/api/gos/documents", express.json({ limit: "40mb" }));
  app.use(express.json({ limit: "15mb" }));
  app.use(express.static(PUBLIC_DIR, {
    setHeaders(response, filePath) {
      if (filePath.endsWith("sw.js")) {
        response.setHeader("Cache-Control", "no-cache, no-store, must-revalidate");
      }
    }
  }));
  app.use((request, response, next) => {
    clearExpiredSessions();
    next();
  });

  app.post("/api/integrations/timemoto/webhook", async (request, response) => {
    const providedToken = String(
      request.query?.token ||
      request.headers["x-timemoto-token"] ||
      request.headers["x-webhook-token"] ||
      ""
    ).trim();

    if (TIMEMOTO_WEBHOOK_TOKEN && providedToken !== TIMEMOTO_WEBHOOK_TOKEN) {
      response.status(401).json({ error: "Invalid webhook token." });
      return;
    }

    const payload = request.body && typeof request.body === "object" ? request.body : {};
    const extracted = extractAttendanceWebhookFields(payload);
    const eventType = pickFirstWebhookValue(
      payload?.event,
      payload?.type,
      payload?.action,
      getWebhookNestedValue(payload, "data.event"),
      getWebhookNestedValue(payload, "data.type"),
      "timemoto-webhook"
    );

    const store = await readStore();
    const usersStore = await readUsersStore();
    store.attendanceWebhookEvents = Array.isArray(store.attendanceWebhookEvents) ? store.attendanceWebhookEvents : [];

    let imported = false;
    let importNote = "";
    let nextEntry = null;

    if (!extracted.person || !extracted.date) {
      importNote = "Webhook captured, but person/date could not be mapped yet.";
    } else {
      store.attendanceEntries = Array.isArray(store.attendanceEntries) ? store.attendanceEntries : [];
      const identity = getHolidayStaffIdentityKey(extracted.person);
      const existingIndex = store.attendanceEntries.findIndex(
        (entry) =>
          getHolidayStaffIdentityKey(entry.person) === identity &&
          String(entry.date || "") === extracted.date
      );

      const existingEntry = existingIndex >= 0 ? sanitizeAttendanceEntry(store.attendanceEntries[existingIndex]) : null;
      const fallbackTime = extracted.rawTime;
      const nextPunches = Array.isArray(existingEntry?.rawPunches) ? [...existingEntry.rawPunches] : [];
      const punchTime = extracted.clockIn || extracted.clockOut || fallbackTime || "";
      const punchType = extracted.action || (extracted.clockOut ? "out" : extracted.clockIn ? "in" : "");
      if (punchTime && punchType) {
        const nextPunch = sanitizeAttendancePunch({
          id: payload?.id || getWebhookNestedValue(payload, "id") || makeId(),
          type: punchType,
          time: punchTime,
          source: "timemoto",
          receivedAt: new Date().toISOString()
        });
        const duplicatePunch = nextPunches.some(
          (entry) =>
            (nextPunch.id && entry.id === nextPunch.id) ||
            (entry.type === nextPunch.type && entry.time === nextPunch.time && entry.source === nextPunch.source)
        );
        if (!duplicatePunch) {
          nextPunches.push(nextPunch);
        }
      }

      let timeMotoClockIn = extracted.clockIn || existingEntry?.timeMotoClockIn || "";
      let timeMotoClockOut = extracted.clockOut || existingEntry?.timeMotoClockOut || "";

      if (!extracted.clockIn && !extracted.clockOut && fallbackTime) {
        if (!existingEntry?.timeMotoClockIn) {
          timeMotoClockIn = fallbackTime;
        } else if (!existingEntry?.timeMotoClockOut && fallbackTime !== existingEntry.timeMotoClockIn) {
          timeMotoClockOut = fallbackTime;
        }
      }

      nextEntry = sanitizeAttendanceEntry({
        ...(existingEntry || {}),
        person: extracted.person,
        date: extracted.date,
        rawPunches: nextPunches,
        timeMotoClockIn,
        timeMotoClockOut,
        source: "timemoto"
      });

      if (!nextEntry.clockIn && !nextEntry.clockOut) {
        importNote = "Webhook captured, but no usable clocking time was found.";
        nextEntry = null;
      } else {
        if (existingIndex >= 0) {
          nextEntry.id = store.attendanceEntries[existingIndex].id;
          nextEntry.createdAt = store.attendanceEntries[existingIndex].createdAt || nextEntry.createdAt;
          nextEntry.employeeNote = store.attendanceEntries[existingIndex].employeeNote || nextEntry.employeeNote;
          store.attendanceEntries[existingIndex] = nextEntry;
        } else {
          store.attendanceEntries.unshift(nextEntry);
        }
        syncAttendanceMissingNotification(store, usersStore.users || [], nextEntry);
        imported = true;
      }
    }

    store.attendanceWebhookEvents.unshift(
      sanitizeAttendanceWebhookEvent({
        provider: "timemoto",
        eventType,
        person: extracted.person,
        date: extracted.date,
        clockIn: nextEntry?.clockIn || "",
        clockOut: nextEntry?.clockOut || "",
        imported,
        importNote,
        payload
      })
    );

    await writeStore(store);
    if (nextEntry) {
      broadcast("attendance-updated", {
        monthId: String(nextEntry.date || "").slice(0, 7),
        date: nextEntry.date
      });
    }

    response.status(202).json({
      ok: true,
      imported,
      importNote,
      mapped: {
        person: extracted.person,
        date: extracted.date,
        clockIn: nextEntry?.clockIn || "",
        clockOut: nextEntry?.clockOut || ""
      }
    });
  });

  app.post("/api/credit-applications", async (request, response) => {
    try {
      const application = sanitizeCreditApplicationPayload(request.body || {});
      const missing = validateCreditApplication(application);
      if (missing.length) {
        response.status(400).json({ error: `Please complete: ${missing.join(", ")}.` });
        return;
      }

      const supportingDocumentRaw = request.body?.supportingDocument;
      const supportingDocument =
        supportingDocumentRaw && typeof supportingDocumentRaw === "object" && !Array.isArray(supportingDocumentRaw)
          ? supportingDocumentRaw
          : null;
      const supportingDataUrl = String(supportingDocument?.dataUrl || "").trim();
      const supportingName = sanitizeCreditApplicationText(
        supportingDocument?.originalName || supportingDocument?.fileName || "supporting-document",
        180
      );
      const supportingDecoded = supportingDataUrl ? decodeDataUrl(supportingDataUrl) : null;
      if (!supportingDecoded) {
        response.status(400).json({ error: "Please attach a company letterhead or supporting document." });
        return;
      }

      const allowedAttachmentTypes = new Set([
        "application/pdf",
        "image/png",
        "image/jpeg",
        "image/jpg",
        "image/webp"
      ]);
      if (!allowedAttachmentTypes.has(String(supportingDecoded.contentType || "").toLowerCase())) {
        response.status(400).json({ error: "The supporting document must be a PDF, PNG, JPG or WEBP file." });
        return;
      }

      const transportConfig = getCreditApplicationTransportConfig();
      if (!transportConfig) {
        response.status(500).json({ error: "Email is not configured yet. Please set SMTP details on the server." });
        return;
      }

      const pdfBuffer = buildCreditApplicationPdf(application);
      const safeCompany = String(application.tradingName || application.companyName || "customer")
        .replace(/[^a-z0-9]+/gi, "-")
        .replace(/^-+|-+$/g, "")
        .slice(0, 80) || "customer";
      const submittedDate = String(application.submittedAt || "").slice(0, 10) || toIsoDate(getTodayInLondon());
      const pdfFileName = `credit-application-${safeCompany}-${submittedDate}.pdf`;

      const htmlReferences = (application.references || [])
        .map((reference, index) => {
          const addressHtml = String(reference.address || "")
            .split("\n")
            .filter(Boolean)
            .map((line) => escapeHtml(line))
            .join("<br />");
          return `
            <div style="margin:12px 0 16px;">
              <strong>Reference ${index + 1}</strong><br />
              Trading name: ${escapeHtml(reference.tradingName || "-")}<br />
              Address: ${addressHtml || "-"}<br />
              Post code: ${escapeHtml(reference.postCode || "-")}<br />
              Email: ${escapeHtml(reference.email || "-")}
            </div>
          `;
        })
        .join("");

      const transporter = nodemailer.createTransport(transportConfig);
      await transporter.sendMail({
        from: getCreditApplicationFromAddress(),
        to: CREDIT_APPLICATION_TO,
        cc: CREDIT_APPLICATION_CC.join(", "),
        replyTo: application.email,
        subject: `Credit application - ${application.tradingName || application.companyName || "Customer"}`,
        text: [
          `A new credit application has been submitted for ${application.tradingName || application.companyName || "Customer"}.`,
          "",
          `Contact: ${application.contactName}`,
          `Email: ${application.email}`,
          `Telephone: ${application.telephone}`,
          "",
          "The completed application PDF is attached."
        ].join("\n"),
        html: `
          <div style="font-family:Arial,Helvetica,sans-serif;color:#0f172a;line-height:1.5;">
            <h2 style="margin:0 0 16px;color:#5f3c74;">New credit application</h2>
            <p><strong>Trading name:</strong> ${escapeHtml(application.tradingName || "-")}<br />
            <strong>Company name:</strong> ${escapeHtml(application.companyName || application.tradingName || "-")}<br />
            <strong>Contact:</strong> ${escapeHtml(application.contactName || "-")}<br />
            <strong>Email:</strong> ${escapeHtml(application.email || "-")}<br />
            <strong>Telephone:</strong> ${escapeHtml(application.telephone || "-")}</p>
            <p><strong>Address:</strong><br />${String(application.address || "")
              .split("\n")
              .filter(Boolean)
              .map((line) => escapeHtml(line))
              .join("<br />")}</p>
            <div>${htmlReferences}</div>
            <p><strong>Cancellation fee notice accepted:</strong> ${application.acceptedCancellationNotice ? "Yes" : "No"}</p>
            <p>The completed application PDF and supporting document are attached.</p>
          </div>
        `,
        attachments: [
          {
            filename: pdfFileName,
            content: pdfBuffer,
            contentType: "application/pdf"
          },
          {
            filename: supportingName || `supporting-document${extensionForContentType(supportingDecoded.contentType)}`,
            content: supportingDecoded.buffer,
            contentType: supportingDecoded.contentType
          }
        ]
      });

      response.status(201).json({ ok: true });
    } catch (error) {
      console.error("Could not submit credit application.", error);
      response.status(500).json({ error: error.message || "Could not submit the credit application." });
    }
  });

  app.get("/api/auth/users", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    const freshSessionUser = await getFreshSessionUser(session);

    const store = await readUsersStore();
    const users = canManagePermissions(freshSessionUser)
      ? store.users
      : store.users.filter((user) => String(user.id || "") === String(freshSessionUser.id || ""));

    response.json(users.map((user) => ({
      ...sanitizeUser(user),
      canManagePermissions: canManagePermissions(sanitizeUser(user))
    })));
  });

  app.get("/api/auth/active-users", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    const freshSessionUser = await getFreshSessionUser(session);
    if (!canAccessBoard(freshSessionUser)) {
      response.status(403).json({ error: "Board access required." });
      return;
    }

    const store = await readUsersStore();
    const users = (Array.isArray(store.users) ? store.users : [])
      .map((user) => sanitizeUser(user))
      .filter((user) => {
        const status = String(user.status || "").trim().toLowerCase();
        return String(user.displayName || "").trim() && user.active !== false && user.isActive !== false && user.disabled !== true && user.deleted !== true && !["inactive", "disabled", "archived"].includes(status);
      })
      .sort((left, right) => String(left.displayName || "").localeCompare(String(right.displayName || "")))
      .map((user) => ({
        id: user.id,
        displayName: user.displayName,
        status: user.status || "",
        active: user.active,
        isActive: user.isActive,
        disabled: user.disabled,
        deleted: user.deleted,
        photoDataUrl: user.photoDataUrl || ""
      }));

    response.json(users);
  });

  app.get("/api/auth/me", (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Not signed in." });
      return;
    }

    getFreshSessionUser(session)
      .then((freshUser) => {
        sessions.set(session.sessionId, {
          user: freshUser,
          expiresAt: session.expiresAt
        });
        response.json({
          user: {
            ...freshUser,
            canManagePermissions: canManagePermissions(freshUser)
          }
        });
      })
      .catch((error) => {
        response.status(500).json({ error: error.message || "Could not load current user." });
      });
  });

  app.post("/api/auth/login", async (request, response) => {
    const displayName = String(request.body?.displayName || "").trim();
    const password = String(request.body?.password || "");
    const store = await readUsersStore();
    const user = store.users.find(
      (entry) => String(entry.displayName || "").toLowerCase() === displayName.toLowerCase()
    );

    if (!user || !user.passwordHash) {
      response.status(401).json({ error: "That account is not ready yet." });
      return;
    }

    if (!verifyPassword(password, user)) {
      response.status(401).json({ error: "Incorrect password." });
      return;
    }

    const sessionUser = sanitizeUser(user);
    if (!canAccessBoard(sessionUser) && !canAccessInstaller(sessionUser) && !canAccessHolidays(sessionUser) && !canAccessAttendance(sessionUser) && !canAccessMileage(sessionUser) && !canAccessMaterials(sessionUser) && !canAccessOrderPanels(sessionUser) && !canAccessVanEstimator(sessionUser) && !canAccessRams(sessionUser) && !canAccessSocialPost(sessionUser) && !canAccessDescriptionPull(sessionUser) && !canAccessProForma(sessionUser) && !canAccessMustang(sessionUser)) {
      response.status(403).json({ error: "That account does not have access." });
      return;
    }
    const { sessionId, expiresAt } = createSession(sessionUser);
    response.setHeader("Set-Cookie", serializeSessionCookie(sessionId, { expiresAt }));
    response.json({ user: { ...sessionUser, canManagePermissions: canManagePermissions(sessionUser) } });
  });

  app.post("/api/auth/users", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    request.user = session.user;
    if (!requirePermissionsManager(request, response)) return;

    try {
      const user = await createUser({
        displayName: request.body?.displayName,
        role: request.body?.role,
        password: request.body?.password
      });

      const store = await readStore();
      const holidayPerson = getHolidayStaffPerson(user.displayName);
      const yearStart = getCurrentHolidayYearStart();
      const allowanceExists = (store.holidayAllowances || []).some(
        (entry) =>
          Number(entry.yearStart || 0) === yearStart &&
          String(entry.person || "").trim().toLowerCase() === String(holidayPerson || "").trim().toLowerCase()
      );

      if (!allowanceExists && holidayPerson) {
        store.holidayAllowances = Array.isArray(store.holidayAllowances) ? store.holidayAllowances : [];
        store.holidayAllowances.unshift(
          sanitizeHolidayAllowance({
            yearStart,
            person: holidayPerson
          })
        );
        await writeStore(store);
      }

      response.json({ user });
    } catch (error) {
      response.status(400).json({ error: error.message || "Could not create user." });
    }
  });

  app.get("/api/auth/backup-export", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    request.user = session.user;
    if (!requirePermissionsManager(request, response)) return;

    try {
      const [store, usersStore, installers, requests] = await Promise.all([
        readStore(),
        readUsersStore(),
        readInstallersStore(),
        readRequestsStore()
      ]);
      const stamp = new Date().toISOString().replace(/[:.]/g, "-");
      const payload = {
        exportedAt: new Date().toISOString(),
        exportedBy: sanitizeUser(request.user),
        data: {
          boardStore: store,
          usersStore,
          installers,
          requests
        }
      };
      response.setHeader("Content-Type", "application/json; charset=utf-8");
      response.setHeader("Content-Disposition", `attachment; filename="sx-portal-backup-${stamp}.json"`);
      response.send(`${JSON.stringify(payload, null, 2)}\n`);
    } catch (error) {
      console.error(error);
      response.status(500).json({ error: error.message || "Could not export backup." });
    }
  });

  app.post("/api/auth/logout", (request, response) => {
    const session = getSessionFromRequest(request);
    if (session?.sessionId) {
      sessions.delete(session.sessionId);
    }
    response.setHeader("Set-Cookie", serializeSessionCookie("", { clear: true }));
    response.json({ ok: true });
  });

  app.patch("/api/auth/users/:id/permissions", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    request.user = session.user;
    if (!requirePermissionsManager(request, response)) return;

    try {
        const updatedUser = await updateUserPermissions(request.params.id, {
          board: request.body?.board,
          designBoard: request.body?.designBoard,
          filtering: request.body?.filtering,
          installer: request.body?.installer,
          holidays: request.body?.holidays,
          attendance: request.body?.attendance,
        mileage: request.body?.mileage,
        materials: request.body?.materials,
        orderPanels: request.body?.orderPanels,
        vanEstimator: request.body?.vanEstimator,
          rams: request.body?.rams,
          socialPost: request.body?.socialPost,
          descriptionPull: request.body?.descriptionPull,
          proForma: request.body?.proForma
        });
      response.json({ user: updatedUser });
    } catch (error) {
      response.status(400).json({ error: error.message || "Could not update permissions." });
    }
  });

  app.patch("/api/auth/users/:id/attendance-profile", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    request.user = session.user;
    if (!canManagePermissions(request.user)) {
      response.status(403).json({ error: "Only Matt Rutlidge can change attendance settings." });
      return;
    }

    try {
      const user = await updateUserAttendanceProfile(request.params.id, request.body || {});
      response.json({ user });
    } catch (error) {
      console.error(error);
      response.status(400).json({ error: error.message || "Could not update attendance settings." });
    }
  });

  app.patch("/api/auth/users/:id/profile", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    request.user = session.user;
    if (!requirePermissionsManager(request, response)) return;

    try {
      const user = await updateUserProfile(request.params.id, request.body || {});
      response.json({ user });
    } catch (error) {
      console.error(error);
      response.status(400).json({ error: error.message || "Could not update user profile." });
    }
  });

  app.patch("/api/auth/users/:id/password", async (request, response) => {
    const session = getSessionFromRequest(request);
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    request.user = session.user;
    if (!requirePermissionsManager(request, response)) return;

    try {
      const user = await setUserPasswordById(request.params.id, request.body?.password);
      response.json({ user });
    } catch (error) {
      response.status(400).json({ error: error.message || "Could not update password." });
    }
  });

    app.delete("/api/auth/users/:id", async (request, response) => {
      const session = getSessionFromRequest(request);
      if (!session) {
        response.status(401).json({ error: "Login required." });
        return;
    }

      request.user = session.user;
      if (!requirePermissionsManager(request, response)) return;

      try {
        const deletedUser = await deleteUser(request.params.id);
        const store = await readStore();
        const deletedDisplayName = String(deletedUser?.displayName || "").trim();
        const deletedPersonKey = getHolidayStaffIdentityKey(getHolidayStaffPerson(deletedDisplayName) || deletedDisplayName);

        store.holidays = (store.holidays || []).filter((entry) => {
          if (getHolidayType(entry) === "birthday") return true;
          return getHolidayStaffIdentityKey(entry.person) !== deletedPersonKey;
        });
        store.holidayRequests = (store.holidayRequests || []).filter((entry) => {
          const samePerson = getHolidayStaffIdentityKey(entry.person) === deletedPersonKey;
          const sameRequester = String(entry.requestedByUserId || "") === String(deletedUser.id || "");
          return !samePerson && !sameRequester;
        });
          store.holidayAllowances = (store.holidayAllowances || []).filter(
            (entry) => getHolidayStaffIdentityKey(entry.person) !== deletedPersonKey
          );
          store.attendanceEntries = (store.attendanceEntries || []).filter(
            (entry) => getHolidayStaffIdentityKey(entry.person) !== deletedPersonKey
          );
          store.mileageClaims = (store.mileageClaims || []).filter(
            (entry) => String(entry.userId || "") !== String(deletedUser.id || "")
          );
          store.notifications = (store.notifications || []).filter(
            (entry) => String(entry.userId || "") !== String(deletedUser.id || "")
          );

        await writeStore(store);
        response.json({ user: deletedUser });
      } catch (error) {
        response.status(400).json({ error: error.message || "Could not delete user." });
      }
    });

  app.use("/api/gos", createGosRouter({
    dataDir: path.join(path.dirname(getDataFile()), "gos-vehicle-liveries"),
    verifyMail: async () => {
      const config = getCreditApplicationTransportConfig();
      if (!config) throw new Error("SMTP is not configured.");
      return nodemailer.createTransport({ ...config, connectionTimeout: 15000, greetingTimeout: 10000, socketTimeout: 15000 }).verify();
    },
    sendMail: async (message) => {
      const config = getCreditApplicationTransportConfig();
      if (!config) throw new Error("SMTP is not configured.");
      return nodemailer.createTransport(config).sendMail({ ...message, from: getCreditApplicationFromAddress() });
    }
  }));

  app.use("/api", async (request, response, next) => {
    if (request.path.startsWith("/auth/")) {
      next();
      return;
    }
    if (request.method === "GET" && (request.path === "/mustang" || request.path.startsWith("/mustang/photos/"))) {
      next();
      return;
    }
    if (request.path === "/igloo/customer/unlock") {
      next();
      return;
    }
    if (request.path === "/scouts/customer/unlock") {
      next();
      return;
    }
    if (request.path.startsWith("/scouts/customer")) {
      if (!hasScoutsCustomerAccess(request)) {
        response.status(401).json({ error: "Scouts portal login required." });
        return;
      }
      next();
      return;
    }
    if (request.path.startsWith("/igloo/customer") || request.path.startsWith("/igloo/templates/") || request.path.startsWith("/igloo/images/") || request.path.startsWith("/igloo/completion-photos/")) {
      if (!hasIglooCustomerAccess(request)) {
        response.status(401).json({ error: "IGLOO password required." });
        return;
      }
      next();
      return;
    }

    const session = getSessionFromRequest(request);
    if (request.path === "/morning-meeting/send") {
      request.user = session ? await getFreshSessionUser(session) : null;
      next();
      return;
    }
    if (!session) {
      response.status(401).json({ error: "Login required." });
      return;
    }

    const freshUser = await getFreshSessionUser(session);
    sessions.set(session.sessionId, {
      user: freshUser,
      expiresAt: session.expiresAt
    });
    request.user = freshUser;
    next();
  });

  app.get("/healthz", (request, response) => {
    response.json({ ok: true });
  });

  app.use("/api/staff-events", createStaffEventsRouter({
    dataDir: path.dirname(getDataFile()),
    canManage: canManagePermissions,
    getUsers: async () => (await readUsersStore()).users.map(({ id, displayName }) => ({ id, displayName }))
  }));

  app.use("/api/staff-history", createStaffHistoryRouter({
    dataDir: path.dirname(getDataFile()),
    isOwner: async (user) => {
      if (!user?.id || !canManagePermissions(user)) return false;
      const { users } = await readUsersStore();
      return users.some((entry) => entry.id === user.id && canManagePermissions(entry));
    }
  }));

  app.get("/api/diagnostics/memory", (request, response) => {
    if (!requirePermissionsManager(request, response)) return;
    response.json({
      ok: true,
      capturedAt: new Date().toISOString(),
      memory: getMemoryDiagnostics(),
      lastMemorySnapshot,
      process: {
        pid: process.pid,
        node: process.version,
        platform: process.platform
      }
    });
  });


  app.post("/api/igloo/customer/unlock", (request, response) => {
    const password = String(request.body?.password || "");
    if (password !== IGLOO_CUSTOMER_PASSWORD) {
      response.status(401).json({ error: "Incorrect password." });
      return;
    }
    response.setHeader("Set-Cookie", serializeIglooCustomerCookie());
    response.json({ ok: true });
  });

  app.post("/api/scouts/customer/unlock", (request, response) => {
    const username = String(request.body?.username || "").trim();
    const password = String(request.body?.password || "");
    if (username.toLowerCase() !== SCOUTS_CUSTOMER_USERNAME.toLowerCase() || password !== SCOUTS_CUSTOMER_PASSWORD) {
      response.status(401).json({ error: "Incorrect username or password." });
      return;
    }
    response.setHeader("Set-Cookie", serializeScoutsCustomerCookie());
    response.json({ ok: true });
  });

  app.get("/api/scouts/customer/session", async (request, response) => {
    try {
      const pricing = getScoutsPublicPricing(await readScoutsPricing());
      response.json({ ok: true, pricing });
    } catch (error) {
      response.status(500).json({ error: "Could not load Scouts pricing." });
    }
  });

  app.post("/api/scouts/customer/orders", async (request, response) => {
    try {
      const rawSigns = Array.isArray(request.body?.signs) ? request.body.signs : [];
      const invalidSign = rawSigns.some((sign) =>
        !String(sign?.groupName || "").trim()
        || (
          !SCOUTS_SIGN_PRODUCTS.some((product) => product.id === String(sign?.productId || ""))
          && String(sign?.productId || "") !== SCOUTS_CUSTOM_PRODUCT_ID
        )
        || (String(sign?.productId || "") === SCOUTS_CUSTOM_PRODUCT_ID && (Number(sign?.width) < 50 || Number(sign?.width) > 5000 || Number(sign?.height) < 50 || Number(sign?.height) > 5000))
        || Number(sign?.quantity || 0) < 1
      );
      if (!String(request.body?.fullName || "").trim() || !String(request.body?.mobile || "").trim() || !looksLikeEmail(request.body?.email) || !String(request.body?.groupName || "").trim() || !String(request.body?.address || "").trim()) {
        response.status(400).json({ error: "Please complete all contact and group details." });
        return;
      }
      if (!rawSigns.length || invalidSign) {
        response.status(400).json({ error: "Add at least one valid sign with a group name, width and height." });
        return;
      }

      const pricingSettings = await readScoutsPricing();
      const publicPricing = getScoutsPublicPricing(pricingSettings);
      let order = sanitizeScoutsOrder({ ...request.body, id: makeId(), submittedAt: new Date().toISOString() }, publicPricing);
      let orders = await readScoutsOrders();
      orders.unshift(order);
      await writeScoutsOrders(orders);

      let emailWarning = "";
      try {
        const transportConfig = getCreditApplicationTransportConfig();
        if (!transportConfig) throw new Error("SMTP is not configured.");
        const signLines = order.signs.map((sign, index) =>
          `${index + 1}. ${sign.title} ${sign.width} x ${sign.height}mm (${sign.code}) - ${sign.groupName} - Qty ${sign.quantity} - £${sign.lineTotal.toFixed(2)} ex VAT`
        );
        const transporter = nodemailer.createTransport(transportConfig);
        await transporter.sendMail({
          from: getCreditApplicationFromAddress(),
          to: SCOUTS_ORDER_TO,
          cc: [...new Set([order.email, ...pricingSettings.ccEmails])],
          replyTo: order.email,
          subject: `Scouts sign order - ${order.groupName} - ${order.id}`,
          text: [
            "A new Scouts sign order has been submitted.",
            "",
            `Order: ${order.id}`,
            `Name: ${order.fullName}`,
            `Mobile: ${order.mobile}`,
            `Email: ${order.email}`,
            `Group: ${order.groupName}`,
            `Address: ${order.address}`,
            `Order notes / requests: ${order.orderNotes || "None"}`,
            `Fulfilment: ${order.collection ? "Collect from store" : "Delivery"}`,
            "",
            ...signLines,
            "",
            `Signs ex VAT: £${order.signsTotal.toFixed(2)}`,
            `Delivery ex VAT: £${order.deliveryFee.toFixed(2)}`,
            `Subtotal ex VAT: £${order.subtotalExVat.toFixed(2)}`,
            `VAT at 20%: £${order.vatAmount.toFixed(2)}`,
            `Total inc VAT: £${order.total.toFixed(2)}`,
            "",
            `Material: ${pricingSettings.productInfo.material}`,
            `Finish: ${pricingSettings.productInfo.finish}`,
            `Lead time: ${pricingSettings.productInfo.leadTime}`,
            `Price note: ${pricingSettings.productInfo.priceNote}`,
            "A payment link will be sent shortly."
          ].join("\n"),
          attachments: order.signs.map((sign, index) => ({
            filename: `scouts-sign-${index + 1}-${sign.width}x${sign.height}.svg`,
            content: buildScoutsSignArtworkSvg(sign, order),
            contentType: "image/svg+xml"
          }))
        });
        order = { ...order, emailSent: true };
        orders = orders.map((entry) => entry.id === order.id ? order : entry);
        await writeScoutsOrders(orders);
      } catch (emailError) {
        console.error("Could not send Scouts order email.", emailError.message || emailError);
        emailWarning = "The order was saved, but the email could not be sent automatically.";
      }

      response.json({ order, emailWarning });
    } catch (error) {
      console.error("Could not save Scouts order.", error.message || error);
      response.status(500).json({ error: "Could not save the order. Please try again." });
    }
  });

  app.get("/api/scouts/admin/orders", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const pricing = await readScoutsPricing();
      response.json({ orders: await readScoutsOrders(), pricing, publicPricing: getScoutsPublicPricing(pricing) });
    } catch (error) {
      response.status(500).json({ error: "Could not load Scouts orders." });
    }
  });

  app.put("/api/scouts/admin/pricing", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const costPerSquareMetre = Number(request.body?.costPerSquareMetre);
      const grossProfitMargin = Number(request.body?.grossProfitMargin);
      const deliveryRates = Array.isArray(request.body?.deliveryRates) ? request.body.deliveryRates : [];
      const rawCcEmails = Array.isArray(request.body?.ccEmails) ? request.body.ccEmails : String(request.body?.ccEmails || "").split(/[\n,;]+/);
      const invalidCcEmail = rawCcEmails.some((email) => String(email || "").trim() && !looksLikeEmail(email));
      const invalidDeliveryRate = DEFAULT_SCOUTS_DELIVERY_RATES.some((expected) => {
        const rate = deliveryRates.find((entry) => String(entry?.id || "") === expected.id);
        return !rate || !Number.isFinite(Number(rate.costPrice)) || Number(rate.costPrice) < 0 || !Number.isFinite(Number(rate.sellPrice)) || Number(rate.sellPrice) < 0;
      });
      if (!Number.isFinite(costPerSquareMetre) || !Number.isFinite(grossProfitMargin) || !(costPerSquareMetre > 0) || grossProfitMargin < 0 || grossProfitMargin >= 95 || invalidDeliveryRate || invalidCcEmail) {
        response.status(400).json({ error: "Enter valid pricing, delivery rates, and CC email addresses." });
        return;
      }
      const pricing = await writeScoutsPricing({ costPerSquareMetre, grossProfitMargin, deliveryRates, customerNotes: request.body?.customerNotes, ccEmails: rawCcEmails, productInfo: request.body?.productInfo });
      response.json({ pricing, publicPricing: getScoutsPublicPricing(pricing) });
    } catch (error) {
      console.error("Could not save Scouts pricing.", error.message || error);
      response.status(500).json({ error: "Could not save Scouts pricing." });
    }
  });

  app.get("/api/igloo/customer", async (request, response) => {
    try {
      response.json(toPublicIglooTracker((await readStore()).igloo));
    } catch (error) {
      console.error("Could not load IGLOO customer tracker.", error.message || error);
      response.status(500).json({ error: "Could not load the IGLOO tracker." });
    }
  });

  app.get("/api/igloo/images/:coolerId", async (request, response) => {
    try {
      const tracker = sanitizeIglooTracker((await readStore()).igloo);
      const cooler = tracker.coolers.find((entry) => entry.id === String(request.params.coolerId || ""));
      if (!cooler) {
        response.status(404).json({ error: "Image not found." });
        return;
      }
      const directory = getIglooImageUploadsDir();
      const storageName = cooler.imageStorageName || await findLatestIglooUploadForCooler(directory, cooler.id);
      if (!storageName) {
        response.status(404).json({ error: "Image not found." });
        return;
      }
      const filePath = path.join(directory, storageName);
      if (!fs.existsSync(filePath)) {
        response.status(404).json({ error: "Image not found." });
        return;
      }
      response.setHeader("Content-Type", cooler.imageContentType || contentTypeForExtension(path.extname(storageName)) || "image/jpeg");
      response.setHeader("Cache-Control", "no-store");
      response.sendFile(filePath);
    } catch (error) {
      console.error("Could not load IGLOO image.", error.message || error);
      response.status(500).json({ error: "Could not load the image." });
    }
  });

  app.get("/api/igloo/completion-photos/:coolerId/:photoId", async (request, response) => {
    try {
      const tracker = sanitizeIglooTracker((await readStore()).igloo);
      const cooler = tracker.coolers.find((entry) => entry.id === String(request.params.coolerId || ""));
      const photo = (cooler?.completionPhotos || []).find((entry) => entry.id === String(request.params.photoId || ""));
      if (!photo?.storageName) {
        response.status(404).json({ error: "Completion photo not found." });
        return;
      }
      const filePath = path.join(getIglooCompletionUploadsDir(), photo.storageName);
      if (!fs.existsSync(filePath)) {
        response.status(404).json({ error: "Completion photo not found." });
        return;
      }
      response.setHeader("Content-Type", photo.contentType || "image/jpeg");
      response.setHeader("Cache-Control", "no-store");
      response.sendFile(filePath);
    } catch (error) {
      console.error("Could not load IGLOO completion photo.", error.message || error);
      response.status(500).json({ error: "Could not load completion photo." });
    }
  });

  app.get("/api/igloo/templates/:coolerId", async (request, response) => {
    try {
      const tracker = sanitizeIglooTracker((await readStore()).igloo);
      const cooler = tracker.coolers.find((entry) => entry.id === String(request.params.coolerId || ""));
      if (!cooler?.templatePdfStorageName) {
        response.status(404).json({ error: "Template not found." });
        return;
      }
      const filePath = path.join(getIglooTemplateUploadsDir(), cooler.templatePdfStorageName);
      if (!fs.existsSync(filePath)) {
        response.status(404).json({ error: "Template not found." });
        return;
      }
      response.setHeader("Content-Type", cooler.templatePdfContentType || "application/pdf");
      response.setHeader("Content-Disposition", "inline; filename=\"" + (cooler.templatePdfFileName || cooler.model + " template.pdf").replace(/[\r\n\"]/g, "") + "\"");
      response.sendFile(filePath);
    } catch (error) {
      console.error("Could not load IGLOO template.", error.message || error);
      response.status(500).json({ error: "Could not load the template." });
    }
  });

  app.post("/api/igloo/customer/coolers/:coolerId/template", async (request, response) => {
    try {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === String(request.params.coolerId || ""));
      if (coolerIndex === -1) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      tracker.coolers[coolerIndex] = await storeIglooTemplateUpload(tracker.coolers[coolerIndex], request.body || {});
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not upload IGLOO customer template.", error.message || error);
      response.status(400).json({ error: error.message || "Could not upload template." });
    }
  });

  app.patch("/api/igloo/customer/coolers/:coolerId/note", async (request, response) => {
    try {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === String(request.params.coolerId || ""));
      if (coolerIndex === -1) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      tracker.coolers[coolerIndex] = {
        ...tracker.coolers[coolerIndex],
        clientNote: sanitizeIglooText(request.body?.clientNote, 1200),
        updatedAt: new Date().toISOString()
      };
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not save IGLOO client note.", error.message || error);
      response.status(400).json({ error: error.message || "Could not save note." });
    }
  });

  app.get("/api/igloo/admin", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      response.json(toPublicIglooTracker((await readStore()).igloo));
    } catch (error) {
      console.error("Could not load IGLOO admin tracker.", error.message || error);
      response.status(500).json({ error: "Could not load IGLOO." });
    }
  });

  app.put("/api/igloo/admin", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      store.igloo = sanitizeIglooTracker(request.body || {});
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not save IGLOO tracker.", error.message || error);
      response.status(400).json({ error: error.message || "Could not save IGLOO." });
    }
  });

  app.post("/api/igloo/admin/coolers", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const family = sanitizeIglooText(request.body?.family || "Custom", 120) || "Custom";
      const model = sanitizeIglooText(request.body?.model, 180);
      if (!model) {
        response.status(400).json({ error: "Product name is required." });
        return;
      }
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const id = toIglooId(family + "-" + model) || "igloo-" + crypto.randomUUID();
      const existingIndex = tracker.coolers.findIndex((entry) => entry.id === id);
      const nextCooler = sanitizeIglooCooler({
        id,
        family,
        model,
        productUrl: sanitizeIglooUrl(request.body?.productUrl),
        material: sanitizeIglooText(request.body?.material, 80),
        startingPrice: sanitizeIglooText(request.body?.startingPrice, 80),
        sortOrder: tracker.coolers.length * 10,
        templateStatus: "untested",
        updatedAt: new Date().toISOString()
      }, tracker.coolers.length);
      tracker.deletedCoolerIds = (tracker.deletedCoolerIds || []).filter((entry) => entry !== id);
      if (existingIndex >= 0) tracker.coolers[existingIndex] = { ...tracker.coolers[existingIndex], ...nextCooler };
      else tracker.coolers.push(nextCooler);
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not add IGLOO cooler.", error.message || error);
      response.status(400).json({ error: error.message || "Could not add product." });
    }
  });

  app.delete("/api/igloo/admin/coolers/:coolerId", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const coolerId = sanitizeIglooText(request.params.coolerId, 120);
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      if (!tracker.coolers.some((entry) => entry.id === coolerId)) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      const deletedIds = new Set([...(tracker.deletedCoolerIds || []), coolerId]);
      tracker.deletedCoolerIds = [...deletedIds];
      tracker.coolers = tracker.coolers.filter((entry) => entry.id !== coolerId);
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not remove IGLOO cooler.", error.message || error);
      response.status(400).json({ error: error.message || "Could not remove product." });
    }
  });

  app.patch("/api/igloo/admin/coolers/:coolerId/details", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const coolerId = String(request.params.coolerId || "");
      const result = await updateIglooTracker(async (tracker) => {
        const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === coolerId);
        if (coolerIndex === -1) {
          const error = new Error("Cooler not found.");
          error.statusCode = 404;
          throw error;
        }
        const family = sanitizeIglooText(request.body?.family, 120) || tracker.coolers[coolerIndex].family || "Custom";
        const model = sanitizeIglooText(request.body?.model, 180);
        if (!model) {
          const error = new Error("Product name is required.");
          error.statusCode = 400;
          throw error;
        }
        tracker.coolers[coolerIndex] = {
          ...tracker.coolers[coolerIndex],
          family,
          model,
          material: request.body?.material === undefined ? tracker.coolers[coolerIndex].material : sanitizeIglooText(request.body?.material, 80),
          startingPrice: request.body?.startingPrice === undefined ? tracker.coolers[coolerIndex].startingPrice : sanitizeIglooText(request.body?.startingPrice, 80),
          updatedAt: new Date().toISOString()
        };
      });
      response.json(toPublicIglooTracker(result.updated.igloo));
    } catch (error) {
      console.error("Could not update IGLOO cooler details.", error.message || error);
      response.status(error.statusCode || 400).json({ error: error.message || "Could not update product." });
    }
  });

  app.patch("/api/igloo/admin/coolers/order", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const requestedIds = Array.isArray(request.body?.coolerIds) ? request.body.coolerIds.map((entry) => sanitizeIglooText(entry, 120)).filter(Boolean) : [];
      if (!requestedIds.length) {
        response.status(400).json({ error: "No product order was supplied." });
        return;
      }
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const orderLookup = new Map(requestedIds.map((id, index) => [id, index * 10]));
      tracker.coolers = tracker.coolers.map((cooler, index) => ({
        ...cooler,
        sortOrder: orderLookup.has(cooler.id) ? orderLookup.get(cooler.id) : (requestedIds.length + index) * 10
      }));
      tracker.orderVersion = 2;
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not reorder IGLOO coolers.", error.message || error);
      response.status(400).json({ error: error.message || "Could not reorder products." });
    }
  });

  app.post("/api/igloo/admin/coolers/:coolerId/image-lookup", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === String(request.params.coolerId || ""));
      if (coolerIndex === -1) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      const cooler = tracker.coolers[coolerIndex];
      const imageUrl = getIglooImageUrl(cooler.model) || await findIglooProductImage(cooler.productUrl);
      if (!imageUrl) {
        response.status(404).json({ error: "No product image found on that page." });
        return;
      }
      tracker.coolers[coolerIndex] = { ...cooler, imageUrl, updatedAt: new Date().toISOString() };
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not find IGLOO image.", error.message || error);
      response.status(400).json({ error: error.message || "Could not find product image." });
    }
  });

  app.post("/api/igloo/admin/coolers/:coolerId/image", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === String(request.params.coolerId || ""));
      if (coolerIndex === -1) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      tracker.coolers[coolerIndex] = await storeIglooImageUpload(tracker.coolers[coolerIndex], request.body || {});
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not upload IGLOO image.", error.message || error);
      response.status(400).json({ error: error.message || "Could not upload product photo." });
    }
  });

  app.post("/api/igloo/admin/coolers/:coolerId/completion-photo", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === String(request.params.coolerId || ""));
      if (coolerIndex === -1) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      tracker.coolers[coolerIndex] = await storeIglooCompletionPhotoUpload(tracker.coolers[coolerIndex], request.body || {});
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not upload IGLOO completion photo.", error.message || error);
      response.status(400).json({ error: error.message || "Could not upload completion photo." });
    }
  });

  app.delete("/api/igloo/admin/coolers/:coolerId/completion-photos/:photoId", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const coolerId = String(request.params.coolerId || "");
      const photoId = String(request.params.photoId || "");
      let removedPhoto = null;
      const result = await updateIglooTracker(async (tracker) => {
        const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === coolerId);
        if (coolerIndex === -1) {
          const error = new Error("Cooler not found.");
          error.statusCode = 404;
          throw error;
        }
        const currentPhotos = Array.isArray(tracker.coolers[coolerIndex].completionPhotos) ? tracker.coolers[coolerIndex].completionPhotos : [];
        removedPhoto = currentPhotos.find((entry) => entry.id === photoId) || null;
        if (!removedPhoto) {
          const error = new Error("Completion photo not found.");
          error.statusCode = 404;
          throw error;
        }
        tracker.coolers[coolerIndex] = {
          ...tracker.coolers[coolerIndex],
          completionPhotos: currentPhotos.filter((entry) => entry.id !== photoId),
          updatedAt: new Date().toISOString()
        };
      });
      if (removedPhoto?.storageName) {
        const filePath = path.join(getIglooCompletionUploadsDir(), sanitizeIglooStorageName(removedPhoto.storageName));
        try { await fsp.unlink(filePath); } catch (error) { if (error.code !== "ENOENT") console.error("Could not delete IGLOO completion photo file.", error.message || error); }
      }
      response.json(toPublicIglooTracker(result.updated.igloo));
    } catch (error) {
      console.error("Could not delete IGLOO completion photo.", error.message || error);
      response.status(error.statusCode || 400).json({ error: error.message || "Could not delete completion photo." });
    }
  });
  app.patch("/api/igloo/admin/coolers/:coolerId/template-status", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const coolerId = String(request.params.coolerId || "");
      const templateStatus = sanitizeIglooTemplateStatus(request.body?.templateStatus, false);
      const result = await updateIglooTracker(async (tracker) => {
        const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === coolerId);
        if (coolerIndex === -1) {
          const error = new Error("Cooler not found.");
          error.statusCode = 404;
          throw error;
        }
        tracker.coolers[coolerIndex] = {
          ...tracker.coolers[coolerIndex],
          templateStatus,
          templateTested: templateStatus === "good",
          updatedAt: new Date().toISOString()
        };
      });
      response.json(toPublicIglooTracker(result.updated.igloo));
    } catch (error) {
      console.error("Could not update IGLOO template status.", error.message || error);
      response.status(error.statusCode || 400).json({ error: error.message || "Could not update template status." });
    }
  });

  app.patch("/api/igloo/admin/coolers/:coolerId/product-link", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === String(request.params.coolerId || ""));
      if (coolerIndex === -1) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      tracker.coolers[coolerIndex] = {
        ...tracker.coolers[coolerIndex],
        productUrl: sanitizeIglooUrl(request.body?.productUrl),
        updatedAt: new Date().toISOString()
      };
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not update IGLOO product link.", error.message || error);
      response.status(400).json({ error: error.message || "Could not update product link." });
    }
  });

  app.post("/api/igloo/admin/coolers/:coolerId/template", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      const tracker = sanitizeIglooTracker(store.igloo);
      const coolerIndex = tracker.coolers.findIndex((entry) => entry.id === String(request.params.coolerId || ""));
      if (coolerIndex === -1) {
        response.status(404).json({ error: "Cooler not found." });
        return;
      }
      tracker.coolers[coolerIndex] = await storeIglooTemplateUpload(tracker.coolers[coolerIndex], request.body || {});
      store.igloo = tracker;
      const updated = await writeStore(store);
      response.json(toPublicIglooTracker(updated.igloo));
    } catch (error) {
      console.error("Could not upload IGLOO template.", error.message || error);
      response.status(400).json({ error: error.message || "Could not upload template." });
    }
  });

  app.post("/api/subcontractor-events", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const nextEvent = sanitizeSubcontractorEvent(request.body || {});
    if (!nextEvent.label || !isValidIsoDate(nextEvent.date)) {
      response.status(400).json({ error: "A valid date and subcontractor note are required." });
      return;
    }

    const store = await readStore();
    store.subcontractorEvents = Array.isArray(store.subcontractorEvents) ? store.subcontractorEvents : [];
    const existingIndex = store.subcontractorEvents.findIndex((entry) => String(entry.id || "") === String(nextEvent.id || ""));
    if (existingIndex >= 0) {
      nextEvent.createdAt = store.subcontractorEvents[existingIndex].createdAt || nextEvent.createdAt;
      store.subcontractorEvents[existingIndex] = nextEvent;
    } else {
      store.subcontractorEvents.push(nextEvent);
    }

    const savedStore = await writeStore(store);
    broadcast("board-updated", { source: "subcontractor-event", id: nextEvent.id });
    response.json(buildBoardRowsFromStore(savedStore));
  });

  app.delete("/api/subcontractor-events/:id", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const store = await readStore();
    const beforeCount = Array.isArray(store.subcontractorEvents) ? store.subcontractorEvents.length : 0;
    store.subcontractorEvents = (store.subcontractorEvents || []).filter((entry) => String(entry.id || "") !== String(request.params.id || ""));
    if (store.subcontractorEvents.length === beforeCount) {
      response.status(404).json({ error: "Subcontractor note not found." });
      return;
    }
    const savedStore = await writeStore(store);
    broadcast("board-updated", { source: "subcontractor-event", id: request.params.id });
    response.json(buildBoardRowsFromStore(savedStore));
  });

  app.get("/api/wip-board", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    response.json(sanitizeWipBoardState(store.wipBoard));
  });

  app.get("/api/wip-board/corebridge", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    try {
      const snapshot = await readCoreBridgeWipSnapshot();
      let rows = snapshot.rows;
      if (!rows.length) {
        const store = await readStore();
        rows = buildCoreBridgeWipRowsFromBoard(store.wipBoard);
      }
      refreshCoreBridgeWipSnapshot();
      response.json({
        rows,
        count: rows.length,
        inspectedCount: rows.length,
        recognizedStatusCount: rows.length,
        statusCheckedCount: COREBRIDGE_WIP_STATUS_BY_ID.size,
        statusLookupTimedOut: false,
        strategy: "cached-status-filter",
        statusIds: Object.fromEntries(COREBRIDGE_WIP_STATUS_BY_ID),
        syncedAt: snapshot.syncedAt || new Date().toISOString(),
        refreshing: true
      });
    } catch (error) {
      console.error("Could not sync WIP from CoreBridge.", error.message || error);
      response.status(error.statusCode || 502).json({
        error: error.message || "Could not sync WIP from CoreBridge."
      });
    }
  });

  app.get("/api/wip-board/invoiced-month-total", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    try {
      const month = /^\d{4}-\d{2}$/.test(String(request.query.month || "")) ? String(request.query.month) : "current";
      const cached = coreBridgeMonthlyInvoiceCache.get(month);
      if (cached && cached.expiresAt > Date.now()) {
        response.json(cached.value);
        return;
      }
      let requestPromise = coreBridgeMonthlyInvoiceRequests.get(month);
      if (!requestPromise) {
        requestPromise = fetchCoreBridgeMonthlyInvoicedTotal(request.query.month)
          .then((value) => {
            coreBridgeMonthlyInvoiceCache.set(month, { value, expiresAt: Date.now() + 5 * 60 * 1000 });
            return value;
          })
          .finally(() => coreBridgeMonthlyInvoiceRequests.delete(month));
        coreBridgeMonthlyInvoiceRequests.set(month, requestPromise);
      }
      response.json(await requestPromise);
    } catch (error) {
      console.error("Could not load CoreBridge monthly invoiced total.", error.message || error);
      response.status(error.statusCode || 502).json({ error: error.message || "Could not load the monthly invoiced total." });
    }
  });

  app.get("/api/wip-board/install-context", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const start = parseIsoDate(String(request.query.start || "").trim());
    const end = parseIsoDate(String(request.query.end || "").trim());
    const payload = await getBoardPayload({ start, end });
    response.json(getWipBoardContextFromPayload(payload));
  });

  app.post("/api/wip-board/enrich", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const normalizeReference = (value) => String(value || "").trim().toUpperCase().replace(/\s+/g, "");
    const requestedCards = Array.isArray(request.body?.cards)
      ? request.body.cards
      : Array.isArray(request.body?.orderNumbers)
        ? request.body.orderNumbers.map((orderNumber) => ({ orderNumber }))
        : [];
    const targetByOrder = new Map();
    requestedCards.forEach((card) => {
      const orderNumber = normalizeReference(card?.orderNumber || card);
      if (!orderNumber || targetByOrder.has(orderNumber)) return;
      targetByOrder.set(orderNumber, {
        orderNumber,
        company: String(card?.company || card?.customerName || "").replace(/\s+/g, " ").trim()
      });
    });
    const targets = [...targetByOrder.values()].slice(0, 100);
    const cacheOnly = request.body?.cacheOnly === true;
    const enrichments = {};
    const errors = [];
    const store = await readStore();
    const storedEnrichmentIndex = buildStoredWipEnrichmentIndex(store);
    let cursor = 0;

    async function enrichNextOrder() {
      while (cursor < targets.length) {
        const target = targets[cursor];
        const orderNumber = target.orderNumber;
        cursor += 1;

        try {
          const storedMatch = getStoredWipEnrichment(storedEnrichmentIndex, orderNumber, target.company);
          if (storedMatch) {
            enrichments[orderNumber] = {
              orderNumber: storedMatch.orderNumber || orderNumber,
              company: storedMatch.company || "",
              description: storedMatch.description || "",
              salesperson: storedMatch.salesperson || "",
              source: storedMatch.source || "saved portal data"
            };
          }

          const cachedMatch = coreBridgeRecentOrdersCache.orders.find((order) =>
            getCoreBridgeReferenceFamilyKey(order.orderReference) === getCoreBridgeReferenceFamilyKey(orderNumber)
          );
          if (cachedMatch) {
            enrichments[orderNumber] = {
              ...(enrichments[orderNumber] || {}),
              orderNumber: normalizeReference(cachedMatch.orderReference) || orderNumber,
              company: enrichments[orderNumber]?.company || String(cachedMatch.customerName || "").replace(/\s+/g, " ").trim(),
              description: enrichments[orderNumber]?.description || String(cachedMatch.description || "").replace(/\s+/g, " ").trim(),
              salesperson: enrichments[orderNumber]?.salesperson || String(cachedMatch.salesperson || "").replace(/\s+/g, " ").trim(),
              source: enrichments[orderNumber]?.source || "CoreBridge recent-order cache"
            };
          }

          if (enrichments[orderNumber]?.company && enrichments[orderNumber]?.description && enrichments[orderNumber]?.salesperson) {
            continue;
          }
          if (cacheOnly) continue;

          const { order: match, lookupAttempts } = await fetchDesignBoardOrderByReference(orderNumber);
          if (match) {
            enrichments[orderNumber] = {
              ...(enrichments[orderNumber] || {}),
              orderNumber: normalizeReference(match.orderReference) || enrichments[orderNumber]?.orderNumber || orderNumber,
              company: enrichments[orderNumber]?.company || String(match.customerName || "").replace(/\s+/g, " ").trim(),
              description: enrichments[orderNumber]?.description || String(match.description || "").replace(/\s+/g, " ").trim(),
              salesperson: enrichments[orderNumber]?.salesperson || String(match.salesperson || "").replace(/\s+/g, " ").trim(),
              source: enrichments[orderNumber]?.source || "CoreBridge",
              lookupAttempts: Array.isArray(lookupAttempts) ? lookupAttempts.length : 0
            };
          }
          if (!enrichments[orderNumber]?.salesperson) {
            const companyMatch = await fetchCoreBridgeSalespersonByCompany(target.company);
            if (companyMatch?.salesperson) {
              enrichments[orderNumber] = {
                ...(enrichments[orderNumber] || {}),
                salesperson: companyMatch.salesperson,
                source: enrichments[orderNumber]?.description ? `${enrichments[orderNumber]?.source || "CoreBridge"} + ${companyMatch.source}` : companyMatch.source
              };
            }
          }
        } catch (error) {
          errors.push({ orderNumber, message: error.message || "Lookup failed" });
        }
      }
    }

    await Promise.all(Array.from({ length: Math.min(4, targets.length) }, enrichNextOrder));
    response.json({ enrichments, errors });
  });

  app.put("/api/wip-board", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    store.wipBoard = {
      ...sanitizeWipBoardState(request.body),
      updatedAt: new Date().toISOString()
    };
    const savedStore = await writeStore(store);
    response.json(sanitizeWipBoardState(savedStore.wipBoard));
  });

  app.get("/api/board", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const mode = String(request.query.mode || "").trim().toLowerCase();
    const monthId = String(request.query.month || "").trim();
    const includeData = String(request.query.include || "").trim().toLowerCase() === "data";
    const start = parseIsoDate(String(request.query.start || "").trim());
    const end = parseIsoDate(String(request.query.end || "").trim());
    const payload = await getBoardPayload({
      start,
      end,
      mode: mode === "month" ? "month" : "rolling",
      monthId
    });
    if (includeData) {
      response.json({
        board: payload.board,
        jobs: toPublicJobs(payload.jobs),
        holidays: payload.holidays
      });
      return;
    }
    response.json(payload.board);
  });

  app.get("/api/mustang", async (request, response) => {
    try {
      const store = await migrateMustangInlinePhotos(await readStore());
      response.json(toPublicMustangTracker(store.mustang));
    } catch (error) {
      console.error("Could not load Mustang tracker.", error.message || error);
      response.status(500).json({ error: "Could not load the Mustang tracker." });
    }
  });

  app.get("/api/mustang/photos/:photoId", async (request, response) => {
    try {
      const store = await migrateMustangInlinePhotos(await readStore());
      const photos = Array.isArray(store.mustang?.photos) ? store.mustang.photos.map((entry, index) => sanitizeMustangPhoto(entry, index)) : [];
      const photo = photos.find((entry) => String(entry.id || "") === String(request.params.photoId || ""));
      if (!photo?.storageName) {
        response.status(404).json({ error: "Photo not found." });
        return;
      }
      const filePath = path.join(getMustangUploadsDir(), photo.storageName);
      if (!fs.existsSync(filePath)) {
        response.status(404).json({ error: "Photo not found." });
        return;
      }
      response.setHeader("Content-Type", photo.contentType || "image/jpeg");
      response.sendFile(filePath);
    } catch (error) {
      console.error("Could not load Mustang photo.", error.message || error);
      response.status(500).json({ error: "Could not load the Mustang photo." });
    }
  });

  app.put("/api/mustang", async (request, response) => {
    if (!requireMustangAccess(request, response)) return;
    try {
      const store = await readStore();
      store.mustang = await prepareMustangTrackerForSave({
        ...(request.body || {}),
        updatedAt: new Date().toISOString()
      });
      const savedStore = await writeStore(store);
      response.json(toPublicMustangTracker(savedStore.mustang));
    } catch (error) {
      console.error("Could not save Mustang tracker.", error.message || error);
      response.status(500).json({ error: "Could not save the Mustang tracker." });
    }
  });

  app.get("/api/morning-meeting", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    try {
      const [store, usersStore] = await Promise.all([readStore(), readUsersStore()]);
      response.json({ ...buildMorningMeetingPayload(store), people: getMorningMeetingPeople(usersStore) });
    } catch (error) {
      console.error("Could not build Morning Meeting outline.", error.message || error);
      response.status(500).json({ error: "Could not load the Morning Meeting outline." });
    }
  });

  app.post("/api/morning-meeting/job-notes", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const [store, usersStore] = await Promise.all([readStore(), readUsersStore()]);
      const updatedCount = applyMorningMeetingJobNotes(store, request.body?.jobNotes);
      const savedStore = await writeStore(store);
      const payload = buildMorningMeetingPayload(savedStore);
      broadcast("board-updated", buildBoardRowsFromStore(savedStore));
      response.json({ ...payload, people: getMorningMeetingPeople(usersStore), updatedCount });
    } catch (error) {
      console.error("Could not save Morning Meeting job notes.", error.message || error);
      response.status(500).json({ error: "Could not save the job notes." });
    }
  });

  app.post("/api/morning-meeting/talking-points", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const [store, usersStore] = await Promise.all([readStore(), readUsersStore()]);
      const payload = buildMorningMeetingPayload(store);
      const targetDate = String(request.body?.date || payload.tomorrowMeetingIso || "").trim();
      if (!/^\d{4}-\d{2}-\d{2}$/.test(targetDate)) {
        response.status(400).json({ error: "A valid meeting date is required." });
        return;
      }
      const talkingPoints = sanitizeMorningMeetingTalkingPoints(store.morningMeetingTalkingPoints);
      const note = String(request.body?.notes || "").trim().slice(0, 10000);
      if (note) talkingPoints[targetDate] = note;
      else delete talkingPoints[targetDate];
      store.morningMeetingTalkingPoints = talkingPoints;
      const savedStore = await writeStore(store);
      response.json({ ...buildMorningMeetingPayload(savedStore), people: getMorningMeetingPeople(usersStore) });
    } catch (error) {
      console.error("Could not save Morning Meeting talking points.", error.message || error);
      response.status(500).json({ error: "Could not save the talking points." });
    }
  });

  app.post("/api/morning-meeting/send", async (request, response) => {
    const notes = String(request.body?.notes || "").trim();

    try {
      const transportConfig = getCreditApplicationTransportConfig();
      if (!transportConfig) {
        response.status(500).json({ error: "Email is not configured yet. Please set SMTP details on the server." });
        return;
      }
      const [store, usersStore] = await Promise.all([readStore(), readUsersStore()]);
      const recipients = [...new Set(
        (usersStore.users || [])
          .map((user) => String(sanitizeUser(user).email || "").trim().toLowerCase())
          .filter(looksLikeEmail)
      )];
      if (!recipients.length) {
        response.status(400).json({ error: "No office user emails have been added in Permissions yet." });
        return;
      }

      const email = buildMorningMeetingEmailV2(
        buildMorningMeetingPayload(store),
        notes,
        String(request.user?.displayName || "SX Portal"),
        getMorningMeetingPeople(usersStore)
      );
      const transporter = nodemailer.createTransport(transportConfig);
      const fromAddress = getCreditApplicationFromAddress();
      const visibleTo = extractEmailAddress(fromAddress) || recipients[0];
      const sendInfo = await transporter.sendMail({
        from: fromAddress,
        to: visibleTo,
        bcc: recipients.join(", "),
        subject: email.subject,
        text: email.text,
        html: email.html
      });
      const acceptedCount = Array.isArray(sendInfo?.accepted) ? sendInfo.accepted.length : 0;
      const rejectedCount = Array.isArray(sendInfo?.rejected) ? sendInfo.rejected.length : 0;
      if (!acceptedCount) {
        console.error("Morning Meeting email was not accepted by SMTP.", {
          envelope: sendInfo?.envelope || null,
          response: sendInfo?.response || "",
          rejected: sendInfo?.rejected || []
        });
        response.status(502).json({ error: "The email server did not accept the Morning Meeting email." });
        return;
      }
      response.json({
        ok: true,
        recipientCount: recipients.length,
        acceptedCount,
        rejectedCount
      });
    } catch (error) {
      console.error("Could not email Morning Meeting notes.", error.message || error);
      response.status(500).json({ error: "Could not email the Morning Meeting notes." });
    }
  });

  app.get("/api/morning-meeting/materials", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      response.json(await buildMorningMeetingMaterialsPayload(await readStore()));
    } catch (error) {
      console.error("Could not build Morning Meeting material stock sheet.", error.message || error);
      response.status(500).json({ error: "Could not fetch the approved-job materials." });
    }
  });

  app.post("/api/board/value-backfill", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    if (installationValueBackfillInFlight) {
      response.json({ changed: false, hasMore: true, busy: true });
      return;
    }
    installationValueBackfillInFlight = true;
    try {
      const result = await backfillInstallationJobValues(await readStore(), request.body || {});
      if (result.changed) broadcast("installation-values-updated", { ok: true });
      response.json(result);
    } catch (error) {
      console.error("Could not complete Installation Board value backfill.", error.message || error);
      response.status(500).json({ error: "Could not update historic Installation Board values." });
    } finally {
      installationValueBackfillInFlight = false;
    }
  });

  app.get("/api/board/backups", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const backupDirectory = path.join(path.dirname(getDataFile()), "backups");
    try {
      const names = fs.existsSync(backupDirectory)
        ? (await fsp.readdir(backupDirectory)).filter((name) => /^jobs-store-\d+.*\.json$/i.test(name))
        : [];
      const backups = [];
      for (const name of names.sort().reverse()) {
        try {
          backups.push(await inspectBoardStoreFile(path.join(backupDirectory, name)));
        } catch (error) {
          backups.push({ name, error: error.message || "Could not inspect backup." });
        }
      }
      response.json({
        current: await inspectBoardStoreFile(getDataFile()),
        backups
      });
    } catch (error) {
      response.status(500).json({ error: error.message || "Could not inspect board backups." });
    }
  });

  app.post("/api/board/recover-history", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const result = await recoverHistoricalJobsFromBackups();
      if (result.changed) broadcast("board-updated", buildBoardRowsFromStore(await readStore()));
      response.json(result);
    } catch (error) {
      console.error("Could not recover historical Installation Board jobs.", error.message || error);
      response.status(500).json({ error: error.message || "Could not recover historical Installation Board jobs." });
    }
  });

  app.get("/api/jobs", async (request, response) => {
    if (!requireBoardOrRamsAccess(request, response)) return;
    const store = await readStore();
    response.json(toPublicJobs(store.jobs));
  });

  app.get("/api/vehicle-pricing/settings", async (request, response) => {
    if (!requireVanEstimatorAccess(request, response)) return;
    const store = await readStore();
    response.json({
      settingsByTemplate:
        store.vehiclePricingSettings && typeof store.vehiclePricingSettings === "object"
          ? store.vehiclePricingSettings
          : null
    });
  });

  app.post("/api/vehicle-pricing/settings", async (request, response) => {
    if (!requireVanEstimatorAdmin(request, response)) return;
    const settingsByTemplate = request.body?.settingsByTemplate;
    if (!settingsByTemplate || typeof settingsByTemplate !== "object" || Array.isArray(settingsByTemplate)) {
      response.status(400).json({ error: "Vehicle pricing settings are required." });
      return;
    }
    const store = await readStore();
    const nextStore = await writeStore({
      ...store,
      vehiclePricingSettings: settingsByTemplate
    });
    response.json({
      settingsByTemplate:
        nextStore.vehiclePricingSettings && typeof nextStore.vehiclePricingSettings === "object"
      ? nextStore.vehiclePricingSettings
          : null
    });
  });

  app.get("/api/rams/logic", async (request, response) => {
    if (!requireRamsAccess(request, response)) return;
    const store = await readStore();
    response.json({
      logic: store.ramsLogic && typeof store.ramsLogic === "object" ? store.ramsLogic : null
    });
  });

  app.patch("/api/rams/logic", async (request, response) => {
    if (!requireRamsAdmin(request, response)) return;
    const logic = request.body?.logic;
    if (!logic || typeof logic !== "object" || Array.isArray(logic)) {
      response.status(400).json({ error: "RAMS logic is required." });
      return;
    }
    const store = await readStore();
    const nextStore = await writeStore({
      ...store,
      ramsLogic: logic
    });
    response.json({
      logic: nextStore.ramsLogic && typeof nextStore.ramsLogic === "object" ? nextStore.ramsLogic : null
    });
  });

  app.get("/api/rams/hospitals", async (request, response) => {
    if (!requireRamsAccess(request, response)) return;
    const address = String(request.query.address || "").trim();
    if (!address) {
      response.status(400).json({ error: "Installation address is required." });
      return;
    }
    try {
      response.json(await findNearestHospitals(address));
    } catch (error) {
      console.error("RAMS hospital lookup failed.", error);
      response.status(500).json({ error: "Could not load nearby hospitals." });
    }
  });

  app.get("/api/rams/profiles", async (request, response) => {
    if (!requireBoardOrRamsAccess(request, response)) return;
    const usersStore = await readUsersStore();
    response.json((usersStore.users || []).map(toPublicRamsProfile));
  });

  app.get("/api/installers", async (request, response) => {
    if (!requireInstallerAccess(request, response)) return;
    const installers = await readInstallersStore();
    console.log(`Serving ${installers.length} installers from ${getInstallersFile()}`);
    response.json(installers);
  });

  app.get("/api/installers/status", async (request, response) => {
    if (!requireInstallerAccess(request, response)) return;
    const installers = await readInstallersStore();
    const requests = await readRequestsStore();
    response.json({
      installers: installers.length,
      requests: requests.length
    });
  });

  app.get("/api/installers/debug", async (request, response) => {
    if (!requireInstallerAccess(request, response)) return;

    const candidates = [
      LEGACY_INSTALLERS_FILE,
      process.env.DATA_FILE ? path.join(path.dirname(process.env.DATA_FILE), "installers.json") : "",
      DEFAULT_INSTALLERS_FILE
    ].filter(Boolean);

    const uniqueCandidates = [...new Set(candidates)];
    const inspections = await Promise.all(uniqueCandidates.map((file) => inspectJsonArrayFile(file)));
    const currentFile = getInstallersFile();
    const installers = await readInstallersStore();

    response.json({
      currentFile,
      currentCount: installers.length,
      sample: installers.slice(0, 3),
      candidates: inspections
    });
  });

  app.get("/api/requests", async (request, response) => {
    if (!requireInstallerAdmin(request, response)) return;
    response.json(await readRequestsStore());
  });

app.get("/api/corebridge/orders", async (request, response) => {
  if (!requireBoardAdmin(request, response)) return;
  try {
    const searchTerm = String(request.query.q || "").trim();
    const includeDebug = String(request.query.debug || "").trim() === "1";
    const modifiedOnOrAfterDate = String(request.query.modifiedOnOrAfterDate || request.query.modifiedSince || "").trim();
      const payload = await fetchCoreBridgeOrders(searchTerm, includeDebug, { modifiedOnOrAfterDate });
      response.json(payload);
    } catch (error) {
      console.error("CoreBridge lookup failed.", error.message);
      response.status(error.statusCode || 500).json({
        error:
          error.statusCode === 503
            ? "CoreBridge is not configured yet."
            : "Could not reach CoreBridge order lookup yet.",
        detail: error.message
      });
    }
  });

  app.get("/api/corebridge/sync-status", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      response.json({
        config: getCoreBridgeSyncConfig(),
        cursor: sanitizeCoreBridgeSyncState(store.coreBridgeSync),
        running: coreBridgeSyncRunning,
        cache: {
          count: coreBridgeRecentOrdersCache.orders.length,
          updatedAt: coreBridgeRecentOrdersCache.updatedAt,
          lastSyncType: coreBridgeRecentOrdersCache.lastSyncType
        }
      });
    } catch (error) {
      response.status(500).json({ error: "Could not read CoreBridge sync status.", detail: error.message });
    }
  });

  app.post("/api/corebridge/sync", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const force = request.body?.full === true || String(request.body?.full || request.query.full || "").trim() === "1";
    const result = await runCoreBridgeIncrementalSync({ force });
    response.status(result.ok ? 200 : result.skipped === "in-flight" ? 409 : 500).json(result);
  });

  app.get("/api/corebridge-explorer/catalog", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    response.json({ apis: getCoreBridgeExplorerCatalog() });
  });

  app.post("/api/corebridge-explorer/query", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      response.json(await runCoreBridgeExplorerQuery(request.body?.apiId, request.body?.reference));
    } catch (error) {
      console.error("CoreBridge Explorer query failed.", error.message || error);
      response.status(error.statusCode || 500).json({
        error: error.message || "Could not query CoreBridge."
      });
    }
  });

  app.get("/api/corebridge/orders/:id", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const orderId = String(request.params.id || "").trim();
      const includeDebug = String(request.query.debug || "").trim() === "1";
      if (!orderId) {
        response.status(400).json({ error: "An order id is required." });
        return;
      }

      const config = getCoreBridgeConfig();
      if (!config.token || !config.subscriptionKey) {
        response.status(503).json({ error: "CoreBridge is not configured yet." });
        return;
      }

      const order = await fetchCoreBridgeOrderDetail(config, orderId, includeDebug);
      try {
        const destinationAddress = await fetchCoreBridgeOrderDestinationAddress(config, orderId);
        if (destinationAddress) {
          order.address = destinationAddress;
        }
      } catch (destinationError) {
        if (includeDebug) {
          order._destinationError = destinationError.message;
        }
      }
      const proFormaPayload = buildProFormaPayload(order);
      order.jobTotalExVat = resolveCoreBridgeJobTotalExVat(order, proFormaPayload.subtotal || 0);
      if (!includeDebug) {
        delete order.debugFields;
        delete order.debugRaw;
      }
      response.json(order);
    } catch (error) {
      console.error("CoreBridge detail lookup failed.", error.message);
      response.status(500).json({
        error: "Could not load the CoreBridge order detail.",
        detail: error.message
      });
    }
  });

  app.get("/api/corebridge/orders/:id/destination-debug", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    try {
      const orderId = String(request.params.id || "").trim();
      if (!orderId) {
        response.status(400).json({ error: "An order id is required." });
        return;
      }

      const config = getCoreBridgeConfig();
      if (!config.token || !config.subscriptionKey) {
        response.status(503).json({ error: "CoreBridge is not configured yet." });
        return;
      }

      const payload = await fetchCoreBridgeOrderDestinationDebug(config, orderId);
      response.json(payload);
    } catch (error) {
      console.error("CoreBridge destination debug failed.", error.message);
      response.status(500).json({
        error: "Could not load the CoreBridge destination debug.",
        detail: error.message
      });
    }
  });

  app.get("/api/social-post/voices", async (request, response) => {
    if (!requireSocialPostAccess(request, response)) return;
    const store = await readStore();
    response.json({
      voices: getSocialPostVoices(store)
    });
  });

  app.get("/api/social-post/status", async (request, response) => {
    if (!requireSocialPostAccess(request, response)) return;
    const store = await readStore();
    const voices = getSocialPostVoices(store);
    response.json({
      ai: getSocialPostAiStatus(),
      voices: voices.map((voice) => ({
        id: voice.id,
        name: voice.name,
        fileName: voice.fileName,
        contentLength: voice.content.length,
        supportingTextLength: voice.supportingText.length,
        toneImageLength: voice.toneImage.length,
        exampleCount: voice.examples.length,
        createdAt: voice.createdAt,
        seeded: voice.seeded
      }))
    });
  });

  app.post("/api/social-post/voices", async (request, response) => {
    if (!canEditSocialPost(request.user)) {
      response.status(403).json({ error: "Only admins can upload tone of voice files." });
      return;
    }

    try {
      const voice = parseToneVoiceUpload(request.body || {});
      if (!voice.content) {
        response.status(400).json({ error: "The tone file did not contain readable text." });
        return;
      }
      const store = await readStore();
      const voices = Array.isArray(store.socialPostToneVoices) ? store.socialPostToneVoices : [];
      store.socialPostDeletedToneVoiceIds = (store.socialPostDeletedToneVoiceIds || []).filter((id) => String(id) !== String(voice.id));
      store.socialPostToneVoices = [voice, ...voices.filter((entry) => String(entry.id) !== String(voice.id))].slice(0, 20);
      const savedStore = await writeStore(store);
      response.json({ voices: getSocialPostVoices(savedStore), voice });
    } catch (error) {
      response.status(400).json({ error: error.message || "Could not upload tone of voice." });
    }
  });

  app.patch("/api/social-post/voices/:id", async (request, response) => {
    if (!canEditSocialPost(request.user)) {
      response.status(403).json({ error: "Only admins can edit tone of voice files." });
      return;
    }

    const store = await readStore();
    const voices = Array.isArray(store.socialPostToneVoices) ? store.socialPostToneVoices : [];
    const index = voices.findIndex((voice) => String(voice.id) === String(request.params.id));
    const editingDefaultVoice = String(request.params.id) === String(getDefaultSocialToneVoice().id);
    if (index === -1 && !editingDefaultVoice) {
      response.status(404).json({ error: "Tone of voice not found." });
      return;
    }

    const existing = sanitizeSocialToneVoice(index === -1 ? getDefaultSocialToneVoice() : voices[index]);
    const nextVoice = sanitizeSocialToneVoice({
      ...existing,
      name: request.body?.name ?? existing.name,
      content: request.body?.content ?? existing.content,
      supportingText: request.body?.supportingText ?? existing.supportingText,
      toneImage: request.body?.toneImage ?? existing.toneImage,
      examples: request.body?.examples ?? existing.examples,
      fileName: request.body?.fileName ?? existing.fileName,
      createdAt: existing.createdAt,
      seeded: false
    });
    if (!nextVoice.content) {
      response.status(400).json({ error: "Tone content cannot be empty." });
      return;
    }

    store.socialPostToneVoices = index === -1
      ? [nextVoice, ...voices].slice(0, 20)
      : voices.map((voice, voiceIndex) => (voiceIndex === index ? nextVoice : voice));
    const savedStore = await writeStore(store);
    response.json({ voices: getSocialPostVoices(savedStore), voice: nextVoice });
  });

  app.delete("/api/social-post/voices/:id", async (request, response) => {
    if (!canEditSocialPost(request.user)) {
      response.status(403).json({ error: "Only admins can delete tone of voice files." });
      return;
    }
    const store = await readStore();
    const deletedId = String(request.params.id || "");
    store.socialPostToneVoices = (store.socialPostToneVoices || []).filter((voice) => String(voice.id) !== deletedId);
    store.socialPostDeletedToneVoiceIds = [
      ...new Set([...(store.socialPostDeletedToneVoiceIds || []).map(String), deletedId].filter(Boolean))
    ];
    const savedStore = await writeStore(store);
    response.json({ voices: getSocialPostVoices(savedStore) });
  });

  app.get("/api/social-post/suggestions/:id", async (request, response) => {
    if (!requireSocialPostAccess(request, response)) return;
    const store = await readStore();
    const suggestions = Array.isArray(store.socialPostSuggestions) ? store.socialPostSuggestions.map(sanitizeSocialPostSuggestion) : [];
    const suggestion = suggestions.find((entry) => String(entry.id || "") === String(request.params.id || ""));
    if (!suggestion || String(suggestion.userId || "") !== String(request.user?.id || "")) {
      response.status(404).json({ error: "Suggested post not found." });
      return;
    }

    const job = store.jobs.find((entry) => String(entry.id || "") === String(suggestion.jobId || ""));
    response.json({
      suggestion,
      job: job ? toPublicJob(job) : null
    });
  });

  app.post("/api/social-post/generate", async (request, response) => {
    if (!requireSocialPostAccess(request, response)) return;
    try {
      const orderReference = String(request.body?.orderReference || "").trim();
      if (!orderReference) {
        response.status(400).json({ error: "Enter a Corebridge order reference." });
        return;
      }
      const store = await readStore();
      const voices = getSocialPostVoices(store);
      const selectedVoice = voices.find((voice) => String(voice.id) === String(request.body?.voiceId)) || voices[0] || sanitizeSocialToneVoice({
        name: "Matt Rutlidge",
        content: "Friendly, practical LinkedIn posts for completed signage work. Mention the customer, what was produced, and the installation or finish where relevant."
      });
      const { lookup, order, lookupAttempts } = await fetchSocialPostOrderByReference(orderReference);
      if (!order) {
        response.status(404).json({ error: "No Corebridge order found for that reference." });
        return;
      }
      const brief = buildSocialPostBrief(order, selectedVoice);
      brief.changeItUp = request.body?.changeItUp === true;
      brief.previousPost = String(request.body?.previousPost || "").trim().slice(0, 3000);
      brief.postLength = ["short", "normal", "long"].includes(String(request.body?.postLength || "").toLowerCase())
        ? String(request.body.postLength).toLowerCase()
        : "normal";
      brief.postTopic = String(request.body?.postTopic || "").trim().slice(0, 500);
      brief.technicalPost = request.body?.technicalPost === true;
      brief.lookupAttempts = lookupAttempts;
      brief.debug.lookupAttempts = lookupAttempts;
      brief.debug.selectedVoice = {
        id: selectedVoice.id,
        name: selectedVoice.name,
        fileName: selectedVoice.fileName,
        contentLength: selectedVoice.content.length,
        supportingTextLength: selectedVoice.supportingText.length,
        exampleCount: selectedVoice.examples.length,
        isFallback: !voices.length
      };
      const generated = await generateSocialPostWithAi(brief);
      response.json({
        order,
        lookup,
        brief,
        voice: selectedVoice,
        post: generated.post,
        source: generated.source,
        warning: generated.warning || "",
        ai: generated.aiStatus || getSocialPostAiStatus(),
        debug: brief.debug
      });
    } catch (error) {
      response.status(error.statusCode || 500).json({
        error: error.statusCode === 503 ? "Corebridge is not configured yet." : "Could not generate the social post.",
        detail: error.message
      });
    }
  });

  app.post("/api/description-pull", async (request, response) => {
    if (!requireDescriptionPullAccess(request, response)) return;
    try {
      const orderReference = String(request.body?.orderReference || "").trim();
      if (!orderReference) {
        response.status(400).json({ error: "Enter a Corebridge order reference." });
        return;
      }

      const lookupReferences = getSocialLookupReferences(orderReference);
      const lookupAttempts = [];
      let lookup = null;
      let order = null;

      for (const reference of lookupReferences) {
        try {
          const candidateLookup = await fetchCoreBridgeOrders(reference, { fields: true, raw: false }, { includeClosed: true });
          const candidateOrder = (candidateLookup.orders || [])[0];
          lookupAttempts.push({ reference, found: Boolean(candidateOrder), sourceUrl: candidateLookup.sourceUrl || "" });
          if (candidateOrder) {
            lookup = candidateLookup;
            order = candidateOrder;
            break;
          }
        } catch (lookupError) {
          lookupAttempts.push({ reference, found: false, error: lookupError.message || "Lookup failed" });
        }
      }

      if (!order) {
        response.status(404).json({ error: "No Corebridge order found for that reference." });
        return;
      }

      const payload = {
        orderReference: order.orderReference || orderReference,
        customerName: order.customerName || "",
        lines: extractDescriptionPullLines(order),
        lookupAttempts
      };

      response.json({
        ...payload,
        text: formatDescriptionPullText(payload),
        order,
        lookup
      });
    } catch (error) {
      response.status(error.statusCode || 500).json({
        error: error.statusCode === 503 ? "Corebridge is not configured yet." : "Could not pull descriptions.",
        detail: error.message
      });
    }
  });

  app.get("/api/pro-forma/asset", async (request, response) => {
    if (!requireProFormaAccess(request, response)) return;
    try {
      const rawUrl = String(request.query?.url || "").trim();
      if (!rawUrl) {
        response.status(400).json({ error: "Asset url is required." });
        return;
      }
      const config = getCoreBridgeConfig();
      if (!config.token || !config.subscriptionKey) {
        response.status(503).json({ error: "CoreBridge is not configured yet." });
        return;
      }
      const base = new URL(config.baseUrl);
      const targetUrl = new URL(rawUrl, config.baseUrl);
      if (targetUrl.hostname !== base.hostname) {
        response.status(400).json({ error: "Asset host is not allowed." });
        return;
      }
      const assetResponse = await fetch(targetUrl.toString(), {
        headers: {
          Authorization: `Bearer ${config.token}`,
          "Ocp-Apim-Subscription-Key": config.subscriptionKey,
          Accept: "image/*,application/pdf,*/*"
        }
      });
      if (!assetResponse.ok) {
        response.status(assetResponse.status).json({ error: "Could not load the CoreBridge asset." });
        return;
      }
      const contentType = String(assetResponse.headers.get("content-type") || "application/octet-stream");
      const arrayBuffer = await assetResponse.arrayBuffer();
      response.setHeader("Content-Type", contentType);
      response.setHeader("Cache-Control", "private, max-age=3600");
      response.send(Buffer.from(arrayBuffer));
    } catch (error) {
      response.status(500).json({ error: "Could not proxy the CoreBridge asset.", detail: error.message });
    }
  });

  app.get("/api/pro-forma/template-asset/:name", async (request, response) => {
    if (!requireProFormaAccess(request, response)) return;
    try {
      const storedName = path.basename(String(request.params.name || "").trim());
      if (!storedName) {
        response.status(400).json({ error: "Asset name is required." });
        return;
      }
      const filePath = path.join(getProFormaAssetsDir(), storedName);
      if (!filePath.startsWith(getProFormaAssetsDir()) || !fs.existsSync(filePath)) {
        response.status(404).json({ error: "Template asset not found." });
        return;
      }
      const extension = path.extname(filePath).toLowerCase();
      const contentType =
        extension === ".pdf"
          ? "application/pdf"
          : extension === ".png"
            ? "image/png"
            : extension === ".jpg" || extension === ".jpeg"
              ? "image/jpeg"
              : extension === ".svg"
                ? "image/svg+xml"
                : extension === ".webp"
                  ? "image/webp"
                  : "application/octet-stream";
      response.setHeader("Content-Type", contentType);
      response.setHeader("Cache-Control", "private, max-age=3600");
      fs.createReadStream(filePath).pipe(response);
    } catch (error) {
      response.status(500).json({ error: "Could not load the template asset." });
    }
  });

  app.get("/api/pro-forma/template", async (request, response) => {
    if (!requireProFormaAccess(request, response)) return;
    const store = await readStore();
    response.json({
      template: sanitizeProFormaTemplate(store.proFormaTemplate || getDefaultProFormaTemplate())
    });
  });

  app.patch("/api/pro-forma/template", async (request, response) => {
    if (!requireProFormaAdmin(request, response)) return;
    const incoming = request.body?.template;
    if (!incoming || typeof incoming !== "object" || Array.isArray(incoming)) {
      response.status(400).json({ error: "Pro-Forma template data is required." });
      return;
    }
    const nextTemplate = sanitizeProFormaTemplate(incoming);
    nextTemplate.referencePdfAsset = await writeProFormaAssetUpload(incoming.referencePdfAsset, "reference");
    nextTemplate.termsPdfAsset = await writeProFormaAssetUpload(incoming.termsPdfAsset, "terms");
    nextTemplate.accreditationAssets = Array.isArray(incoming.accreditationAssets)
      ? (await Promise.all(incoming.accreditationAssets.map((asset, index) => writeProFormaAssetUpload(asset, `accreditation-${index + 1}`)))).filter(Boolean)
      : [];
    const store = await readStore();
    const nextStore = await writeStore({
      ...store,
      proFormaTemplate: nextTemplate
    });
    response.json({
      template: sanitizeProFormaTemplate(nextStore.proFormaTemplate || nextTemplate)
    });
  });

  app.post("/api/pro-forma/pull", async (request, response) => {
    if (!requireProFormaAccess(request, response)) return;
    try {
      const orderReference = String(request.body?.orderReference || "").trim();
      if (!orderReference) {
        response.status(400).json({ error: "Enter an EST or ORD reference." });
        return;
      }

      const { lookup, order, lookupAttempts } = await fetchSocialPostOrderByReference(orderReference);
      if (!order) {
        response.status(404).json({ error: "No CoreBridge order found for that reference." });
        return;
      }

      const payload = buildProFormaPayload(order);
      response.json({
        ...payload,
        lookup,
        lookupAttempts,
        order
      });
    } catch (error) {
      response.status(error.statusCode || 500).json({
        error: error.statusCode === 503 ? "Corebridge is not configured yet." : "Could not pull the Pro-Forma details.",
        detail: error.message
      });
    }
  });

  app.get("/api/design-board", async (request, response) => {
    if (!requireDesignBoardAccess(request, response)) return;
    try {
      const store = await readStore();
      response.json(buildDesignBoardPayload(store));
    } catch (error) {
      response.status(500).json({
        error: "Could not load the Design Board.",
        detail: error.message
      });
    }
  });

  app.post("/api/design-board/backfill-values", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    try {
      const store = await backfillDesignBoardDetails(await readStore(), { limit: 8 });
      response.json(buildDesignBoardPayload(store));
    } catch (error) {
      response.status(500).json({
        error: "Could not back-fill Design Board values.",
        detail: error.message
      });
    }
  });

  app.patch("/api/design-board/settings", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      const state = sanitizeDesignBoardState(store.designBoard);
      state.settings = sanitizeDesignBoardSettings({
        ...state.settings,
        ...(request.body || {})
      });
      store.designBoard = state;
      const savedStore = await writeStore(store);
      response.json(buildDesignBoardPayload(savedStore));
    } catch (error) {
      response.status(500).json({
        error: "Could not save the Design Board settings.",
        detail: error.message
      });
    }
  });

  app.post("/api/design-board/pull", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    try {
      const orderReference = String(request.body?.orderReference || "").trim();
      if (!orderReference) {
        response.status(400).json({ error: "Enter an ORD or EST reference." });
        return;
      }
      const { order } = await fetchDesignBoardOrderByReference(orderReference);
      if (!order) {
        response.status(404).json({ error: "No CoreBridge order found for that reference." });
        return;
      }
      const store = await readStore();
      const state = sanitizeDesignBoardState(store.designBoard);
      const existingIndex = state.cards.findIndex(
        (card) => getCoreBridgeReferenceFamilyKey(card.orderReference || "") === getCoreBridgeReferenceFamilyKey(order.orderReference || orderReference)
      );
      const nextCard = await buildDesignBoardCardFromOrder(order);
      if (existingIndex >= 0) {
        nextCard.id = state.cards[existingIndex].id;
        nextCard.createdAt = state.cards[existingIndex].createdAt || nextCard.createdAt;
        nextCard.uploadedByUserId = state.cards[existingIndex].uploadedByUserId || request.user?.id || "";
        nextCard.uploadedByName = state.cards[existingIndex].uploadedByName || request.user?.displayName || "";
        nextCard.uploadedByPhotoDataUrl = state.cards[existingIndex].uploadedByPhotoDataUrl || request.user?.photoDataUrl || "";
        nextCard.status = state.cards[existingIndex].status || nextCard.status;
        nextCard.scheduledDate = state.cards[existingIndex].scheduledDate || "";
        nextCard.signOffRequestedAt = state.cards[existingIndex].signOffRequestedAt || "";
        nextCard.lastCustomerResponseAt = state.cards[existingIndex].lastCustomerResponseAt || "";
        nextCard.lastAmendmentAt = state.cards[existingIndex].lastAmendmentAt || "";
        nextCard.lastChasedAt = state.cards[existingIndex].lastChasedAt || "";
        nextCard.lastChaseMethod = state.cards[existingIndex].lastChaseMethod || "";
        nextCard.designerNote = state.cards[existingIndex].designerNote || "";
        nextCard.isPriority = state.cards[existingIndex].isPriority || false;
        state.cards[existingIndex] = sanitizeDesignBoardCard(nextCard);
      } else {
        nextCard.uploadedByUserId = request.user?.id || "";
        nextCard.uploadedByName = request.user?.displayName || "";
        nextCard.uploadedByPhotoDataUrl = request.user?.photoDataUrl || "";
        state.cards.unshift(nextCard);
      }
      store.designBoard = state;
      const savedStore = await writeStore(store);
      response.json({
        card: existingIndex >= 0 ? state.cards[existingIndex] : nextCard,
        board: buildDesignBoardPayload(savedStore)
      });
    } catch (error) {
      response.status(error.statusCode || 500).json({
        error: error.statusCode === 503 ? "CoreBridge is not configured yet." : "Could not pull the design-board job.",
        detail: error.message
      });
    }
  });

  app.post("/api/design-board/tasks", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    try {
      const title = String(request.body?.title || request.body?.description || "").trim();
      if (!title) {
        response.status(400).json({ error: "Add a task title." });
        return;
      }
      const store = await readStore();
      const state = sanitizeDesignBoardState(store.designBoard);
      const nowIso = new Date().toISOString();
      const nextTask = sanitizeDesignBoardCard({
        cardType: "task",
        orderReference: "TASK",
        customerName: String(request.body?.customerName || request.body?.owner || "Internal task").trim() || "Internal task",
        description: title,
        contact: String(request.body?.contact || "").trim(),
        number: String(request.body?.number || request.body?.contactNumber || "").trim(),
        contactEmail: String(request.body?.contactEmail || request.body?.email || "").trim(),
        address: String(request.body?.address || "").trim(),
        notes: String(request.body?.notes || "").trim(),
        designerNote: String(request.body?.designerNote || "").trim(),
        uploadedByUserId: request.user?.id || "",
        uploadedByName: request.user?.displayName || "",
        uploadedByPhotoDataUrl: request.user?.photoDataUrl || "",
        status: "new",
        createdAt: nowIso,
        updatedAt: nowIso
      });
      state.cards.unshift(nextTask);
      store.designBoard = state;
      const savedStore = await writeStore(store);
      response.json({
        card: nextTask,
        board: buildDesignBoardPayload(savedStore)
      });
    } catch (error) {
      response.status(500).json({
        error: "Could not add the task card.",
        detail: error.message
      });
    }
  });

  app.patch("/api/design-board/cards/:id", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    const store = await readStore();
    const state = sanitizeDesignBoardState(store.designBoard);
    const index = state.cards.findIndex((card) => String(card.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Design card not found." });
      return;
    }
    const existing = state.cards[index];
    const incoming = request.body || {};
    const nextCard = sanitizeDesignBoardCard({
      ...existing,
      ...incoming,
      id: existing.id,
      coreBridgeOrderId: existing.coreBridgeOrderId || incoming.coreBridgeOrderId || "",
      items: Array.isArray(incoming.items) ? incoming.items : existing.items,
      updatedAt: new Date().toISOString()
    });
    state.cards[index] = nextCard;
    store.designBoard = state;
    const savedStore = await writeStore(store);
    response.json({
      card: nextCard,
      board: buildDesignBoardPayload(savedStore)
    });
  });

  app.post("/api/design-board/cards/:id/artwork-complete", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    const store = await readStore();
    const state = sanitizeDesignBoardState(store.designBoard);
    const index = state.cards.findIndex((card) => String(card.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Design card not found." });
      return;
    }
    state.cards[index] = sanitizeDesignBoardCard({
      ...state.cards[index],
      status: "awaiting-sign-off",
      signOffRequestedAt: new Date().toISOString(),
      updatedAt: new Date().toISOString()
    });
    store.designBoard = state;
    const savedStore = await writeStore(store);
    response.json(buildDesignBoardPayload(savedStore));
  });

  app.post("/api/design-board/cards/:id/chased", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    const store = await readStore();
    const state = sanitizeDesignBoardState(store.designBoard);
    const index = state.cards.findIndex((card) => String(card.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Design card not found." });
      return;
    }
    const method = String(request.body?.method || "").trim().toLowerCase();
    const safeMethod = ["phone", "email", "phone-email"].includes(method) ? method : "";
    if (!safeMethod) {
      response.status(400).json({ error: "Choose how the customer was chased." });
      return;
    }
    state.cards[index] = sanitizeDesignBoardCard({
      ...state.cards[index],
      lastChasedAt: new Date().toISOString(),
      lastChaseMethod: safeMethod,
      updatedAt: new Date().toISOString()
    });
    store.designBoard = state;
    const savedStore = await writeStore(store);
    response.json(buildDesignBoardPayload(savedStore));
  });

  app.post("/api/design-board/cards/:id/repull", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    try {
      const store = await readStore();
      const state = sanitizeDesignBoardState(store.designBoard);
      const index = state.cards.findIndex((card) => String(card.id || "") === String(request.params.id || ""));
      if (index === -1) {
        response.status(404).json({ error: "Design card not found." });
        return;
      }
      state.cards[index] = await repullDesignBoardCard(state.cards[index]);
      store.designBoard = state;
      const savedStore = await writeStore(store);
      response.json(buildDesignBoardPayload(savedStore));
    } catch (error) {
      response.status(error.statusCode || 500).json({
        error: error.statusCode === 404 ? (error.message || "No matching CoreBridge order was found.") : "Could not re-pull the Design Board card.",
        detail: error.message
      });
    }
  });

  app.post("/api/design-board/cards/:id/amendments", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    const store = await readStore();
    const state = sanitizeDesignBoardState(store.designBoard);
    const index = state.cards.findIndex((card) => String(card.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Design card not found." });
      return;
    }
    state.cards[index] = sanitizeDesignBoardCard({
      ...state.cards[index],
      status: "amendments",
      scheduledDate: "",
      signOffRequestedAt: "",
      lastCustomerResponseAt: new Date().toISOString(),
      lastAmendmentAt: new Date().toISOString(),
      updatedAt: new Date().toISOString()
    });
    store.designBoard = state;
    const savedStore = await writeStore(store);
    response.json(buildDesignBoardPayload(savedStore));
  });

  app.post("/api/design-board/cards/:id/approve", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    const store = await readStore();
    const state = sanitizeDesignBoardState(store.designBoard);
    const filteringState = sanitizeFilteringBoardState(store.filteringBoard);
    const index = state.cards.findIndex((card) => String(card.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Design card not found." });
      return;
    }
    let [approvedCard] = state.cards.splice(index, 1);
    if (needsDesignBoardCoreBridgeRefresh(approvedCard)) {
      try {
        approvedCard = await refreshDesignBoardCardDetails(approvedCard);
      } catch (error) {
        console.error(`Could not refresh Design Board card ${approvedCard.orderReference} before approval.`, error.message || error);
      }
    }
    filteringState.cards.unshift(
      sanitizeFilteringCard({
        ...approvedCard,
        approvedAt: new Date().toISOString(),
        sourceBoardId: approvedCard.id
      })
    );
    store.designBoard = state;
    store.filteringBoard = filteringState;
    const savedStore = await writeStore(store);
    response.json(buildDesignBoardPayload(savedStore));
  });

  app.delete("/api/design-board/cards/:id", async (request, response) => {
    if (!requireDesignBoardAdmin(request, response)) return;
    const store = await readStore();
    const state = sanitizeDesignBoardState(store.designBoard);
    state.cards = state.cards.filter((card) => String(card.id || "") !== String(request.params.id || ""));
    store.designBoard = state;
    const savedStore = await writeStore(store);
    response.json(buildDesignBoardPayload(savedStore));
  });

  app.get("/api/filtering-board", async (request, response) => {
    if (!requireFilteringAccess(request, response)) return;
    try {
      const store = await readStore();
      response.json({
        cards: sanitizeFilteringBoardState(store.filteringBoard).cards
      });
    } catch (error) {
      response.status(500).json({
        error: "Could not load Filtering.",
        detail: error.message
      });
    }
  });

  app.post("/api/jobs", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const nextJob = sanitizeJob(request.body || {});
    if (!nextJob.customerName) {
      response.status(400).json({ error: "Customer name is required." });
      return;
    }
    if (nextJob.date && !isValidIsoDate(nextJob.date)) {
      response.status(400).json({ error: "If a date is supplied, it must be valid." });
      return;
    }

    const store = await readStore();
    const index = store.jobs.findIndex((job) => job.id === nextJob.id);
    const existingJob = index >= 0 ? sanitizeJob(store.jobs[index]) : null;
    if (index >= 0) {
      nextJob.createdAt = store.jobs[index].createdAt || nextJob.createdAt;
      if (request.body?.morningMeetingNotes === undefined) {
        nextJob.morningMeetingNotes = existingJob.morningMeetingNotes;
      }
      store.jobs[index] = nextJob;
    } else {
      store.jobs.unshift(nextJob);
    }

    const usersStore = await readUsersStore();
    if (!existingJob && nextJob.date) {
      const jobSummary = getJobNotificationSummary(nextJob);
      const bookedDate = formatBoardNotificationDate(nextJob.date);
        pushBoardNotification(store, usersStore.users || [], () => ({
          jobId: nextJob.id,
          type: "job-added",
          title: "Job added to board",
          message: `${jobSummary} was added to the installation board for ${bookedDate} by ${request.user?.displayName || "a user"}.`
        }));
    } else if (existingJob && existingJob.date !== nextJob.date && nextJob.date) {
      const jobSummary = getJobNotificationSummary(nextJob);
      const fromLabel = existingJob.date ? formatBoardNotificationDate(existingJob.date) : "Unscheduled";
      const toLabel = formatBoardNotificationDate(nextJob.date);
        pushBoardNotification(store, usersStore.users || [], () => ({
          jobId: nextJob.id,
          type: "job-moved",
          title: existingJob.date ? "Job moved on board" : "Job added to board",
          message: existingJob.date
            ? `${jobSummary} moved from ${fromLabel} to ${toLabel} by ${request.user?.displayName || "a user"}.`
          : `${jobSummary} was added to the installation board for ${toLabel} by ${request.user?.displayName || "a user"}.`
      }));
    }

    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/jobs/:id/rams", async (request, response) => {
    if (!requireRamsAccess(request, response)) return;
    const store = await readStore();
    const index = store.jobs.findIndex((job) => String(job.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const existing = sanitizeJob(store.jobs[index]);
    const incoming = sanitizeRamsDocument({
      ...(request.body || {}),
      createdByName: request.body?.createdByName || request.user?.displayName || ""
    });
    const existingRams = existing.ramsDocuments.find((entry) => String(entry.id || "") === String(incoming.id || ""));
    const nextDocument = sanitizeRamsDocument({
      ...incoming,
      viewPayload: request.body?.viewPayload || request.body?.pdf || incoming.viewPayload || {},
      createdAt: existingRams?.createdAt || incoming.createdAt || new Date().toISOString(),
      createdByName: existingRams?.createdByName || incoming.createdByName || request.user?.displayName || "",
      updatedAt: new Date().toISOString(),
      pdfStorageName: "",
      pdfFileName: "",
      pdfSize: 0
    });
    const ramsDocuments = existing.ramsDocuments.some((entry) => String(entry.id || "") === String(nextDocument.id || ""))
      ? existing.ramsDocuments.map((entry) => String(entry.id || "") === String(nextDocument.id || "") ? nextDocument : entry)
      : [nextDocument, ...existing.ramsDocuments];
    const nextJob = sanitizeJob({
      ...existing,
      ramsDocuments
    });

    store.jobs[index] = nextJob;
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob),
      ramsDocument: nextDocument
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/jobs/:jobId/rams/:ramsId/amendments", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const note = String(request.body?.note || "").trim();
    if (!note) {
      response.status(400).json({ error: "Add a note explaining the amendment required." });
      return;
    }

    const store = await readStore();
    const job = store.jobs.find((entry) => String(entry.id || "") === String(request.params.jobId || ""));
    const document = Array.isArray(job?.ramsDocuments)
      ? job.ramsDocuments.map(sanitizeRamsDocument).find((entry) => String(entry.id || "") === String(request.params.ramsId || ""))
      : null;
    if (!job || !document) {
      response.status(404).json({ error: "RAMS document not found." });
      return;
    }

    const usersStore = await readUsersStore();
    const creatorName = String(document.createdByName || "").trim().toLowerCase();
    const creator = (usersStore.users || []).find((user) => String(user.displayName || "").trim().toLowerCase() === creatorName);
    const recipients = creator
      ? [creator]
      : getBoardEditorNotificationRecipients(usersStore.users || []);
    const jobSummary = getJobNotificationSummary(job);
    store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
    recipients.forEach((user) => {
      store.notifications.unshift(
        createNotification({
          userId: user.id,
          type: "rams-amendment",
          title: "RAMS amendment requested",
          message: `${request.user?.displayName || "A user"} requested a RAMS amendment for ${jobSummary}: ${note}`,
          link: `/rams?jobId=${encodeURIComponent(job.id)}&ramsId=${encodeURIComponent(document.id)}`
        })
      );
    });

    const savedStore = await writeStore(store);
    response.json({
      ok: true,
      notifications: savedStore.notifications.filter((entry) => String(entry.userId || "") === String(request.user?.id || ""))
    });
  });

  app.get("/api/jobs/:jobId/rams/:ramsId/pdf", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    const job = store.jobs.find((entry) => String(entry.id || "") === String(request.params.jobId || ""));
    const document = Array.isArray(job?.ramsDocuments)
      ? job.ramsDocuments.map(sanitizeRamsDocument).find((entry) => String(entry.id || "") === String(request.params.ramsId || ""))
      : null;
    if (!job || !document?.pdfStorageName) {
      response.status(404).json({ error: "RAMS PDF not found." });
      return;
    }
    const filePath = path.join(getRamsUploadsDir(), document.pdfStorageName);
    if (!fs.existsSync(filePath)) {
      response.status(404).json({ error: "RAMS PDF file not found." });
      return;
    }
    response.setHeader("Content-Type", "application/pdf");
    response.setHeader("Content-Disposition", `inline; filename="${(document.pdfFileName || "RAMS.pdf").replace(/"/g, "")}"`);
    fs.createReadStream(filePath).pipe(response);
  });

  app.delete("/api/jobs/:jobId/rams/:ramsId", async (request, response) => {
    if (!requireRamsAccess(request, response)) return;
    const store = await readStore();
    const index = store.jobs.findIndex((entry) => String(entry.id || "") === String(request.params.jobId || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }
    const existing = sanitizeJob(store.jobs[index]);
    const document = existing.ramsDocuments.find((entry) => String(entry.id || "") === String(request.params.ramsId || ""));
    if (!document) {
      response.status(404).json({ error: "RAMS document not found." });
      return;
    }
    if (document.pdfStorageName) {
      try {
        await fsp.unlink(path.join(getRamsUploadsDir(), document.pdfStorageName));
      } catch (error) {
        if (error?.code !== "ENOENT") throw error;
      }
    }
    const nextJob = sanitizeJob({
      ...existing,
      ramsDocuments: existing.ramsDocuments.filter((entry) => String(entry.id || "") !== String(request.params.ramsId || ""))
    });
    store.jobs[index] = nextJob;
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/jobs/:id/complete", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    const index = store.jobs.findIndex((job) => String(job.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const existing = sanitizeJob(store.jobs[index]);
    const nextJob = sanitizeJob({
      ...existing,
      isCompleted: true,
      isSnagging: false,
      completedAt: existing.completedAt || new Date().toISOString(),
      completedByUserId: request.user?.id || existing.completedByUserId,
      completedByName: request.user?.displayName || existing.completedByName,
      snaggingAt: "",
      snaggingByUserId: "",
      snaggingByName: ""
    });

    store.jobs[index] = nextJob;
    const usersStore = await readUsersStore();
    const jobSummary = getJobNotificationSummary(nextJob);
    const photoCount = Array.isArray(nextJob.photos) ? nextJob.photos.length : 0;
    const photoSummary =
      photoCount === 0
        ? "No photos were uploaded."
        : photoCount === 1
          ? "1 photo was uploaded."
          : `${photoCount} photos were uploaded.`;
    pushBoardNotification(store, usersStore.users || [], () => ({
      jobId: nextJob.id,
      type: "job-completed",
      title: "Job marked complete",
      message: `${jobSummary} was marked complete by ${request.user?.displayName || "a user"}. ${photoSummary}`
    }));
    try {
      await queueAutoSocialSuggestionsForCompletedJob({
        store,
        users: usersStore.users || [],
        job: nextJob,
        actorName: request.user?.displayName || "a user"
      });
    } catch (socialError) {
      console.error("Could not queue social post suggestions.", socialError);
    }
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/jobs/:id/snagging", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const store = await readStore();
    const index = store.jobs.findIndex((job) => String(job.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const existing = sanitizeJob(store.jobs[index]);
    const nextJob = sanitizeJob({
      ...existing,
      isSnagging: true,
      snaggingAt: existing.snaggingAt || new Date().toISOString(),
      snaggingByUserId: request.user?.id || existing.snaggingByUserId,
      snaggingByName: request.user?.displayName || existing.snaggingByName
    });

    store.jobs[index] = nextJob;
    if (!existing.isSnagging) {
      const usersStore = await readUsersStore();
      const jobSummary = getJobNotificationSummary(nextJob);
      pushBoardEditorNotification(store, usersStore.users || [], () => ({
        jobId: nextJob.id,
        type: "job-snagging",
        title: "Snagging raised",
        message: `${jobSummary} was marked as snagging by ${request.user?.displayName || "a user"}.`
      }));
    }

    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/jobs/:id/unsnagging", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const store = await readStore();
    const index = store.jobs.findIndex((job) => String(job.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const existing = sanitizeJob(store.jobs[index]);
    const nextJob = sanitizeJob({
      ...existing,
      isSnagging: false,
      snaggingAt: "",
      snaggingByUserId: "",
      snaggingByName: ""
    });

    store.jobs[index] = nextJob;
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/jobs/:id/uncomplete", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    const index = store.jobs.findIndex((job) => String(job.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const existing = sanitizeJob(store.jobs[index]);
    const nextJob = sanitizeJob({
      ...existing,
      isCompleted: false,
      completedAt: "",
      completedByUserId: "",
      completedByName: ""
    });

    store.jobs[index] = nextJob;
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/jobs/:id/photos", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;

    const store = await readStore();
    const index = store.jobs.findIndex((job) => String(job.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const dataUrl = String(request.body?.dataUrl || "").trim();
    const fileName = String(request.body?.fileName || "job-photo.jpg").trim() || "job-photo.jpg";
    const match = dataUrl.match(/^data:(image\/jpeg|image\/jpg);base64,(.+)$/i);
    if (!match) {
      response.status(400).json({ error: "Photos must be uploaded as JPEG images." });
      return;
    }

    let buffer;
    try {
      buffer = Buffer.from(match[2], "base64");
    } catch (error) {
      response.status(400).json({ error: "Invalid image data." });
      return;
    }

    if (!buffer.length) {
      response.status(400).json({ error: "Image data is empty." });
      return;
    }

    const photoId = makeId();
    const storageName = `${String(request.params.id || "").trim()}-${photoId}.jpg`;
    const uploadDir = await ensureJobUploadsDir();
    await fsp.writeFile(path.join(uploadDir, storageName), buffer);
    const dimensions = parseJpegDimensions(buffer);

    const existing = sanitizeJob(store.jobs[index]);
    const photos = Array.isArray(existing.photos) ? existing.photos.map(sanitizeJobPhoto) : [];
    photos.unshift(
      sanitizeJobPhoto({
        id: photoId,
        storageName,
        fileName,
        contentType: "image/jpeg",
        size: buffer.length,
        width: Number(request.body?.width) || dimensions.width,
        height: Number(request.body?.height) || dimensions.height,
        uploadedByName: request.user?.displayName || ""
      })
    );

    const nextJob = sanitizeJob({
      ...existing,
      photos
    });

    store.jobs[index] = nextJob;
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.get("/api/jobs/:jobId/photos/:photoId", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    const job = store.jobs.find((entry) => String(entry.id || "") === String(request.params.jobId || ""));
    const photo = Array.isArray(job?.photos)
      ? job.photos.map(sanitizeJobPhoto).find((entry) => String(entry.id || "") === String(request.params.photoId || ""))
      : null;

    if (!job || !photo?.storageName) {
      response.status(404).json({ error: "Photo not found." });
      return;
    }

    const filePath = path.join(getJobUploadsDir(), photo.storageName);
    if (!fs.existsSync(filePath)) {
      response.status(404).json({ error: "Photo file not found." });
      return;
    }

    response.setHeader("Content-Type", photo.contentType || "image/jpeg");
    response.sendFile(filePath);
  });

  app.delete("/api/jobs/:jobId/photos/:photoId", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    const index = store.jobs.findIndex((entry) => String(entry.id || "") === String(request.params.jobId || ""));
    if (index === -1) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const existing = sanitizeJob(store.jobs[index]);
    const photo = existing.photos.find((entry) => String(entry.id || "") === String(request.params.photoId || ""));
    if (!photo) {
      response.status(404).json({ error: "Photo not found." });
      return;
    }

    try {
      if (photo.storageName) {
        await fsp.unlink(path.join(getJobUploadsDir(), photo.storageName));
      }
    } catch (error) {
      if (error?.code !== "ENOENT") {
        throw error;
      }
    }

    const nextJob = sanitizeJob({
      ...existing,
      photos: existing.photos.filter((entry) => String(entry.id || "") !== String(request.params.photoId || ""))
    });
    store.jobs[index] = nextJob;
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore),
      job: toPublicJob(nextJob)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.get("/api/jobs/:id/export", async (request, response) => {
    if (!requireBoardAccess(request, response)) return;
    const store = await readStore();
    const job = store.jobs.find((entry) => String(entry.id || "") === String(request.params.id || ""));
    if (!job) {
      response.status(404).json({ error: "Job not found." });
      return;
    }

    const normalizedJob = sanitizeJob(job);
    const photoAssets = [];
    for (const photo of normalizedJob.photos) {
      const filePath = path.join(getJobUploadsDir(), photo.storageName);
      if (!photo.storageName || !fs.existsSync(filePath)) continue;
      const buffer = await fsp.readFile(filePath);
      const dimensions = parseJpegDimensions(buffer);
      photoAssets.push({
        ...photo,
        buffer,
        width: photo.width || dimensions.width || 1,
        height: photo.height || dimensions.height || 1
      });
    }

    const pdfBuffer = buildPdfDocument(normalizedJob, photoAssets);
    const safeName = String(normalizedJob.orderReference || normalizedJob.customerName || "job-export")
      .replace(/[^a-z0-9_-]+/gi, "-")
      .replace(/^-+|-+$/g, "") || "job-export";
    response.setHeader("Content-Type", "application/pdf");
    response.setHeader("Content-Disposition", `attachment; filename=\"${safeName}.pdf\"`);
    response.send(pdfBuffer);
  });

  app.delete("/api/jobs/:id", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const store = await readStore();
    const removedJob = store.jobs.find((job) => String(job.id || "") === String(request.params.id || ""));
    store.jobs = store.jobs.filter((job) => job.id !== request.params.id);
    if (removedJob) {
      await deleteJobPhotoFiles(removedJob);
      await deleteRamsPdfFiles(removedJob);
    }
    const savedStore = await writeStore(store);
    const payload = {
      jobs: toPublicJobs(savedStore.jobs),
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.post("/api/installers", async (request, response) => {
    if (!requireInstallerAdmin(request, response)) return;
    const nextInstaller = sanitizeInstaller(request.body || {});

    if (!nextInstaller.name) {
      response.status(400).json({ error: "Installer name is required." });
      return;
    }

    const installers = await readInstallersStore();
    const index = installers.findIndex((installer) => installer.id === nextInstaller.id);

    if (index >= 0) {
      nextInstaller.createdAt = installers[index].createdAt || nextInstaller.createdAt;
      installers[index] = nextInstaller;
    } else {
      installers.unshift(nextInstaller);
    }

    response.json(await writeInstallersStore(installers));
  });

  app.post("/api/requests", async (request, response) => {
    if (!requireInstallerAdmin(request, response)) return;
    const nextRequest = sanitizeRequest(request.body || {});

    if (!nextRequest.name && !nextRequest.company) {
      response.status(400).json({ error: "A company or contact name is required." });
      return;
    }

    const requests = await readRequestsStore();
    const index = requests.findIndex((requestItem) => requestItem.id === nextRequest.id);

    if (index >= 0) {
      nextRequest.createdAt = requests[index].createdAt || nextRequest.createdAt;
      requests[index] = nextRequest;
    } else {
      requests.unshift(nextRequest);
    }

    response.json(await writeRequestsStore(requests));
  });

  app.delete("/api/installers/:id", async (request, response) => {
    if (!requireInstallerAdmin(request, response)) return;
    const installers = await readInstallersStore();
    const filtered = installers.filter((installer) => installer.id !== request.params.id);
    response.json(await writeInstallersStore(filtered));
  });

  app.delete("/api/requests/:id", async (request, response) => {
    if (!requireInstallerAdmin(request, response)) return;
    const requests = await readRequestsStore();
    const filtered = requests.filter((requestItem) => requestItem.id !== request.params.id);
    response.json(await writeRequestsStore(filtered));
  });

  app.get("/api/holidays", async (request, response) => {
    if (!requireHolidayAccess(request, response)) return;
    const store = await readStore();
    response.json(store.holidays);
  });

  app.get("/api/holiday-requests", async (request, response) => {
    if (!requireHolidayAccess(request, response)) return;
    const yearStart = Number(request.query.yearStart || getCurrentHolidayYearStart());
    const payload = await getHolidayPayload(request.user, yearStart);
    response.json(payload);
  });

  app.get("/api/notifications", async (request, response) => {
    const store = await readStore();
    const userId = String(request.user?.id || "");
    const notifications = (store.notifications || []).filter(
      (entry) => String(entry.userId || "") === userId
    );
    response.json(notifications);
  });

  app.get("/api/push/public-key", async (request, response) => {
    if (!request.user) {
      response.status(401).json({ error: "Authentication required." });
      return;
    }
    const keys = getPushKeys();
    response.json({ publicKey: keys.publicKey });
  });

  app.get("/api/push/subscription", async (request, response) => {
    if (!request.user) {
      response.status(401).json({ error: "Authentication required." });
      return;
    }
    const store = await readStore();
    const userId = String(request.user?.id || "");
    const subscriptions = (store.pushSubscriptions || []).filter((entry) => String(entry.userId || "") === userId);
    response.json({
      enabled: subscriptions.length > 0,
      subscriptions: subscriptions.map((entry) => ({
        id: entry.id,
        endpoint: entry.endpoint,
        updatedAt: entry.updatedAt || entry.createdAt || "",
        lastSuccessAt: entry.lastSuccessAt || "",
        lastErrorAt: entry.lastErrorAt || "",
        lastError: entry.lastError || ""
      }))
    });
  });

  app.post("/api/push/subscribe", async (request, response) => {
    if (!request.user) {
      response.status(401).json({ error: "Authentication required." });
      return;
    }
    const endpoint = String(request.body?.endpoint || "").trim();
    const p256dh = String(request.body?.keys?.p256dh || "").trim();
    const auth = String(request.body?.keys?.auth || "").trim();
    if (!endpoint || !p256dh || !auth) {
      response.status(400).json({ error: "A complete browser push subscription is required." });
      return;
    }
    const store = await readStore();
    const userId = String(request.user?.id || "");
    const existing = (store.pushSubscriptions || []).find((entry) => String(entry.endpoint || "") === endpoint);
    const nextSubscription = sanitizePushSubscription({
      ...(existing || {}),
      userId,
      endpoint,
      keys: { p256dh, auth },
      userAgent: request.get("user-agent") || "",
      createdAt: existing?.createdAt || new Date().toISOString()
    });
    const others = (store.pushSubscriptions || []).filter((entry) => String(entry.endpoint || "") !== endpoint);
    store.pushSubscriptions = [...others, nextSubscription];
    const savedStore = await writeStore(store);
    response.json({
      enabled: true,
      subscriptions: (savedStore.pushSubscriptions || []).filter((entry) => String(entry.userId || "") === userId)
    });
  });

  app.post("/api/push/unsubscribe", async (request, response) => {
    if (!request.user) {
      response.status(401).json({ error: "Authentication required." });
      return;
    }
    const endpoint = String(request.body?.endpoint || "").trim();
    const userId = String(request.user?.id || "");
    const store = await readStore();
    store.pushSubscriptions = (store.pushSubscriptions || []).filter((entry) => {
      if (!endpoint) {
        return String(entry.userId || "") !== userId;
      }
      return String(entry.endpoint || "") !== endpoint;
    });
    const savedStore = await writeStore(store);
    response.json({
      enabled: (savedStore.pushSubscriptions || []).some((entry) => String(entry.userId || "") === userId),
      subscriptions: (savedStore.pushSubscriptions || []).filter((entry) => String(entry.userId || "") === userId)
    });
  });

  app.patch("/api/notifications/:id/read", async (request, response) => {
    const store = await readStore();
    const userId = String(request.user?.id || "");
    const notificationIndex = (store.notifications || []).findIndex(
      (entry) =>
        String(entry.id || "") === String(request.params.id || "") &&
        String(entry.userId || "") === userId
    );

    if (notificationIndex === -1) {
      response.status(404).json({ error: "Notification not found." });
      return;
    }

    store.notifications[notificationIndex] = sanitizeNotification({
      ...store.notifications[notificationIndex],
      read: true
    });

    const savedStore = await writeStore(store);
    response.json(
      savedStore.notifications.filter((entry) => String(entry.userId || "") === userId)
    );
  });

  app.post("/api/notifications/read-all", async (request, response) => {
    const store = await readStore();
    const userId = String(request.user?.id || "");
    store.notifications = (store.notifications || []).map((entry) =>
      String(entry.userId || "") === userId
        ? sanitizeNotification({ ...entry, read: true })
        : entry
    );
    const savedStore = await writeStore(store);
    response.json(
      savedStore.notifications.filter((entry) => String(entry.userId || "") === userId)
    );
  });

  app.post("/api/notifications/broadcast", async (request, response) => {
    if (!requireBoardAdmin(request, response)) return;
    const message = String(request.body?.message || "").trim();
    const customTitle = String(request.body?.title || "").trim();
    if (!message) {
      response.status(400).json({ error: "Write a message before sending it." });
      return;
    }

    const store = await readStore();
    const usersStore = await readUsersStore();
    const senderId = String(request.user?.id || "");
    const senderName = String(request.user?.displayName || "Admin").trim() || "Admin";
    const title = customTitle || `Message from ${senderName}`;
    const recipients = (usersStore.users || []).filter((user) => String(user.id || "") && String(user.id || "") !== senderId);

    recipients.forEach((user) => {
      store.notifications.unshift(
        createNotification({
          userId: user.id,
          title,
          message,
          link: "/notifications",
          type: "message"
        })
      );
    });

    await writeStore(store);
    response.json({
      delivered: recipients.length,
      title,
      message
    });
  });

  app.get("/api/material-requests", async (request, response) => {
    if (!requireMaterialsAccess(request, response)) return;
    const store = await readStore();
    const refreshed = await refreshMaterialRequestCatalogIfNeeded(store);
    if (refreshed.changed) {
      store.materialRequestCatalog = refreshed.catalog;
      const savedStore = await writeStore(store);
      response.json(buildMaterialRequestPayload(savedStore, request.user));
      return;
    }
    store.materialRequestCatalog = refreshed.catalog;
    response.json(buildMaterialRequestPayload(store, request.user));
  });

  app.post("/api/material-requests", async (request, response) => {
    if (!requireMaterialsAccess(request, response)) return;
    const lines = Array.isArray(request.body?.lines)
      ? request.body.lines.map((line) => sanitizeMaterialRequestLine(line)).filter((line) => line.materialName || line.sectionTitle)
      : [];
    if (!lines.length) {
      response.status(400).json({ error: "Add at least one material to the basket." });
      return;
    }

    const store = await readStore();
    const nextRequest = sanitizeMaterialRequest({
      userId: request.user?.id || "",
      userName: request.user?.displayName || "Unknown user",
      notes: request.body?.notes || "",
      status: "submitted",
      lines
    });
    store.materialRequests = [nextRequest, ...(store.materialRequests || [])];

    try {
      const usersStore = await readUsersStore();
      const recipients = (usersStore.users || []).filter((user) => canEditMaterials(user));
      recipients.forEach((user) => {
        store.notifications.unshift(
          createNotification({
            userId: user.id,
            type: "materials",
            title: "Material request received",
            message: `${nextRequest.userName} sent ${lines.length} material ${lines.length === 1 ? "item" : "items"} for review.`,
            link: "/materials"
          })
        );
      });
    } catch (error) {
      console.error("Could not create material request notifications.", error);
    }

    const savedStore = await writeStore(store);
    response.json({
      request: nextRequest,
      ...buildMaterialRequestPayload(savedStore, request.user)
    });
  });

  app.patch("/api/material-requests/catalog", async (request, response) => {
    if (!requireMaterialsAdmin(request, response)) return;
    const store = await readStore();
    store.materialRequestCatalog = sanitizeMaterialRequestCatalog(request.body?.catalog);
    const savedStore = await writeStore(store);
    response.json(buildMaterialRequestPayload(savedStore, request.user));
  });

  app.patch("/api/material-requests/:id", async (request, response) => {
    if (!requireMaterialsAdmin(request, response)) return;
    const store = await readStore();
    const index = (store.materialRequests || []).findIndex((entry) => String(entry.id || "") === String(request.params.id || ""));
    if (index === -1) {
      response.status(404).json({ error: "Material request not found." });
      return;
    }
    const existing = sanitizeMaterialRequest(store.materialRequests[index]);
    store.materialRequests[index] = sanitizeMaterialRequest({
      ...existing,
      status: request.body?.status || existing.status,
      hostNotes: request.body?.hostNotes ?? existing.hostNotes,
      createdAt: existing.createdAt
    });
    const savedStore = await writeStore(store);
    response.json(buildMaterialRequestPayload(savedStore, request.user));
  });

  app.get("/api/material-requests/corebridge/materials", async (request, response) => {
    if (!requireMaterialsAdmin(request, response)) return;
    try {
      const payload = await fetchCoreBridgeMaterials(request.query?.query || "");
      response.json(payload);
    } catch (error) {
      response.status(error.statusCode || 500).json({ error: error.message || "Could not load CoreBridge materials." });
    }
  });

  app.get("/api/material-requests/corebridge/debug", async (request, response) => {
    if (!requireMaterialsAdmin(request, response)) return;
    try {
      const payload = await debugCoreBridgeMaterialPath(request.query?.path || "", request.query?.query || "");
      response.json(payload);
    } catch (error) {
      response.status(error.statusCode || 500).json({ error: error.message || "Could not debug CoreBridge materials." });
    }
  });

  app.get("/api/mileage/admin", async (request, response) => {
    if (!requireMileageAdmin(request, response)) return;
    const requestedMonth = String(request.query.month || "").trim();
    const monthId = parseMonthId(requestedMonth) ? requestedMonth : getCurrentMonthId();
    const store = await readStore();
    const usersStore = await readUsersStore();
    response.json(buildMileageAdminOverview(store.mileageClaims || [], usersStore.users || [], monthId));
  });

  app.get("/api/mileage", async (request, response) => {
    if (!requireMileageAccess(request, response)) return;
    const store = await readStore();
    const userId = String(request.user?.id || "");
    const requestedMonth = String(request.query.month || "").trim();
    const monthId = parseMonthId(requestedMonth) ? requestedMonth : getCurrentMonthId();
    const userClaims = (store.mileageClaims || [])
      .map((claim) => sanitizeMileageClaim(claim))
      .filter((claim) => String(claim.userId || "") === userId);
    const currentClaim =
      userClaims.find((claim) => String(claim.monthId || "") === monthId) ||
      sanitizeMileageClaim({
        userId,
        userName: request.user?.displayName || "",
        monthId,
        lines: []
      });

    response.json({
      monthId,
      monthLabel: formatMileageMonthLabel(monthId),
      claim: currentClaim,
      history: buildMileageHistory(userClaims)
    });
  });

  app.post("/api/mileage/estimate", async (request, response) => {
    if (!requireMileageAccess(request, response)) return;
    const from = String(request.body?.from || "").trim();
    const to = String(request.body?.to || "").trim();
    if (!from || !to) {
      response.status(400).json({ error: "From and To destinations are required." });
      return;
    }

    try {
      response.json(await estimateDrivingMiles(from, to));
    } catch (error) {
      console.error("Mileage estimate failed.", error.message);
      response.json({ miles: 0, resolved: false, message: "Could not calculate a driving route yet." });
    }
  });

  app.post("/api/mileage", async (request, response) => {
    if (!requireMileageAccess(request, response)) return;
    const requestedMonth = String(request.body?.monthId || "").trim();
    const monthId = parseMonthId(requestedMonth) ? requestedMonth : getCurrentMonthId();
    const userId = String(request.user?.id || "");
    const nextClaim = sanitizeMileageClaim({
      ...request.body,
      userId,
      userName: request.user?.displayName || "",
      monthId,
      status: "submitted"
    });

    if (!nextClaim.lines.length) {
      response.status(400).json({ error: "Add at least one mileage line before submitting." });
      return;
    }
    const invalidLine = nextClaim.lines.find((line) => !isValidIsoDate(line.date) || !line.from || !line.to || !line.note || !Number(line.miles));
    if (invalidLine) {
      response.status(400).json({ error: "Every mileage line needs Date, From, To, Miles and a note explaining what it was for." });
      return;
    }

    const store = await readStore();
    store.mileageClaims = Array.isArray(store.mileageClaims) ? store.mileageClaims : [];
    const existingIndex = store.mileageClaims.findIndex(
      (claim) => String(claim.userId || "") === userId && String(claim.monthId || "") === monthId
    );
    let savedClaim;

    if (existingIndex >= 0) {
      const existingClaim = sanitizeMileageClaim(store.mileageClaims[existingIndex]);
      savedClaim = sanitizeMileageClaim({
        ...existingClaim,
        lines: [...existingClaim.lines, ...nextClaim.lines],
        submittedAt: new Date().toISOString()
      });
      store.mileageClaims[existingIndex] = savedClaim;
    } else {
      savedClaim = nextClaim;
      store.mileageClaims.unshift(savedClaim);
    }

    const usersStore = await readUsersStore();
    const matt = (usersStore.users || []).find(
      (user) => String(user.displayName || "").trim().toLowerCase() === "matt rutlidge"
    );
    if (matt?.id) {
      store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
      store.notifications.unshift(
        createNotification({
          userId: matt.id,
          type: "mileage-submitted",
          title: "Mileage submitted",
          message: `${request.user?.displayName || "A user"} submitted ${nextClaim.totalMiles} miles for ${formatMileageMonthLabel(monthId)}.`,
          link: `/mileage?month=${encodeURIComponent(monthId)}`
        })
      );
    }

    const savedStore = await writeStore(store);
    const savedClaims = (savedStore.mileageClaims || [])
      .map((claim) => sanitizeMileageClaim(claim))
      .filter((claim) => String(claim.userId || "") === userId);
    response.json({
      monthId,
      monthLabel: formatMileageMonthLabel(monthId),
      claim: sanitizeMileageClaim({
        userId,
        userName: request.user?.displayName || "",
        monthId,
        lines: []
      }),
      history: buildMileageHistory(savedClaims)
    });
  });

  app.delete("/api/mileage/:monthId/lines/:lineId", async (request, response) => {
    if (!requireMileageAccess(request, response)) return;
    const monthId = String(request.params.monthId || "").trim();
    const lineId = String(request.params.lineId || "").trim();
    if (!parseMonthId(monthId) || !lineId) {
      response.status(400).json({ error: "A valid mileage month and journey are required." });
      return;
    }

    const userId = String(request.user?.id || "");
    const store = await readStore();
    const claimIndex = (store.mileageClaims || []).findIndex(
      (claim) => String(claim.userId || "") === userId && String(claim.monthId || "") === monthId
    );

    if (claimIndex === -1) {
      response.status(404).json({ error: "Mileage submission not found." });
      return;
    }

    const existingClaim = sanitizeMileageClaim(store.mileageClaims[claimIndex]);
    const removedLine = existingClaim.lines.find((line) => String(line.id || "") === lineId);
    if (!removedLine) {
      response.status(404).json({ error: "Mileage journey not found." });
      return;
    }

    const nextLines = existingClaim.lines.filter((line) => String(line.id || "") !== lineId);
    if (nextLines.length) {
      store.mileageClaims[claimIndex] = sanitizeMileageClaim({
        ...existingClaim,
        lines: nextLines
      });
    } else {
      store.mileageClaims = (store.mileageClaims || []).filter((_, index) => index !== claimIndex);
    }

    const usersStore = await readUsersStore();
    const matt = (usersStore.users || []).find(
      (user) => String(user.displayName || "").trim().toLowerCase() === "matt rutlidge"
    );
    if (matt?.id) {
      store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
      store.notifications.unshift(
        createNotification({
          userId: matt.id,
          type: "mileage-journey-deleted",
          title: "Mileage journey deleted",
          message: `${request.user?.displayName || "A user"} deleted a ${removedLine.miles} mile journey from ${formatMileageMonthLabel(monthId)} mileage.`,
          link: `/mileage?month=${encodeURIComponent(monthId)}`
        })
      );
    }

    const savedStore = await writeStore(store);
    const savedClaims = (savedStore.mileageClaims || [])
      .map((claim) => sanitizeMileageClaim(claim))
      .filter((claim) => String(claim.userId || "") === userId);
    const savedClaim =
      savedClaims.find((claim) => String(claim.monthId || "") === monthId) ||
      sanitizeMileageClaim({
        userId,
        userName: request.user?.displayName || "",
        monthId,
        lines: []
      });
    response.json({
      monthId,
      monthLabel: formatMileageMonthLabel(monthId),
      claim: savedClaim,
      history: buildMileageHistory(savedClaims)
    });
  });

  app.delete("/api/mileage/:monthId", async (request, response) => {
    if (!requireMileageAccess(request, response)) return;
    const monthId = String(request.params.monthId || "").trim();
    if (!parseMonthId(monthId)) {
      response.status(400).json({ error: "A valid mileage month is required." });
      return;
    }

    const userId = String(request.user?.id || "");
    const store = await readStore();
    const existingClaim = (store.mileageClaims || []).find(
      (claim) => String(claim.userId || "") === userId && String(claim.monthId || "") === monthId
    );
    store.mileageClaims = (store.mileageClaims || []).filter(
      (claim) => !(String(claim.userId || "") === userId && String(claim.monthId || "") === monthId)
    );

    if (existingClaim) {
      const usersStore = await readUsersStore();
      const matt = (usersStore.users || []).find(
        (user) => String(user.displayName || "").trim().toLowerCase() === "matt rutlidge"
      );
      if (matt?.id) {
        store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
        store.notifications.unshift(
          createNotification({
            userId: matt.id,
            type: "mileage-deleted",
            title: "Mileage deleted",
            message: `${request.user?.displayName || "A user"} deleted their ${formatMileageMonthLabel(monthId)} mileage submission.`,
            link: `/mileage?month=${encodeURIComponent(monthId)}`
          })
        );
      }
    }

    const savedStore = await writeStore(store);
    const savedClaims = (savedStore.mileageClaims || [])
      .map((claim) => sanitizeMileageClaim(claim))
      .filter((claim) => String(claim.userId || "") === userId);
    response.json({
      monthId,
      monthLabel: formatMileageMonthLabel(monthId),
      claim: sanitizeMileageClaim({
        userId,
        userName: request.user?.displayName || "",
        monthId,
        lines: []
      }),
      history: buildMileageHistory(savedClaims)
    });
  });

  app.get("/api/attendance", async (request, response) => {
    if (!requireAttendanceAccess(request, response)) return;
    const payload = await getAttendancePayload(request.user, String(request.query.month || "").trim());
    response.json(payload);
  });

  app.get("/api/attendance/webhook-events", async (request, response) => {
    if (!requireAttendanceAdmin(request, response)) return;
    const store = await readStore();
    response.json(
      (Array.isArray(store.attendanceWebhookEvents) ? store.attendanceWebhookEvents : [])
        .map((entry) => sanitizeAttendanceWebhookEvent(entry))
        .slice(0, 30)
    );
  });

  app.post("/api/attendance/entries", async (request, response) => {
    if (!requireAttendanceAdmin(request, response)) return;
    const nextEntry = sanitizeAttendanceEntry(request.body || {});
    if (!nextEntry.person || !isValidIsoDate(nextEntry.date)) {
      response.status(400).json({ error: "A valid employee and date are required." });
      return;
    }

    const store = await readStore();
    const usersStore = await readUsersStore();
    store.attendanceEntries = Array.isArray(store.attendanceEntries) ? store.attendanceEntries : [];
    const identity = getHolidayStaffIdentityKey(nextEntry.person);
    const existingIndex = store.attendanceEntries.findIndex(
      (entry) =>
        getHolidayStaffIdentityKey(entry.person) === identity &&
        String(entry.date || "") === nextEntry.date
    );

    const existingEntry = existingIndex >= 0 ? sanitizeAttendanceEntry(store.attendanceEntries[existingIndex]) : null;
    const changedFields = Array.isArray(request.body?.changedFields)
      ? request.body.changedFields.map((field) => String(field || "").trim()).filter(Boolean)
      : [];
    const nextAdminStatus = changedFields.includes("adminStatus")
      ? String(request.body?.adminStatus || "").trim().toLowerCase()
      : existingEntry?.adminStatus || "";

    const mergedEntry = sanitizeAttendanceEntry({
      ...(existingEntry || {}),
      person: nextEntry.person,
      date: nextEntry.date,
      source:
        changedFields.includes("clockIn") || changedFields.includes("clockOut")
          ? "manual"
          : existingEntry?.source || nextEntry.source || "manual",
      manualClockIn: changedFields.includes("clockIn")
        ? (nextAdminStatus === "absent" ? "" : sanitizeAttendanceTime(request.body?.clockIn))
        : existingEntry?.manualClockIn || "",
      manualClockOut: changedFields.includes("clockOut")
        ? (nextAdminStatus === "absent" ? "" : sanitizeAttendanceTime(request.body?.clockOut))
        : existingEntry?.manualClockOut || "",
      adminStatus: nextAdminStatus,
      adminNote: changedFields.includes("adminNote")
        ? String(request.body?.adminNote || "").trim()
        : nextEntry.adminNote || existingEntry?.adminNote || "",
      requestedClockIn: changedFields.includes("clockIn")
        ? ""
        : existingEntry?.requestedClockIn || "",
      requestedClockOut: changedFields.includes("clockOut")
        ? ""
        : existingEntry?.requestedClockOut || ""
    });

    if (existingIndex >= 0) {
      mergedEntry.id = store.attendanceEntries[existingIndex].id;
      mergedEntry.createdAt = store.attendanceEntries[existingIndex].createdAt || mergedEntry.createdAt;
      mergedEntry.employeeNote = store.attendanceEntries[existingIndex].employeeNote || mergedEntry.employeeNote;
      store.attendanceEntries[existingIndex] = mergedEntry;
    } else {
      store.attendanceEntries.unshift(mergedEntry);
    }

    if (Boolean(request.body?.notifyEmployee)) {
      notifyAttendanceAdminAction(store, usersStore.users || [], mergedEntry, request.user?.displayName || "A manager", {
        manualOverride: changedFields.includes("clockIn") || changedFields.includes("clockOut")
      });
    }

    syncAttendanceMissingNotification(store, usersStore.users || [], mergedEntry);
    const savedStore = await writeStore(store);
    broadcast("attendance-updated", { monthId: String(mergedEntry.date || "").slice(0, 7), date: mergedEntry.date });
    const payload = await getAttendancePayload(request.user, String(mergedEntry.date || "").slice(0, 7));
    response.json(payload);
  });

  app.post("/api/attendance/month-notes", async (request, response) => {
    if (!requireAttendanceAdmin(request, response)) return;
    const person = String(request.body?.person || "").trim();
    const monthId = String(request.body?.monthId || "").trim();
    const note = String(request.body?.note || "").trim();
    if (!person || !parseMonthId(monthId)) {
      response.status(400).json({ error: "A valid employee and attendance month are required." });
      return;
    }

    const store = await readStore();
    store.attendanceMonthNotes = Array.isArray(store.attendanceMonthNotes) ? store.attendanceMonthNotes : [];
    const identity = getHolidayStaffIdentityKey(person);
    const existingIndex = store.attendanceMonthNotes.findIndex(
      (entry) =>
        getHolidayStaffIdentityKey(entry.person) === identity &&
        String(entry.monthId || "") === monthId
    );

    if (note) {
      const nextNote = sanitizeAttendanceMonthNote({
        ...(existingIndex >= 0 ? store.attendanceMonthNotes[existingIndex] : {}),
        person,
        monthId,
        note,
        updatedBy: request.user?.displayName || ""
      });
      if (existingIndex >= 0) {
        nextNote.id = store.attendanceMonthNotes[existingIndex].id || nextNote.id;
        nextNote.createdAt = store.attendanceMonthNotes[existingIndex].createdAt || nextNote.createdAt;
        store.attendanceMonthNotes[existingIndex] = nextNote;
      } else {
        store.attendanceMonthNotes.unshift(nextNote);
      }
    } else if (existingIndex >= 0) {
      store.attendanceMonthNotes = store.attendanceMonthNotes.filter((_, index) => index !== existingIndex);
    }

    await writeStore(store);
    broadcast("attendance-updated", { monthId });
    const payload = await getAttendancePayload(request.user, monthId);
    response.json(payload);
  });

  app.post("/api/attendance/explanations", async (request, response) => {
    if (!requireAttendanceAccess(request, response)) return;
    const targetDate = String(request.body?.date || "").trim();
    const note = String(request.body?.employeeNote ?? request.body?.note ?? "").trim();
    const proposedClockIn = sanitizeAttendanceTime(request.body?.proposedClockIn);
    const proposedClockOut = sanitizeAttendanceTime(request.body?.proposedClockOut);
    if (!isValidIsoDate(targetDate)) {
      response.status(400).json({ error: "A valid attendance date is required." });
      return;
    }

    const person = getHolidayStaffPerson(request.user?.displayName) || request.user?.displayName || "";
    if (!person) {
      response.status(400).json({ error: "This user is not linked to an attendance record." });
      return;
    }

    const store = await readStore();
    const usersStore = await readUsersStore();
    store.attendanceEntries = Array.isArray(store.attendanceEntries) ? store.attendanceEntries : [];
    const identity = getHolidayStaffIdentityKey(person);
    const existingIndex = store.attendanceEntries.findIndex(
      (entry) =>
        getHolidayStaffIdentityKey(entry.person) === identity &&
        String(entry.date || "") === targetDate
    );

    let nextEntry = sanitizeAttendanceEntry({
      person,
      date: targetDate,
      employeeNote: note,
      requestedClockIn: proposedClockIn,
      requestedClockOut: proposedClockOut
    });

    if (existingIndex >= 0) {
      nextEntry = sanitizeAttendanceEntry({
        ...store.attendanceEntries[existingIndex],
        employeeNote: note,
        requestedClockIn: proposedClockIn || store.attendanceEntries[existingIndex]?.requestedClockIn || "",
        requestedClockOut: proposedClockOut || store.attendanceEntries[existingIndex]?.requestedClockOut || ""
      });
      store.attendanceEntries[existingIndex] = nextEntry;
    } else {
      store.attendanceEntries.unshift(nextEntry);
    }

    const adminRecipients = (usersStore.users || []).filter((user) => canEditAttendance(sanitizeUser(user)));
    const requestedBits = [
      proposedClockIn ? `In ${proposedClockIn}` : "",
      proposedClockOut ? `Out ${proposedClockOut}` : ""
    ].filter(Boolean);
    const explanationMessage = `${person} requested an attendance correction for ${formatBoardNotificationDate(targetDate)}${requestedBits.length ? ` (${requestedBits.join(", ")})` : ""}${note ? ` - ${note}` : "."}`;
    adminRecipients.forEach((user) => {
      store.notifications.unshift(
        createNotification({
          userId: user.id,
          type: "attendance-note",
          title: "Attendance note added",
          message: explanationMessage,
          link: getAttendanceLinkForUser(user, targetDate)
        })
      );
    });

    syncAttendanceMissingNotification(store, usersStore.users || [], nextEntry);
    const savedStore = await writeStore(store);
    broadcast("attendance-updated", { monthId: String(targetDate).slice(0, 7), date: targetDate });
    const payload = await getAttendancePayload(request.user, String(targetDate).slice(0, 7));
    response.json(payload);
  });

  app.post("/api/holiday-requests", async (request, response) => {
    if (!requireHolidayAccess(request, response)) return;
    const store = await readStore();
    const usersStore = await readUsersStore();
    const holidayStaffList = buildHolidayStaffList(usersStore.users || [], store.holidayAllowances || []);
    const personLabel = getHolidayStaffPersonForUser(request.user, holidayStaffList);
    if (!personLabel && !canEditHolidays(request.user)) {
      response.status(400).json({ error: "This account is not linked to a holiday calendar code." });
      return;
    }

    const nextRequest = sanitizeHolidayRequest({
      ...request.body,
      person: canEditHolidays(request.user) ? request.body?.person || personLabel : personLabel,
      requestedByUserId: request.user?.id || "",
      requestedByName: request.user?.displayName || "",
      status: "pending"
    });

    if (!holidayStaffList.some((entry) => getHolidayStaffIdentityKey(entry.person) === getHolidayStaffIdentityKey(nextRequest.person))) {
      response.status(400).json({ error: "A valid employee is required." });
      return;
    }

    if (!isValidIsoDate(nextRequest.startDate) || !isValidIsoDate(nextRequest.endDate)) {
      response.status(400).json({ error: "Valid start and end dates are required." });
      return;
    }

    if (parseIsoDate(nextRequest.startDate) > parseIsoDate(nextRequest.endDate)) {
      response.status(400).json({ error: "End date must be on or after the start date." });
      return;
    }

    const requestYearStart = getHolidayYearStartForIsoDate(nextRequest.startDate);
    const requestEndYearStart = getHolidayYearStartForIsoDate(nextRequest.endDate);
    if (!requestYearStart || requestYearStart !== requestEndYearStart) {
      response.status(400).json({ error: "Holiday requests must fit within a single holiday year." });
      return;
    }
    if (!canEditHolidays(request.user) && nextRequest.action === "book") {
      const allowanceSummary = buildHolidayAllowanceSummaries(store, requestYearStart, holidayStaffList).find(
          (entry) => getHolidayStaffIdentityKey(entry.person) === getHolidayStaffIdentityKey(nextRequest.person)
        );
      const requestedDays = calculateHolidayDays(nextRequest.startDate, nextRequest.endDate, nextRequest.duration);
      if (allowanceSummary && requestedDays > allowanceSummary.daysLeft) {
        response.status(400).json({
          error: `Only ${allowanceSummary.daysLeft} holiday days remain in ${getHolidayYearLabel(requestYearStart)}.`
        });
        return;
      }
    }

    store.holidayRequests = Array.isArray(store.holidayRequests) ? store.holidayRequests : [];
    store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
    store.holidayRequests.unshift(nextRequest);

    const recipientUsers = getHolidayNotificationRecipients(usersStore.users || [], [request.user?.id || ""]);
    const requestDateRange = formatHolidayRequestDateRange(nextRequest.startDate, nextRequest.endDate);
    recipientUsers.forEach((user) => {
      store.notifications.unshift(
        createNotification({
          userId: user.id,
          type: nextRequest.action === "cancel" ? "holiday-request" : "holiday-request",
          title: nextRequest.action === "cancel" ? "Holiday cancellation requested" : "Holiday request received",
          message: nextRequest.action === "cancel"
            ? `${nextRequest.requestedByName || nextRequest.person} requested cancellation for ${requestDateRange}${nextRequest.notes ? ` (${nextRequest.notes})` : ""}.`
            : `${nextRequest.requestedByName || nextRequest.person} requested ${requestDateRange}${nextRequest.notes ? ` (${nextRequest.notes})` : ""}.`,
          link: "/holidays"
        })
      );
    });

    const savedStore = await writeStore(store);
    const visiblePayload = await getHolidayPayload(request.user, requestYearStart);
    broadcast("board-updated", buildBoardRowsFromStore(savedStore));
    response.json(visiblePayload);
  });

  app.patch("/api/holiday-requests/:id", async (request, response) => {
    if (!requireHolidayAdmin(request, response)) return;
    const status = String(request.body?.status || "").trim().toLowerCase();
    if (!["approved", "rejected"].includes(status)) {
      response.status(400).json({ error: "Status must be approved or rejected." });
      return;
    }

    const store = await readStore();
    store.holidayRequests = Array.isArray(store.holidayRequests) ? store.holidayRequests : [];
    store.notifications = Array.isArray(store.notifications) ? store.notifications : [];
    const requestIndex = store.holidayRequests.findIndex((item) => String(item.id || "") === String(request.params.id || ""));
    if (requestIndex === -1) {
      response.status(404).json({ error: "Holiday request not found." });
      return;
    }

    const holidayRequest = {
      ...store.holidayRequests[requestIndex],
      status,
      reviewedAt: new Date().toISOString(),
      reviewedBy: request.user?.displayName || "",
      updatedAt: new Date().toISOString()
    };
    store.holidayRequests[requestIndex] = holidayRequest;

    if (status === "approved" && holidayRequest.action !== "cancel") {
      const requestDates = enumerateIsoDates(holidayRequest.startDate, holidayRequest.endDate).filter(isWeekdayIsoDate);
      for (const date of requestDates) {
        const holidayEntry = sanitizeStaffHoliday({
          id: makeId(),
          date,
          person: holidayRequest.person,
          duration: holidayRequest.duration
        });

          const existingIndex = store.holidays.findIndex(
            (entry) =>
              String(entry.date || "") === date &&
              getHolidayType(entry) !== "birthday" &&
              getHolidayStaffIdentityKey(entry.person) === getHolidayStaffIdentityKey(holidayRequest.person)
          );

        if (existingIndex >= 0) {
          holidayEntry.id = store.holidays[existingIndex].id;
          holidayEntry.createdAt = store.holidays[existingIndex].createdAt || holidayEntry.createdAt;
          store.holidays[existingIndex] = holidayEntry;
        } else {
          store.holidays.unshift(holidayEntry);
        }
      }
    }

    if (status === "approved" && holidayRequest.action === "cancel") {
      const requestDates = enumerateIsoDates(holidayRequest.startDate, holidayRequest.endDate).filter(isWeekdayIsoDate);
      store.holidays = (store.holidays || []).filter((entry) => {
        if (getHolidayType(entry) === "birthday") return true;
        const samePerson = getHolidayStaffIdentityKey(entry.person) === getHolidayStaffIdentityKey(holidayRequest.person);
        const sameDate = requestDates.includes(String(entry.date || ""));
        return !(samePerson && sameDate);
      });

      if (holidayRequest.targetRequestId) {
        store.holidayRequests = store.holidayRequests.filter(
          (entry, index) =>
            index === requestIndex ||
            String(entry.id || "") !== String(holidayRequest.targetRequestId || "")
        );
      }
    }

    if (holidayRequest.requestedByUserId) {
      const requestDateRange = formatHolidayRequestDateRange(holidayRequest.startDate, holidayRequest.endDate);
      store.notifications.unshift(
        createNotification({
          userId: holidayRequest.requestedByUserId,
          type: status === "approved" ? "holiday-approved" : "holiday-declined",
          title:
            holidayRequest.action === "cancel"
              ? status === "approved"
                ? "Holiday cancellation approved"
                : "Holiday cancellation declined"
              : status === "approved"
                ? "Holiday approved"
                : "Holiday declined",
          message:
            holidayRequest.action === "cancel"
              ? `${requestDateRange} cancellation for ${holidayRequest.person} was ${status} by ${request.user?.displayName || "admin"}.`
              : `${requestDateRange} for ${holidayRequest.person} was ${status} by ${request.user?.displayName || "admin"}.`,
          link: "/holidays"
        })
      );
    }

    const savedStore = await writeStore(store);
    const payloadYearStart = getHolidayYearStartForIsoDate(holidayRequest.startDate) || getCurrentHolidayYearStart();
    const visiblePayload = await getHolidayPayload(request.user, payloadYearStart);
    broadcast("board-updated", buildBoardRowsFromStore(savedStore));
    response.json(visiblePayload);
  });

  app.delete("/api/holiday-requests/:id", async (request, response) => {
    if (!requireHolidayAccess(request, response)) return;

    const store = await readStore();
    store.holidayRequests = Array.isArray(store.holidayRequests) ? store.holidayRequests : [];
    const requestIndex = store.holidayRequests.findIndex((item) => String(item.id || "") === String(request.params.id || ""));
    if (requestIndex === -1) {
      response.status(404).json({ error: "Holiday request not found." });
      return;
    }

    const holidayRequest = store.holidayRequests[requestIndex];
    const ownsRequest = String(holidayRequest.requestedByUserId || "") === String(request.user?.id || "");
    if (!canEditHolidays(request.user) && !ownsRequest) {
      response.status(403).json({ error: "You can only cancel your own holiday requests." });
      return;
    }

    if (String(holidayRequest.status || "").toLowerCase() === "approved") {
      const requestDates = enumerateIsoDates(holidayRequest.startDate, holidayRequest.endDate).filter(isWeekdayIsoDate);
      store.holidays = (store.holidays || []).filter((entry) => {
        if (getHolidayType(entry) === "birthday") return true;
        const samePerson = getHolidayStaffIdentityKey(entry.person) === getHolidayStaffIdentityKey(holidayRequest.person);
        const sameDate = requestDates.includes(String(entry.date || ""));
        return !(samePerson && sameDate);
      });
    }

    store.holidayRequests.splice(requestIndex, 1);
    const savedStore = await writeStore(store);
    const payloadYearStart = getHolidayYearStartForIsoDate(holidayRequest.startDate) || getCurrentHolidayYearStart();
    const visiblePayload = await getHolidayPayload(request.user, payloadYearStart);
    broadcast("board-updated", buildBoardRowsFromStore(savedStore));
    response.json(visiblePayload);
  });

  app.post("/api/holiday-allowances", async (request, response) => {
    if (!requireHolidayAdmin(request, response)) return;

    const nextAllowance = sanitizeHolidayAllowance(request.body || {});
    const usersStore = await readUsersStore();
    const holidayStaffList = buildHolidayStaffList(usersStore.users || [], []);
    if (!holidayStaffList.some((entry) => getHolidayStaffIdentityKey(entry.person) === getHolidayStaffIdentityKey(nextAllowance.person))) {
      response.status(400).json({ error: "A valid employee is required." });
      return;
    }

    const store = await readStore();
    store.holidayAllowances = Array.isArray(store.holidayAllowances) ? store.holidayAllowances : [];
    const existingIndex = store.holidayAllowances.findIndex(
      (entry) =>
        Number(entry.yearStart || 0) === Number(nextAllowance.yearStart || 0) &&
        String(entry.person || "").trim().toLowerCase() === String(nextAllowance.person || "").trim().toLowerCase()
    );

    if (existingIndex >= 0) {
      nextAllowance.id = store.holidayAllowances[existingIndex].id;
      nextAllowance.createdAt = store.holidayAllowances[existingIndex].createdAt || nextAllowance.createdAt;
      store.holidayAllowances[existingIndex] = nextAllowance;
    } else {
      store.holidayAllowances.unshift(nextAllowance);
    }

    await writeStore(store);
    const payload = await getHolidayPayload(request.user, nextAllowance.yearStart);
    response.json(payload);
  });

  app.post("/api/holiday-events", async (request, response) => {
    if (!requireHolidayAdmin(request, response)) return;

    const nextEvent = sanitizeHolidayEvent(request.body || {});
    if (!nextEvent.title || !isValidIsoDate(nextEvent.date)) {
      response.status(400).json({ error: "A valid date and event title are required." });
      return;
    }

    const store = await readStore();
    store.holidayEvents = Array.isArray(store.holidayEvents) ? store.holidayEvents : [];
    const existingIndex = store.holidayEvents.findIndex((entry) => String(entry.id || "") === String(nextEvent.id || ""));

    if (existingIndex >= 0) {
      nextEvent.createdAt = store.holidayEvents[existingIndex].createdAt || nextEvent.createdAt;
      store.holidayEvents[existingIndex] = nextEvent;
    } else {
      store.holidayEvents.unshift(nextEvent);
    }

    await writeStore(store);
    const payload = await getHolidayPayload(request.user, getHolidayYearStartForIsoDate(nextEvent.date) || getCurrentHolidayYearStart());
    response.json(payload);
  });

  app.delete("/api/holiday-events/:id", async (request, response) => {
    if (!requireHolidayAdmin(request, response)) return;
    const store = await readStore();
    store.holidayEvents = (store.holidayEvents || []).filter((entry) => String(entry.id || "") !== String(request.params.id || ""));
    await writeStore(store);
    const payload = await getHolidayPayload(request.user, Number(request.query.yearStart || getCurrentHolidayYearStart()));
    response.json(payload);
  });

  app.post("/api/holidays", async (request, response) => {
      if (!requireBoardAdmin(request, response)) return;
      const nextHoliday = sanitizeStaffHoliday(request.body || {});
    if (!nextHoliday.person || !isValidIsoDate(nextHoliday.date)) {
      response.status(400).json({ error: "A valid date and person are required." });
      return;
    }

      const store = await readStore();
      const nextIdentity = getHolidayStaffIdentityKey(nextHoliday.person);
      const matchingIndexes = store.holidays.reduce((indexes, item, index) => {
        if (item.id === nextHoliday.id) {
          indexes.push(index);
        return indexes;
      }

        if (
          getHolidayType(item) !== "birthday" &&
          getHolidayType(nextHoliday) !== "birthday" &&
          String(item.date || "") === String(nextHoliday.date || "") &&
          getHolidayStaffIdentityKey(item.person) === nextIdentity
        ) {
          indexes.push(index);
        }

      return indexes;
    }, []);

    if (matchingIndexes.length > 0) {
      const canonicalIndex = matchingIndexes[0];
      const canonicalEntry = store.holidays[canonicalIndex];
      nextHoliday.createdAt = canonicalEntry.createdAt || nextHoliday.createdAt;
      nextHoliday.id = canonicalEntry.id || nextHoliday.id;
      store.holidays = store.holidays.filter((_, index) => !matchingIndexes.includes(index));
      store.holidays.unshift(nextHoliday);
    } else {
      store.holidays.unshift(nextHoliday);
    }

    const savedStore = await writeStore(store);
    const payload = {
      jobs: savedStore.jobs,
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

    app.delete("/api/holidays/:id", async (request, response) => {
      if (!requireBoardAdmin(request, response)) return;
      const store = await readStore();
      const deleteDate = String(request.query?.date || "").trim();
      const deletePerson = String(request.query?.person || "").trim();
      const deleteIdentity = deletePerson ? getHolidayStaffIdentityKey(deletePerson) : "";
      store.holidays = store.holidays.filter((item) => {
        if (item.id === request.params.id) return false;
        if (
          deleteDate &&
          deleteIdentity &&
          getHolidayType(item) !== "birthday" &&
          String(item.date || "") === deleteDate &&
          getHolidayStaffIdentityKey(item.person) === deleteIdentity
        ) {
          return false;
        }
        return true;
      });
      const savedStore = await writeStore(store);
    const payload = {
      jobs: savedStore.jobs,
      holidays: savedStore.holidays,
      board: buildBoardRowsFromStore(savedStore)
    };
    broadcast("board-updated", payload.board);
    response.json(payload);
  });

  app.get("/api/events", (request, response) => {
    response.writeHead(200, {
      "Content-Type": "text/event-stream",
      "Cache-Control": "no-cache, no-transform",
      Connection: "keep-alive"
    });

    response.write(`event: ready\ndata: ${JSON.stringify({ ok: true })}\n\n`);
    streamClients.add(response);

    const keepAlive = setInterval(() => {
      response.write(`event: ping\ndata: ${Date.now()}\n\n`);
    }, 15000);

    request.on("close", () => {
      clearInterval(keepAlive);
      streamClients.delete(response);
    });
  });

  app.use("/api", (request, response) => {
    response.status(404).json({ error: "API route not found. The latest server deployment may still be starting." });
  });

  if (fs.existsSync(DIST_DIR)) {
    app.use(express.static(DIST_DIR, {
      setHeaders(response, filePath) {
        if (filePath.endsWith("index.html")) {
          response.setHeader("Cache-Control", "no-cache, no-store, must-revalidate");
        } else if (filePath.includes(`${path.sep}assets${path.sep}`)) {
          response.setHeader("Cache-Control", "public, max-age=31536000, immutable");
        }
      }
    }));
    app.get("*", (request, response) => {
      response.setHeader("Cache-Control", "no-cache, no-store, must-revalidate");
      response.sendFile(path.join(DIST_DIR, "index.html"));
    });
  } else {
    app.get("*", (request, response) => {
      const requestHost = String(request.headers.host || `localhost:${PORT}`).split(":")[0];
      response.redirect(`http://${requestHost}:${DEV_FRONTEND_PORT}${request.originalUrl}`);
    });
  }

  return app;
}

async function startServer() {
  const app = createServer();
  ensureSocialPostQueueWorker();
  await compactHistoricalInstallData();
  const historicalMaintenanceInterval = setInterval(() => {
    compactHistoricalInstallData().catch((error) => {
      console.error("Could not compact historical Installation Board data.", error);
    });
  }, 6 * 60 * 60 * 1000);
  if (typeof historicalMaintenanceInterval.unref === "function") historicalMaintenanceInterval.unref();
  return new Promise((resolve) => {
    const server = app.listen(PORT, HOST, () => {
      console.log(`Installation board server running on http://${HOST}:${PORT}`);
      console.log(`Installation board data file: ${getDataFile()}`);
      warmCoreBridgeMonthlyInvoiceCache();
      const wipRefreshTimer = setTimeout(() => refreshCoreBridgeWipSnapshot(), 30000);
      if (typeof wipRefreshTimer.unref === "function") wipRefreshTimer.unref();
      const wipRefreshInterval = setInterval(() => refreshCoreBridgeWipSnapshot(), 5 * 60 * 1000);
      if (typeof wipRefreshInterval.unref === "function") wipRefreshInterval.unref();
      resolve(server);
    });
  });
}

if (require.main === module) {
  startServer().catch((error) => {
    console.error(error);
    process.exit(1);
  });
}

module.exports = {
  COREBRIDGE_INVOICED_STATUS_IDS,
  buildBoardRows,
  compactHistoricalInstallJob,
  createServer,
  findCoreBridgeInvoiceRecordDate,
  findCoreBridgeInvoicedDate,
  getCoreBridgeInvoicePreTaxTotal,
  getHistoricalInstallCutoffIso,
  getCoreBridgeWipStatusFromId,
  getUkBankHolidays,
  isCoreBridgeWipStatus,
  normalizeCoreBridgeWipOrder,
  normalizeCoreBridgeOrder,
  pickCoreBridgeOrderStatusResponse,
  pickCoreBridgeOrderStatusId,
  pickCoreBridgeWipStatus,
  startServer
};
