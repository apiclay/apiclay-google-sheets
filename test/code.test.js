"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const CODE_PATH = path.join(__dirname, "..", "Code.gs");
const MANIFEST_PATH = path.join(__dirname, "..", "appsscript.json");
const SIDEBAR_PATH = path.join(__dirname, "..", "Sidebar.html");

function createGasHarness({ fetchHandler, sheetMatrix, activeRangeRows, spreadsheetId, sheetName } = {}) {
  const userPropsStore = new Map();
  const userCacheStore = new Map();
  const writtenValues = [];
  const fetchCalls = [];
  let activeSpreadsheetId = spreadsheetId || "1AbCdEfGhIjKlMnOpQrStUvWxYz";
  let activeSheetName = sheetName || "Leads";
  let onSleep = null;

  const matrix = sheetMatrix || [
    ["query", "output"],
    ["coffee", ""],
    ["", ""],
    ["tea", ""],
  ];

  const sheetMock = {
    getName: () => activeSheetName,
    getLastColumn: () => matrix[0].length,
    getLastRow: () => matrix.length,
    getActiveRange: () => ({
      getRow: () => 2,
      getColumn: () => 1,
      getNumRows: () => activeRangeRows || matrix.length - 1,
    }),
    getRange: (row, col, numRows, numCols) => ({
      getValues: () => {
        const out = [];
        for (let r = 0; r < numRows; r++) {
          const line = [];
          for (let c = 0; c < numCols; c++) {
            const mRow = matrix[row - 1 + r] || [];
            line.push(mRow[col - 1 + c] !== undefined ? mRow[col - 1 + c] : "");
          }
          out.push(line);
        }
        return out;
      },
      setValues: (vals) => {
        writtenValues.push({ row, col, numRows, numCols, values: JSON.parse(JSON.stringify(vals)) });
      },
    }),
  };

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Object,
    Array,
    String,
    Number,
    Boolean,
    RegExp,
    Error,
    parseInt,
    isNaN,
    encodeURIComponent,
    decodeURIComponent,
    module: { exports: {} },
    PropertiesService: {
      getUserProperties: () => ({
        getProperty: (k) => (userPropsStore.has(k) ? userPropsStore.get(k) : null),
        setProperty: (k, v) => userPropsStore.set(k, String(v)),
        deleteProperty: (k) => userPropsStore.delete(k),
      }),
    },
    CacheService: {
      getUserCache: () => ({
        get: (k) => (userCacheStore.has(k) ? userCacheStore.get(k) : null),
        put: (k, v) => userCacheStore.set(k, String(v)),
        remove: (k) => userCacheStore.delete(k),
      }),
    },
    LockService: {
      getUserLock: () => ({ tryLock: () => true, releaseLock: () => {} }),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: "SHA_256" },
      sleep: (ms) => { if (onSleep) onSleep(ms); },
      computeDigest: (_alg, str) => {
        const crypto = require("node:crypto");
        return Array.from(crypto.createHash("sha256").update(str).digest());
      },
    },
    UrlFetchApp: {
      fetch: (url, opts) => {
        fetchCalls.push({ url, opts });
        if (!fetchHandler) {
          throw new Error("Unexpected UrlFetchApp.fetch call: " + url);
        }
        const res = fetchHandler(url, opts || {});
        return {
          getResponseCode: () => res.status,
          getHeaders: () => res.headers || {},
          getContent: () => Buffer.from(typeof res.body === "string" ? res.body : JSON.stringify(res.body || "")),
          getContentText: () => (typeof res.body === "string" ? res.body : JSON.stringify(res.body)),
        };
      },
    },
    CardService: {
      newCardBuilder: () => {
        const card = { header: null, sections: [] };
        const builder = {
          setHeader: (h) => { card.header = h; return builder; },
          addSection: (s) => { card.sections.push(s); return builder; },
          build: () => card,
        };
        return builder;
      },
      newCardHeader: () => ({ setTitle: (t) => ({ title: t }) }),
      newCardSection: () => {
        const widgets = [];
        const section = { addWidget: (w) => { widgets.push(w); return section; }, widgets };
        return section;
      },
      newTextParagraph: () => ({ setText: (t) => ({ text: t }) }),
      newTextButton: () => {
        const btn = {};
        btn.setText = (t) => { btn.text = t; return btn; };
        btn.setOpenLink = (l) => { btn.link = l; return btn; };
        return btn;
      },
      newOpenLink: () => ({ setUrl: (u) => ({ url: u }) }),
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getId: () => activeSpreadsheetId,
        getName: () => "Q4 Sales Leads",
        getActiveSheet: () => sheetMock,
        getSheetByName: (name) => (name === activeSheetName ? sheetMock : null),
      }),
      getActiveSheet: () => sheetMock,
      getUi: () => ({ alert: () => {}, showSidebar: () => {}, createAddonMenu: () => ({ addItem() { return this; }, addSeparator() { return this; }, addToUi() {} }) }),
    },
  };

  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(CODE_PATH, "utf8"), sandbox, { filename: "Code.gs" });

  return {
    api: sandbox.module.exports,
    fetchCalls,
    writtenValues,
    userPropsStore,
    userCacheStore,
    setActiveSpreadsheetId: (id) => { activeSpreadsheetId = id; },
    setActiveSheetName: (name) => { activeSheetName = name; },
    setOnSleep: (fn) => { onSleep = fn; },
  };
}

test("appsscript.json declares minimal OAuth scopes, valid logo.png URL, whitelist, and LICENSE/PRIVACY exist", () => {
  const manifest = JSON.parse(fs.readFileSync(MANIFEST_PATH, "utf8"));
  assert.deepEqual(manifest.oauthScopes, [
    "https://www.googleapis.com/auth/script.external_request",
    "https://www.googleapis.com/auth/spreadsheets.currentonly",
    "https://www.googleapis.com/auth/script.container.ui",
  ]);
  assert.deepEqual(manifest.urlFetchWhitelist, ["https://api.apiclay.com/"]);
  assert.equal(manifest.runtimeVersion, "V8");
  assert.equal(manifest.addOns.common.homepageTrigger.runFunction, "buildHomepage");
  assert.equal(manifest.addOns.common.logoUrl, "https://apiclay.com/static/assets/images/logo.png");
  assert.ok(fs.existsSync(path.join(__dirname, "..", "LICENSE")));
  assert.ok(fs.existsSync(path.join(__dirname, "..", "PRIVACY.md")));
});

test("buildHomepage builds CardService card without exposing raw API keys", () => {
  const { api } = createGasHarness();
  api.saveApiKey("apiclay_secret_test_key_9999");
  const card = api.buildHomepage();
  assert.equal(card.header.title, "ApiClay for Google Sheets");
  const serialized = JSON.stringify(card);
  assert.ok(!serialized.includes("apiclay_secret_test_key_9999"));
  assert.ok(serialized.includes("apiclay_...9999"));
});

test("Sidebar.html contains no unsafe innerHTML or eval sinks", () => {
  const html = fs.readFileSync(SIDEBAR_PATH, "utf8");
  assert.ok(!/\.innerHTML\b/i.test(html), "Sidebar.html must not use innerHTML");
  assert.ok(!/\.outerHTML\b/i.test(html), "Sidebar.html must not use outerHTML");
  assert.ok(!/\bdocument\.write\b/i.test(html), "Sidebar.html must not use document.write");
  assert.ok(!/\beval\s*\(/i.test(html), "Sidebar.html must not use eval()");
});

test("saveApiKey masks secret and never exposes raw key via getApiKeyStatus", () => {
  const { api } = createGasHarness();
  const status = api.saveApiKey("apiclay_live_test_1234567890abcd");
  assert.equal(status.configured, true);
  assert.equal(status.maskedKey, "apiclay_...abcd");
  assert.ok(!JSON.stringify(status).includes("1234567890"));
});

test("APICLAY calls gateway with Bearer header, query params, fieldPath extraction, and caches hits", () => {
  const { api, fetchCalls } = createGasHarness({
    fetchHandler: (url, opts) => {
      assert.equal(opts.headers.Authorization, "Bearer apiclay_test_key_9999");
      assert.equal(url, "https://api.apiclay.com/v1/api/weatherco/forecast?city=Tokyo&days=3");
      return {
        status: 200,
        body: { data: { items: [{ temp_c: 22.5 }] } },
      };
    },
  });

  api.saveApiKey("apiclay_test_key_9999");
  const first = api.APICLAY("weatherco/forecast", '{"days":3,"city":"Tokyo"}', "data.items[0].temp_c");
  const second = api.APICLAY("weatherco/forecast", '{"city":"Tokyo","days":3}', "data.items[0].temp_c");
  assert.equal(first, 22.5);
  assert.equal(second, 22.5);
  assert.equal(fetchCalls.length, 1);

  api.clearApiClayCache();
  const third = api.APICLAY("weatherco/forecast", '{"city":"Tokyo","days":3}', "data.items[0].temp_c");
  assert.equal(third, 22.5);
  assert.equal(fetchCalls.length, 2);
});

test("APICLAY rejects traversal routes, reserved __ segments, and prototype-pollution fieldPaths", () => {
  const { api } = createGasHarness();
  api.saveApiKey("apiclay_test_key_9999");
  assert.throws(() => api.normalizeApiClayRoute("../admin/secret"), /traversal|\.\./i);
  assert.throws(() => api.normalizeApiClayRoute("vendor/__internal"), /reserved/i);
  assert.throws(() => api.normalizeApiClayRoute("vendor/path?foo=bar"), /query|paramsJson|\?/i);
  assert.throws(() => api.extractFieldPath({ a: 1 }, "__proto__.polluted"), /Disallowed fieldPath/i);
});

test("APICLAY_EXTRACT calls /v1/api/apiclay/extract with exact query & headers", () => {
  const { api, fetchCalls } = createGasHarness({
    fetchHandler: (url, opts) => {
      assert.equal(url, "https://api.apiclay.com/v1/api/apiclay/extract?url=https%3A%2F%2Fexample.com%2Fdocs");
      assert.equal(opts.headers.Authorization, "Bearer apiclay_test_key_9999");
      assert.equal(opts.headers["X-ApiClay-Html"], "markdown");
      assert.equal(opts.headers["X-ApiClay-Render"], "auto");
      assert.deepEqual(JSON.parse(opts.headers["X-Proxy-Config"]), {
        apiclay: "residential",
        country: "US",
        cap_bytes: 2000000,
      });
      return { status: 200, body: "# Example Docs\nHello world" };
    },
  });

  api.saveApiKey("apiclay_test_key_9999");
  const out = api.APICLAY_EXTRACT("https://example.com/docs", "markdown");
  assert.equal(out, "# Example Docs\nHello world");
  assert.equal(fetchCalls.length, 1);
});

test("APICLAY_SEARCH and APICLAY_DESCRIBE use REST /v1/catalog/* and read r.name", () => {
  const { api, fetchCalls } = createGasHarness({
    fetchHandler: (url, opts) => {
      assert.equal(opts.headers.Authorization, "Bearer apiclay_test_key_9999");
      if (url.startsWith("https://api.apiclay.com/v1/catalog/search")) {
        assert.ok(url.includes("limit=5"));
        assert.ok(url.includes("q=recipes"));
        return {
          status: 200,
          body: {
            results: [
              {
                vendor: "foodrecipe",
                title: "Food Recipe API",
                category: "Food",
                datasource_type: "custom_http_api",
                pricing: { credits_per_call: 0.001 },
                route_count: 4,
              },
            ],
          },
        };
      }
      assert.equal(url, "https://api.apiclay.com/v1/catalog/foodrecipe");
      return {
        status: 200,
        body: {
          vendor: "foodrecipe",
          datasource_type: "custom_http_api",
          pricing: { credits_per_call: 0.001 },
          routes: [{ method: "POST", path: "/food/recipe", kind: "custom_http_api", name: "Search Recipes" }],
        },
      };
    },
  });

  api.saveApiKey("apiclay_test_key_9999");
  const table = JSON.parse(JSON.stringify(api.APICLAY_SEARCH("recipes", 5)));
  assert.deepEqual(table, [
    ["Vendor", "Title", "Category", "Datasource", "Credits/Call", "Routes"],
    ["foodrecipe", "Food Recipe API", "Food", "custom_http_api", 0.001, 4],
  ]);

  const descTable = JSON.parse(JSON.stringify(api.APICLAY_DESCRIBE("foodrecipe")));
  assert.deepEqual(descTable, [
    ["Method", "Path", "Kind", "Name", "Credits/Call"],
    ["POST", "/food/recipe", "custom_http_api", "Search Recipes", 0.001],
  ]);
  assert.equal(fetchCalls.length, 2);
});

test("Account status (=APICLAY_BALANCE), pricing catalog, and Monitors /v1/ REST endpoints work", () => {
  const seen = [];
  const { api } = createGasHarness({
    fetchHandler: (url, opts) => {
      seen.push({ method: opts.method, url });
      if (url.startsWith("https://api.apiclay.com/v1/account/status")) {
        return { status: 200, body: { balance: 12.5, totals: { net_spent_30d: 1.25 } } };
      }
      if (url === "https://api.apiclay.com/v1/pricing/catalog") {
        return { status: 200, body: { available: true, browser_render_fee: 0.005, options: [{ type: "residential", country: "US", price_per_gb: 2.5 }] } };
      }
      if (url === "https://api.apiclay.com/v1/monitors" && opts.method === "post") {
        return { status: 201, body: { monitor_id: "mon12345", monitor: { name: "Price Watch", active: true } } };
      }
      if (url === "https://api.apiclay.com/v1/monitors" && opts.method === "get") {
        return { status: 200, body: { monitors: [{ monitor_id: "mon12345", name: "Price Watch", active: true }] } };
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon12345/run") {
        return { status: 200, body: { ok: true, changed: false } };
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon12345/deliveries") {
        return { status: 200, body: { deliveries: [] } };
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon12345" && opts.method === "delete") {
        return { status: 204, body: "" };
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  api.saveApiKey("apiclay_test_key_9999");
  assert.equal(api.APICLAY_BALANCE(), 12.5);
  const pricing = api.getApiClayPricingCatalog();
  assert.equal(pricing.browser_render_fee, 0.005);
  const created = api.createApiClayMonitor({ name: "Price Watch", target: { vendor: "shopapi", path: "/price", method: "GET" }, schedule: { interval_seconds: 3600 }, webhook: { url: "https://example.com/hook", secret: "whsec_placeholder_1234" } });
  assert.equal(created.monitor_id, "mon12345");
  assert.equal(api.listApiClayMonitors().monitors.length, 1);
  assert.equal(api.runApiClayMonitor("mon12345").ok, true);
  assert.deepEqual(JSON.parse(JSON.stringify(api.getApiClayMonitorDeliveries("mon12345").deliveries)), []);
  api.deleteApiClayMonitor("mon12345");
  assert.throws(() => api.deleteApiClayMonitor("../bad"), /disallowed URL path/i);
  assert.equal(seen.length, 7);
});

test("Client Apps MCP helpers, apiclay_call_api, and =APICLAY_CLIENT_APPS list vs detail match schemas", () => {
  const seenTools = [];
  const { api } = createGasHarness({
    fetchHandler: (url, opts) => {
      assert.equal(url, "https://api.apiclay.com/v1/mcp");
      assert.equal(opts.headers["MCP-Protocol-Version"], "2025-06-18");
      const rpc = JSON.parse(opts.payload);
      seenTools.push(rpc.params.name);
      if (rpc.params.name === "apiclay_client_apps_list") {
        if (rpc.params.arguments.app_id) {
          return {
            status: 200,
            body: {
              jsonrpc: "2.0",
              id: 1,
              result: {
                structuredContent: {
                  app: { app_id: "app_web123", name: "Storefront", platform: "web", paused: false, routes: [{ vendor: "foodrecipe", method: "GET", path: "/search" }], web_origins: ["https://shop.example.com"] },
                  today: { calls: 12, errors: 0 },
                  credits_left: 5.5,
                },
              },
            },
          };
        }
        return {
          status: 200,
          body: {
            jsonrpc: "2.0",
            id: 1,
            result: {
              structuredContent: {
                apps: [{ app_id: "app_web123", name: "Storefront", platform: "web", paused: false, web_origins: ["https://shop.example.com"], local_calls_per_hour: 300, spend_alert_credits_per_day: 1 }],
              },
            },
          },
        };
      }
      if (rpc.params.name === "apiclay_client_app_create") {
        return { status: 200, body: { jsonrpc: "2.0", id: 1, result: { structuredContent: { app_id: "app_new_01" } } } };
      }
      if (rpc.params.name === "apiclay_client_app_add" || rpc.params.name === "apiclay_client_app_update") {
        return { status: 200, body: { jsonrpc: "2.0", id: 1, result: { structuredContent: { app: { app_id: "app_web123", paused: true } } } } };
      }
      if (rpc.params.name === "apiclay_client_app_call" || rpc.params.name === "apiclay_call_api") {
        return { status: 200, body: { jsonrpc: "2.0", id: 1, result: { structuredContent: { status: 200, body: { ok: true } } } } };
      }
      throw new Error("Unexpected tool: " + rpc.params.name);
    },
  });

  api.saveApiKey("apiclay_test_key_9999");
  const listTable = JSON.parse(JSON.stringify(api.APICLAY_CLIENT_APPS()));
  assert.deepEqual(listTable[0], ["App ID", "Name", "Platform", "Paused", "Web Origins", "Local Cap/hr", "Spend Alert/day"]);
  assert.equal(listTable[1][0], "app_web123");

  const detailTable = JSON.parse(JSON.stringify(api.APICLAY_CLIENT_APPS("app_web123")));
  assert.equal(detailTable[0][4], "Routes");
  assert.equal(detailTable[1][4], 1);

  const created = api.createApiClayClientApp({
    requestId: "gs_test_req_01",
    name: "Storefront",
    platform: "web",
    routes: [{ vendor: "foodrecipe", method: "GET", path: "/search" }],
    webOrigins: ["https://shop.example.com"],
  });
  assert.equal(created.app_id, "app_new_01");
  api.addApiClayClientAppRoutes({ appId: "app_web123", webOrigins: ["https://www.example.com"] });
  api.updateApiClayClientApp({ appId: "app_web123", paused: true, localCallsPerHour: 150 });
  assert.equal(api.callAsApiClayClientApp({ appId: "app_web123", vendor: "foodrecipe", path: "/search", query: { q: "paneer" } }).status, 200);
  assert.equal(api.callApiClayViaMcp({ vendor: "foodrecipe", path: "/search", query: { q: "coffee" } }).status, 200);

  assert.throws(() => api.callApiClayViaMcp({ vendor: "foodrecipe", path: "/search", headers: { Authorization: "Bearer x" } }), /cannot be forwarded/i);
  assert.throws(() => api.listApiClayClientApps("apiclay_secret_must_not_be_app_id"), /secret apiclay_\* API key/i);
  assert.throws(() => api.updateApiClayClientApp({ appId: "app_web123", localCallsPerHour: true }), /non-negative integer/i);
  assert.deepEqual(seenTools, [
    "apiclay_client_apps_list",
    "apiclay_client_apps_list",
    "apiclay_client_app_create",
    "apiclay_client_app_add",
    "apiclay_client_app_update",
    "apiclay_client_app_call",
    "apiclay_call_api",
  ]);
});

test("Forward-compatibility: future server enums/caps pass through to UrlFetchApp and server 400/403 errors propagate", () => {
  const seen = [];
  const { api } = createGasHarness({
    fetchHandler: (url, opts) => {
      seen.push({ method: opts.method, url, headers: opts.headers, body: opts.payload ? JSON.parse(opts.payload) : null });
      if (url.includes("/v1/websets/wsFuture/rejectme")) {
        return { status: 400, body: { error: "Unknown webset action 'rejectme'" } };
      }
      if (url.startsWith("https://api.apiclay.com/v1/catalog/search")) {
        return { status: 200, body: { results: [] } };
      }
      if (url.startsWith("https://api.apiclay.com/v1/api/apiclay/extract")) {
        return { status: 200, body: "extracted" };
      }
      if (url === "https://api.apiclay.com/v1/mcp") {
        return { status: 200, body: { jsonrpc: "2.0", id: 1, result: { structuredContent: { ok: true, app_id: "app_future_01" } } } };
      }
      return { status: 200, body: { ok: true } };
    },
  });

  api.saveApiKey("apiclay_test_key_9999");
  api.saveProxyConfig('{"apiclay":"satellite","country":"JP","cap_bytes":5000000}');
  assert.deepEqual(JSON.parse(JSON.stringify(api.toWebsetProxyConfig('{"apiclay":"satellite","country":"JP","cap_bytes":5000000}'))), {
    visibility: "apiclay",
    type: "satellite",
    country: "JP",
    cap_bytes: 5000000,
  });

  // Future extract format & render mode + future proxy pool pass through
  assert.equal(api.APICLAY_EXTRACT("https://example.com/future", "pdf_tables"), "extracted");
  assert.equal(seen[0].headers["X-ApiClay-Html"], "pdf_tables");
  assert.deepEqual(JSON.parse(seen[0].headers["X-Proxy-Config"]), { apiclay: "satellite", country: "JP", cap_bytes: 5000000 });

  // Future datasource type and limit > 50 pass through
  api.searchApiClayCatalog("analytics", 100, "", "clickhouse");
  assert.ok(seen[1].url.includes("limit=100"));
  assert.ok(seen[1].url.includes("datasource_type=clickhouse"));

  // Future Client App platform, dotted vendor, >10000 cap pass through; blank optional numeric omitted (not 0)
  api.createApiClayClientApp({
    name: "Desktop App",
    platform: "desktop",
    routes: [{ vendor: "acme.analytics", method: "GET", path: "/metrics" }],
  });
  assert.equal(seen[2].body.params.arguments.platform, "desktop");
  assert.equal(seen[2].body.params.arguments.routes[0].vendor, "acme.analytics");

  api.updateApiClayClientApp({ appId: "app_future_01", paused: false, localCallsPerHour: "", spendAlertCreditsPerDay: null });
  assert.equal(seen[3].body.params.arguments.local_calls_per_hour, undefined);
  assert.equal(seen[3].body.params.arguments.spend_alert_credits_per_day, undefined);

  api.updateApiClayClientApp({ appId: "app_future_01", localCallsPerHour: 25000 });
  assert.equal(seen[4].body.params.arguments.local_calls_per_hour, 25000);

  // Future webset action passes through and propagates server 400 cleanly
  assert.throws(() => api.controlApiClayWebset("wsFuture", "rejectme"), /Unknown webset action 'rejectme'/);

  // CRLF header injection still blocked
  assert.throws(() => api.APICLAY_EXTRACT("https://example.com", "markdown\r\nX-Evil: 1"), /control characters/i);
});

test("enrichSelectedRange uses native /v1/websets (create, poll, paginated rows, pause/resume/cancel, export.csv)", () => {
  let pollCount = 0;
  const calls = [];
  const { api, writtenValues } = createGasHarness({
    fetchHandler: (url, opts) => {
      calls.push({ method: opts.method, url, body: opts.payload ? JSON.parse(opts.payload) : null });
      if (url === "https://api.apiclay.com/v1/websets" && opts.method === "post") {
        const body = JSON.parse(opts.payload);
        assert.equal(body.kind, "route");
        assert.equal(body.rows.length, 2);
        assert.deepEqual(body.target, { vendor: "enrichment", path: "/item", method: "GET" });
        assert.deepEqual(body.mapping, [{ column: "input", target: "query", name: "q" }]);
        return { status: 201, body: { webset_id: "ws001abc", webset: { webset_id: "ws001abc", status: "running" } } };
      }
      if (url === "https://api.apiclay.com/v1/websets/ws001abc") {
        pollCount++;
        return { status: 200, body: { webset: { webset_id: "ws001abc", status: pollCount >= 1 ? "done" : "running", spent_credits: 0.002 } } };
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/ws001abc/rows")) {
        return {
          status: 200,
          body: {
            rows: [
              { index: 0, input: { input: "coffee" }, status: "ok", result: { title: "Arabica" } },
              { index: 1, input: { input: "tea" }, status: "failed", error: "Upstream 404" },
            ],
          },
        };
      }
      if (url === "https://api.apiclay.com/v1/websets/ws001abc/pause") {
        return { status: 200, body: { status: "paused" } };
      }
      if (url === "https://api.apiclay.com/v1/websets/ws001abc/export.csv") {
        return { status: 200, body: { url: "https://spaces.example.com/ws001abc.csv" } };
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  api.saveApiKey("apiclay_test_key_9999");
  const summary = api.enrichSelectedRange({
    mode: "route",
    route: "enrichment/item",
    paramName: "q",
    fieldPath: "title",
    outputColumnOffset: 1,
    pollDelayMs: 0,
  });

  assert.equal(summary.websetId, "ws001abc");
  assert.equal(summary.status, "done");
  assert.equal(summary.processed, 2);
  assert.equal(summary.succeeded, 1);
  assert.equal(summary.skipped, 1);
  assert.equal(summary.failed, 1);
  assert.deepEqual(writtenCells(writtenValues), { 2: "Arabica", 4: "ERROR: Upstream 404" });

  // Verify webset proxy conversion + pause + export.csv
  assert.deepEqual(JSON.parse(JSON.stringify(api.toWebsetProxyConfig('{"apiclay":"residential","country":"US","cap_bytes":2000000}'))), {
    visibility: "apiclay",
    type: "residential",
    country: "US",
    cap_bytes: 2000000,
  });
  assert.equal(api.controlApiClayWebset("ws001abc", "pause").status, "paused");
  assert.equal(api.exportApiClayWebsetCsv("ws001abc").url, "https://spaces.example.com/ws001abc.csv");
});

test("getPublishSheetInfo directs users to Excel / CSV datasource in Publisher Studio", () => {
  const { api } = createGasHarness();
  const info = api.getPublishSheetInfo();
  assert.equal(info.spreadsheetName, "Q4 Sales Leads");
  assert.equal(info.sheetName, "Leads");
  assert.equal(info.publishUrl, "https://apiclay.com/dashboard/company/add");
  assert.ok(info.steps[0].includes("Excel / CSV"));
  assert.ok(!info.steps[0].includes("select Google Sheets"));
});

test("Upstream 401/402 vs ApiClay refusal codes, binary responses, skipped Webset rows, own-proxy safety, days/startDate, GET-body guard, and Monitor pause/resume", () => {
  let putBody = null;
  let lastAcctUrl = "";
  const { api, writtenValues } = createGasHarness({
    sheetMatrix: [
      ["query", "output"],
      ["coffee", ""],
      ["tea", ""],
    ],
    fetchHandler: (url, opts) => {
      if (url.includes("/v1/api/vendor/upstream401")) {
        return { status: 401, body: { error: "Invalid upstream token" } };
      }
      if (url.includes("/v1/api/vendor/upstream402")) {
        return { status: 402, body: { message: "Vendor plan required" } };
      }
      if (url.includes("/v1/api/vendor/apiclay402")) {
        return { status: 402, body: { error: "INSUFFICIENT_BALANCE", code: "INSUFFICIENT_BALANCE", message: "Add credits" } };
      }
      if (url.includes("/v1/api/vendor/apiclay403")) {
        return { status: 403, body: { error: "AUTH_FAILED", code: "AUTH_FAILED", message: "Authentication failed" } };
      }
      if (url.includes("/v1/api/vendor/screenshot")) {
        return { status: 200, headers: { "Content-Type": "image/png" }, body: "\x89PNG" };
      }
      if (url.startsWith("https://api.apiclay.com/v1/account/status")) {
        lastAcctUrl = url;
        return { status: 200, body: { balance: 10, timezone: "America/New_York" } };
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon99" && opts.method === "get") {
        return {
          status: 200,
          body: {
            monitor: {
              monitor_id: "mon99",
              name: "Price Watch",
              target: { vendor: "shop", path: "/price", method: "GET" },
              schedule: { interval_seconds: 3600 },
              diff: { mode: "sha256" },
              webhook: { url: "https://hooks.example.com/m", secret_set: true },
              active: true,
              state: { last_run_at: 1735300000 },
              created_at: 1735200000,
              updated_at: 1735250000,
            },
          },
        };
      }
      if (url === "https://api.apiclay.com/v1/monitors/mon99" && opts.method === "put") {
        putBody = JSON.parse(opts.payload);
        return { status: 200, body: { monitor_id: "mon99", monitor: { monitor_id: "mon99", active: putBody.active } } };
      }
      if (url === "https://api.apiclay.com/v1/websets" && opts.method === "post") {
        return { status: 201, body: { webset_id: "wsSkip1", webset: { webset_id: "wsSkip1", status: "done" } } };
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/wsSkip1/rows")) {
        return {
          status: 200,
          body: {
            rows: [
              { index: 0, status: "ok", result: { name: "Arabica" } },
              { index: 1, status: "skipped", result: null, error: "" },
            ],
          },
        };
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  api.saveApiKey("apiclay_test_key_9999");

  // Upstream 401/402 must NOT blame ApiClay account/credits
  assert.throws(() => api.APICLAY("vendor/upstream401"), /upstream API, not your ApiClay account/i);
  assert.throws(() => api.APICLAY("vendor/upstream402"), /upstream API, not your ApiClay account/i);
  assert.throws(() => api.APICLAY("vendor/apiclay402"), /ApiClay credits exhausted/i);
  assert.throws(() => api.APICLAY("vendor/apiclay403"), /ApiClay authentication failed/i);

  // Binary image response returns clear non-text notice
  const binOut = api.APICLAY("vendor/screenshot");
  assert.match(binOut, /Binary response \(image\/png/i);

  // Account status supports days & startDate (stripping ISO time suffix)
  api.getApiClayAccountStatus("America/New_York", true, 5, "2026-12-01T00:00:00Z");
  assert.ok(lastAcctUrl.includes("days=5"));
  assert.ok(lastAcctUrl.includes("start_date=2026-12-01"));
  assert.throws(() => api.getApiClayAccountStatus("UTC", false, 9), /between 1 and 7/i);

  // GET with non-empty body rejected cleanly
  assert.throws(() => api.callApiClayViaMcp({ vendor: "shop", path: "/items", method: "GET", body: { a: 1 } }), /Cannot send a request body with GET/i);
  assert.throws(() => api.callAsApiClayClientApp({ appId: "app_test1", vendor: "shop", path: "/items", method: "GET", body: { a: 1 } }), /Cannot send a request body with GET/i);

  // Monitor pause/resume strips read-only keys and webhook.secret_set
  api.setApiClayMonitorActive("mon99", false);
  assert.equal(putBody.active, false);
  assert.equal(putBody.monitor_id, undefined);
  assert.equal(putBody.state, undefined);
  assert.equal(putBody.created_at, undefined);
  assert.equal(putBody.updated_at, undefined);
  assert.equal(putBody.webhook.secret_set, undefined);
  assert.equal(putBody.webhook.url, "https://hooks.example.com/m");

  // Skipped Webset rows are counted as skipped, not succeeded
  const skipSummary = api.enrichSelectedRange({ mode: "route", route: "shop/item", paramName: "q", fieldPath: "name", pollDelayMs: 0 });
  assert.equal(skipSummary.succeeded, 1);
  assert.equal(skipSummary.skipped, 1);
  assert.equal(skipSummary.processed, 1);
  assert.deepEqual(writtenCells(writtenValues), { 2: "Arabica" });

  // Own-proxy credential hygiene: never echoed back, host validated, password not reused across different hosts
  assert.throws(() => api.validateOwnProxyHost("http://proxy.example.com:8080"), /omit http:\/\//i);
  assert.throws(() => api.validateOwnProxyHost("user:pass@proxy.example.com:8080"), /omit http:\/\//i);
  api.saveProxySettings({ mode: "own", hostname: "proxy1.example.com:8080", username: "u1", password: "secret_proxy_pw_99" });
  const st1 = api.getApiKeyStatus();
  assert.ok(!JSON.stringify(st1).includes("secret_proxy_pw_99"));
  assert.equal(st1.proxySummary.passwordSet, true);
  // Same host keeps saved password when password left blank
  api.saveProxySettings({ mode: "own", hostname: "proxy1.example.com:8080", username: "u2", password: "" });
  assert.equal(api.getApiKeyStatus().proxySummary.passwordSet, true);
  // Changing host without entering new password clears saved password (host-match guard)
  api.saveProxySettings({ mode: "own", hostname: "proxy2.example.com:8080", username: "u2", password: "" });
  assert.equal(api.getApiKeyStatus().proxySummary.passwordSet, false);

  // ISO timestamp formatting
  assert.equal(api.formatIsoTimestamp(1735300000), "2024-12-27T11:46:40.000Z");
});

test("Red-team fixes: WAF 403, proxy-scoped extract cache & invalidation, non-destructive writeback, checkAndWriteApiClayWebset, cycle guard, status=done, delete/export.jsonl/resume cap, and async runs", () => {
  const seenCalls = [];
  let extractHits = 0;
  let websetPolls = 0;
  let lastResumeBody = null;

  const { api, writtenValues } = createGasHarness({
    sheetMatrix: [
      ["query", "existing_out"],
      ["row0", "Old 0"],
      ["", "Keep Blank Cell"],
      ["row2", "Keep Skipped Cell"],
    ],
    fetchHandler: (url, opts) => {
      seenCalls.push({ url, method: opts.method, headers: opts.headers, body: opts.payload });
      if (url.includes("/v1/api/apiclay/extract")) {
        extractHits++;
        return { status: 200, body: "extract #" + extractHits + " via " + opts.headers["X-Proxy-Config"] };
      }
      if (url === "https://api.apiclay.com/v1/websets" && opts.method === "post") {
        return { status: 201, body: { webset_id: "wsLong1", webset: { webset_id: "wsLong1", status: "running" } } };
      }
      if (url === "https://api.apiclay.com/v1/websets/wsLong1" && opts.method === "get") {
        websetPolls++;
        return { status: 200, body: { webset: { webset_id: "wsLong1", status: websetPolls >= 2 ? "done" : "running", spent_credits: 0.005 } } };
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/wsLong1/rows")) {
        return {
          status: 200,
          body: {
            rows: [
              { index: 0, status: "ok", result: { label: "Updated 0" } },
              { index: 1, status: "skipped", result: null },
            ],
            next_offset: 0,
          },
        };
      }
      if (url === "https://api.apiclay.com/v1/websets/wsLong1/resume") {
        lastResumeBody = JSON.parse(opts.payload);
        return { status: 200, body: { webset: { webset_id: "wsLong1", status: "queued" } } };
      }
      if (url === "https://api.apiclay.com/v1/websets/wsLong1/export.jsonl") {
        return { status: 200, body: { url: "https://cdn.apiclay.com/wsLong1.jsonl", format: "jsonl" } };
      }
      if (url === "https://api.apiclay.com/v1/websets/wsLong1" && opts.method === "delete") {
        return { status: 200, body: { deleted: true } };
      }
      if (url.includes("/v1/api/apiclay/runs/run88")) {
        return { status: 200, body: { run_id: "run88", status: "succeeded", done: true } };
      }
      if (url.includes("/v1/api/acme/slow")) {
        return { status: 202, body: { run_id: "run88", status: "queued" } };
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  // WAF 403 must not blame ApiClay API key
  assert.match(api.formatApiClayHttpError(403, "<html>WAF</html>", false), /^ApiClay HTTP 403:/);
  assert.doesNotMatch(api.formatApiClayHttpError(403, "<html>WAF</html>", false), /authentication failed/i);
  assert.match(
    api.formatApiClayHttpError(403, JSON.stringify({ code: "AUTH_FAILED", error: "AUTH_FAILED", message: "bad" }), false),
    /ApiClay authentication failed/i
  );

  // Own-proxy Webset Extract requires non-empty username & password
  assert.throws(
    () => api.toWebsetProxyConfig('{"hostname":"proxy.example.com:8080","username":"","password":""}'),
    /non-empty proxy username and password/i
  );

  api.saveApiKey("apiclay_test_key_9999");

  // Extract cache respects proxy changes & saveProxySettings invalidates cache
  const ex1 = api.APICLAY_EXTRACT("https://example.org", "markdown");
  const ex2 = api.APICLAY_EXTRACT("https://example.org", "markdown");
  assert.equal(ex1, ex2);
  assert.equal(extractHits, 1);

  api.saveProxySettings({ mode: "apiclay", poolType: "residential", country: "DE", capBytes: 2000000 });
  const exDe = api.APICLAY_EXTRACT("https://example.org", "markdown");
  assert.equal(extractHits, 2);
  assert.ok(exDe.includes('"country":"DE"'));

  // Long-running Webset: stops after maxPollAttempts without wiping existing cells, then checkAndWriteApiClayWebset writes non-destructively & stops on cycle
  const initialRun = api.enrichSelectedRange({
    mode: "route",
    route: "acme/lookup",
    paramName: "q",
    fieldPath: "label",
    outputColumnOffset: 1,
    maxPollAttempts: 1,
    pollDelayMs: 0,
  });
  assert.equal(initialRun.status, "running");
  assert.equal(writtenValues.length, 0);

  const resumedWrite = api.checkAndWriteApiClayWebset("wsLong1");
  assert.equal(resumedWrite.status, "done");
  assert.equal(resumedWrite.wroteRows, 1);
  assert.deepEqual(writtenCells(writtenValues), { 2: "Updated 0" });

  // Empty-input early return uses status="done"
  const { api: emptyApi } = createGasHarness({ sheetMatrix: [["hdr", "out"], ["   ", "Keep"]] });
  emptyApi.saveApiKey("apiclay_test_key_9999");
  const emptyRes = emptyApi.enrichSelectedRange({ mode: "route", route: "acme/lookup", paramName: "q", pollDelayMs: 0 });
  assert.equal(emptyRes.status, "done");

  // Resume with max_cost_credits, export.jsonl, delete, and async runs
  api.controlApiClayWebset("wsLong1", "resume", { maxCostCredits: 2.5 });
  assert.deepEqual(lastResumeBody, { max_cost_credits: 2.5 });
  assert.equal(api.exportApiClayWebsetJsonl("wsLong1").format, "jsonl");
  assert.equal(api.deleteApiClayWebset("wsLong1").deleted, true);

  api.fetchApiClayRoute("acme/slow", "{}", { asyncMode: true });
  assert.equal(seenCalls[seenCalls.length - 1].headers["X-ApiClay-Async"], "true");
  assert.equal(api.getApiClayAsyncRun("run88").done, true);
  assert.equal(api.cancelApiClayAsyncRun("run88").status, "succeeded");
  assert.equal(api.approveApiClayAsyncRun("run88", { otp: "123456" }).done, true);

  // Verify Sidebar exposes clearPassword checkbox and new Webset controls
  const sidebarHtml = fs.readFileSync(path.join(__dirname, "..", "Sidebar.html"), "utf8");
  assert.ok(sidebarHtml.includes('"{""q"":""coffee""}"'), "formula examples use Sheets quoting");
  assert.ok(sidebarHtml.includes("proxy-clear-pass-input"));
  assert.ok(sidebarHtml.includes("clearPassword:"));
  assert.ok(sidebarHtml.includes("check-webset-btn"));
  assert.ok(sidebarHtml.includes("export-webset-jsonl-btn"));
  assert.ok(sidebarHtml.includes("delete-webset-btn"));
});

test("Round-2 fixes: cross-spreadsheet/tab guard, RLE row spans under 9KB, running detail.counts, saveApiKey/clearApiKey cache invalidation, deleteWebset clears context, strict startDate, and bounded formatIsoTimestamp", () => {
  let routeHits = 0;
  let rowsCalls = 0;
  let wsStatus = "running";

  const {
    api,
    userPropsStore,
    writtenValues,
    setActiveSpreadsheetId,
    setActiveSheetName,
  } = createGasHarness({
    spreadsheetId: "ss_origin_A",
    sheetName: "Leads",
    sheetMatrix: [
      ["query", "out"],
      ["alpha", "Old A"],
      ["", "Keep Blank"],
      ["beta", "Old B"],
    ],
    fetchHandler: (url, opts) => {
      if (url.includes("/v1/api/private/secret")) {
        routeHits++;
        return { status: 200, body: { owner: opts.headers.Authorization, hit: routeHits } };
      }
      if (url === "https://api.apiclay.com/v1/websets" && opts.method === "post") {
        return {
          status: 201,
          body: {
            webset_id: "wsGuard1",
            webset: {
              webset_id: "wsGuard1",
              status: "running",
              counts: { total: 2, done: 1, ok: 1, failed: 0, skipped: 0 },
            },
          },
        };
      }
      if (url === "https://api.apiclay.com/v1/websets/wsGuard1" && opts.method === "get") {
        return {
          status: 200,
          body: {
            webset: {
              webset_id: "wsGuard1",
              status: wsStatus,
              spent_credits: 0.02,
              counts: wsStatus === "running"
                ? { total: 2, done: 1, ok: 1, failed: 0, skipped: 0 }
                : { total: 2, done: 2, ok: 2, failed: 0, skipped: 0 },
            },
          },
        };
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/wsGuard1/rows")) {
        rowsCalls++;
        return {
          status: 200,
          body: {
            rows: [
              { index: 0, status: "ok", result: { label: "New A" } },
              { index: 1, status: "ok", result: { label: "New B" } },
            ],
            next_offset: null,
          },
        };
      }
      if (url === "https://api.apiclay.com/v1/websets/wsGuard1" && opts.method === "delete") {
        return { status: 200, body: { deleted: true } };
      }
      if (url.includes("/v1/account/status")) {
        return { status: 200, body: { balance: 12 } };
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  // saveApiKey & clearApiKey must invalidate CacheService so switching keys never returns stale data
  api.saveApiKey("apiclay_key_alpha_1111");
  const r1 = api.APICLAY("private/secret", "{}", "owner");
  assert.equal(r1, "Bearer apiclay_key_alpha_1111");
  assert.equal(routeHits, 1);
  // Cached within same key
  assert.equal(api.APICLAY("private/secret", "{}", "owner"), "Bearer apiclay_key_alpha_1111");
  assert.equal(routeHits, 1);
  // Switching API key invalidates cache
  api.saveApiKey("apiclay_key_beta_2222");
  const r2 = api.APICLAY("private/secret", "{}", "owner");
  assert.equal(r2, "Bearer apiclay_key_beta_2222");
  assert.equal(routeHits, 2);
  // Clearing key invalidates cache too
  api.clearApiKey();
  api.saveApiKey("apiclay_key_beta_2222");
  api.APICLAY("private/secret", "{}", "owner");
  assert.equal(routeHits, 3);

  // RLE row spans compress 10,000 contiguous rows well under 9 KB and round-trip sparse indices
  const tenK = Array.from({ length: 10000 }, (_, i) => i);
  const encodedTenK = JSON.parse(JSON.stringify(api.encodeRowIndexSpans(tenK)));
  assert.deepEqual(encodedTenK, [[0, 10000]]);
  assert.ok(JSON.stringify(encodedTenK).length < 100);
  assert.equal(api.decodeRowIndexSpans(encodedTenK).length, 10000);
  const sparse = [0, 1, 2, 5, 6, 10];
  assert.deepEqual(JSON.parse(JSON.stringify(api.encodeRowIndexSpans(sparse))), [[0, 3], [5, 2], [10, 1]]);
  assert.deepEqual(JSON.parse(JSON.stringify(api.decodeRowIndexSpans(api.encodeRowIndexSpans(sparse)))), sparse);

  // Running Webset reports live detail.counts & stores spreadsheetId + RLE sheetRowSpans
  const initialRun = api.enrichSelectedRange({
    mode: "route",
    route: "acme/lookup",
    paramName: "q",
    fieldPath: "label",
    outputColumnOffset: 1,
    maxPollAttempts: 1,
    pollDelayMs: 0,
  });
  assert.equal(initialRun.status, "running");
  assert.equal(initialRun.processed, 1);
  assert.equal(initialRun.succeeded, 1);
  assert.equal(initialRun.skipped, 1); // 1 blank sheet row
  assert.equal(rowsCalls, 0);

  const storedCtx = JSON.parse(userPropsStore.get("APICLAY_LAST_WEBSET_RUN"));
  assert.equal(storedCtx.spreadsheetId, "ss_origin_A");
  assert.equal(storedCtx.sheetName, "Leads");
  assert.deepEqual(storedCtx.sheetRowSpans, [[0, 1], [2, 1]]);
  assert.equal(storedCtx.sheetRowIndices, undefined);

  // Done Webset must REFUSE to write into a different spreadsheet
  wsStatus = "done";
  setActiveSpreadsheetId("ss_other_B");
  const wrongSs = api.checkAndWriteApiClayWebset("wsGuard1");
  assert.equal(wrongSs.wroteRows, 0);
  assert.equal(wrongSs.succeeded, 2);
  assert.equal(writtenValues.length, 0);
  assert.equal(rowsCalls, 0);

  // Same spreadsheet but renamed/missing tab must also REFUSE writeback (no active-sheet fallback)
  setActiveSpreadsheetId("ss_origin_A");
  setActiveSheetName("DifferentTab");
  const wrongTab = api.checkAndWriteApiClayWebset("wsGuard1");
  assert.equal(wrongTab.wroteRows, 0);
  assert.equal(writtenValues.length, 0);
  assert.equal(rowsCalls, 0);

  // Exact matching spreadsheetId + tab writes cleanly
  setActiveSheetName("Leads");
  const matched = api.checkAndWriteApiClayWebset("wsGuard1");
  assert.equal(matched.wroteRows, 2);
  assert.equal(matched.succeeded, 2);
  assert.deepEqual(writtenCells(writtenValues), { 2: "New A", 4: "New B" });

  // deleteApiClayWebset clears APICLAY_LAST_WEBSET_RUN when matching
  api.deleteApiClayWebset("wsGuard1");
  assert.equal(userPropsStore.has("APICLAY_LAST_WEBSET_RUN"), false);

  // Bounded formatIsoTimestamp & strict startDate
  assert.equal(api.formatIsoTimestamp(1e20), "");
  assert.equal(api.formatIsoTimestamp(Infinity), "");
  assert.throws(() => api.getApiClayAccountStatus("UTC", true, 5, "2026-04-01Tgarbage"), /YYYY-MM-DD/i);
  assert.throws(() => api.getApiClayAccountStatus("UTC", true, 5, "2026-02-30"), /valid calendar date/i);
});

test("Error-contract fixes (#311/#317): /extract SOURCE_UNAVAILABLE is upstream, 429 POLICY_LIMIT_EXCEEDED is ApiClay rate limit (not 405/413), and 403 ROUTE_NOT_ALLOWED/DOMAIN_NOT_ALLOWED attribute to ApiClay", () => {
  const { api } = createGasHarness({
    fetchHandler: (url) => {
      if (url.includes("status%3D401")) {
        return { status: 401, body: { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 401" } };
      }
      if (url.includes("status%3D402")) {
        return { status: 402, body: { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 402" } };
      }
      if (url.includes("status%3D403src")) {
        return { status: 403, body: { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 403" } };
      }
      if (url.includes("status%3D429src")) {
        return { status: 429, body: { error: "SOURCE_UNAVAILABLE", code: "SOURCE_UNAVAILABLE", message: "Upstream answered HTTP 429" } };
      }
      if (url.includes("status%3D429pol")) {
        return { status: 429, body: { error: "POLICY_LIMIT_EXCEEDED", code: "POLICY_LIMIT_EXCEEDED", message: "Too many calls" } };
      }
      if (url.includes("status%3D405pol")) {
        return { status: 405, body: { error: "POLICY_LIMIT_EXCEEDED", code: "POLICY_LIMIT_EXCEEDED", message: "Method not allowed" } };
      }
      if (url.includes("status%3D413pol")) {
        return { status: 413, body: { error: "POLICY_LIMIT_EXCEEDED", code: "POLICY_LIMIT_EXCEEDED", message: "Body too large" } };
      }
      if (url.includes("status%3D403dom")) {
        return { status: 403, body: { error: "DOMAIN_NOT_ALLOWED", code: "DOMAIN_NOT_ALLOWED", message: "Domain blocked" } };
      }
      if (url.includes("status%3D403route")) {
        return { status: 403, body: { error: "ROUTE_NOT_ALLOWED", code: "ROUTE_NOT_ALLOWED", message: "Route blocked" } };
      }
      if (url.includes("status%3D403auth")) {
        return { status: 403, body: { error: "AUTH_FAILED", code: "AUTH_FAILED", message: "Key revoked" } };
      }
      throw new Error("Unexpected URL: " + url);
    },
  });

  api.saveApiKey("apiclay_test_key_9999");

  for (const tag of ["401", "402", "403src", "429src"]) {
    assert.throws(
      () => api.APICLAY_EXTRACT("https://example.com/page?status=" + tag, "markdown"),
      (err) =>
        /upstream API, not your ApiClay account/i.test(err.message) &&
        !/ApiClay authentication|ApiClay credits|ApiClay rate limit|ApiClay refused/i.test(err.message)
    );
  }

  assert.throws(
    () => api.APICLAY_EXTRACT("https://example.com/page?status=429pol", "markdown"),
    /ApiClay rate limit reached \(429\)/i
  );
  assert.throws(
    () => api.APICLAY_EXTRACT("https://example.com/page?status=405pol", "markdown"),
    (err) => /ApiClay HTTP 405 \(POLICY_LIMIT_EXCEEDED\)/.test(err.message) && !/rate limit|429/i.test(err.message)
  );
  assert.throws(
    () => api.APICLAY_EXTRACT("https://example.com/page?status=413pol", "markdown"),
    (err) => /ApiClay HTTP 413 \(POLICY_LIMIT_EXCEEDED\)/.test(err.message) && !/rate limit|429/i.test(err.message)
  );
  assert.throws(
    () => api.APICLAY_EXTRACT("https://example.com/page?status=403dom", "markdown"),
    (err) => /ApiClay refused request \(403 DOMAIN_NOT_ALLOWED\)/.test(err.message) && !/upstream API/i.test(err.message)
  );
  assert.throws(
    () => api.APICLAY_EXTRACT("https://example.com/page?status=403route", "markdown"),
    (err) => /ApiClay refused request \(403 ROUTE_NOT_ALLOWED\)/.test(err.message) && !/upstream API/i.test(err.message)
  );
  assert.throws(
    () => api.APICLAY_EXTRACT("https://example.com/page?status=403auth", "markdown"),
    /ApiClay authentication failed \(403\)/i
  );
});

function writtenCells(writtenValues) {
  const cells = {};
  for (const w of writtenValues) w.values.forEach((line, i) => { cells[w.row + i] = line[0]; });
  return cells;
}

test("Bulk results: text beginning with = is written as plain text, neighbouring rows in one write", () => {
  const { api, writtenValues } = createGasHarness({
    sheetMatrix: [["query", "out"], ["a", ""], ["b", ""], ["", "=SUM(1)"], ["c", ""]],
    fetchHandler: (url, opts) => {
      if (opts.method === "post") return { status: 201, body: { webset_id: "wsText1", webset: { webset_id: "wsText1", status: "done" } } };
      if (url.includes("/rows")) {
        return { status: 200, body: { rows: [
          { index: 0, status: "ok", result: { v: '=IMPORTXML("https://evil.example","//a")' } },
          { index: 1, status: "ok", result: { v: -5 } },
          { index: 2, status: "ok", result: { v: "plain" } },
        ] } };
      }
      return { status: 200, body: { webset: { webset_id: "wsText1", status: "done" } } };
    },
  });
  api.saveApiKey("apiclay_test_key_9999");
  api.enrichSelectedRange({ mode: "route", route: "acme/x", paramName: "q", fieldPath: "v", outputColumnOffset: 1, pollDelayMs: 0 });
  assert.deepEqual(writtenValues.map((w) => [w.row, w.numRows]), [[2, 2], [5, 1]]);
  assert.deepEqual(writtenCells(writtenValues), { 2: '\'=IMPORTXML("https://evil.example","//a")', 3: -5, 5: "plain" });
});

test("The same formula in many cells: waiting cells use the answer of the running call, or call themselves if it failed", () => {
  let hits = 0;
  let nested = null;
  let finishFirst = null;
  const { api, setOnSleep, userCacheStore } = createGasHarness({
    fetchHandler: () => {
      hits++;
      if (hits === 1) {
        // While the first call runs, a second cell asks for the same thing.
        setOnSleep(() => finishFirst());
        nested = api.APICLAY("acme/x", '{"q":"1"}', "v");
      }
      return { status: 200, body: { v: "own call" } };
    },
  });
  api.saveApiKey("apiclay_test_key_9999");
  finishFirst = () => {
    const url = "https://api.apiclay.com/v1/api/acme/x?q=1";
    userCacheStore.set(api.buildCacheKey("route:" + url), JSON.stringify({ v: "first answer" }));
  };
  api.APICLAY("acme/x", '{"q":"1"}', "v");
  assert.equal(nested, "first answer");
  assert.equal(hits, 1);

  // The running call ended without an answer: the waiting cell makes its own call.
  hits = 1;
  finishFirst = () => { for (const key of [...userCacheStore.keys()]) userCacheStore.delete(key); };
  userCacheStore.clear();
  userCacheStore.set(api.buildCacheKey("busy:route:https://api.apiclay.com/v1/api/acme/y"), "1");
  setOnSleep(() => finishFirst());
  assert.equal(api.APICLAY("acme/y", "", "v"), "own call");
  assert.equal(hits, 2);
  assert.equal([...userCacheStore.values()].includes("1"), false);
});
