"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const CODE_PATH = path.join(__dirname, "..", "Code.gs");
const MANIFEST_PATH = path.join(__dirname, "..", "appsscript.json");
const SIDEBAR_PATH = path.join(__dirname, "..", "Sidebar.html");

function createGasHarness({ fetchHandler, sheetMatrix, activeRangeRows } = {}) {
  const userPropsStore = new Map();
  const userCacheStore = new Map();
  const writtenValues = [];
  const fetchCalls = [];

  const matrix = sheetMatrix || [
    ["query", "output"],
    ["coffee", ""],
    ["", ""],
    ["tea", ""],
  ];

  const sheetMock = {
    getName: () => "Leads",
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
      }),
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: "SHA_256" },
      sleep: () => {},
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
        getId: () => "1AbCdEfGhIjKlMnOpQrStUvWxYz",
        getName: () => "Q4 Sales Leads",
        getActiveSheet: () => sheetMock,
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
        return { status: 200, body: { webset: { webset_id: "ws001abc", status: pollCount >= 1 ? "completed" : "running", spent_credits: 0.002 } } };
      }
      if (url.startsWith("https://api.apiclay.com/v1/websets/ws001abc/rows")) {
        return {
          status: 200,
          body: {
            rows: [
              { index: 0, input: { input: "coffee" }, status: "succeeded", result: { title: "Arabica" } },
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
  assert.equal(summary.status, "completed");
  assert.equal(summary.processed, 2);
  assert.equal(summary.succeeded, 1);
  assert.equal(summary.skipped, 1);
  assert.equal(summary.failed, 1);
  assert.deepEqual(writtenValues[0].values, [["Arabica"], [""], ["ERROR: Upstream 404"]]);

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
