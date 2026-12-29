/**
 * ApiClay for Google Sheets - Google Workspace Add-on
 *
 * Custom functions:
 *   =APICLAY(route, paramsJson, fieldPath)
 *   =APICLAY_EXTRACT(url, format)
 *   =APICLAY_SEARCH(query, limit)        -> GET /v1/catalog/search (free)
 *   =APICLAY_DESCRIBE(vendor)            -> GET /v1/catalog/<vendor> (free)
 *   =APICLAY_CLIENT_APPS(appId)          -> POST /v1/mcp apiclay_client_apps_list (free)
 *   =APICLAY_BALANCE()                   -> GET /v1/account/status (free)
 *
 * Native ApiClay REST helpers (https://api.apiclay.com/v1/*):
 *   - Catalog:  searchApiClayCatalog, describeApiClayVendor
 *   - Websets:  createApiClayWebset, listApiClayWebsets, getApiClayWebsetStatus,
 *               getApiClayWebsetRows, exportApiClayWebsetCsv, controlApiClayWebset,
 *               enrichSelectedRange (backed by native /v1/websets)
 *   - Account:  getApiClayAccountStatus, getApiClayPricingCatalog
 *   - Monitors: listApiClayMonitors, createApiClayMonitor, updateApiClayMonitor,
 *               deleteApiClayMonitor, runApiClayMonitor, getApiClayMonitorDeliveries
 *   - MCP:      callApiClayViaMcp, listApiClayClientApps, createApiClayClientApp,
 *               addApiClayClientAppRoutes, updateApiClayClientApp, callAsApiClayClientApp
 *
 * Security & billing design:
 *   - API keys are stored per-user in PropertiesService.getUserProperties() and never written
 *     into cells, DocumentProperties, or returned in plaintext to the sidebar.
 *   - Read responses are cached per-user in CacheService.getUserCache() to avoid redundant credit
 *     spend when Sheets recalculates formulas.
 *   - All outbound requests target https://api.apiclay.com only.
 */

var APICLAY_BASE_URL = "https://api.apiclay.com";
var APICLAY_PROP_API_KEY = "APICLAY_API_KEY";
var APICLAY_PROP_PROXY_CONFIG = "APICLAY_PROXY_CONFIG";
var APICLAY_PROP_CACHE_VERSION = "APICLAY_CACHE_VERSION";
var APICLAY_DEFAULT_PROXY_CONFIG = '{"apiclay":"residential","country":"US","cap_bytes":2000000}';
var APICLAY_CACHE_TTL_SECONDS = 300;
var APICLAY_MAX_CACHE_VALUE_CHARS = 95000;
var APICLAY_MAX_CELL_CHARS = 49000;
var APICLAY_WEBSET_ROWS_PAGE = 500;
var APICLAY_WEBSET_POLL_MAX_ATTEMPTS = 24;
var APICLAY_WEBSET_POLL_DELAY_MS = 1500;

var APICLAY_FORBIDDEN_KEYS = {
  __proto__: true,
  constructor: true,
  prototype: true
};

var APICLAY_HTTP_METHOD_RE = /^[A-Za-z-]+$/;

function onInstall(e) {
  onOpen(e);
}

function onOpen(e) {
  var ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
    .addItem("Open ApiClay Sidebar", "showSidebar")
    .addSeparator()
    .addItem("Clear Response Cache", "clearApiClayCacheWithAlert")
    .addItem("Publish Sheet as ApiClay API", "showPublishSidebar")
    .addToUi();
}

function buildHomepage() {
  if (typeof CardService === "undefined" || !CardService) {
    return null;
  }
  var status = getApiKeyStatus();
  var section = CardService.newCardSection()
    .addWidget(
      CardService.newTextParagraph().setText(
        status.configured
          ? "ApiClay key connected (" + status.maskedKey + "). Use =APICLAY, =APICLAY_EXTRACT, =APICLAY_SEARCH, =APICLAY_DESCRIBE, =APICLAY_BALANCE, and =APICLAY_CLIENT_APPS in cells."
          : "Open Extensions > ApiClay > Open ApiClay Sidebar to configure your buyer API key from apiclay.com/dashboard/keys."
      )
    )
    .addWidget(
      CardService.newTextButton()
        .setText("Get API Key")
        .setOpenLink(CardService.newOpenLink().setUrl("https://apiclay.com/dashboard/keys"))
    )
    .addWidget(
      CardService.newTextButton()
        .setText("Manage Client Apps")
        .setOpenLink(CardService.newOpenLink().setUrl("https://apiclay.com/dashboard/client-apps"))
    );
  return CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle("ApiClay for Google Sheets"))
    .addSection(section)
    .build();
}

function showSidebar() {
  var html = HtmlService.createHtmlOutputFromFile("Sidebar")
    .setTitle("ApiClay")
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showPublishSidebar() {
  showSidebar();
}

function normalizeApiClayRoute(rawRoute) {
  if (typeof rawRoute !== "string") {
    throw new Error("Route must be a non-empty string in the format 'vendor/path'.");
  }
  var trimmed = rawRoute.trim().replace(/^\/+/, "").replace(/\/+$/, "");
  if (!trimmed) {
    throw new Error("Route must be a non-empty string in the format 'vendor/path'.");
  }
  if (/[\x00-\x20\x7f]/.test(trimmed)) {
    throw new Error("Route must not contain spaces or control characters.");
  }
  if (trimmed.indexOf("?") !== -1 || trimmed.indexOf("#") !== -1 || trimmed.indexOf("\\") !== -1) {
    throw new Error("Route must not include '?', '#', or '\\'; pass parameters via paramsJson.");
  }
  if (trimmed.indexOf("//") !== -1 || /%(?:2e|2f|5c|25|00|3f|23|3b)/i.test(trimmed)) {
    throw new Error("Route contains disallowed path or percent-encoded traversal sequences.");
  }
  var segments = trimmed.split("/");
  if (segments.length < 2) {
    throw new Error("Route must include both vendor and path (e.g. 'vendor/search').");
  }
  for (var i = 0; i < segments.length; i++) {
    if (!segments[i] || segments[i] === "." || segments[i] === "..") {
      throw new Error("Route must not contain '.' or '..' segments.");
    }
    if (segments[i].indexOf("__") === 0) {
      throw new Error("Route must not contain reserved '__' segments.");
    }
  }
  return trimmed;
}

function validateSafeSegment(rawValue, label) {
  var val = String(rawValue === undefined || rawValue === null ? "" : rawValue).trim();
  var name = label || "segment";
  if (!val) {
    throw new Error(name + " must be a non-empty string.");
  }
  if (/[\x00-\x20\x7f]/.test(val)) {
    throw new Error(name + " must not contain whitespace or control characters.");
  }
  if (val === "." || val === ".." || val.indexOf("/") !== -1 || val.indexOf("\\") !== -1 || val.indexOf("?") !== -1 || val.indexOf("#") !== -1) {
    throw new Error(name + " contains disallowed URL path characters.");
  }
  if (/%(?:2e|2f|5c|25|00|3f|23|3b)/i.test(val)) {
    throw new Error(name + " contains disallowed percent-encoded traversal sequences.");
  }
  return val;
}

function validateHeaderValue(rawValue, label) {
  var val = String(rawValue === undefined || rawValue === null ? "" : rawValue).trim();
  if (!val) {
    throw new Error((label || "header value") + " must be a non-empty string.");
  }
  if (/[\r\n\x00-\x1f\x7f]/.test(val)) {
    throw new Error((label || "header value") + " must not contain control characters.");
  }
  return val;
}

function validateHttpMethod(rawMethod, fallback) {
  var m = String(rawMethod || fallback || "GET").trim().toUpperCase();
  if (!APICLAY_HTTP_METHOD_RE.test(m)) {
    throw new Error("HTTP method must contain ASCII letters or hyphens only.");
  }
  return m;
}

function validateExtractUrl(rawUrl) {
  if (typeof rawUrl !== "string") {
    throw new Error("URL must be a non-empty string.");
  }
  var trimmed = rawUrl.trim();
  if (!/^https?:\/\/[^\s/$.?#].[^\s]*$/i.test(trimmed) || /[\r\n\x00-\x1f\x7f]/.test(trimmed)) {
    throw new Error("URL must start with http:// or https:// and contain no whitespace or control characters.");
  }
  return trimmed;
}

function validateProxyConfigJson(rawProxyJson) {
  if (!rawProxyJson || typeof rawProxyJson !== "string" || !rawProxyJson.trim()) {
    return APICLAY_DEFAULT_PROXY_CONFIG;
  }
  var parsed;
  try {
    parsed = JSON.parse(rawProxyJson);
  } catch (err) {
    throw new Error("Proxy config must be valid JSON.");
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new Error("Proxy config must be a JSON object.");
  }
  var serialized = JSON.stringify(parsed);
  if (/[\r\n\x00]/.test(serialized)) {
    throw new Error("Proxy config contains invalid header control characters.");
  }
  return serialized;
}

/**
 * Converts a header X-Proxy-Config JSON string or object into the Webset extract.proxy shape
 * expected by POST /v1/websets ({visibility:"apiclay", type, country, cap_bytes} or any future proxy object).
 */
function toWebsetProxyConfig(rawProxy) {
  var parsed = rawProxy;
  if (typeof rawProxy === "string") {
    parsed = JSON.parse(validateProxyConfigJson(rawProxy));
  } else if (!rawProxy) {
    parsed = JSON.parse(APICLAY_DEFAULT_PROXY_CONFIG);
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new Error("Webset proxy must be a JSON object.");
  }
  if (parsed.apiclay && !parsed.visibility) {
    var outApi = { visibility: "apiclay", type: String(parsed.apiclay) };
    var keys = Object.keys(parsed);
    for (var i = 0; i < keys.length; i++) {
      var k = keys[i];
      if (k === "apiclay") continue;
      if (k === "cap_bytes" && parsed[k] !== undefined && parsed[k] !== null && parsed[k] !== "") {
        outApi.cap_bytes = Number(parsed[k]);
      } else if (parsed[k] !== undefined && parsed[k] !== null) {
        outApi[k] = parsed[k];
      }
    }
    return outApi;
  }
  return parsed;
}

function validateVendorName(rawVendor) {
  return validateSafeSegment(rawVendor, "vendor");
}

function validateClientAppVendor(rawVendor) {
  return validateSafeSegment(rawVendor, "vendor");
}

function validateBridgeId(rawId, label) {
  return validateSafeSegment(rawId, label || "id");
}

function validateClientAppId(rawAppId) {
  var id = validateSafeSegment(rawAppId, "appId");
  if (/^apiclay_/i.test(id)) {
    throw new Error("Refusing to use a secret apiclay_* API key where a public Client App ID (app_...) is required.");
  }
  return id;
}

function validateClientAppRoutes(rawRoutes) {
  if (!Array.isArray(rawRoutes) || rawRoutes.length === 0) {
    throw new Error("routes must be a non-empty array of {vendor, method, path} objects.");
  }
  var clean = [];
  for (var i = 0; i < rawRoutes.length; i++) {
    var r = rawRoutes[i];
    if (!r || typeof r !== "object" || Array.isArray(r)) {
      throw new Error("Each route must be an object with vendor, method, and path.");
    }
    var vendor = validateClientAppVendor(r.vendor);
    var method = validateHttpMethod(r.method, "GET");
    var cleanPath = String(r.path || "").trim();
    if (!cleanPath) {
      throw new Error("Route path must be a non-empty string.");
    }
    normalizeApiClayRoute(vendor + "/" + cleanPath.replace(/^\/+/, ""));
    clean.push({ vendor: vendor, method: method, path: cleanPath });
  }
  return clean;
}

function validateWebOrigins(rawOrigins) {
  if (!Array.isArray(rawOrigins)) {
    throw new Error("web_origins must be an array of origin strings.");
  }
  var out = [];
  for (var i = 0; i < rawOrigins.length; i++) {
    var origin = String(rawOrigins[i] || "").trim();
    if (!origin || /[\s\x00-\x1f\x7f]/.test(origin)) {
      throw new Error("Each web origin must be a non-empty string without whitespace or control characters.");
    }
    out.push(origin);
  }
  return out;
}

function saveApiKey(apiKey) {
  if (typeof apiKey !== "string") {
    throw new Error("API key must be a string.");
  }
  var trimmed = apiKey.trim();
  if (!trimmed || trimmed.length < 8 || /[\s\x00-\x1f\x7f]/.test(trimmed)) {
    throw new Error("Enter a valid ApiClay API key without whitespace.");
  }
  PropertiesService.getUserProperties().setProperty(APICLAY_PROP_API_KEY, trimmed);
  return getApiKeyStatus();
}

function clearApiKey() {
  PropertiesService.getUserProperties().deleteProperty(APICLAY_PROP_API_KEY);
  return { configured: false, maskedKey: "" };
}

function maskApiKey(key) {
  if (!key || typeof key !== "string") {
    return "";
  }
  if (key.length <= 8) {
    return "****";
  }
  return key.slice(0, 8) + "..." + key.slice(-4);
}

function getApiKeyStatus() {
  var props = PropertiesService.getUserProperties();
  var key = props.getProperty(APICLAY_PROP_API_KEY) || "";
  var proxy = props.getProperty(APICLAY_PROP_PROXY_CONFIG) || APICLAY_DEFAULT_PROXY_CONFIG;
  return {
    configured: Boolean(key),
    maskedKey: maskApiKey(key),
    proxyConfig: proxy
  };
}

function saveProxyConfig(proxyJson) {
  var normalized = validateProxyConfigJson(proxyJson);
  PropertiesService.getUserProperties().setProperty(APICLAY_PROP_PROXY_CONFIG, normalized);
  return { proxyConfig: normalized };
}

function requireApiKey() {
  var key = PropertiesService.getUserProperties().getProperty(APICLAY_PROP_API_KEY);
  if (!key || !key.trim()) {
    throw new Error("ApiClay API key not configured. Open Extensions > ApiClay > Open ApiClay Sidebar to add your key from https://apiclay.com/dashboard/keys.");
  }
  return key.trim();
}

function getEffectiveProxyConfig() {
  var stored = PropertiesService.getUserProperties().getProperty(APICLAY_PROP_PROXY_CONFIG);
  return validateProxyConfigJson(stored || APICLAY_DEFAULT_PROXY_CONFIG);
}

function getCacheVersion() {
  var props = PropertiesService.getUserProperties();
  var v = props.getProperty(APICLAY_PROP_CACHE_VERSION);
  if (!v) {
    v = "1";
    props.setProperty(APICLAY_PROP_CACHE_VERSION, v);
  }
  return v;
}

function clearApiClayCache() {
  var props = PropertiesService.getUserProperties();
  var next = String((parseInt(props.getProperty(APICLAY_PROP_CACHE_VERSION) || "1", 10) || 1) + 1);
  props.setProperty(APICLAY_PROP_CACHE_VERSION, next);
  return { cleared: true, version: next };
}

function clearApiClayCacheWithAlert() {
  clearApiClayCache();
  SpreadsheetApp.getUi().alert("ApiClay response cache cleared.");
}

function buildCacheKey(rawKey) {
  var prefix = "apiclay:v" + getCacheVersion() + ":";
  if (typeof Utilities !== "undefined" && Utilities && typeof Utilities.computeDigest === "function") {
    var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, rawKey);
    var hex = [];
    for (var i = 0; i < bytes.length; i++) {
      var b = bytes[i];
      if (b < 0) b += 256;
      var h = b.toString(16);
      hex.push(h.length === 1 ? "0" + h : h);
    }
    return prefix + hex.join("");
  }
  var h1 = 0x811c9dc5;
  var h2 = 0x811c9dc5;
  for (var j = 0; j < rawKey.length; j++) {
    var c = rawKey.charCodeAt(j);
    h1 ^= c;
    h1 = Math.imul(h1, 0x01000193) >>> 0;
    h2 ^= (c + j) & 0xff;
    h2 = Math.imul(h2, 0x01000193) >>> 0;
  }
  return prefix + h1.toString(16) + "_" + h2.toString(16);
}

function cacheGet(rawKey) {
  var cache = CacheService.getUserCache();
  if (!cache) return null;
  return cache.get(buildCacheKey(rawKey));
}

function cachePut(rawKey, value) {
  var cache = CacheService.getUserCache();
  if (!cache || typeof value !== "string") return;
  if (value.length > APICLAY_MAX_CACHE_VALUE_CHARS) return;
  cache.put(buildCacheKey(rawKey), value, APICLAY_CACHE_TTL_SECONDS);
}

function serializeQueryParams(paramsJson) {
  if (paramsJson === undefined || paramsJson === null || paramsJson === "") {
    return "";
  }
  var obj = paramsJson;
  if (typeof paramsJson === "string") {
    var trimmed = paramsJson.trim();
    if (!trimmed) return "";
    try {
      obj = JSON.parse(trimmed);
    } catch (err) {
      throw new Error("paramsJson must be a valid JSON object (e.g. '{\"q\":\"coffee\"}').");
    }
  }
  if (!obj || typeof obj !== "object" || Array.isArray(obj)) {
    throw new Error("paramsJson must be a JSON object.");
  }
  var keys = Object.keys(obj).sort();
  var parts = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    var v = obj[k];
    if (v === undefined || v === null) continue;
    if (Array.isArray(v)) {
      for (var j = 0; j < v.length; j++) {
        if (v[j] === undefined || v[j] === null) continue;
        var itemVal = typeof v[j] === "object" ? JSON.stringify(v[j]) : String(v[j]);
        parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(itemVal));
      }
    } else {
      var valStr = typeof v === "object" ? JSON.stringify(v) : String(v);
      parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(valStr));
    }
  }
  return parts.join("&");
}

function extractFieldPath(data, fieldPath) {
  if (fieldPath === undefined || fieldPath === null || String(fieldPath).trim() === "") {
    return data;
  }
  var path = String(fieldPath).trim().replace(/^\$\.?/, "");
  if (!path) return data;

  var tokens = [];
  var re = /[^.[\]]+|\[(\d+|"[^"]*"|'[^']*')\]/g;
  var match;
  while ((match = re.exec(path)) !== null) {
    var token = match[1] !== undefined ? match[1].replace(/^['"]|['"]$/g, "") : match[0];
    if (APICLAY_FORBIDDEN_KEYS[token]) {
      throw new Error("Disallowed fieldPath segment: " + token);
    }
    tokens.push(token);
  }

  var current = data;
  for (var i = 0; i < tokens.length; i++) {
    if (current === null || current === undefined) {
      return "";
    }
    var seg = tokens[i];
    if (Array.isArray(current)) {
      var idx = parseInt(seg, 10);
      if (isNaN(idx) || idx < 0 || idx >= current.length) {
        return "";
      }
      current = current[idx];
    } else if (typeof current === "object") {
      if (!Object.prototype.hasOwnProperty.call(current, seg)) {
        return "";
      }
      current = current[seg];
    } else {
      return "";
    }
  }
  return current;
}

function formatForSheetCell(value) {
  if (value === null || value === undefined) {
    return "";
  }
  if (typeof value === "number" || typeof value === "boolean") {
    return value;
  }
  if (typeof value === "string") {
    return truncateCellText(value);
  }
  if (Array.isArray(value)) {
    var allPrimitives = true;
    for (var i = 0; i < value.length; i++) {
      if (value[i] !== null && typeof value[i] === "object") {
        allPrimitives = false;
        break;
      }
    }
    if (allPrimitives) {
      var col = [];
      for (var j = 0; j < value.length; j++) {
        col.push([value[j] === null || value[j] === undefined ? "" : truncateCellText(String(value[j]))]);
      }
      return col.length > 0 ? col : "";
    }
  }
  return truncateCellText(JSON.stringify(value));
}

function truncateCellText(text) {
  if (text.length <= APICLAY_MAX_CELL_CHARS) {
    return text;
  }
  return text.slice(0, APICLAY_MAX_CELL_CHARS - 16) + "\n...[truncated]";
}

function formatApiClayHttpError(status, bodyText) {
  var detail = "";
  try {
    var parsed = JSON.parse(bodyText);
    if (parsed && typeof parsed === "object") {
      detail = parsed.message || parsed.error || parsed.code || "";
    }
  } catch (e) {
    detail = (bodyText || "").slice(0, 200);
  }
  if (status === 401 || status === 403) {
    return "ApiClay authentication failed (" + status + "): " + (detail || "check your API key in the ApiClay sidebar.");
  }
  if (status === 402) {
    return "ApiClay credits exhausted (402). Top up at https://apiclay.com/dashboard/credits (failed calls are never charged).";
  }
  if (status === 429) {
    return "ApiClay rate limit reached (429): " + (detail || "retry shortly.");
  }
  return "ApiClay HTTP " + status + (detail ? ": " + detail : "");
}

/**
 * Shared ApiClay /v1/ REST JSON helper targeting https://api.apiclay.com/v1/*.
 */
function fetchApiClayJson(method, pathAndQuery, bodyObj, useCache) {
  var m = String(method || "GET").trim().toUpperCase();
  var url = APICLAY_BASE_URL + pathAndQuery;
  var cacheKey = "v1:" + m + ":" + url;
  if (useCache && m === "GET") {
    var cached = cacheGet(cacheKey);
    if (cached !== null) {
      return JSON.parse(cached);
    }
  }

  var apiKey = requireApiKey();
  var reqOpts = {
    method: m.toLowerCase(),
    headers: {
      Authorization: "Bearer " + apiKey,
      Accept: "application/json"
    },
    muteHttpExceptions: true
  };
  if (bodyObj !== undefined && bodyObj !== null && (m === "POST" || m === "PUT" || m === "PATCH")) {
    reqOpts.contentType = "application/json";
    reqOpts.payload = JSON.stringify(bodyObj);
  }

  var response = UrlFetchApp.fetch(url, reqOpts);
  var status = response.getResponseCode();
  var text = response.getContentText();
  if (status < 200 || status >= 300) {
    throw new Error(formatApiClayHttpError(status, text));
  }
  if (status === 204 || !text || !text.trim()) {
    return { status: status };
  }
  var parsed = JSON.parse(text);
  if (useCache && m === "GET") {
    cachePut(cacheKey, JSON.stringify(parsed));
  }
  return parsed;
}

/**
 * Invokes any ApiClay MCP JSON-RPC 2.0 tool at POST https://api.apiclay.com/v1/mcp.
 */
function callApiClayMcpTool(toolName, argsObj, useCache) {
  var cleanArgs = argsObj || {};
  var cacheKey = "mcp:" + toolName + ":" + JSON.stringify(cleanArgs);
  if (useCache) {
    var cached = cacheGet(cacheKey);
    if (cached !== null) {
      return JSON.parse(cached);
    }
  }

  var apiKey = requireApiKey();
  var response = UrlFetchApp.fetch(APICLAY_BASE_URL + "/v1/mcp", {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + apiKey,
      Accept: "application/json",
      "MCP-Protocol-Version": "2025-06-18"
    },
    payload: JSON.stringify({
      jsonrpc: "2.0",
      id: 1,
      method: "tools/call",
      params: {
        name: toolName,
        arguments: cleanArgs
      }
    }),
    muteHttpExceptions: true
  });

  var status = response.getResponseCode();
  var text = response.getContentText();
  if (status < 200 || status >= 300) {
    throw new Error(formatApiClayHttpError(status, text));
  }
  var rpcResp = JSON.parse(text);
  if (rpcResp.error) {
    throw new Error("ApiClay MCP error: " + (rpcResp.error.message || "unknown error"));
  }
  var res = rpcResp.result || {};
  var payloadObj;
  if (res.structuredContent) {
    payloadObj = res.structuredContent;
  } else if (res.content && res.content[0] && typeof res.content[0].text === "string") {
    try {
      payloadObj = JSON.parse(res.content[0].text);
    } catch (e) {
      payloadObj = { message: res.content[0].text };
    }
  } else {
    payloadObj = {};
  }
  if (res.isError) {
    var errCode = payloadObj && payloadObj.error && payloadObj.error.code ? payloadObj.error.code : "ERROR";
    var errMsg = (payloadObj && payloadObj.error && payloadObj.error.message) ||
      (payloadObj && payloadObj.message) ||
      (res.content && res.content[0] && res.content[0].text) ||
      "MCP tool call failed";
    throw new Error("ApiClay MCP tool error (" + errCode + "): " + errMsg);
  }
  if (useCache) {
    cachePut(cacheKey, JSON.stringify(payloadObj));
  }
  return payloadObj;
}

function fetchApiClayRoute(route, paramsJson) {
  var cleanRoute = normalizeApiClayRoute(route);
  var queryString = serializeQueryParams(paramsJson);
  var url = APICLAY_BASE_URL + "/v1/api/" + cleanRoute + (queryString ? "?" + queryString : "");
  var cacheKey = "route:" + url;

  var cached = cacheGet(cacheKey);
  if (cached !== null) {
    try {
      return { data: JSON.parse(cached), fromCache: true };
    } catch (e) {
      return { data: cached, fromCache: true };
    }
  }

  var apiKey = requireApiKey();
  var response = UrlFetchApp.fetch(url, {
    method: "get",
    headers: {
      Authorization: "Bearer " + apiKey,
      Accept: "application/json, text/plain;q=0.9, */*;q=0.5"
    },
    muteHttpExceptions: true
  });

  var status = response.getResponseCode();
  var text = response.getContentText();
  if (status < 200 || status >= 300) {
    throw new Error(formatApiClayHttpError(status, text));
  }

  var parsed;
  try {
    parsed = JSON.parse(text);
    cachePut(cacheKey, JSON.stringify(parsed));
    return { data: parsed, fromCache: false };
  } catch (e) {
    cachePut(cacheKey, text);
    return { data: text, fromCache: false };
  }
}

/**
 * Calls any ApiClay marketplace or private API route and optionally extracts a field path.
 *
 * @param {string} route ApiClay route in "vendor/path" format (e.g. "weather/forecast").
 * @param {string} [paramsJson] Optional JSON object string of query parameters.
 * @param {string} [fieldPath] Optional dot/bracket path to extract.
 * @return {*} Extracted value, 2D spill range, or JSON string.
 * @customfunction
 */
function APICLAY(route, paramsJson, fieldPath) {
  var result = fetchApiClayRoute(route, paramsJson);
  var extracted = extractFieldPath(result.data, fieldPath);
  return formatForSheetCell(extracted);
}

function fetchApiClayExtract(targetUrl, format, renderMode) {
  var cleanUrl = validateExtractUrl(targetUrl);
  var cleanFormat = validateHeaderValue(format ? String(format).trim().toLowerCase() : "markdown", "format");
  var cleanRender = validateHeaderValue(renderMode ? String(renderMode).trim().toLowerCase() : "auto", "renderMode");

  var proxyConfig = getEffectiveProxyConfig();
  var endpoint = APICLAY_BASE_URL + "/v1/api/apiclay/extract?url=" + encodeURIComponent(cleanUrl);
  var cacheKey = "extract:" + cleanFormat + ":" + cleanRender + ":" + endpoint;

  var cached = cacheGet(cacheKey);
  if (cached !== null) {
    return { content: cached, fromCache: true };
  }

  var apiKey = requireApiKey();
  var response = UrlFetchApp.fetch(endpoint, {
    method: "get",
    headers: {
      Authorization: "Bearer " + apiKey,
      "X-Proxy-Config": proxyConfig,
      "X-ApiClay-Html": cleanFormat,
      "X-ApiClay-Render": cleanRender
    },
    muteHttpExceptions: true
  });

  var status = response.getResponseCode();
  var text = response.getContentText();
  if (status < 200 || status >= 300) {
    throw new Error(formatApiClayHttpError(status, text));
  }

  cachePut(cacheKey, text);
  return { content: text, fromCache: false };
}

/**
 * Extracts clean Markdown, text, links, or structured JSON from any public webpage via ApiClay.
 *
 * @param {string} url Public http:// or https:// URL to extract.
 * @param {string} [format="markdown"] Output format: markdown, text, json, semantic_tree, links, xhr_json, or page_json.
 * @return {string} Extracted content (cached per user to save credits).
 * @customfunction
 */
function APICLAY_EXTRACT(url, format) {
  var result = fetchApiClayExtract(url, format || "markdown", "auto");
  return truncateCellText(result.content);
}

/**
 * Searches the ApiClay marketplace via REST GET /v1/catalog/search (free - 0 credits).
 */
function searchApiClayCatalog(query, limit, category, datasourceType) {
  var q = query === undefined || query === null ? "" : String(query).trim();
  var lim = 10;
  if (limit !== undefined && limit !== null && limit !== "") {
    if (typeof limit === "boolean") {
      throw new Error("limit must be a positive integer.");
    }
    var parsedLim = Number(limit);
    if (!Number.isInteger(parsedLim) || parsedLim < 1) {
      throw new Error("limit must be a positive integer.");
    }
    lim = parsedLim;
  }
  var params = { limit: lim };
  if (q) params.q = q;
  if (category && String(category).trim()) params.category = String(category).trim();
  if (datasourceType && String(datasourceType).trim()) params.datasource_type = String(datasourceType).trim();
  var qs = serializeQueryParams(params);
  return fetchApiClayJson("GET", "/v1/catalog/search" + (qs ? "?" + qs : ""), null, true);
}

/**
 * Searches the ApiClay marketplace via GET /v1/catalog/search (free - 0 credits).
 *
 * @param {string} [query] Search keywords (leave empty to list available APIs).
 * @param {number} [limit=10] Maximum results to return (1-50).
 * @return {Array<Array<*>>} Table of matching ApiClay APIs.
 * @customfunction
 */
function APICLAY_SEARCH(query, limit) {
  var payloadObj = searchApiClayCatalog(query, limit);
  var rows = [["Vendor", "Title", "Category", "Datasource", "Credits/Call", "Routes"]];
  var items = payloadObj.results || [];
  for (var i = 0; i < items.length; i++) {
    var item = items[i] || {};
    var credits = item.pricing && item.pricing.credits_per_call !== undefined ? item.pricing.credits_per_call : "";
    rows.push([
      item.vendor || "",
      item.title || "",
      item.category || "",
      item.datasource_type || "",
      credits,
      item.route_count !== undefined ? item.route_count : ""
    ]);
  }
  return rows;
}

/**
 * Inspects a vendor's API via REST GET /v1/catalog/<vendor> (free - 0 credits).
 */
function describeApiClayVendor(vendor) {
  var cleanVendor = validateVendorName(vendor);
  return fetchApiClayJson("GET", "/v1/catalog/" + encodeURIComponent(cleanVendor), null, true);
}

/**
 * Describes a vendor's ApiClay API routes and pricing via GET /v1/catalog/<vendor> (free - 0 credits).
 *
 * @param {string} vendor ApiClay vendor username (from =APICLAY_SEARCH).
 * @return {Array<Array<*>>} Table of routes, methods, names, and pricing.
 * @customfunction
 */
function APICLAY_DESCRIBE(vendor) {
  var desc = describeApiClayVendor(vendor);
  var credits = desc.pricing && desc.pricing.credits_per_call !== undefined ? desc.pricing.credits_per_call : "";
  var rows = [["Method", "Path", "Kind", "Name", "Credits/Call"]];
  var routes = Array.isArray(desc.routes) ? desc.routes : [];
  for (var i = 0; i < routes.length; i++) {
    var r = routes[i] || {};
    rows.push([
      r.method || "GET",
      r.path || "",
      r.kind || desc.datasource_type || "",
      r.name || "",
      credits
    ]);
  }
  return rows;
}

/**
 * Returns live account balance, 30-day spend totals, and per-vendor spend via GET /v1/account/status (free).
 */
function getApiClayAccountStatus(tz, includeAnalytics) {
  var params = {};
  if (tz && String(tz).trim()) params.tz = String(tz).trim();
  if (includeAnalytics) params.include_analytics = "1";
  var qs = serializeQueryParams(params);
  return fetchApiClayJson("GET", "/v1/account/status" + (qs ? "?" + qs : ""), null, false);
}

/**
 * Returns the caller's live ApiClay credit balance via GET /v1/account/status (free).
 *
 * @return {number} Current credit balance.
 * @customfunction
 */
function APICLAY_BALANCE() {
  var status = getApiClayAccountStatus("UTC", false);
  return status && status.balance !== undefined ? status.balance : 0;
}

/**
 * Returns live proxy pool pricing and browser/CAPTCHA fees via GET /v1/pricing/catalog (free).
 */
function getApiClayPricingCatalog() {
  return fetchApiClayJson("GET", "/v1/pricing/catalog", null, true);
}

/**
 * Lists your ApiClay Client Apps or inspects one Client App via MCP (free - 0 credits).
 * Note: apiclay_client_apps_list omits per-app routes in list view and returns full routes when appId is passed.
 *
 * @param {string} [appId] Optional Client App ID (app_...) to inspect one app, routes, and today's usage.
 * @return {Array<Array<*>>} Table of Client Apps or single-app details.
 * @customfunction
 */
function APICLAY_CLIENT_APPS(appId) {
  var cleanId = appId ? validateClientAppId(appId) : "";
  var data = listApiClayClientApps(cleanId || null, null);
  if (cleanId && data.app) {
    var a = data.app;
    var today = data.today || {};
    return [
      ["App ID", "Name", "Platform", "Paused", "Routes", "Web Origins", "Today Calls", "Today Errors", "Credits Left"],
      [
        a.app_id || cleanId,
        a.name || "",
        a.platform || "",
        Boolean(a.paused),
        Array.isArray(a.routes) ? a.routes.length : 0,
        Array.isArray(a.web_origins) ? a.web_origins.join(", ") : "",
        today.calls !== undefined ? today.calls : 0,
        today.errors !== undefined ? today.errors : 0,
        data.credits_left !== undefined ? data.credits_left : ""
      ]
    ];
  }
  var rows = [["App ID", "Name", "Platform", "Paused", "Web Origins", "Local Cap/hr", "Spend Alert/day"]];
  var apps = Array.isArray(data.apps) ? data.apps : [];
  for (var i = 0; i < apps.length; i++) {
    var item = apps[i] || {};
    rows.push([
      item.app_id || "",
      item.name || "",
      item.platform || "",
      Boolean(item.paused),
      Array.isArray(item.web_origins) ? item.web_origins.join(", ") : "",
      item.local_calls_per_hour !== undefined ? item.local_calls_per_hour : "",
      item.spend_alert_credits_per_day !== undefined ? item.spend_alert_credits_per_day : ""
    ]);
  }
  return rows;
}

function listApiClayClientApps(appId, cursor) {
  var args = {};
  if (appId) args.app_id = validateClientAppId(appId);
  if (cursor) args.cursor = String(cursor).trim();
  return callApiClayMcpTool("apiclay_client_apps_list", args, false);
}

function createApiClayClientApp(options) {
  options = options || {};
  var name = String(options.name || "").trim();
  if (!name) {
    throw new Error("Client App name is required.");
  }
  var platform = String(options.platform || "web").trim().toLowerCase();
  if (!platform) {
    throw new Error("platform is required.");
  }
  var routes = validateClientAppRoutes(options.routes);
  var reqId = validateHeaderValue(
    options.request_id || options.requestId || ("gs_" + String(Date.now()) + "_" + Math.floor(Math.random() * 100000)),
    "request_id"
  );
  var args = {
    request_id: reqId,
    name: name,
    platform: platform,
    routes: routes
  };
  var origins = options.web_origins || options.webOrigins;
  if (origins && origins.length > 0) {
    args.web_origins = validateWebOrigins(origins);
  }
  return callApiClayMcpTool("apiclay_client_app_create", args, false);
}

function addApiClayClientAppRoutes(options) {
  options = options || {};
  var appId = validateClientAppId(options.app_id || options.appId);
  var args = { app_id: appId };
  if (options.routes && options.routes.length > 0) {
    args.routes = validateClientAppRoutes(options.routes);
  }
  var origins = options.web_origins || options.webOrigins;
  if (origins && origins.length > 0) {
    args.web_origins = validateWebOrigins(origins);
  }
  if (!args.routes && !args.web_origins) {
    throw new Error("Provide at least one route or web_origin to add.");
  }
  return callApiClayMcpTool("apiclay_client_app_add", args, false);
}

function updateApiClayClientApp(options) {
  options = options || {};
  var appId = validateClientAppId(options.app_id || options.appId);
  var args = { app_id: appId };
  if (typeof options.paused === "boolean") {
    args.paused = options.paused;
  }
  var remRoutes = options.remove_routes || options.removeRoutes;
  if (remRoutes && remRoutes.length > 0) {
    args.remove_routes = validateClientAppRoutes(remRoutes);
  }
  var remOrigins = options.remove_web_origins || options.removeWebOrigins;
  if (remOrigins && remOrigins.length > 0) {
    args.remove_web_origins = validateWebOrigins(remOrigins);
  }
  var localLimit = options.local_calls_per_hour !== undefined ? options.local_calls_per_hour : options.localCallsPerHour;
  if (localLimit !== undefined && localLimit !== null && localLimit !== "") {
    if (typeof localLimit === "boolean") {
      throw new Error("local_calls_per_hour must be a non-negative integer.");
    }
    var parsedLimit = Number(localLimit);
    if (!Number.isInteger(parsedLimit) || parsedLimit < 0) {
      throw new Error("local_calls_per_hour must be a non-negative integer.");
    }
    args.local_calls_per_hour = parsedLimit;
  }
  var spendAlert = options.spend_alert_credits_per_day !== undefined ? options.spend_alert_credits_per_day : options.spendAlertCreditsPerDay;
  if (spendAlert !== undefined && spendAlert !== null && spendAlert !== "") {
    if (typeof spendAlert === "boolean") {
      throw new Error("spend_alert_credits_per_day must be a non-negative number.");
    }
    var parsedAlert = Number(spendAlert);
    if (!Number.isFinite(parsedAlert) || parsedAlert < 0) {
      throw new Error("spend_alert_credits_per_day must be a non-negative number.");
    }
    args.spend_alert_credits_per_day = parsedAlert;
  }
  if (Object.keys(args).length <= 1) {
    throw new Error("Provide at least one field to update.");
  }
  return callApiClayMcpTool("apiclay_client_app_update", args, false);
}

function callApiClayViaMcp(options) {
  options = options || {};
  var vendor = validateVendorName(options.vendor);
  var routePath = String(options.path || "").trim();
  if (!routePath) {
    throw new Error("path is required.");
  }
  normalizeApiClayRoute(vendor + "/" + routePath.replace(/^\/+/, ""));
  var method = validateHttpMethod(options.method, "GET");
  var args = { vendor: vendor, path: routePath, method: method };
  if (options.query !== undefined && options.query !== null) {
    if (typeof options.query !== "object" || Array.isArray(options.query)) {
      throw new Error("query must be a plain object.");
    }
    var cleanQuery = {};
    var qKeys = Object.keys(options.query);
    for (var i = 0; i < qKeys.length; i++) {
      var qv = options.query[qKeys[i]];
      if (qv !== undefined && qv !== null) cleanQuery[qKeys[i]] = String(qv);
    }
    args.query = cleanQuery;
  }
  if (options.body !== undefined && options.body !== null) {
    if (typeof options.body !== "object" || Array.isArray(options.body)) {
      throw new Error("body must be a JSON object.");
    }
    args.body = options.body;
  }
  if (options.headers !== undefined && options.headers !== null) {
    if (typeof options.headers !== "object" || Array.isArray(options.headers)) {
      throw new Error("headers must be a plain object.");
    }
    var cleanHeaders = {};
    var hKeys = Object.keys(options.headers);
    for (var j = 0; j < hKeys.length; j++) {
      var hk = String(hKeys[j]).trim();
      var lower = hk.toLowerCase();
      if (lower === "authorization" || lower === "token" || lower === "cookie" || lower === "host") {
        throw new Error("Header '" + hk + "' cannot be forwarded via apiclay_call_api.");
      }
      var hv = options.headers[hKeys[j]];
      if (hv !== undefined && hv !== null) {
        var hvStr = String(hv);
        if (/[\r\n\x00]/.test(hk + hvStr)) throw new Error("Invalid header characters.");
        cleanHeaders[hk] = hvStr;
      }
    }
    args.headers = cleanHeaders;
  }
  return callApiClayMcpTool("apiclay_call_api", args, false);
}

function callAsApiClayClientApp(options) {
  options = options || {};
  var appId = validateClientAppId(options.app_id || options.appId);
  var vendor = validateClientAppVendor(options.vendor);
  var routePath = String(options.path || "").trim();
  if (!routePath) {
    throw new Error("path is required.");
  }
  normalizeApiClayRoute(vendor + "/" + routePath.replace(/^\/+/, ""));
  var method = validateHttpMethod(options.method, "GET");
  var args = {
    app_id: appId,
    vendor: vendor,
    path: routePath,
    method: method
  };
  if (options.query !== undefined && options.query !== null) {
    if (typeof options.query !== "object" || Array.isArray(options.query)) {
      throw new Error("query must be a plain object.");
    }
    var cleanQuery = {};
    var qKeys = Object.keys(options.query);
    for (var i = 0; i < qKeys.length; i++) {
      var qv = options.query[qKeys[i]];
      if (qv !== undefined && qv !== null) cleanQuery[qKeys[i]] = String(qv);
    }
    args.query = cleanQuery;
  }
  if (options.body !== undefined && options.body !== null) {
    if (typeof options.body !== "object" || Array.isArray(options.body)) {
      throw new Error("body must be a JSON object.");
    }
    args.body = options.body;
  }
  return callApiClayMcpTool("apiclay_client_app_call", args, false);
}

// ── Native /v1/websets bulk enrichment ───────────────────────────────────────

function createApiClayWebset(payload) {
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
    throw new Error("Webset payload must be an object.");
  }
  if (!Array.isArray(payload.rows) || payload.rows.length === 0) {
    throw new Error("Webset rows must be a non-empty array.");
  }
  return fetchApiClayJson("POST", "/v1/websets", payload, false);
}

function listApiClayWebsets() {
  return fetchApiClayJson("GET", "/v1/websets", null, false);
}

function getApiClayWebsetStatus(websetId) {
  var id = validateBridgeId(websetId, "websetId");
  return fetchApiClayJson("GET", "/v1/websets/" + id, null, false);
}

function getApiClayWebsetRows(websetId, offset, limit) {
  var id = validateBridgeId(websetId, "websetId");
  var off = 0;
  if (offset !== undefined && offset !== null && offset !== "") {
    if (typeof offset === "boolean" || !Number.isInteger(Number(offset)) || Number(offset) < 0) {
      throw new Error("offset must be a non-negative integer.");
    }
    off = Number(offset);
  }
  var lim = 100;
  if (limit !== undefined && limit !== null && limit !== "") {
    if (typeof limit === "boolean" || !Number.isInteger(Number(limit)) || Number(limit) < 1) {
      throw new Error("limit must be a positive integer.");
    }
    lim = Number(limit);
  }
  var qs = serializeQueryParams({ offset: off, limit: lim });
  return fetchApiClayJson("GET", "/v1/websets/" + id + "/rows?" + qs, null, false);
}

function exportApiClayWebsetCsv(websetId) {
  var id = validateBridgeId(websetId, "websetId");
  return fetchApiClayJson("GET", "/v1/websets/" + id + "/export.csv", null, false);
}

function controlApiClayWebset(websetId, action, bodyObj) {
  var id = validateBridgeId(websetId, "websetId");
  var act = validateSafeSegment(String(action || "").trim().toLowerCase(), "action");
  return fetchApiClayJson("POST", "/v1/websets/" + id + "/" + act, bodyObj || {}, false);
}

/**
 * Bulk-enriches the selected column using ApiClay's native server-side /v1/websets
 * engine (POST /v1/websets -> poll GET /v1/websets/<id> -> page GET /v1/websets/<id>/rows).
 */
function enrichSelectedRange(options) {
  options = options || {};
  var mode = options.mode === "extract" ? "extract" : "route";
  var offset = parseInt(options.outputColumnOffset, 10);
  if (isNaN(offset) || offset === 0) offset = 1;
  var maxRows = parseInt(options.maxRows, 10);
  if (isNaN(maxRows) || maxRows < 1) maxRows = 100;
  var concurrency = 8;
  if (options.concurrency !== undefined && options.concurrency !== null && options.concurrency !== "") {
    if (typeof options.concurrency === "boolean" || !Number.isInteger(Number(options.concurrency)) || Number(options.concurrency) < 1) {
      throw new Error("concurrency must be a positive integer.");
    }
    concurrency = Number(options.concurrency);
  }

  var vendor = "";
  var routePath = "";
  var paramName = "";
  var staticParams = {};
  if (mode === "route") {
    var normalized = normalizeApiClayRoute(options.route);
    var slash = normalized.indexOf("/");
    vendor = normalized.slice(0, slash);
    routePath = "/" + normalized.slice(slash + 1);
    paramName = String(options.paramName || "").trim();
    if (!paramName) {
      throw new Error("Input parameter name is required for route enrichment.");
    }
    if (options.staticParamsJson && String(options.staticParamsJson).trim()) {
      staticParams = JSON.parse(options.staticParamsJson);
      if (!staticParams || typeof staticParams !== "object" || Array.isArray(staticParams)) {
        throw new Error("Static params must be a JSON object.");
      }
    }
  }

  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) {
    throw new Error("Select a column of input cells before running bulk enrichment.");
  }

  var numRows = Math.min(range.getNumRows(), maxRows);
  var startRow = range.getRow();
  var startCol = range.getColumn();
  var targetCol = startCol + offset;
  if (targetCol < 1) {
    throw new Error("Output column offset points before column A.");
  }

  var inputValues = sheet.getRange(startRow, startCol, numRows, 1).getValues();
  var seedRows = [];
  var sheetRowIndices = [];
  var skipped = 0;

  for (var r = 0; r < numRows; r++) {
    var cellVal = inputValues[r][0];
    var inputStr = cellVal === null || cellVal === undefined ? "" : String(cellVal).trim();
    if (!inputStr) {
      skipped++;
      continue;
    }
    if (mode === "extract") {
      validateExtractUrl(inputStr);
      seedRows.push({ url: inputStr });
    } else {
      var rowObj = { input: inputStr };
      var sKeys = Object.keys(staticParams);
      for (var k = 0; k < sKeys.length; k++) {
        rowObj["p_" + sKeys[k]] = staticParams[sKeys[k]];
      }
      seedRows.push(rowObj);
    }
    sheetRowIndices.push(r);
  }

  if (seedRows.length === 0) {
    return {
      websetId: "",
      status: "completed",
      processed: 0,
      succeeded: 0,
      skipped: skipped,
      failed: 0,
      errors: []
    };
  }

  var websetBody = {
    name: String(options.jobName || ("Sheets " + mode + " (" + seedRows.length + " rows)")),
    kind: mode,
    rows: seedRows,
    concurrency: concurrency
  };
  if (options.maxCostCredits !== undefined && options.maxCostCredits !== null && options.maxCostCredits !== "") {
    if (typeof options.maxCostCredits === "boolean") {
      throw new Error("maxCostCredits must be a positive number.");
    }
    var cap = Number(options.maxCostCredits);
    if (!Number.isFinite(cap) || cap <= 0) {
      throw new Error("maxCostCredits must be a positive number.");
    }
    websetBody.max_cost_credits = cap;
  }

  if (mode === "extract") {
    var fmt = validateHeaderValue(String(options.format || "markdown").trim().toLowerCase(), "format");
    websetBody.extract = {
      output_mode: fmt,
      render_mode: validateHeaderValue(String(options.renderMode || "auto").trim().toLowerCase(), "renderMode"),
      proxy: toWebsetProxyConfig(getEffectiveProxyConfig())
    };
  } else {
    var mapping = [{ column: "input", target: "query", name: paramName }];
    var stKeys = Object.keys(staticParams);
    for (var m = 0; m < stKeys.length; m++) {
      mapping.push({ column: "p_" + stKeys[m], target: "query", name: stKeys[m] });
    }
    websetBody.target = {
      vendor: vendor,
      path: routePath,
      method: "GET"
    };
    websetBody.mapping = mapping;
  }

  var created = createApiClayWebset(websetBody);
  var websetId = validateBridgeId(created.webset_id || (created.webset && created.webset.webset_id), "webset_id");
  var pollLimit = parseInt(options.maxPollAttempts, 10);
  if (isNaN(pollLimit) || pollLimit < 1) pollLimit = APICLAY_WEBSET_POLL_MAX_ATTEMPTS;
  var pollDelay = parseInt(options.pollDelayMs, 10);
  if (isNaN(pollDelay) || pollDelay < 0) pollDelay = APICLAY_WEBSET_POLL_DELAY_MS;

  var detail = created.webset || created;
  var status = String(detail.status || "queued");
  for (var attempt = 0; attempt < pollLimit; attempt++) {
    if (status === "completed" || status === "failed" || status === "cancelled" || status === "paused") {
      break;
    }
    if (pollDelay > 0 && typeof Utilities !== "undefined" && Utilities && typeof Utilities.sleep === "function") {
      Utilities.sleep(pollDelay);
    }
    var polled = getApiClayWebsetStatus(websetId);
    detail = polled.webset || polled;
    status = String(detail.status || status);
  }

  var outputValues = [];
  for (var init = 0; init < numRows; init++) {
    outputValues.push([""]);
  }

  var summary = {
    websetId: websetId,
    status: status,
    processed: 0,
    succeeded: 0,
    skipped: skipped,
    failed: 0,
    spentCredits: detail.spent_credits !== undefined ? detail.spent_credits : 0,
    errors: []
  };

  if (status === "completed" || status === "paused" || status === "cancelled" || status === "failed") {
    var nextOffset = 0;
    var fetchedRows = 0;
    while (fetchedRows < seedRows.length) {
      var page = getApiClayWebsetRows(websetId, nextOffset, Math.min(APICLAY_WEBSET_ROWS_PAGE, seedRows.length - fetchedRows));
      var rowsList = Array.isArray(page.rows) ? page.rows : [];
      if (rowsList.length === 0) break;
      for (var p = 0; p < rowsList.length; p++) {
        var rowItem = rowsList[p] || {};
        var seedIdx = typeof rowItem.index === "number" ? rowItem.index : fetchedRows;
        var sheetRowOffset = sheetRowIndices[seedIdx];
        if (sheetRowOffset === undefined) continue;
        summary.processed++;
        if (rowItem.error || rowItem.status === "failed") {
          summary.failed++;
          var rowErr = String(rowItem.error || "Row failed");
          if (summary.errors.length < 10) {
            summary.errors.push("Row " + (startRow + sheetRowOffset) + ": " + rowErr);
          }
          outputValues[sheetRowOffset] = ["ERROR: " + rowErr];
        } else {
          var extracted = mode === "route" ? extractFieldPath(rowItem.result, options.fieldPath) : rowItem.result;
          var formatted = formatForSheetCell(extracted);
          if (Array.isArray(formatted)) {
            formatted = truncateCellText(JSON.stringify(extracted));
          }
          summary.succeeded++;
          outputValues[sheetRowOffset] = [formatted];
        }
        fetchedRows++;
      }
      if (page.next_offset !== undefined && page.next_offset !== null && page.next_offset > nextOffset) {
        nextOffset = page.next_offset;
      } else {
        nextOffset += rowsList.length;
      }
      if (rowsList.length < APICLAY_WEBSET_ROWS_PAGE && (page.next_offset === undefined || page.next_offset === null)) {
        break;
      }
    }
    sheet.getRange(startRow, targetCol, numRows, 1).setValues(outputValues);
  }

  return summary;
}

// -- Monitors (/v1/monitors) ------------------------------------------------

function listApiClayMonitors(monitorId) {
  if (monitorId) {
    return fetchApiClayJson("GET", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId"), null, false);
  }
  return fetchApiClayJson("GET", "/v1/monitors", null, false);
}

function createApiClayMonitor(payload) {
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
    throw new Error("Monitor payload must be an object.");
  }
  return fetchApiClayJson("POST", "/v1/monitors", payload, false);
}

function updateApiClayMonitor(monitorId, payload) {
  var id = validateBridgeId(monitorId, "monitorId");
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
    throw new Error("Monitor payload must be an object.");
  }
  return fetchApiClayJson("PUT", "/v1/monitors/" + id, payload, false);
}

function deleteApiClayMonitor(monitorId) {
  return fetchApiClayJson("DELETE", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId"), null, false);
}

function runApiClayMonitor(monitorId) {
  return fetchApiClayJson("POST", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId") + "/run", {}, false);
}

function getApiClayMonitorDeliveries(monitorId) {
  return fetchApiClayJson("GET", "/v1/monitors/" + validateBridgeId(monitorId, "monitorId") + "/deliveries", null, false);
}

/**
 * Inspects the active spreadsheet and returns metadata & steps to publish it as a
 * monetized REST + MCP API on ApiClay.
 */
function getPublishSheetInfo() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var lastCol = Math.min(sheet.getLastColumn(), 50);
  var lastRow = sheet.getLastRow();
  var headers = [];
  if (lastCol > 0 && lastRow > 0) {
    var rawHeaders = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
    for (var i = 0; i < rawHeaders.length; i++) {
      var h = String(rawHeaders[i] || "").trim();
      if (h) headers.push(h);
    }
  }
  return {
    spreadsheetId: ss.getId(),
    spreadsheetName: ss.getName(),
    sheetName: sheet.getName(),
    rowCount: Math.max(0, lastRow - 1),
    headers: headers,
    publishUrl: "https://apiclay.com/dashboard/company/add",
    suggestedEndpointExample: APICLAY_BASE_URL + "/v1/api/<your-vendor>/" + encodeURIComponent(sheet.getName().toLowerCase().replace(/[^a-z0-9_-]+/g, "_")),
    steps: [
      "Open ApiClay Publisher Studio at https://apiclay.com/dashboard/company/add and select Excel / CSV as your datasource, then paste this Google Sheet URL.",
      "For private sheets, share this spreadsheet (ID: " + ss.getId() + ") as Viewer with the ApiClay Google service account email displayed in the studio.",
      "Select the '" + sheet.getName() + "' tab, choose queryable columns (" + (headers.slice(0, 5).join(", ") || "row 1 headers") + "), and configure row limits.",
      "Set free trial requests, subscription tiers, or pay-as-you-go credit pricing, then publish as a private or public REST + MCP API."
    ]
  };
}

if (typeof module !== "undefined" && module.exports) {
  module.exports = {
    APICLAY_BASE_URL: APICLAY_BASE_URL,
    APICLAY_DEFAULT_PROXY_CONFIG: APICLAY_DEFAULT_PROXY_CONFIG,
    onInstall: onInstall,
    onOpen: onOpen,
    buildHomepage: buildHomepage,
    showSidebar: showSidebar,
    normalizeApiClayRoute: normalizeApiClayRoute,
    validateExtractUrl: validateExtractUrl,
    validateProxyConfigJson: validateProxyConfigJson,
    toWebsetProxyConfig: toWebsetProxyConfig,
    validateVendorName: validateVendorName,
    validateClientAppVendor: validateClientAppVendor,
    validateBridgeId: validateBridgeId,
    validateClientAppId: validateClientAppId,
    validateClientAppRoutes: validateClientAppRoutes,
    validateWebOrigins: validateWebOrigins,
    saveApiKey: saveApiKey,
    clearApiKey: clearApiKey,
    maskApiKey: maskApiKey,
    getApiKeyStatus: getApiKeyStatus,
    saveProxyConfig: saveProxyConfig,
    requireApiKey: requireApiKey,
    clearApiClayCache: clearApiClayCache,
    buildCacheKey: buildCacheKey,
    serializeQueryParams: serializeQueryParams,
    extractFieldPath: extractFieldPath,
    formatForSheetCell: formatForSheetCell,
    fetchApiClayJson: fetchApiClayJson,
    callApiClayMcpTool: callApiClayMcpTool,
    APICLAY: APICLAY,
    APICLAY_EXTRACT: APICLAY_EXTRACT,
    APICLAY_SEARCH: APICLAY_SEARCH,
    APICLAY_DESCRIBE: APICLAY_DESCRIBE,
    APICLAY_BALANCE: APICLAY_BALANCE,
    APICLAY_CLIENT_APPS: APICLAY_CLIENT_APPS,
    searchApiClayCatalog: searchApiClayCatalog,
    describeApiClayVendor: describeApiClayVendor,
    getApiClayAccountStatus: getApiClayAccountStatus,
    getApiClayPricingCatalog: getApiClayPricingCatalog,
    callApiClayViaMcp: callApiClayViaMcp,
    listApiClayClientApps: listApiClayClientApps,
    createApiClayClientApp: createApiClayClientApp,
    addApiClayClientAppRoutes: addApiClayClientAppRoutes,
    updateApiClayClientApp: updateApiClayClientApp,
    callAsApiClayClientApp: callAsApiClayClientApp,
    createApiClayWebset: createApiClayWebset,
    listApiClayWebsets: listApiClayWebsets,
    getApiClayWebsetStatus: getApiClayWebsetStatus,
    getApiClayWebsetRows: getApiClayWebsetRows,
    exportApiClayWebsetCsv: exportApiClayWebsetCsv,
    controlApiClayWebset: controlApiClayWebset,
    enrichSelectedRange: enrichSelectedRange,
    listApiClayMonitors: listApiClayMonitors,
    createApiClayMonitor: createApiClayMonitor,
    updateApiClayMonitor: updateApiClayMonitor,
    deleteApiClayMonitor: deleteApiClayMonitor,
    runApiClayMonitor: runApiClayMonitor,
    getApiClayMonitorDeliveries: getApiClayMonitorDeliveries,
    getPublishSheetInfo: getPublishSheetInfo
  };
}
