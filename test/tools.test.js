"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const { fakeGoogle } = require("./fake-sheet.js");

const read = (name) => fs.readFileSync(path.join(__dirname, "..", name), "utf8");
const plain = (value) => JSON.parse(JSON.stringify(value));

function open(options) {
  const fake = fakeGoogle({ answer: () => { throw new Error("No call was expected."); }, ...options });
  const box = { ...fake.services, console };
  vm.createContext(box);
  vm.runInContext(read("Code.gs"), box);
  vm.runInContext(read("Tools.gs"), box);
  box.saveApiKey("apiclay_test_key_1234");
  return { gs: box, ...fake };
}

const input = (name, more) => ({ name, type: "string", required: true, column: "", value: "", ...more });
const SHOP = () => [["Name", "Price", "Id"], ["Cup", 12.5, 7], ["", "", ""], ["Pot \"big\"", "ask us", 9]];

test("a formula reads its own row, keeps quotes and stays empty without input", () => {
  const { gs } = open({ cells: SHOP() });
  const form = { route: "acme/find", method: "GET", inputs: [input("q", { column: "A" }), input("limit", { value: "5", required: false })] };
  assert.equal(gs.buildApiClayFormula(form, "data[0].name", 2),
    '=IF(A2="","",APICLAY("acme/find","{""q"":"""&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A2,"\\","\\\\"),"""","\\"""),CHAR(10),"\\n")&""",""limit"":""5""}","data[0].name"))');
  assert.equal(gs.buildApiClayFormula({ route: "acme/users/{id}", inputs: [input("id", { column: "C" })] }, "", 4),
    '=IF(C4="","",APICLAY("acme/users/{id}","{""id"":"""&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(C4,"\\","\\\\"),"""","\\"""),CHAR(10),"\\n")&"""}"))');
  assert.equal(gs.buildApiClayFormula({ route: "acme/users/{id}", inputs: [input("id", { value: "a b" })] }, "", 4), '=APICLAY("acme/users/{id}","{""id"":""a b""}")');
  assert.throws(() => gs.buildApiClayFormula({ ...form, method: "POST" }, "", 2), /only use GET/);
});

test("the formula asks before it replaces a cell and never reads its own column", () => {
  const { gs, select, formulas, grid } = open({ cells: SHOP() });
  const form = { route: "acme/find", inputs: [input("q", { column: "A" })] };
  select(2, 2);
  assert.deepEqual(plain(gs.insertApiClayFormula(form, ["a", "b"], false)), { filled: 2 });
  assert.equal(gs.insertApiClayFormula(form, ["a", "b"], true).count, 2);
  assert.match(formulas["2:3"], /,"b"\)\)$/);
  // A formula that shows nothing now is still something to replace.
  grid[1][1] = grid[1][2] = "";
  assert.deepEqual(plain(gs.insertApiClayFormula(form, ["a", "b"], false)), { filled: 2 });
  select(2, 1);
  assert.throws(() => gs.insertApiClayFormula(form, [], true), /also reads/);
  select(1, 5);
  assert.throws(() => gs.insertApiClayFormula(form, [], true), /below the header/);
});

test("one answer: a POST body keeps numbers, true/false and lists, a value of the address goes as an input", () => {
  const { gs, calls } = open({ cells: SHOP(), answer: () => ({ body: { ok: true } }) });
  const got = gs.getOneAnswer({ route: "acme/users/{id}/orders", method: "POST", rows: "all", inputs: [
    input("id", { column: "C" }), input("price", { column: "B", type: "number" }), input("count", { value: "3", type: "integer" }),
    input("paid", { value: "false", type: "boolean" }), input("tags", { value: '["a"]', type: "array" }), input("code", { value: "007" }),
  ] });
  assert.equal(got.row, 2);
  assert.equal(calls[0].url, "https://api.apiclay.com/v1/api/acme/users/%7Bid%7D/orders");
  assert.deepEqual(calls[0].body, { id: "7", price: 12.5, count: 3, paid: false, tags: ["a"], code: "007" });
});

test("a job sends several columns with their types and writes several values in the right rows", () => {
  let job = null;
  const { gs, grid, calls, state } = open({ cells: SHOP(), answer: (call) => {
    if (call.url.endsWith("/v1/catalog/acme")) return { body: { pricing: { credits_per_call: 0.002 } } };
    if (call.method === "POST" && call.url.endsWith("/v1/websets")) { job = call.body; return { status: 201, body: { webset_id: "job1" } }; }
    if (call.url.includes("/job1/rows")) return { body: { rows: [
      { index: 0, status: "ok", result: { title: "=HYPERLINK(1)", stock: 4 } }, { index: 1, status: "failed", error: "Upstream 404" }] } };
    return { body: { webset: { webset_id: "job1", status: "done" } } };
  } });
  const form = { route: "acme/find/{id}", method: "POST", rows: "all", inputs: [input("id", { column: "C" }), input("q.name", { column: "A" }), input("max", { value: "2", type: "integer" })] };
  const check = gs.checkApiClayRows(form, ["title", "stock"]);
  assert.deepEqual(plain(check), { rows: 2, skipped: 1, price: 0.002, total: 0.004, from: "D", to: "E", filled: 0 });
  assert.throws(() => gs.startApiClayRows(form, ["title"], "", false), /most credits/);
  assert.equal(job, null);
  state.maxColumns = 3;
  gs.startApiClayRows(form, ["title", "stock"], "0,5", false);
  assert.deepEqual(plain(job.rows), [{ id: "7", q_name: "Cup", max: 2 }, { id: "9", q_name: 'Pot "big"', max: 2 }]);
  assert.deepEqual(plain(job.mapping), [{ column: "id", target: "body", name: "id" }, { column: "q_name", target: "body", name: "q.name" }, { column: "max", target: "body", name: "max" }]);
  assert.deepEqual(plain(job.target), { vendor: "acme", path: "find/%7Bid%7D", method: "POST" });
  assert.equal(job.max_cost_credits, 0.5);
  assert.deepEqual(grid[0].slice(3), ["title", "stock"]);
  assert.equal(gs.countWaitingJobs(), 1);

  grid[1][0] = "Other";
  assert.equal(gs.checkAndWriteApiClayWebset("job1").moved, true);
  assert.equal(grid[1][3], undefined);
  grid[1][0] = "Cup";
  assert.equal(gs.checkAndWriteApiClayWebset("job1").wroteRows, 2);
  assert.deepEqual(grid[1].slice(3), ["=HYPERLINK(1)", 4]);
  assert.deepEqual(grid[3].slice(3), ["ERROR: Upstream 404", ""]);
  assert.equal(gs.countWaitingJobs(), 0);
  assert.ok(calls.every((call) => call.url.startsWith("https://api.apiclay.com/")));
});

test("an answer that the job cut off shows an error, not an empty cell", () => {
  const { gs, grid } = open({ cells: [["Name"], ["a"], ["b"]], answer: (call) => {
    if (call.url.endsWith("/v1/catalog/acme")) return { body: { pricing: { credits_per_call: 0.002 } } };
    if (call.method === "POST") return { status: 201, body: { webset_id: "cut1" } };
    if (call.url.includes("/rows")) return { body: { rows: [{ index: 0, status: "ok", truncated: true, result: '{"html":"cut of' }, { index: 1, status: "ok", result: { stats: { nodes: 5 }, name: "b" } }] } };
    return { body: { webset: { webset_id: "cut1", status: "done" } } };
  } });
  const form = { route: "acme/find", rows: "all", inputs: [input("q", { column: "A" })] };
  gs.startApiClayRows(form, ["stats.nodes", "name"], "1", false);
  const done = gs.checkAndWriteApiClayWebset("cut1");
  assert.deepEqual([done.wroteRows, done.failed], [2, 1]);
  assert.match(done.errors[0], /^Row 2: This answer is over 64 KB/);
  assert.match(grid[1][1], /^ERROR: This answer is over 64 KB/);
  assert.deepEqual(grid[2].slice(1), [5, "b"]);
});

test("a job names the row with a missing value and refuses to write over its inputs", () => {
  const { gs } = open({ cells: [["Name", "Id"], ["Cup", 7], ["Pot", ""]] });
  const form = { route: "acme/find", rows: "all", inputs: [input("q", { column: "A" }), input("id", { column: "B" })] };
  assert.throws(() => gs.checkApiClayRows(form, []), /"id" is empty in row 3/);
  assert.throws(() => gs.checkApiClayRows({ ...form, inputs: [input("q", { column: "A" })], output: "A" }, []), /is an input/);
  assert.throws(() => gs.checkApiClayRows({ ...form, inputs: [input("q", { value: "x" })] }, []), /from a column/);
});

test("only the failed rows run again, in their own places", () => {
  const made = [];
  const { gs, grid } = open({ cells: [["Name"], ["a"], ["b"], ["c"]], answer: (call) => {
    if (call.method === "POST") { made.push(call.body); return { status: 201, body: { webset_id: "job" + made.length } }; }
    if (call.url.includes("job1/rows")) return { body: { rows: [{ index: 0, status: "ok", result: 1 }, { index: 1, status: "failed", input: { q: "b" } }, { index: 2, status: "ok", result: 3 }] } };
    if (call.url.includes("job2/rows")) return { body: { rows: [{ index: 0, status: "ok", result: "second" }] } };
    return { body: { webset: { webset_id: "job1", status: "done", kind: "route", name: "n", target: { vendor: "acme", path: "find", method: "GET", headers: {} }, mapping: [{ column: "q", target: "query", name: "q" }], max_cost_credits: 1 } } };
  } });
  gs.startApiClayRows({ route: "acme/find", rows: "all", inputs: [input("q", { column: "A" })] }, [], 1, false);
  gs.retryFailedRows("job1");
  assert.deepEqual(plain(made[1].rows), [{ q: "b" }]);
  gs.checkAndWriteApiClayWebset("job2");
  assert.deepEqual(grid.map((line) => line[1]), ["acme/find", undefined, "second", undefined]);
  gs.deleteApiClayWebset("job2");
  assert.deepEqual(plain(gs.rememberedJobIds()), ["job1"]);
});

test("a list is written in one step, asks first, and cannot put a formula in the sheet", () => {
  const { gs, grid, select, sheet, state } = open({ cells: SHOP() });
  select(1, 1);
  assert.equal(gs.writeApiClayTable(["t"], [["x"]], false).filled, 2);
  select(6, 2);
  state.maxRows = 7;
  gs.writeApiClayTable(["title", "n"], [["=1+1", -5], ["+49 30", "-5"], ["@SUM(1)", { a: 1 }]], false);
  assert.equal(sheet.writes.length, 1);
  assert.deepEqual(sheet.writes[0].values, [["title", "n"], ["'=1+1", -5], ["'+49 30", "-5"], ["'@SUM(1)", '{"a":1}']]);
  assert.equal(grid.length, 9);
});

test("pages: product details in columns, unclear prices with a note, a failed page keeps its reason", () => {
  const pages = {
    "https://a.shop/p/1": { body: { name: "Mug &amp; cup", image: ["/img/1.jpg"], offers: { price: "1.299,00", priceCurrency: "eur" } } },
    "https://a.shop/p/2": { body: { og_title: "Pan", meta_price: "1.299", ld_blocks: [] } },
    "https://a.shop/p/3": { status: 422, body: { error: "response exceeded the route's data cap" } },
    "https://a.shop/p/4": { body: { ld_blocks: ['{"@graph":[{"@type":"ProductGroup","name":"Shirt","hasVariant":[{"image":"https://i.x/s.png","offers":{"price":20,"priceCurrency":"USD"}}]}]}'] } },
  };
  const { gs, grid, select, calls } = open({ cells: [["Link"]], answer: (call) => pages[decodeURIComponent(call.url.split("url=")[1])] });
  select(2, 1);
  const place = gs.preparePages(Object.keys(pages).map((url) => ({ url })), "product", "", false);
  const errors = place.links.map((link) => gs.readPageToRow(place, link, { format: "product", render: "auto", selector: "" }).error);
  assert.deepEqual(plain(grid[2].slice(1)), ["Mug & cup", 1299, "EUR", "https://a.shop/img/1.jpg", ""]);
  assert.deepEqual(plain(grid[3].slice(1)), ["Pan", "", "", "", "Unclear price: 1.299"]);
  assert.match(grid[4][1], /^ERROR: This page needs more data than your limit/);
  assert.deepEqual(plain(grid[5].slice(1)), ["Shirt", 20, "USD", "https://i.x/s.png", ""]);
  assert.equal(errors.filter(Boolean).length, 1);
  assert.ok(calls[0].headers["X-ApiClay-Extract"].includes("ld+json:Product"));

  grid[2][0] = "https://other.shop/";
  const before = calls.length;
  assert.match(gs.readPageToRow(place, place.links[0], { format: "product" }).error, /another link/);
  assert.equal(calls.length, before);
});

test("links from cells: results stand next to their own link, also as a job", () => {
  let job = null;
  const { gs, grid, select } = open({ cells: [["Link", "Note"], ["https://a.shop/1", "x"], ["none", ""], ["https://a.shop/1", ""], ["https://a.shop/2", ""]], answer: (call) => {
    if (call.method === "POST") { job = call.body; return { status: 201, body: { webset_id: "p1" } }; }
    if (call.url.includes("/rows")) return { body: { rows: [{ index: 0, status: "ok", result: "one" }, { index: 1, status: "ok", result: "two" }] } };
    return { body: { webset: { webset_id: "p1", status: "done" } } };
  } });
  select(2, 1, 4);
  const got = gs.getSelectedLinks();
  assert.equal(got.left, 2);
  const place = gs.preparePages(got.links, "text", got.column, false);
  assert.throws(() => gs.startPageJob(place, { format: "product" }, 1), /cannot read/);
  gs.startPageJob(place, { format: "text", selector: "main" }, 1);
  assert.equal(job.extract.output_mode, "text");
  assert.equal(job.extract.html_selector, "main");
  gs.checkAndWriteApiClayWebset("p1");
  assert.deepEqual(grid.map((line) => line[2]), ["Text", "one", undefined, undefined, "two"]);
});

test("price rule: a normal formula with the right results", () => {
  const { gs, grid } = open({ cells: SHOP() });
  assert.equal(gs.buildPriceFormula("B2", { percent: "10" }), '=IF(ISNUMBER(B2),ROUND(B2*1.1,2),"")');
  assert.equal(gs.insertPriceColumn({ column: "B", rows: "all", percent: "10", amount: "-1", rate: "", ending: "0.99" }).column, "D");
  assert.equal(grid[1][3], '=IF(ISNUMBER(B2),0.99-INT(-ROUND(B2*1.1-1-0.99,2)),"")');
  const price = (value, rule) => {
    const words = gs.buildPriceFormula("X", rule).replace(/^=IF\(ISNUMBER\(X\),(.*),""\)$/, "$1");
    return Number(new Function("X", "ROUND", "INT", "return " + words)(value, (n, d) => Number(n.toFixed(d)), Math.floor).toFixed(2));
  };
  assert.equal(price(12.5, { ending: "0.99" }), 12.99);
  assert.equal(price(12.99, { ending: "0.99" }), 12.99);
  assert.equal(price(13, { ending: "0.95" }), 13.95);
  assert.equal(price(12.2, { ending: "0.00" }), 13);
  assert.throws(() => gs.buildPriceFormula("B2", { percent: "x" }), /must be a number/);
  assert.throws(() => gs.buildPriceFormula("B2", { percent: "-100" }), /more than -100/);
});

test("readPrice takes one clear price only", () => {
  const { gs } = open({ cells: SHOP() });
  const cases = { "$1,299.00": 1299, "1.299,00 €": 1299, "Rs. 1,299": 1299, "12,50": 12.5, "1.299": null, "10 - 20": null, "free": null, "1 299,90 kr": 1299.9 };
  Object.entries(cases).forEach(([words, price]) => assert.equal(gs.readPrice(words), price, words));
});

test("a monitor gets its own secret, which is returned once and not stored", () => {
  const { gs, calls, store } = open({ cells: SHOP(), answer: () => ({ status: 201, body: { monitor_id: "m1" } }) });
  const form = { route: "acme/price", method: "GET", name: "Coffee", interval: "3600", watch: "data.price", url: "https://example.com/hook", inputs: [input("q", { value: "coffee" })] };
  const { secret } = gs.createSheetMonitor(form);
  assert.equal(secret.length, 64);
  assert.deepEqual(calls[0].body, {
    name: "Coffee", target: { vendor: "acme", path: "price", method: "GET", query: { q: "coffee" } }, schedule: { interval_seconds: 3600 },
    webhook: { url: "https://example.com/hook", secret }, active: true, diff: { mode: "jsonpath", paths: ["data.price"] },
  });
  assert.ok(![...store.values()].some((value) => value.includes(secret)));
  assert.throws(() => gs.createSheetMonitor({ ...form, url: "http://example.com/hook" }), /https/);
  assert.throws(() => gs.createSheetMonitor({ ...form, interval: "10" }), /how often/);
});

test("too many gaps are refused before anything is paid", () => {
  const cells = [["Name"]].concat(Array.from({ length: 3000 }, (_v, i) => [i % 2 ? "" : "x" + i]));
  const { gs, state, calls } = open({ cells });
  state.maxRows = 4000;
  assert.throws(() => gs.startApiClayRows({ route: "acme/find", rows: "all", inputs: [input("q", { column: "A" })] }, [], 1, false), /too many gaps/);
  assert.equal(calls.length, 0);
});

test("the search box reads a cURL command without its key", () => {
  const box = { window: {} };
  vm.runInNewContext(read("ApiPicker.html").replace(/<\/?script>/g, ""), box);
  const got = plain(box.window.ApiClayPicker.readCurl("curl -X POST 'https://apiclay.com/v1/api/acme/find?a=1' -H 'Authorization: Bearer apiclay_abcdefgh12345' -d '{\"q\":\"x\",\"key\":\"apiclay_abcdefgh12345\"}'"));
  assert.deepEqual([got.vendor, got.path, got.method, got.inputs, got.body], ["acme", "find", "POST", { a: "1" }, { q: "x" }]);
  assert.equal(box.window.ApiClayPicker.readCurl("curl https://evil.example/v1/api/acme/find"), null);
});

test("the sidebar's parts exist, use no HTML sinks and ask for no new Google permission", () => {
  const sidebar = read("Sidebar.html");
  [...sidebar.matchAll(/<\?!= include\("(\w+)"\) \?>/g)].forEach(([, name]) => assert.ok(read(name + ".html")));
  ["ApiPicker.html", "SidebarTools.html"].forEach((name) => assert.doesNotMatch(read(name), /innerHTML|outerHTML|insertAdjacentHTML|document\.write|\beval\s*\(/));
  const { gs } = open({ cells: SHOP() });
  [...read("SidebarTools.html").matchAll(/server\("(\w+)"/g)].forEach(([, name]) => assert.equal(typeof gs[name], "function", name));
  assert.equal(JSON.parse(read("appsscript.json")).oauthScopes.length, 3);
});
