/**
 * ApiClay for Google Sheets: the server side of the sidebar's "Call an API", "Read websites", jobs and monitor forms.
 * Formulas, settings and the calls to ApiClay itself are in Code.gs.
 */

var APICLAY_JOB_PREFIX = "APICLAY_JOB_";
var APICLAY_MAX_REMEMBERED_JOBS = 10;
var APICLAY_MAX_JOB_ROWS = 10000;
var APICLAY_MAX_JOB_CELL_CHARS = 2000;
var APICLAY_MONITOR_INTERVALS = [300, 900, 3600, 21600, 86400, 604800];
var APICLAY_PAGE_JOB_FORMATS = ["markdown", "text", "json", "semantic_tree", "links", "xhr_json"];

/** Puts another HTML file into the sidebar. */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

// -- Cells ------------------------------------------------------------------

function columnLetter(column) {
  var out = "";
  for (var n = column; n > 0; n = Math.floor((n - 1) / 26)) {
    out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
  }
  return out;
}

function columnNumber(letter) {
  var text = String(letter || "").trim().toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(text)) {
    throw new Error("Choose a column, such as B.");
  }
  var out = 0;
  for (var i = 0; i < text.length; i++) out = out * 26 + text.charCodeAt(i) - 64;
  return out;
}

/** Text that a spreadsheet could run as a formula is written as text. A plain negative number stays a number. */
function safeCell(value) {
  if (value === null || value === undefined) return "";
  if (typeof value === "number" || typeof value === "boolean") return value;
  var text = truncateCellText(typeof value === "string" ? value : JSON.stringify(value));
  return /^[=+@\-\t\r]/.test(text) && !/^-\d+(\.\d+)?$/.test(text) ? "'" + text : text;
}

function isBlank(value) {
  return value === "" || value === null || value === undefined;
}

function countFilled(values) {
  var filled = 0;
  for (var r = 0; r < values.length; r++) {
    for (var c = 0; c < values[r].length; c++) {
      if (!isBlank(values[r][c])) filled++;
    }
  }
  return filled;
}

/** Adds rows and columns at the end of the sheet when the area does not fit. */
function makeRoom(sheet, lastRow, lastColumn) {
  if (lastRow > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), lastRow - sheet.getMaxRows());
  if (lastColumn > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), lastColumn - sheet.getMaxColumns());
}

/** Cells to the right of the sheet may not exist yet. They are empty. */
function readArea(sheet, row, column, rows, columns) {
  var fits = Math.min(columns, sheet.getMaxColumns() - column + 1);
  var fitRows = Math.min(rows, sheet.getMaxRows() - row + 1);
  return fits > 0 && fitRows > 0 ? sheet.getRange(row, column, fitRows, fits).getValues() : [];
}

function sheetByName(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error("The sheet \"" + name + "\" was not found. It may have been renamed or deleted.");
  return sheet;
}

/** The columns with their names, and what is selected now. */
function getSheetPlace() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var last = sheet.getLastColumn();
  var names = last > 0 ? sheet.getRange(1, 1, 1, last).getValues()[0] : [];
  var range = sheet.getActiveRange();
  return {
    sheet: sheet.getName(),
    rows: Math.max(0, sheet.getLastRow() - 1),
    columns: names.map(function (name, i) {
      return { letter: columnLetter(i + 1), name: String(name).slice(0, 60) };
    }),
    cell: range ? columnLetter(range.getColumn()) + range.getRow() : ""
  };
}

// -- Inputs of a route ------------------------------------------------------

function isDate(value) {
  return Object.prototype.toString.call(value) === "[object Date]";
}

function cellInput(value) {
  if (!isDate(value)) return typeof value === "string" ? value.trim() : value;
  var zone = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  var hasTime = Utilities.formatDate(value, zone, "HH:mm:ss") !== "00:00:00";
  return Utilities.formatDate(value, zone, hasTime ? "yyyy-MM-dd'T'HH:mm:ss" : "yyyy-MM-dd");
}

/** A query holds only text. A POST body keeps numbers, true/false, lists and objects. */
function typedInput(value, type, isBody) {
  if (isBlank(value)) return "";
  if (!isBody) return String(value);
  var kind = String(type || "").toLowerCase();
  if (/^(number|integer|int|float|double)/.test(kind) && typeof value === "string" && isFinite(Number(value))) return Number(value);
  if (/^bool/.test(kind) && /^(true|false)$/i.test(String(value))) return String(value).toLowerCase() === "true";
  if (/^(array|object|list|json)/.test(kind) && typeof value === "string") {
    try {
      return JSON.parse(value);
    } catch (e) {
      throw new Error("This input must be JSON, such as [\"a\", \"b\"]: " + value.slice(0, 60));
    }
  }
  return kind.indexOf("string") === 0 ? String(value) : value;
}

/** Checks the form: vendor, path, method and one entry for each input. */
function readForm(form) {
  var route = normalizeApiClayRoute(form.route);
  var method = validateHttpMethod(form.method, "GET");
  if (method !== "GET" && method !== "POST") {
    throw new Error("Only GET and POST routes work here.");
  }
  var inputs = (Array.isArray(form.inputs) ? form.inputs : []).map(function (one) {
    var name = String(one.name || "").trim();
    if (!name) throw new Error("An input has no name.");
    return {
      name: name,
      type: one.type,
      required: Boolean(one.required) || route.indexOf("{" + name + "}") !== -1,
      column: one.column ? columnNumber(one.column) : 0,
      value: isBlank(one.value) ? "" : one.value,
      inPath: route.indexOf("{" + name + "}") !== -1
    };
  });
  inputs.forEach(function (one) {
    if (one.required && !one.column && isBlank(one.value)) throw new Error("Fill in \"" + one.name + "\".");
  });
  (route.match(/\{[^{}]*\}/g) || []).forEach(function (part) {
    if (!inputs.some(function (one) { return "{" + one.name + "}" === part; })) {
      throw new Error("Fill in " + part + ". It is a part of the address.");
    }
  });
  return { route: route, method: method, inputs: inputs };
}

/** First row that the form's "rows" choice means: the selected rows, or all below the header. */
function chosenRows(sheet, choice) {
  var first = 2;
  var last = sheet.getLastRow();
  if (choice === "selected") {
    var range = sheet.getActiveRange();
    if (!range) throw new Error("Select the rows first.");
    first = Math.max(2, range.getRow());
    last = Math.min(last, range.getRow() + range.getNumRows() - 1);
  }
  if (last < first) throw new Error("There are no rows with data below the header.");
  return { first: first, count: last - first + 1 };
}

// -- One answer -------------------------------------------------------------

/** Calls the route once. Uses credits, unless the same GET answer is still remembered. */
function getOneAnswer(form) {
  var call = readForm(form);
  var isBody = call.method === "POST";
  var values = {};
  var rowNumber = 0;
  if (call.inputs.some(function (one) { return one.column; })) {
    var sheet = SpreadsheetApp.getActiveSheet();
    rowNumber = chosenRows(sheet, form.rows).first;
  }
  call.inputs.forEach(function (one) {
    var raw = one.column ? cellInput(sheet.getRange(rowNumber, one.column, 1, 1).getValues()[0][0]) : one.value;
    if (isBlank(raw)) {
      if (one.required) throw new Error("\"" + one.name + "\" is empty in row " + rowNumber + ".");
      return;
    }
    if (one.inPath) call.route = call.route.replace("{" + one.name + "}", encodeURIComponent(String(raw)));
    else values[one.name] = typedInput(raw, one.type, isBody);
  });
  var got = isBody ? postApiClayRoute(call.route, values) : fetchApiClayRoute(call.route, values);
  if (got.binary) throw new Error(got.data);
  return { json: JSON.stringify(got.data), saved: got.fromCache === true, row: rowNumber };
}

function postApiClayRoute(route, body) {
  var response = UrlFetchApp.fetch(APICLAY_BASE_URL + "/v1/api/" + normalizeApiClayRoute(route), {
    method: "post",
    contentType: "application/json",
    headers: { Authorization: "Bearer " + requireApiKey(), Accept: "application/json, text/plain;q=0.9, */*;q=0.5" },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  var status = response.getResponseCode();
  if (status < 200 || status >= 300) {
    throw new Error(formatApiClayHttpError(status, response.getContentText(), true));
  }
  var contentType = getResponseContentType(response);
  if (!isTextContentType(contentType)) {
    return { data: formatBinaryNotice(contentType, response), binary: true };
  }
  var text = response.getContentText();
  try {
    return { data: JSON.parse(text) };
  } catch (e) {
    return { data: text };
  }
}

// -- Formula ----------------------------------------------------------------

function formulaText(text) {
  return "\"" + String(text).replace(/"/g, "\"\"") + "\"";
}

/** The formula part that puts a cell into JSON text: backslash, quote and line end are escaped. */
function cellAsJsonText(ref) {
  return "SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(" + ref + ",\"\\\",\"\\\\\"),\"\"\"\",\"\\\"\"\"),CHAR(10),\"\\n\")";
}

function buildApiClayFormula(form, fieldPath, row) {
  var call = readForm(form);
  if (call.method !== "GET") {
    throw new Error("A formula can only use GET routes. Use \"Fill many rows\" for this one.");
  }
  var routeParts = [];
  var rest = call.route;
  var json = [];
  var pending = "{";
  var needed = [];
  var first = true;
  function refOf(one) {
    return columnLetter(one.column) + row;
  }
  call.inputs.forEach(function (one) {
    if (one.column && one.required) needed.push(refOf(one) + "=\"\"");
    if (one.inPath && !one.column) rest = rest.replace("{" + one.name + "}", encodeURIComponent(String(one.value)));
    if (one.inPath || (!one.column && isBlank(one.value))) return;
    pending += (first ? "" : ",") + JSON.stringify(one.name) + ":";
    first = false;
    if (one.column) {
      json.push(formulaText(pending + "\""), cellAsJsonText(refOf(one)));
      pending = "\"";
    } else {
      pending += JSON.stringify(String(one.value));
    }
  });
  if (!first) json.push(formulaText(pending + "}"));
  rest.split(/(\{[^{}]*\})/).forEach(function (part) {
    if (!part) return;
    var inPath = call.inputs.filter(function (one) { return one.inPath && one.column && "{" + one.name + "}" === part; })[0];
    routeParts.push(inPath ? "ENCODEURL(" + refOf(inPath) + ")" : formulaText(part));
  });
  var args = [routeParts.join("&"), json.length ? json.join("&") : "\"\""];
  if (fieldPath) args.push(formulaText(fieldPath));
  var formula = "APICLAY(" + args.join(",") + ")";
  if (!needed.length) return "=" + formula;
  return "=IF(" + (needed.length > 1 ? "OR(" + needed.join(",") + ")" : needed[0]) + ",\"\"," + formula + ")";
}

/** Writes one formula for each chosen value, from the selected cell to the right. */
function insertApiClayFormula(form, fieldPaths, replace) {
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) throw new Error("Select the cell for the formula first.");
  var row = range.getRow();
  var column = range.getColumn();
  var paths = fieldPaths && fieldPaths.length ? fieldPaths : [""];
  (form.inputs || []).forEach(function (one) {
    if (!one.column) return;
    if (row === 1) throw new Error("Select a cell below the header. The formula uses values of its own row.");
    var from = columnNumber(one.column);
    if (from >= column && from < column + paths.length) {
      throw new Error("The formula would stand in column " + one.column + ", which it also reads. Select a cell in another column.");
    }
  });
  var formulas = [paths.map(function (path) { return buildApiClayFormula(form, path, row); })];
  var filled = countFilled(readArea(sheet, row, column, 1, paths.length));
  if (filled && !replace) return { filled: filled };
  makeRoom(sheet, row, column + paths.length - 1);
  sheet.getRange(row, column, 1, paths.length).setFormulas(formulas);
  return { cell: columnLetter(column) + row, count: paths.length, formula: formulas[0][0] };
}

// -- Write a list -----------------------------------------------------------

/** Writes a header and rows from the selected cell, in one step. */
function writeApiClayTable(header, rows, replace) {
  if (!rows || !rows.length) throw new Error("There is nothing to write.");
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) throw new Error("Select the cell where the table should start.");
  var row = range.getRow();
  var column = range.getColumn();
  var table = [header].concat(rows).map(function (line) { return line.map(safeCell); });
  var filled = countFilled(readArea(sheet, row, column, table.length, header.length));
  if (filled && !replace) return { filled: filled };
  makeRoom(sheet, row + table.length - 1, column + header.length - 1);
  sheet.getRange(row, column, table.length, header.length).setValues(table);
  return { cell: columnLetter(column) + row, rows: rows.length };
}

// -- Fill many rows ---------------------------------------------------------

function lastPathName(path) {
  var parts = String(path || "").replace(/\[\d+\]$/, "").split(/[.\[\]"']+/).filter(function (part) { return part && !/^\d+$/.test(part); });
  return parts.length ? parts[parts.length - 1] : "";
}

/** Reads the rows of the form and checks them, without any call. */
function planRows(form, fieldPaths) {
  var call = readForm(form);
  var isBody = call.method === "POST";
  if (!call.inputs.some(function (one) { return one.column; })) {
    throw new Error("Take at least one input from a column. Every row needs its own value.");
  }
  var sheet = SpreadsheetApp.getActiveSheet();
  var rows = chosenRows(sheet, form.rows);
  if (rows.count > APICLAY_MAX_JOB_ROWS) {
    throw new Error("One job takes at most " + APICLAY_MAX_JOB_ROWS + " rows. Select fewer rows.");
  }
  var names = {};
  call.inputs = call.inputs.filter(function (one) { return one.column || !isBlank(one.value); });
  call.inputs.forEach(function (one) {
    // ApiClay does not take a dot or a dollar sign in the name of a column.
    one.key = one.name.replace(/[.$]/g, "_");
    while (names[one.key]) one.key += "_";
    names[one.key] = true;
  });
  var width = sheet.getLastColumn();
  var cells = sheet.getRange(rows.first, 1, rows.count, width).getValues();
  var seeds = [];
  var offsets = [];
  var skipped = 0;
  cells.forEach(function (line, r) {
    var seed = {};
    var fromCells = 0;
    var missing = "";
    call.inputs.forEach(function (one) {
      var raw = one.column ? cellInput(line[one.column - 1]) : one.value;
      if (isBlank(raw)) {
        if (one.required) missing = missing || one.name;
        return;
      }
      if (one.column) fromCells++;
      var value = typedInput(raw, one.type, isBody && !one.inPath);
      if (value !== null && typeof value === "object") {
        throw new Error("\"" + one.name + "\" is a list or an object. A job can only send text, numbers and true/false.");
      }
      if (String(value).length > APICLAY_MAX_JOB_CELL_CHARS) {
        throw new Error("The value for \"" + one.name + "\" in row " + (rows.first + r) + " is too long for a job.");
      }
      seed[one.key] = value;
    });
    if (!fromCells) {
      skipped++;
      return;
    }
    if (missing) throw new Error("\"" + missing + "\" is empty in row " + (rows.first + r) + ".");
    seeds.push(seed);
    offsets.push(r);
  });
  if (!seeds.length) throw new Error("The chosen columns are empty in these rows.");

  var paths = fieldPaths && fieldPaths.length ? fieldPaths : [""];
  var targetCol = form.output ? columnNumber(form.output) : width + 1;
  call.inputs.forEach(function (one) {
    if (one.column >= targetCol && one.column < targetCol + paths.length) {
      throw new Error("The results would replace column " + columnLetter(one.column) + ", which is an input. Choose another column.");
    }
  });
  return {
    call: call, sheet: sheet, seeds: seeds, offsets: offsets, skipped: skipped, paths: paths,
    first: rows.first, count: rows.count, targetCol: targetCol,
    inputCols: call.inputs.filter(function (one) { return one.column; }).map(function (one) { return one.column; }),
    filled: countFilled(readArea(sheet, rows.first, targetCol, rows.count, paths.length))
  };
}

/** Free: how many rows, what they cost and where the results go. */
function checkApiClayRows(form, fieldPaths) {
  var plan = planRows(form, fieldPaths);
  var price = null;
  var pricing = describeApiClayVendor(plan.call.route.split("/")[0]).pricing || {};
  var each = pricing.credits_per_call !== undefined ? pricing.credits_per_call : pricing.cost_per_request;
  if (each !== undefined && each !== null && isFinite(Number(each))) price = Number(each);
  return {
    rows: plan.seeds.length,
    skipped: plan.skipped,
    price: price,
    total: price === null ? null : Number((price * plan.seeds.length).toFixed(6)),
    from: columnLetter(plan.targetCol),
    to: columnLetter(plan.targetCol + plan.paths.length - 1),
    filled: plan.filled
  };
}

/** A short mark of the input cells, to notice that rows were moved while a job ran. */
function rowsMark(sheet, first, count, columns) {
  var width = Math.max.apply(null, columns);
  var cells = readArea(sheet, first, 1, count, width);
  var text = cells.map(function (line) {
    return columns.map(function (column) { return String(cellInput(line[column - 1])); }).join("\u001f");
  }).join("\u001e");
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8).slice(0, 12).join(",");
}

function creditLimit(raw) {
  var limit = Number(String(raw === undefined || raw === null ? "" : raw).replace(",", "."));
  if (!isFinite(limit) || limit <= 0) throw new Error("Set the most credits that this job may use.");
  return limit;
}

/** Writes names above the results when that header row is still empty. */
function writeLabels(sheet, first, column, labels) {
  if (first !== 2) return;
  var now = readArea(sheet, 1, column, 1, labels.length);
  if (countFilled(now) === 0) sheet.getRange(1, column, 1, labels.length).setValues([labels.map(safeCell)]);
}

function startJob(body, sheet, context, offsets) {
  // One stored setting holds at most 9 KB. Without it, the results could not find their rows again.
  if (JSON.stringify(encodeRowIndexSpans(offsets)).length + JSON.stringify(context.fieldPaths).length > 8000) {
    throw new Error("There are too many gaps between these rows. Sort the sheet so that the empty rows are together, or select fewer rows.");
  }
  var created = createApiClayWebset(body);
  var id = validateBridgeId(created.webset_id || (created.webset && created.webset.webset_id), "webset_id");
  context.websetId = id;
  context.spreadsheetId = SpreadsheetApp.getActiveSpreadsheet().getId();
  context.sheetName = sheet.getName();
  context.sheetRowSpans = encodeRowIndexSpans(offsets);
  context.initialSkipped = 0;
  saveLastWebsetContext(context);
  return { websetId: id, rows: offsets.length };
}

/** Starts the job. Uses credits, never more than the limit. */
function startApiClayRows(form, fieldPaths, limit, replace) {
  var plan = planRows(form, fieldPaths);
  var cap = creditLimit(limit);
  if (plan.filled && !replace) return { filled: plan.filled };
  var slash = plan.call.route.indexOf("/");
  var isBody = plan.call.method === "POST";
  makeRoom(plan.sheet, 1, plan.targetCol + plan.paths.length - 1);
  var started = startJob({
    name: ("Sheets: " + plan.call.route).slice(0, 80),
    kind: "route",
    rows: plan.seeds,
    target: { vendor: plan.call.route.slice(0, slash), path: plan.call.route.slice(slash + 1), method: plan.call.method },
    mapping: plan.call.inputs.map(function (one) {
      return { column: one.key, target: one.inPath ? "path" : isBody ? "body" : "query", name: one.name };
    }),
    max_cost_credits: cap
  }, plan.sheet, {
    startRow: plan.first, numRows: plan.count, targetCol: plan.targetCol, mode: "route",
    fieldPaths: plan.paths, inputCols: plan.inputCols, mark: rowsMark(plan.sheet, plan.first, plan.count, plan.inputCols)
  }, plan.offsets);
  writeLabels(plan.sheet, plan.first, plan.targetCol, plan.paths.map(function (path) {
    return lastPathName(path) || plan.call.route;
  }));
  return started;
}

// -- Jobs -------------------------------------------------------------------

function jobView(job) {
  var counts = job.counts || {};
  var context = loadWebsetContext(String(job.webset_id || ""));
  var here = Boolean(context) && context.spreadsheetId === SpreadsheetApp.getActiveSpreadsheet().getId();
  return {
    id: String(job.webset_id || ""),
    name: String(job.name || ""),
    status: String(job.status || ""),
    reason: String(job.status_reason || ""),
    total: Number(counts.total || 0),
    done: Number(counts.done || 0),
    failed: Number(counts.failed || 0),
    spent: job.spent_credits === undefined ? null : job.spent_credits,
    limit: job.max_cost_credits === undefined ? null : job.max_cost_credits,
    created: Number(job.created_at || 0),
    here: here,
    sheet: here ? context.sheetName : "",
    written: here && context.written === true
  };
}

/** The last jobs of the account, newest first. Free. */
function getApiClayJobs() {
  var jobs = listApiClayWebsets().websets || [];
  return jobs.slice(0, 15).map(jobView);
}

function getApiClayJob(websetId) {
  var got = getApiClayWebsetStatus(websetId);
  return jobView(got.webset || got);
}

/** Started from this spreadsheet and not written yet. Reads only the user's own storage. */
function countWaitingJobs() {
  var id = SpreadsheetApp.getActiveSpreadsheet().getId();
  return rememberedJobIds().filter(function (job) {
    var context = loadWebsetContext(job);
    return context && context.spreadsheetId === id && !context.written;
  }).length;
}

/** A new job for the rows that failed. They are the only ones that are paid again. */
function retryFailedRows(websetId) {
  var id = validateBridgeId(websetId, "websetId");
  var context = loadWebsetContext(id);
  if (!context) throw new Error("This job was not started from this sheet, so its rows are not known.");
  var got = getApiClayWebsetStatus(id);
  var job = got.webset || got;
  var sheet = sheetByName(context.sheetName);
  var places = decodeRowIndexSpans(context.sheetRowSpans);
  var seeds = [];
  var offsets = [];
  var offset = 0;
  for (var page = 0; page < APICLAY_WEBSET_MAX_ROW_PAGES; page++) {
    var part = getApiClayWebsetRows(id, offset, APICLAY_WEBSET_ROWS_PAGE);
    (part.rows || []).forEach(function (row) {
      if (row.status === "failed" && places[row.index] !== undefined) {
        seeds.push(row.input);
        offsets.push(places[row.index]);
      }
    });
    if (!part.next_offset || part.next_offset <= offset) break;
    offset = part.next_offset;
  }
  if (!seeds.length) throw new Error("No row of this job failed.");
  var body = { name: job.name, kind: job.kind || "route", rows: seeds, max_cost_credits: creditLimit(job.max_cost_credits) };
  if (body.kind === "extract") {
    body.extract = pageJobSettings(job.extract || {});
  } else {
    body.target = { vendor: job.target.vendor, path: job.target.path, method: job.target.method };
    body.mapping = job.mapping;
  }
  var next = {};
  Object.keys(context).forEach(function (key) { next[key] = context[key]; });
  delete next.written;
  return startJob(body, sheet, next, offsets);
}

// -- Read websites ----------------------------------------------------------

/** Links in the selected cells, each with its row. Empty and repeated ones are left out. */
function getSelectedLinks() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) throw new Error("Select the cells with the links first.");
  var column = range.getColumn();
  var first = range.getRow();
  var count = Math.min(range.getNumRows(), sheet.getLastRow() - first + 1);
  var seen = {};
  var links = [];
  var left = 0;
  (count > 0 ? sheet.getRange(first, column, count, 1).getValues() : []).forEach(function (line, i) {
    var url = String(line[0]).trim();
    if (!/^https?:\/\/\S+$/i.test(url) || seen[url]) {
      if (url) left++;
      return;
    }
    seen[url] = true;
    links.push({ url: url, row: first + i });
  });
  if (!links.length) throw new Error("The selected cells have no links that start with http:// or https://.");
  return { links: links, left: left, column: columnLetter(column) };
}

var APICLAY_PRODUCT_LABELS = ["Title", "Price", "Currency", "Picture", "Note"];
var APICLAY_PAGE_LABELS = {
  markdown: "Markdown", text: "Text", links: "Links", json: "Structured data", page_json: "Page data",
  semantic_tree: "Semantic tree", xhr_json: "Loaded data"
};

function pageLabels(format) {
  if (format === "product") return APICLAY_PRODUCT_LABELS;
  if (!APICLAY_PAGE_LABELS[format]) throw new Error("Choose what to read.");
  return [APICLAY_PAGE_LABELS[format]];
}

/**
 * Prepares the place for the results. Links from cells get their results in the next free columns of the same rows.
 * Links from the box make a table that starts at the selected cell.
 */
function preparePages(links, format, linkColumn, replace) {
  if (!Array.isArray(links) || !links.length) throw new Error("Add at least one link.");
  if (links.length > APICLAY_MAX_JOB_ROWS) throw new Error("Read at most " + APICLAY_MAX_JOB_ROWS + " pages at once.");
  links.forEach(function (link) { validateExtractUrl(link.url); });
  var labels = pageLabels(format);
  var sheet = SpreadsheetApp.getActiveSheet();
  var range = sheet.getActiveRange();
  if (!range) throw new Error("Select a cell first.");
  if (linkColumn) {
    var column = sheet.getLastColumn() + 1;
    makeRoom(sheet, 1, column + labels.length - 1);
    writeLabels(sheet, links[0].row === 1 ? 1 : 2, column, labels);
    return { sheet: sheet.getName(), linkCol: columnNumber(linkColumn), column: column, links: links };
  }
  var row = range.getRow();
  var start = range.getColumn();
  var table = [["Link"].concat(labels)].concat(links.map(function (link) {
    return [link.url].concat(labels.map(function () { return ""; }));
  }));
  var filled = countFilled(readArea(sheet, row, start, table.length, table[0].length));
  if (filled && !replace) return { filled: filled };
  makeRoom(sheet, row + table.length - 1, start + labels.length);
  sheet.getRange(row, start, table.length, table[0].length).setValues(table.map(function (line) { return line.map(safeCell); }));
  return {
    sheet: sheet.getName(), linkCol: start, column: start + 1,
    links: links.map(function (link, i) { return { url: link.url, row: row + 1 + i }; })
  };
}

/** Reads one page and writes it in its row at once, so a paid result is never lost. Uses credits. */
function readPageToRow(place, link, options) {
  var sheet = sheetByName(place.sheet);
  var url = validateExtractUrl(link.url);
  var now = sheet.getRange(link.row, place.linkCol, 1, 1).getValues()[0][0];
  if (String(now).trim() !== url) {
    return { error: "Row " + link.row + " has another link now, so this page was not read." };
  }
  var labels = pageLabels(options.format);
  var cells;
  var error = "";
  try {
    if (options.format === "product") {
      var read = fetchApiClayExtract(url, "json", options.render, options.selector, APICLAY_PRODUCT_FIELDS);
      if (read.binary) throw new Error(read.content);
      var product = readProduct(JSON.parse(read.content), url);
      cells = [product.title, product.price === null ? "" : product.price, product.currency, product.image, product.note];
    } else {
      cells = [fetchApiClayExtract(url, options.format, options.render, options.selector).content];
    }
  } catch (err) {
    error = pageError(err);
    cells = labels.map(function (_label, i) { return i ? "" : "ERROR: " + error; });
  }
  sheet.getRange(link.row, place.column, 1, labels.length).setValues([cells.map(safeCell)]);
  return { error: error };
}

function pageError(err) {
  var words = String(err && err.message ? err.message : err);
  return /data cap/i.test(words) ? "This page needs more data than your limit. Raise \"Max bytes per request\" in Setup, then try again." : words;
}

function pageJobSettings(options) {
  var out = {
    output_mode: options.format || options.output_mode,
    render_mode: options.render || options.render_mode || "auto",
    proxy: toWebsetProxyConfig(getEffectiveProxyConfig())
  };
  var selector = options.selector || options.html_selector;
  if (selector) out.html_selector = validateHeaderValue(selector, "CSS selector");
  return out;
}

/** Many pages as one job, which goes on when the sidebar is closed. Uses credits, never more than the limit. */
function startPageJob(place, options, limit) {
  if (APICLAY_PAGE_JOB_FORMATS.indexOf(options.format) === -1) {
    throw new Error("A job cannot read this kind of data. Read at most 25 links at once.");
  }
  var cap = creditLimit(limit);
  var sheet = sheetByName(place.sheet);
  var first = place.links[0].row;
  var count = place.links[place.links.length - 1].row - first + 1;
  return startJob({
    name: "Sheets: read " + place.links.length + " pages",
    kind: "extract",
    rows: place.links.map(function (link) { return { url: link.url }; }),
    extract: pageJobSettings(options),
    max_cost_credits: cap
  }, sheet, {
    startRow: first, numRows: count, targetCol: place.column, mode: "extract", fieldPaths: [""],
    inputCols: [place.linkCol], mark: rowsMark(sheet, first, count, [place.linkCol])
  }, place.links.map(function (link) { return link.row - first; }));
}

// -- Product details of a page ----------------------------------------------

function metaField(css) {
  return { css: css, attr: "content" };
}

// Most shops describe a product in JSON-LD. The meta tags are for the others.
var APICLAY_PRODUCT_FIELDS = {
  source: "html",
  embedded: { script: "ld+json:Product" },
  fields: {
    // A product with sizes can be a "ProductGroup". It is read from these blocks.
    ld_blocks: { css: "script[type=\"application/ld+json\"]", all: true },
    name: { path: "name" },
    image: { path: "image" },
    offers: { path: "offers" },
    og_title: metaField("meta[property=\"og:title\"]"),
    h1: { css: "h1" },
    og_image: metaField("meta[property=\"og:image\"]"),
    meta_price: metaField("meta[property=\"product:price:amount\"], meta[property=\"og:price:amount\"], meta[itemprop=\"price\"]"),
    meta_currency: metaField("meta[property=\"product:price:currency\"], meta[property=\"og:price:currency\"], meta[itemprop=\"priceCurrency\"]")
  }
};

function asList(value) {
  return isBlank(value) ? [] : Array.isArray(value) ? value : [value];
}

function isRecord(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function plainText(value) {
  if (typeof value !== "string") return "";
  var names = { amp: "&", lt: "<", gt: ">", quot: "\"", apos: "'", nbsp: " " };
  return value.replace(/<[^>]*>/g, " ").replace(/&(?:#(\d+)|#x([0-9a-f]+)|([a-z]+));/gi, function (all, dec, hex, name) {
    if (name) return names[name.toLowerCase()] || all;
    var code = dec ? parseInt(dec, 10) : parseInt(hex, 16);
    return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : all;
  }).replace(/\s+/g, " ").trim();
}

function firstText(values) {
  for (var i = 0; i < values.length; i++) {
    var text = plainText(values[i]);
    if (text) return text;
  }
  return "";
}

function fullAddress(link, pageUrl) {
  var text = plainText(link);
  if (!text || /^https?:\/\//i.test(text)) return text;
  var page = /^(https?:)(\/\/[^\/?#]+)([^?#]*)/i.exec(pageUrl);
  if (/^[a-z][a-z0-9+.-]*:/i.test(text) || !page) return "";
  if (text.indexOf("//") === 0) return page[1] + text;
  if (text.charAt(0) === "/") return page[1] + page[2] + text;
  return page[1] + page[2] + (page[3].replace(/[^\/]*$/, "") || "/") + text;
}

function findProductGroup(value, depth) {
  if (value === null || typeof value !== "object" || depth > 4) return null;
  if (Array.isArray(value)) {
    for (var i = 0; i < value.length; i++) {
      var hit = findProductGroup(value[i], depth + 1);
      if (hit) return hit;
    }
    return null;
  }
  if (asList(value["@type"]).indexOf("ProductGroup") !== -1) return value;
  return value["@graph"] ? findProductGroup(value["@graph"], depth + 1) : null;
}

/** One clear price from 12.5, "$1,299.00", "1.299,00 €" or "Rs. 1,299". Null when it has two meanings, like "1.299". */
function readPrice(value) {
  if (typeof value === "number") return isFinite(value) && value > 0 ? value : null;
  if (typeof value !== "string" || value.length > 500) return null;
  var found = value.replace(/[\u00a0\u202f']/g, " ").match(/\d(?:[\d.,]|\s(?=\d{3}(?:\D|$)))*/g);
  if (!found || found.length !== 1) return null;
  var text = found[0].replace(/\s/g, "").replace(/[.,]+$/, "");
  var dot = text.lastIndexOf(".");
  var comma = text.lastIndexOf(",");
  if (dot !== -1 && comma !== -1) {
    text = dot > comma ? text.replace(/,/g, "") : text.replace(/\./g, "").replace(",", ".");
  } else if (comma !== -1) {
    text = /,\d{3}$/.test(text) ? text.replace(/,/g, "") : text.replace(",", ".");
  } else if (text.split(".").length > 2) {
    text = text.replace(/\./g, "");
  } else if (/^\d{1,3}\.\d{3}$/.test(text)) {
    return null;
  }
  var number = Number(text);
  return isFinite(number) && number > 0 ? number : null;
}

function readProduct(read, pageUrl) {
  var data = isRecord(read) ? read : {};
  var name = data.name;
  var images = asList(data.image);
  var offers = asList(data.offers);
  if (!name) {
    var blocks = asList(data.ld_blocks).slice(0, 20);
    for (var i = 0; i < blocks.length; i++) {
      var block = blocks[i];
      try {
        if (typeof block === "string") block = JSON.parse(block);
      } catch (e) {
        continue;
      }
      var group = findProductGroup(block, 0);
      if (!group) continue;
      var variants = asList(group.hasVariant).filter(isRecord);
      name = group.name;
      images = asList(group.image);
      offers = asList(group.offers);
      variants.forEach(function (variant) {
        offers = offers.concat(asList(variant.offers));
        if (!group.image) images = images.concat(asList(variant.image));
      });
      break;
    }
  }
  offers = offers.filter(isRecord);
  offers.slice().forEach(function (offer) { offers = offers.concat(asList(offer.offers).filter(isRecord)); });

  var price = null;
  var currency = "";
  var written = "";
  for (var j = 0; j < offers.length && price === null; j++) {
    var spec = asList(offers[j].priceSpecification).filter(isRecord)[0] || {};
    var raw = [offers[j].price, offers[j].lowPrice, spec.price].filter(function (one) { return !isBlank(one); })[0];
    if (raw === undefined) continue;
    written = String(raw);
    price = readPrice(raw);
    currency = firstText([offers[j].priceCurrency, spec.priceCurrency]);
  }
  if (price === null && !isBlank(data.meta_price)) {
    written = String(data.meta_price);
    price = readPrice(data.meta_price);
    currency = firstText([data.meta_currency]) || currency;
  }
  var picture = images.concat(asList(data.og_image)).map(function (one) {
    return fullAddress(isRecord(one) ? one.contentUrl || one.url : one, pageUrl);
  }).filter(Boolean)[0] || "";
  var title = firstText([name, data.og_title, data.h1]);
  if (!title) throw new Error("No product was found on this page.");
  return {
    title: title, price: price, currency: price === null ? "" : currency.toUpperCase().slice(0, 3), image: picture,
    note: price !== null ? "" : written ? "Unclear price: " + written.slice(0, 40) : "No price found"
  };
}

// -- Price rule -------------------------------------------------------------

function ruleNumber(raw, words, fallback) {
  var text = String(raw === undefined || raw === null ? "" : raw).trim().replace(",", ".");
  if (!text) return fallback;
  if (!/^-?\d+(\.\d+)?$/.test(text)) throw new Error(words + " must be a number.");
  return Number(text);
}

function buildPriceFormula(ref, rule) {
  var percent = ruleNumber(rule.percent, "The percentage", 0);
  var amount = ruleNumber(rule.amount, "The amount", 0);
  var rate = ruleNumber(rule.rate, "The exchange rate", 1);
  var ending = String(rule.ending || "");
  if (percent <= -100) throw new Error("The percentage must be more than -100.");
  if (rate <= 0) throw new Error("The exchange rate must be more than 0.");
  if (["", "0.99", "0.95", "0.00"].indexOf(ending) === -1) throw new Error("The price ending must be .99, .95 or .00.");
  var price = ref + (rate === 1 ? "" : "*" + rate) + (percent ? "*" + Number((1 + percent / 100).toFixed(6)) : "") +
    (amount ? (amount > 0 ? "+" : "") + amount : "");
  // With an ending, the price goes up to the next one, never below the price that the rule gives.
  var tail = Number(ending);
  var result = !ending ? "ROUND(" + price + ",2)" : (tail ? tail : "") + "-INT(-ROUND(" + price + (tail ? "-" + tail : "") + ",2))";
  return "=IF(ISNUMBER(" + ref + ")," + result + ",\"\")";
}

/** Adds a column with a normal Sheets formula. No ApiClay call. */
function insertPriceColumn(form) {
  var sheet = SpreadsheetApp.getActiveSheet();
  var from = columnNumber(form.column);
  var rows = chosenRows(sheet, form.rows);
  var letter = columnLetter(from);
  var formulas = [];
  for (var i = 0; i < rows.count; i++) formulas.push([buildPriceFormula(letter + (rows.first + i), form)]);
  var column = sheet.getLastColumn() + 1;
  makeRoom(sheet, 1, column);
  sheet.getRange(rows.first, column, rows.count, 1).setFormulas(formulas);
  writeLabels(sheet, 2, column, ["New price"]);
  return { column: columnLetter(column), rows: rows.count, formula: formulas[0][0] };
}

// -- Monitors ---------------------------------------------------------------

/** Creates a monitor. Its signing secret is returned once and is not kept here. */
function createSheetMonitor(form) {
  var name = String(form.name || "").trim();
  if (!name || name.length > 80) throw new Error("Give the monitor a name of at most 80 characters.");
  var call = readForm(form);
  if (call.inputs.some(function (one) { return one.column; })) {
    throw new Error("A monitor needs typed values, because it runs without this sheet.");
  }
  var interval = Number(form.interval);
  if (APICLAY_MONITOR_INTERVALS.indexOf(interval) === -1) throw new Error("Choose how often to check.");
  var url = String(form.url || "").trim();
  if (!/^https:\/\/[^\s\/]+\.[^\s]+$/i.test(url)) {
    throw new Error("Enter a web address that starts with https:// and can receive the message.");
  }
  var isBody = call.method === "POST";
  var values = {};
  call.inputs.forEach(function (one) {
    if (isBlank(one.value)) return;
    if (one.inPath) call.route = call.route.replace("{" + one.name + "}", encodeURIComponent(String(one.value)));
    else values[one.name] = typedInput(one.value, one.type, isBody);
  });
  var slash = call.route.indexOf("/");
  var target = { vendor: call.route.slice(0, slash), path: call.route.slice(slash + 1), method: call.method };
  if (Object.keys(values).length) target[isBody ? "body" : "query"] = values;
  var secret = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");
  var payload = {
    name: name, target: target, schedule: { interval_seconds: interval }, webhook: { url: url, secret: secret }, active: true
  };
  var watch = String(form.watch || "").trim();
  if (watch) payload.diff = { mode: "jsonpath", paths: [watch] };
  createApiClayMonitor(payload);
  return { secret: secret };
}
