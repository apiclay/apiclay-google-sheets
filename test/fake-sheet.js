"use strict";

// A small stand-in for Google's services, with a sheet that keeps its cells.
(function (root) {
  function fakeGoogle({ cells, answer, name = "Products" }) {
    const store = new Map();
    const cache = new Map();
    const calls = [];
    const state = { row: 2, column: 1, rows: 1, maxRows: 1000, maxColumns: 26 };
    const grid = cells.map((line) => line.slice());
    const formulas = {};
    const get = (r, c) => (grid[r - 1] && grid[r - 1][c - 1] !== undefined ? grid[r - 1][c - 1] : "");
    const set = (r, c, v) => {
      while (grid.length < r) grid.push([]);
      // As in Google Sheets, an apostrophe in front is not shown.
      grid[r - 1][c - 1] = typeof v === "string" && v[0] === "'" ? v.slice(1) : v;
    };
    const range = (row, column, rows, columns) => {
      if (row < 1 || column < 1 || rows < 1 || columns < 1 || row + rows - 1 > state.maxRows || column + columns - 1 > state.maxColumns) {
        throw new Error("The coordinates of the range are outside the dimensions of the sheet.");
      }
      const each = (work) => Array.from({ length: rows }, (_a, r) => Array.from({ length: columns }, (_b, c) => work(r, c)));
      return {
        getRow: () => row, getColumn: () => column, getNumRows: () => rows,
        getValues: () => each((r, c) => get(row + r, column + c)),
        getFormulas: () => each((r, c) => formulas[`${row + r}:${column + c}`] || ""),
        setValues: (v) => {
          if (v.length !== rows || v.some((line) => line.length !== columns)) throw new Error("Wrong number of rows or columns.");
          sheet.writes.push({ row, column, values: JSON.parse(JSON.stringify(v)) });
          each((r, c) => { set(row + r, column + c, v[r][c]); delete formulas[`${row + r}:${column + c}`]; });
        },
        setFormulas: (v) => each((r, c) => { set(row + r, column + c, v[r][c]); formulas[`${row + r}:${column + c}`] = v[r][c]; }),
      };
    };
    const used = () => grid.map((line, i) => (line.some((v) => v !== "" && v !== undefined) ? i + 1 : 0));
    const sheet = {
      writes: [],
      getName: () => state.name || name,
      getLastRow: () => Math.max(0, ...used()),
      getLastColumn: () => Math.max(0, ...grid.map((line) => line.reduce((last, v, i) => (v !== "" && v !== undefined ? i + 1 : last), 0))),
      getMaxRows: () => state.maxRows,
      getMaxColumns: () => state.maxColumns,
      insertRowsAfter: (_at, n) => { state.maxRows += n; },
      insertColumnsAfter: (_at, n) => { state.maxColumns += n; },
      getActiveRange: () => range(state.row, state.column, state.rows, 1),
      getRange: range,
    };
    const book = {
      getId: () => "book-1", getName: () => "My shop", getActiveSheet: () => sheet,
      getSheetByName: (n) => (n === sheet.getName() ? sheet : null), getSpreadsheetTimeZone: () => "Etc/UTC",
    };
    let uuid = 0;
    const services = {
      PropertiesService: { getUserProperties: () => ({
        getProperty: (k) => (store.has(k) ? store.get(k) : null),
        setProperty: (k, v) => { if (String(v).length > 9216) throw new Error("Argument too large"); store.set(k, String(v)); },
        deleteProperty: (k) => store.delete(k),
      }) },
      CacheService: { getUserCache: () => ({ get: (k) => (cache.has(k) ? cache.get(k) : null), put: (k, v) => cache.set(k, String(v)), remove: (k) => cache.delete(k) }) },
      LockService: { getUserLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
      Utilities: {
        DigestAlgorithm: { SHA_256: "SHA_256" }, Charset: { UTF_8: "UTF_8" }, sleep: () => {},
        getUuid: () => `0000000${++uuid}-1111-2222-3333-444444444444`,
        // Good enough to tell two texts apart. Google uses the real one.
        computeDigest: (_a, text) => { const out = Array(32).fill(7); [...text].forEach((ch, i) => { out[i % 32] = (out[i % 32] * 31 + ch.codePointAt(0) + i) % 256; }); return out; },
        formatDate: (date, _zone, form) => { const iso = date.toISOString(); return form === "HH:mm:ss" ? iso.slice(11, 19) : form === "yyyy-MM-dd" ? iso.slice(0, 10) : iso.slice(0, 19); },
      },
      UrlFetchApp: { fetch: (url, opts) => {
        const call = { method: String(opts.method).toUpperCase(), url, headers: opts.headers, body: opts.payload ? JSON.parse(opts.payload) : null };
        calls.push(call);
        const got = answer(call);
        const text = typeof got.body === "string" ? got.body : JSON.stringify(got.body === undefined ? {} : got.body);
        return { getResponseCode: () => got.status || 200, getHeaders: () => got.headers || { "Content-Type": "application/json" }, getContentText: () => text, getContent: () => text };
      } },
      SpreadsheetApp: { getActiveSpreadsheet: () => book, getActiveSheet: () => sheet, getUi: () => ({}) },
    };
    return {
      services, calls, grid, formulas, sheet, store,
      select: (row, column, rows = 1) => Object.assign(state, { row, column, rows }),
      state,
    };
  }
  if (typeof module !== "undefined" && module.exports) module.exports = { fakeGoogle };
  else root.fakeGoogle = fakeGoogle;
})(typeof window === "undefined" ? globalThis : window);
