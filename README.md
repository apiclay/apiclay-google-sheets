# ApiClay for Google Sheets: REST API Connector, JSON Import and Web Scraper

Import REST API data into Google Sheets without writing code. Search for an API, fill its inputs from your cells, and put the answer in the sheet with a formula or a bulk job. You can also scrape web pages into rows, and watch a price or another value for changes. The APIs come from [ApiClay](https://apiclay.com), and one API key works for all of them.

## Features

- **API connector:** search for an API, or paste a cURL command, and choose which values of the JSON answer you want.
- **Formulas:** call an API or read a web page from any cell with `=APICLAY()` and `=APICLAY_EXTRACT()`.
- **Bulk enrichment:** run one API for up to 10,000 rows. The job goes on when you close the sidebar, and you set the most credits it may use.
- **JSON to table:** write a list from an API answer as rows and columns.
- **Web scraper:** read links from a column as text, Markdown, links, structured data, or product details such as title, price and picture.
- **Price rules:** add a column with new prices, made with a normal Sheets formula.
- **Monitors:** call an API on a schedule and send a webhook when its answer changes.
- **Your sheet as an API:** open the ApiClay page that offers a Google Sheet as an API.

## Common uses

- Import JSON from a REST API into Google Sheets
- Enrich a list of companies, products or places with API data
- Collect product prices from a list of links
- Get exchange rates, weather or news into a spreadsheet
- Turn a cURL command into a Google Sheets formula

## Install

The add-on is a Google Apps Script project, so you can add it to one sheet yourself:

1. In your sheet, open **Extensions > Apps Script** and name the project `ApiClay`.
2. In **Project Settings**, turn on **Show "appsscript.json" manifest file in editor**.
3. Make files with the same names as the `.gs` and `.html` files here, and paste their content. Replace the content of `appsscript.json` too.
4. Save, and reload the sheet.
5. Open **Extensions > ApiClay > Open ApiClay Sidebar**. Google asks for your permission the first time.
6. Copy an API key from [apiclay.com/dashboard/keys](https://apiclay.com/dashboard/keys) and save it in the **Setup** tab.

To test it for free, type `=APICLAY_BALANCE()` in a cell.

## Formulas

| Formula | What it does | Cost |
|---|---|---|
| `=APICLAY(route, inputs, field)` | Calls an API and shows the answer, or one value of it | The price of the API |
| `=APICLAY_EXTRACT(url, format)` | Reads a web page | From 0.0001 credits, plus proxy data |
| `=APICLAY_SEARCH(query, limit)` | Searches for APIs | Free |
| `=APICLAY_DESCRIBE(vendor)` | Lists the routes and prices of an API | Free |
| `=APICLAY_BALANCE()` | Shows your credits | Free |
| `=APICLAY_CLIENT_APPS(app_id)` | Lists your Client Apps, or shows one | Free |

Inputs are written as JSON. The API in these examples is a placeholder:

```text
=APICLAY("weather/forecast", "{""city"":""London""}", "current.temp_c")
=APICLAY("users/profile/{id}", "{""id"":""42""}", "name")
=APICLAY_EXTRACT("https://example.com/guide", "markdown")
```

If a route has a part in braces, such as `{id}`, leave it as it is and give its value as an input. The sidebar writes these formulas for you.

## Costs

The add-on is free. API calls use the credits of your ApiClay account, and failed calls are refunded. Google can run a formula again, for example when you open the sheet. The same call within 5 minutes is answered from a cache and costs nothing. For many rows, use a bulk job instead of formulas.

## Shared sheets

Google runs formulas with the settings of the sheet's **owner**. So every `=APICLAY` formula uses the owner's key and credits, also when another editor typed it. Give edit access only to people who may spend your credits. The sidebar uses the key of the person who opened it.

## Security

- Your API key is saved in your own Google user settings. It is never written in a cell or sent back to the sidebar.
- The add-on can open only the sheet it runs in, not your other files.
- It can send requests only to `https://api.apiclay.com/`. This is fixed in `appsscript.json`.

[PRIVACY.md](PRIVACY.md) lists the data that is sent. Please report security problems to [hello@apiclay.com](mailto:hello@apiclay.com), not in a public issue.

## Working on the add-on

There is no build step. The tests need Node 18 or newer and use no network:

```bash
node --test test/*.test.js
```

| File | What it holds |
|---|---|
| `Code.gs` | Formulas, menu, and requests to ApiClay |
| `Tools.gs` | Server side of the sidebar tools |
| `Sidebar.html`, `SidebarTools.html`, `Style.html` | The sidebar |
| `ApiPicker.html` | The API search box |
| `appsscript.json` | Google permissions and the allowed address |

## Help

- Questions: [hello@apiclay.com](mailto:hello@apiclay.com) or [apiclay.com/contact](https://apiclay.com/contact)
- Bugs: [GitHub issues](https://github.com/apiclay/apiclay-google-sheets/issues)
- All APIs: [apiclay.com/discover](https://apiclay.com/discover)

## License

MIT, see [LICENSE](LICENSE).
