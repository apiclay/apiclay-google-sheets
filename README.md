# ApiClay for Google Sheets

Call 1,500+ REST APIs, extract webpages, run server-side Websets bulk enrichment, check balances, and manage monitors or Client Apps inside Google Sheets.

## What It Does

ApiClay for Google Sheets connects spreadsheets to `https://api.apiclay.com` using minimal Google Workspace OAuth scopes (`spreadsheets.currentonly`, `script.external_request`, `script.container.ui`) and a strict `urlFetchWhitelist` pinned to `https://api.apiclay.com/`.

- **Custom Formulas:**
  - `=APICLAY(route, paramsJson, fieldPath)` calls any marketplace or private API via `GET /v1/api/<vendor>/<path>` with per-user `CacheService` caching.
  - `=APICLAY_EXTRACT(url, format)` extracts public webpages to Markdown, text, JSON, semantic trees, links, or XHR JSON via `GET /v1/api/apiclay/extract`.
  - `=APICLAY_SEARCH(query, limit)` searches the ApiClay catalog for free via `GET /v1/catalog/search`.
  - `=APICLAY_DESCRIBE(vendor)` lists a vendor's routes, HTTP methods, route names, and credit pricing for free via `GET /v1/catalog/<vendor>`.
  - `=APICLAY_BALANCE()` returns your live credit balance via `GET /v1/account/status`.
  - `=APICLAY_CLIENT_APPS(appId)` lists your Client Apps or inspects one `app_...` ID via `POST /v1/mcp`.
- **Call an API (sidebar):** Search for an API or paste its cURL command, fill in the inputs from cells, look at one answer, then insert a formula, write a list as a table, or fill up to 10,000 rows with several inputs and several result columns.
- **Read websites (sidebar):** Read links from a box or a column as text, Markdown, links, structured data or product details (title, price, currency, picture), and add a price column with a normal Sheets formula.
- **Native Server-Side Websets Bulk Enrichment (`/v1/websets`):** Enrich up to 10,000 selected rows via `POST /v1/websets`, poll `GET /v1/websets/<id>`, read paginated rows via `GET /v1/websets/<id>/rows`, export CSV via `/export.csv`, and pause, resume, or cancel jobs from the sidebar.
- **Live Account Balance, Pricing & Scheduled Monitors:** Inspect live balances (`GET /v1/account/status`), proxy and browser render fees (`GET /v1/pricing/catalog`), and list, create, update, delete, or trigger monitors (`/v1/monitors`).
- **Publish Sheet Helper:** Guides you to publish your active Google Sheet in ApiClay Publisher Studio by selecting **Excel / CSV** as the datasource and pasting your Google Sheet URL.

## Setup

1. Create a personal buyer API key at [apiclay.com/dashboard/keys](https://apiclay.com/dashboard/keys).
2. Open a Google Sheet, launch **Extensions -> ApiClay -> Open ApiClay Sidebar**, and save your API key (stored in per-user `UserProperties`, never in cells).

**Shared sheets:** Google runs custom functions with the spreadsheet owner's settings. `=APICLAY(...)` and the other ApiClay formulas therefore always use the key saved by the spreadsheet **owner** and spend the owner's credits, also when another editor types the formula. Give edit access only to people who may spend your credits. The sidebar and the menu use the key of the person who opened them.
3. Test free catalog discovery with `=APICLAY_SEARCH("weather", 5)` or `=APICLAY_BALANCE()`.

## Security and Privacy

- Minimal OAuth scopes only; `urlFetchWhitelist` restricts outbound HTTP traffic solely to `https://api.apiclay.com/`.
- The sidebar uses DOM `textContent` updates with zero `innerHTML` sinks.
- Read [PRIVACY.md](PRIVACY.md) and [LICENSE](LICENSE) for privacy disclosures and MIT license terms.

## Testing Locally

```bash
node --test test/code.test.js test/tools.test.js
```

## Publisher and Support

- **Author:** ApiClay Team (`https://apiclay.com`)
- **Support:** [hello@apiclay.com](mailto:hello@apiclay.com) | [https://apiclay.com/contact](https://apiclay.com/contact)
- **Privacy Policy:** [PRIVACY.md](PRIVACY.md) | [https://apiclay.com/privacy](https://apiclay.com/privacy)
- **License:** [LICENSE](LICENSE) (MIT)
