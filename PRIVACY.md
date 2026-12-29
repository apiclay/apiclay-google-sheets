# Privacy Policy for ApiClay for Google Sheets

Published by **ApiClay Team** (`https://apiclay.com`, `hello@apiclay.com`).

## What This Add-on Accesses

- **Current Spreadsheet Only (`spreadsheets.currentonly`):** Reads only the cells you pass to custom formulas or select for bulk enrichment, and writes results back to your chosen output column in the active spreadsheet. It cannot access other Google Sheets or Google Drive files.
- **External Requests (`script.external_request`):** Sends HTTPS requests exclusively to `https://api.apiclay.com/` (strictly enforced by `urlFetchWhitelist` in `appsscript.json`).
- **Sidebar and Card UI (`script.container.ui`):** Displays the ApiClay configuration sidebar and CardService homepage panel inside Google Sheets.

## How Data Is Forwarded to Upstream APIs

When you invoke `=APICLAY`, `=APICLAY_EXTRACT`, `=APICLAY_SEARCH`, `=APICLAY_DESCRIBE`, `=APICLAY_BALANCE`, `=APICLAY_CLIENT_APPS`, native `/v1/websets` bulk enrichment, `/v1/monitors`, or MCP helpers, your request inputs are sent over HTTPS to `https://api.apiclay.com/`. For gateway route calls, Webset jobs, and URL extractions, ApiClay forwards only the public parameters needed to fulfill the call to the chosen upstream API provider or target webpage.

## Credential Storage and Authentication

- Your personal ApiClay buyer API key is stored per user in Apps Script `PropertiesService.getUserProperties()`. It is never written into spreadsheet cells, shared `DocumentProperties`, or returned in plaintext to the sidebar.
- If you configure your own proxy credentials in the sidebar, they are stored per user in `PropertiesService.getUserProperties()`, never echoed back to the sidebar UI, used by ApiClay only for that extraction request (never saved to your ApiClay proxy list), and may remain encrypted in a background Webset job record until that Webset is deleted.
- Google Sheets uses personal buyer API keys (`Authorization: Bearer <api_key>`) managed at [apiclay.com/dashboard/keys](https://apiclay.com/dashboard/keys). You can clear your key anytime in the sidebar or revoke it immediately in the ApiClay dashboard. (ApiClay's OAuth 2.1 sign-in flow serves supported MCP clients such as ChatGPT, Cursor, Claude, Claude Code, and VS Code rather than Google Apps Script.)
- Read responses may be cached temporarily in per-user `CacheService.getUserCache()` (default 5 minutes) to reduce duplicate credit spend during recalculations.

## Full Policy and Contact

Read the full ApiClay Privacy Policy at [https://apiclay.com/privacy](https://apiclay.com/privacy). For privacy requests or support, email [hello@apiclay.com](mailto:hello@apiclay.com) or visit [https://apiclay.com/contact](https://apiclay.com/contact).
