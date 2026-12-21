# Sheet Studio — OpenUI for Excel

An Excel Office add-in that writes a dashboard into the workbook, not into a chat bubble. Open WebUI can generate the OpenUI Lang; Excel owns the cells, calculations, editable tables and charts.

**[Release and video](https://github.com/AalindOg/sheet-studio/releases/tag/v0.1.0)** · **[Editable forecast workbook](https://github.com/AalindOg/sheet-studio/releases/download/v0.1.0/Revenue-Forecast.xlsx)** · **[Excel add-in manifest](https://github.com/AalindOg/sheet-studio/releases/download/v0.1.0/Sheet-Studio.xml)**

## Judges: try the forecast in 30 seconds

1. Open the editable workbook. Switch **Scenario** from **Base** to **Stretch**. The forecast moves from **$140,000 to $161,000**; the chart follows.
2. Set **Growth** to **20%**. It moves to **$172,500**. Select the result cell to see the real formula behind it.
3. [Watch the 61-second demo](https://github.com/AalindOg/sheet-studio/releases/download/v0.1.0/Sheet-Studio-Demo.mp4) to see the real Open WebUI stream drive worksheet operations in the Office.js test recorder **before the response ends**. Start at [the stream-to-worksheet planner](src/plan.js), then follow the writes into [the Office.js adapter](src/excel.js).

**What’s different:** the add-in turns a prompt into a spreadsheet tool you can edit after closing the pane, not a chat answer you have to copy into cells. The public workbook is keyless; signed-in Excel add-in acceptance remains pending.

The forecast workbook is a standalone `.xlsx` example built from the same validated OpenUI program. It is not a capture of the add-in running in Excel. The [video](https://github.com/AalindOg/sheet-studio/releases/download/v0.1.0/Sheet-Studio-Demo.mp4) separates the Open WebUI generation from the editable workbook footage in LibreOffice.

## Try it inside Excel

1. Get the [demo manifest](https://nick-produce-linux-stages.trycloudflare.com/manifest.xml) from the temporary HTTPS install host. Save it as `Sheet-Studio.xml`.
2. In a signed-in Excel for the web workbook, go to **Home → Add-ins → More Settings → Upload My Add-in**. Choose the XML. If the option is missing, the account or organization may not allow sideloading. See [Microsoft’s directions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing).
3. In the Home ribbon under **OpenUI**, select **Open Studio**, then **Revenue forecast**. Choose **Stretch** in the sheet’s Scenario dropdown. In the sample, projected revenue moves from $140,000 to $161,000. Change the growth assumption to 20% and it moves to $172,500. The formula and chart reference real cells.

The hosted demo offers examples and **Paste OpenUI Lang**. It does not call a model. See [Open WebUI setup](docs/OPEN-WEBUI.md) for private natural-language generation and for using the same prompt as an Open WebUI model preset.

## What lands in the workbook

- **Dashboard, Heading, Note:** formatted sheet, section bands, and explanatory text on a fresh worksheet. Existing worksheets are not taken over.
- **NumberInput, TextInput, Dropdown:** editable cells, including Excel’s own list and numeric validation.
- **Slider:** in-cell value with step/limits and data bar; the Excel pane supplies the draggable control tied to that cell. This is not an embedded Excel scroll-bar Form Control.
- **Metric, Table, Chart:** native formulas, formatted Excel tables, and range-linked line, column, and bar charts. Use Excel’s ordinary save/download for `.xlsx`. These objects stay editable when the pane is closed.
- **Button:** reset only. On ExcelApi 1.18+ the worksheet action uses an in-cell checkbox. On earlier compatible versions it uses a Run dropdown. Actions require the pane to stay open; they are not VBA. A new build opens a new sheet and takes ownership of that sheet’s action callbacks.

Live generation validates completed statements and commits each with `Excel.run` and `context.sync()` before reading the next component. IDs and cell references stay stable; append-only streaming does not redraw or overwrite previously committed fields. This release does not support model-authored live patches to an existing worksheet, arbitrary Excel formulas, arbitrary generated actions, or Google Sheets. A stopped or malformed stream can leave a partially built worksheet; it does not undo completed writes. Review generated formulas and sample data before using them for decisions.

## Run the source

Use Node 24 LTS, then `npm ci`, `npm test`, and `npm run build`. Serve `server.mjs` behind trusted HTTPS; `APP_ORIGIN` must match the HTTPS address visible to Excel. Without model config, only examples and paste mode are available. `node manifest.mjs https://your-addin-origin` prints the install manifest. [Model configuration](docs/OPEN-WEBUI.md) includes separate owner and provider keys, with no workbook cells sent to providers.

## Code map

- [OpenUI parsing, component rules, stable layout, and stream commit](src/plan.js)
- [The native Excel object adapter](src/excel.js)
- [The in-Excel task pane](src/pane.js)
- [Open WebUI API streaming bridge](server.mjs) and [system prompt for an Open WebUI preset](open-webui/prompt.txt)
- [Excel add-in manifest](manifest.mjs) and [real-host acceptance checklist](docs/HOST-CHECK.md)
- [Offline example exporter](tools/export-sample.mjs) and [XLSX writer](tools/sample.py): install `xlsxwriter==3.2.9` in a Python virtual environment, then run `node tools/export-sample.mjs forecast Revenue-Forecast.xlsx` with that environment active. The exporter is not required to run the add-in.

## What was verified

The XML manifest passed Microsoft’s manifest validator. The Office.js tests record calls against a test host, not Microsoft Excel. A real Open WebUI v0.11.4 test instance backed by local Ollama streamed a new ad-budget program in 89 chunks; in the run used in the release video, the first worksheet operation reached the recorder at 6.1 seconds, before the stream ended at 12.8 seconds. The workbook creation route in Excel for the web requires a Microsoft sign-in that was not available for this run. The add-in has not been sideloaded inside a signed-in Excel session, and the project is not installed on your existing Open WebUI instance.
