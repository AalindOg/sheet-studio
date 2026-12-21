# Excel host acceptance checklist

Use a blank, disposable workbook in a signed-in Microsoft Excel host. Do not test on an existing production workbook. First, write `DO NOT CHANGE` in `A1` on the initial worksheet and leave that worksheet open.

1. Upload the generated add-in-only XML via **Home → Add-ins → More Settings → Upload My Add-in** in Excel for the web. Open **Sheet Studio**. The pane should say **Connected to Excel**. An anonymous browser hitting the HTTPS URL directly shows install instructions by design.
2. Select **Revenue forecast**. A new worksheet should appear and the activity entries should advance as commits complete. Confirm `DO NOT CHANGE` still exists on the original sheet. To verify streaming from a real model rather than the sample, repeat using **Build worksheet** with a configured provider; separately record the first sheet write and the provider EOF.
3. Read the `Q4 scenario forecast` cell, initially **$140,000**. Pick **Stretch** from the Scenario cell's dropdown; the metric should become **$161,000**, and its source table and plotted forecast should change. Move the pane slider from 12% to 20% and release it; the sheet control changes to 20% and forecast becomes **$172,500**. Also edit the cell directly, with the pane visible.
4. Invoke **Reset assumptions** in the workbook (checkbox or Run selection, depending on Excel requirements). Confirm the generated inputs return to defaults; data-table edits are not reset. Repeat from the pane button. The sheet action listener requires the pane to stay loaded.
5. Close the pane. Edit the scenario again: dropdowns, charts and formulas must still work. Save an ordinary `.xlsx`, reopen, and verify Excel still exposes editable native table and chart objects. The pane/worksheet action and drag slider are not standalone macro controls.
6. Start a second generation and click **Stop** mid-stream. The original workbook and earlier sheet should remain intact. Already committed objects may remain on the new partial sheet. Never claim a cancelled request can undo an already running Excel sync.

Evidence from mock Office.js objects is contract coverage, not a real Microsoft runtime test. The Excel-on-the-web workbook route required Microsoft sign-in in the available browser. Only mark this checklist passed after actually opening the add-in in a licensed/permitted host.
