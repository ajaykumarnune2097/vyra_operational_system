VYRA Recipe Controller — Stage 4 Upgrade

Files:
- Code.gs: complete Apps Script backend, based on the supplied Stage 3 source with Stage 4 additions.
- Index.html: complete frontend, based on the supplied Stage 3 source with the Daily Sales module.

Install:
1. Make a backup copy of the current Apps Script project and linked Google Sheet.
2. In Apps Script, replace the contents of Code.gs with this Code.gs.
3. Replace the contents of Index.html with this Index.html.
4. For .xlsx/.xls POS imports, enable the Advanced Google service: Apps Script editor > Services (+) > Drive API > Add. CSV imports do not require this service.
5. Save. In the linked Google Sheet, reload and run VYRA Controller > Initialise Stage 4 Sales & Shawarma. Authorize requested Google permissions.
6. Deploy > Manage deployments > Edit the existing Web App deployment > select New version > Deploy.
7. Open the deployed web app and select Daily Sales.

Important:
- The importer supports POS reports with columns similar to Order Item, Quantity, Rate, Value, Discount and Item Total. It scans the first 30 rows for the header.
- The business date is selected manually at import.
- Generic Shawarma names map to Rumali by default. Explicit Kubboos/Kubus names map to Kubboos. Salad wording is used to select the matching salad variant when present.
- Kubboos menu variants are initially inactive. VYRA Special Chicken Shawarma is represented as one item with a Rumali/Kubboos choice and optional salad in its variant text.
- Cash and UPI are entered manually; POS payment-mode totals are not imported.
- Sold-out status is manual and separate from sales quantity.
- Original uploaded POS files are retained in a Drive folder created for the import. A SHA-256 fingerprint blocks importing the exact same report again.
- No ingredient stock deduction is performed.

Validation performed here:
- JavaScript syntax checks passed for Code.gs and the inline frontend script.
- Apps Script execution, Drive API conversion, sheet permissions, and live web-app behavior have not been executed in the user's Google account. Test with a copy of the Sheet and one POS report before using for live daily close.
