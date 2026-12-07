VYRA RECIPE CONTROLLER — STAGE 3 UPGRADE

Included:
- Complete updated Code.gs (preserves Stage 1 / Stage 2 / Stage 2.1.1 code and appends Stage 3)
- Complete updated Index.html (preserves existing modules and adds Menu Master & Portion Costing)

INSTALL
1. Make a copy of the bound Google Sheet first.
2. Open Extensions > Apps Script.
3. Replace the complete contents of Code.gs with this package's Code.gs.
4. Replace the complete contents of Index.html with this package's Index.html.
5. Save both files.
6. Run setupVYRAController once from the Apps Script editor and authorize if prompted. This creates only missing tabs and does not clear existing records.
7. Run seedVYRAStage3Menu once, or use the Import menu PDF items button in the app. It adds missing menu records and does not overwrite existing menu rows/prices.
8. Deploy > Manage deployments > Edit the existing Web App deployment > select New version > Deploy.
9. Reload the Web App and open Menu & Costing.

IMPORTANT
- Menu recipe portions are intentionally blank. Enter measured per-serving quantities; no portions are fabricated.
- Ingredient component quantity must match Ingredient Master Base Unit.
- Batch component quantity must match Batch Net Yield Unit.
- Pending / Verify Rate components do not produce an approved complete food cost.
- Menu PDF add-ons are listed as separate records where shown: meal upgrade, extra cheese, and pasta upgrades. Combo descriptions are preserved as source notes in the menu PDF; no combo recipes are auto-created.
- Google Apps Script execution and deployment must be tested in the user's Google account. Local JavaScript syntax checks passed; Apps Script runtime cannot be simulated in this package.
