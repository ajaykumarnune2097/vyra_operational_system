# VYRA Recipe Controller — Stage 2.1.1 Non-costed recipe lines

This is a small upgrade to the Stage 2.1 Batch Recipe Editor. It adds an explicit **Non-costed** cost treatment for recipe inputs that are used but have no direct purchase cost (for example, the user's on-site water source).

## Install safely
1. Keep the existing Google Sheets backup and optionally copy the current Apps Script files.
2. In the existing bound Apps Script project, append the complete contents of this package's `Code.gs` to the very bottom of the existing `Code.gs`. It includes the Stage 2.1 editor functions plus the newer overrides for costing and saving. Do not replace your entire existing Code.gs with this file; it includes the Stage 2.1 editor layer, not the original Stage 1/2 foundation.
3. Replace the existing `Index.html` contents with this package's `Index.html`.
4. Save, then Deploy → Manage deployments → Edit → New version → Deploy. Keep Execute as Me and access Only myself.
5. Hard refresh the web app (Ctrl+Shift+R).
6. Do NOT run the Stage 2 seed function.

## Mark Garlic Mayo water as Non-costed
1. Open Batch Recipes → Garlic Mayo → View details → Edit recipe.
2. Find the Water line (1 glass; costing quantity 285 g).
3. Keep Ingredient = Water, recipe quantity = 1, recipe unit = glass, costing quantity = 285, costing unit = g.
4. In Cost treatment / notes, select **Non-costed**.
5. Add note: `On-site water source; no direct purchase cost allocated.`
6. Save recipe changes.

The line remains in the recipe, receives Unit Cost ₹0 and Line Cost ₹0, and is not counted as a pending cost line. This is a direct ingredient-cost treatment only; indirect water utility costs can be handled later as overheads.

## Meaning of treatments
- Confirmed / Derived: normal costing path; Derived preserves that conversion was calculated from confirmed measurements.
- Verify Rate: cost exists but requires verification.
- Pending: unresolved ingredient match, rate or conversion.
- Non-costed: explicitly accepted zero direct ingredient cost. Do not use this just because a rate is missing.

No seed or database migration is required. Existing 11 batches and recipe lines are preserved.
