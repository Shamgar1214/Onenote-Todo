# ONTM-1 · Restyle the task list and sync controls

Bundled DM Sans, blue approval page, system themes, task bands and selection edge, add ribbon, sync footer and attached picker.

## Checks

53 tests passed and TypeScript passed. Checked the page shell at 390 and 1280 px in both themes. Live sync and physical pen input remain unverified.

## Delivery

Branch `style/ontm-1` targets `main`. The changes are for review. No merge or deployment is included. Review the changed screens and complete outstanding device checks before release.

The offline shell now precaches the picker and DM Sans. Rechecked all 53 tests and TypeScript. A local Edge check with synthetic pages exercised handwriting heading selection and cancel on desktop and phone widths in both themes.
