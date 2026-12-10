# Simple Decision Tree — macOS 2026 Edition

Community adaptation of Simple Decision Tree 1.4, an Excel add-in for creating and evaluating decision trees. This is an independent candidate release, not an official upstream release.

![Ribbon](screenshots/ribbon.png)

## Features

- Native Excel Ribbon with eleven custom icons.
- Decision and chance nodes, branch editing and complementary probabilities.
- Modernised Help and About dialogs.
- Linear and exponential utility options.

## Installation

1. Download `dist/SimpleDecisionTree_v1.5_Mac.xlam`.
2. In Excel for Mac, open Tools > Excel Add-ins and disable older Simple Decision Tree versions.
3. Browse to the XLAM, enable it and restart Excel.
4. Open a workbook and select the Decision Tree tab.

Only enable macros from sources you trust. No programmatic VBA project access is required for normal use.

## Help

![Help](screenshots/help.png)

## Compatibility and status

Tested interactively by the contributor on Excel for macOS during development. Windows and other Excel versions are not verified. The supplied candidate retains the legacy Utility prompt; the improved prompt was demonstrated in Excel but is not present in the supplied saved binary. See TEST_REPORT.md before publishing.

## Source and build

`src/` contains VBA code extracted from the supplied candidate, with legacy form designer resources from the original export. These form resources have not been independently verified against the final binary. The XLAM also contains the complete embedded VBA project. See SOURCE_NOTES.md for limitations and instructions to complete a reproducible source export.

## Credits and licence

Original: Thomas Seyller (2008). Contributions: William VanHoomissen (2009–2012). macOS adaptation and Ribbon interface: Carlos Villalobos (2026).

Upstream: https://decisiontree.sourceforge.net/

GNU GPL version 3 or later, with the original additional permission for Office library calls retained in the source and LICENSE-NOTICE.md. No warranty.
