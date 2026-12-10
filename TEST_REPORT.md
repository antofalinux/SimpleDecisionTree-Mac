# Test report

## Static checks on supplied candidate

- ZIP integrity: PASS.
- Embedded VBA project: present; 19 code components extracted.
- Ribbon: 11 embedded PNG icons and callbacks.
- Help and About: final styling and short contributor name present in extracted RibbonMac source.
- Utility: legacy prompt still present; improved wording not in supplied binary.
- SHA-256: `eb731fb75af2436b2267c8f1c08986460769b0a3e93b91f5ee5ff54b7d5744dd`.

## Interactive tests reported by contributor during development

Ribbon controls, tree editing, complementary probabilities, Utility and Petroil regression (expected value 30,000) were reported working. Screenshots confirm final Help rendering and earlier About and Ribbon rendering. These are development-session results, not an independent execution of the exact packaged binary.

## Before public release

- Save the intended Utility prompt in the installed XLAM and re-export the final file.
- Export all VBA components and matching form designer files from that exact final XLAM.
- Confirm all nine Help sections fit, restart Excel and repeat Petroil and utility tests (including exponential cases).
- Review embedded metadata for personal paths before public distribution.
- Windows compatibility remains untested.
