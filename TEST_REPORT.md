# Test report

## Static checks on final supplied candidate

- ZIP integrity: PASS.
- Embedded VBA: 19 code components extracted.
- Utility: updated prompts, format preservation, result focus with Scroll:=False, status feedback confirmed in source.
- SHA-256: `c509bb7ac9946e7ad6459c28435499d945c2484cab8a9c8ae6dc5ccdfdc87816`.

## Interactive tests reported by contributor

Petroil Linear: 30,000, Drill selected. Exponential gamma 0.00001: Drill certainty equivalent approximately -23,379; No Drill selected, root 0. Return to Linear restored 30,000 and original formatting. Contributor confirmed focus and status feedback. These are reported Excel for Mac tests, not independently executed here.

## Remaining before public release

- Verify exact UserForm designer exports and reproducible source.
- Remove personal path from VBA project metadata and re-export.
- Confirm restart persistence and all Help sections if not already checked.
- Windows remains untested.
