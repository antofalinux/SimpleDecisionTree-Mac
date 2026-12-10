# Source provenance and build notes

The VBA code was extracted directly from the supplied XLAM. The three .frm designer headers and .frx resources were taken from the earlier exported source archive and paired with the extracted form code. They are provisional, not a verified exact designer export. Document class code should be copied into the existing ThisWorkbook and Sheet1 modules, not imported as ordinary classes.

To obtain exact corresponding source, open the final XLAM in Excel VBA editor, export each standard module, document module and UserForm (including .frx), and replace src/ with those exports. Preserve original licence headers. Compile and save in Excel as XLAM. The customUI package parts are included in ribbon/customUI; if Excel does not preserve them, restore the customUI parts and their package relationships and content types from the supplied XLAM using an Open XML packaging tool. Do not publish until a complete corresponding source and build procedure have been verified.

The supplied binary is unchanged and contains the full embedded VBA project. Its project metadata includes a local user-directory path; review before public release. No executable macros were run during packaging.
