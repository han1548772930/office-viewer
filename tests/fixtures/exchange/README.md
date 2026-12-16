# Office compatibility fixtures

`native-header-invalid-area.xlsx` is a synthetic derivative of
`native-header-picture.xlsx`. It uses a sheet-local `#REF!` print area,
a 107.25 × 30.75 pt VML logo, the odd header on page one and no manual
page breaks. The browser test checks rejection before area replacement,
then renders and reopens the repaired workbook. The optional external
sample runs separately via `OFFICE_NATIVE_HEADER_SAMPLE`.

SHA-256 `af3adcea56c2ee7fc887bc5e571e13b5d80c2519f010a6f71e80320436ab8969`.

The two `exchange-synthetic-*` files contain fictional test content already used
by the production import/export suite.

`native-excel-synthetic-roundtrip.xlsx` is the actual Excel 16.0, build 20625 save
of this project's browser export of `exchange-synthetic-sheets.xlsx`, generated
on 2026-12-01 (Asia/Shanghai). The browser changes A2 to `生产表格回环验证` before
export. Excel independently verifies A2 and formula D2 (`=B2*C2`), then saves a
new XLSX through its native object model. This fixture retains that binary
without rewriting its Office XML or project extensions.

SHA-256: `31c8b1e5b5c63a7899a2dd40a3c220bcd7142e79299e6b92c0684bea416cc9e4`.

It covers shared strings, a structured table, frozen first row, and a chart in
an absolute drawing anchor. Excel writes the inner `graphicFrame` transform
with zero width/height while the outer anchor owns its real extent. The parser
must retain the chart and source data with that standard representation.

`native-office-expectations.json` supplies the four external Office assertions
to the PowerShell validation script and browser reimport suite. See
`scripts/validation/native-office-roundtrip.ps1` and
`tests/browser/native-office-roundtrip.spec.ts`.
