# DrawingML text-warp definitions

The XML is data from docx4j `VERSION_17_2_1`, file
`docx4j-core/src/main/resources/org/docx4j/model/shapes/presetTextWarpDefinitions.xml`.
Source: https://github.com/plutext/docx4j/blob/VERSION_17_2_1/docx4j-core/src/main/resources/org/docx4j/model/shapes/presetTextWarpDefinitions.xml

SHA-256: `665b2e494d853d1e776d5b59322926a089ba7933236a9458e49389545c621fd1`.
The upstream Apache 2.0 license and notice are retained in this directory.
No docx4j runtime, commercial SDK or executable upstream renderer is included.

`python scripts/generate-sheet-shape-presets.py --text-warp` converts this XML
to the project's existing `SheetShapePresetGeometry` data contract. Its guides
and paths use the same geometry evaluator as ordinary Docs and Sheets shapes.
Generation is a data transformation; it is not application verification.
