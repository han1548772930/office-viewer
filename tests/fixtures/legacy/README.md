# Binary Office regression fixtures

Unmodified Apache POI test files, from the fixed `REL_5_2_0` tag, licensed under
the [Apache License 2.0](https://www.apache.org/licenses/LICENSE-2.0).

| Local file | Upstream | SHA-256 |
| --- | --- | --- |
| poi-simple.doc | [simple.doc](https://svn.apache.org/repos/asf/poi/tags/REL_5_2_0/test-data/document/simple.doc) | `4876e828e62d490fa188c7c4e47013e2e0dfdf02f5903dfd374bc0d2b2049ca1` |
| poi-Simple.xls | [Simple.xls](https://svn.apache.org/repos/asf/poi/tags/REL_5_2_0/test-data/spreadsheet/Simple.xls) | `2b5ec8298bacffdca61c50f6f7607da0a4e63cf76fa011c62f203e6a66bc072a` |

These contain genuine OLE Compound File data, rather than renamed OOXML ZIPs.
The production browser suite imports each through the visible file chooser,
checks known source content, edits it, downloads DOCX/XLSX, and imports that
download again. Broader legacy layout fidelity remains subject to its own samples.
