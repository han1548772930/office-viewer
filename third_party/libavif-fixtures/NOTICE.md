# libavif test images

The original test images in `tests/fixtures/pdf-images` were retrieved from
`AOMediaCodec/libavif` tag `v1.3.0` on 2026-12-11:

- `tests/data/white_1x1.avif`
- `tests/data/draw_points_idat.avif`

The upstream `tests/data/README.md` licenses both files under the same terms as
libavif. The complete upstream license and notices are preserved in `LICENSE`.
Source URLs, byte lengths and SHA-256 are recorded in
`.codex-artifacts/univer-1.6.3/pdf-image-fixture-sources.json`.

These files exercise this project's PDF image decoding and native round trips.
No libavif library is installed, linked or executed. They do not provide product
behavior evidence; that remains the fixed Univer 1.6.3 reference.
