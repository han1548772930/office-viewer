"""Build ordinary PDF fixtures without the OfficeViewerObjects private layer.

The image is the repository's existing PDF writer fixture. Both pages use
native Tj, TJ and Do operations. A single Form is invoked twice per page;
each invocation must remain independent when one native target is edited.
The second file contains an invalid, visible-to-inspection signature marker,
not a cryptographically valid signature. It exercises the existing edit guard.
"""

from hashlib import sha256
from pathlib import Path


ROOT = Path(__file__).resolve().parents[3]
DIRECTORY = Path(__file__).resolve().parent
IMAGE = ROOT / "crates/office-writer/tests/fixtures/pdf-page.jpg"


def jpeg_geometry(data: bytes) -> tuple[int, int, int]:
    if data[:2] != b"\xff\xd8":
        raise ValueError("Expected a JPEG fixture")
    offset = 2
    while offset + 4 <= len(data):
        if data[offset] != 0xFF:
            raise ValueError("Invalid JPEG marker")
        marker = data[offset + 1]
        offset += 2
        length = int.from_bytes(data[offset:offset + 2], "big")
        if marker in {0xC0, 0xC1, 0xC2}:
            height = int.from_bytes(data[offset + 3:offset + 5], "big")
            width = int.from_bytes(data[offset + 5:offset + 7], "big")
            return width, height, data[offset + 7]
        offset += length
    raise ValueError("JPEG frame header is missing")


def stream(attributes: str, content: bytes) -> bytes:
    return (f"<< {attributes} /Length {len(content)} >>\nstream\n".encode("ascii")
            + content + b"\nendstream")


def build(signature_marker: bool) -> bytes:
    image = IMAGE.read_bytes()
    width, height, channels = jpeg_geometry(image)
    color_space = "/DeviceGray" if channels == 1 else "/DeviceRGB"
    if channels not in {1, 3}:
        raise ValueError("Fixture must use a gray or RGB JPEG")
    resources = "/Resources << /Font << /F1 5 0 R >> /XObject << /Im1 6 0 R /Fm1 7 0 R >> >>"
    form = (b"BT /F1 12 Tf 1 0 0 1 4 20 Tm (Shared form text) Tj ET\n"
            b"q 18 0 0 18 122 14 cm /Im1 Do Q\n")

    def page_content(page: int) -> bytes:
        return (f"BT /F1 18 Tf 1 0 0 1 42 458 Tm (Native Tj page {page}) Tj ET\n"
                f"BT /F1 16 Tf 1 0 0 1 42 412 Tm [(Native TJ ) 0 (page {page})] TJ ET\n"
                "q 60 0 0 40 42 326 cm /Im1 Do Q\n"
                "q 1 0 0 1 42 218 cm /Fm1 Do Q\n"
                "q 1 0 0 1 42 138 cm /Fm1 Do Q\n").encode("ascii")

    objects = [
        ("<< /Type /Catalog /Pages 2 0 R"
         + (" /AcroForm 13 0 R" if signature_marker else "") + " >>").encode("ascii"),
        b"<< /Type /Pages /Count 2 /Kids [3 0 R 4 0 R] >>",
        f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 360 540] /Rotate 0 {resources} /Contents 8 0 R >>".encode("ascii"),
        f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 360 540] /Rotate 90 {resources} /Contents 9 0 R >>".encode("ascii"),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>",
        stream(f"/Type /XObject /Subtype /Image /Width {width} /Height {height} /ColorSpace {color_space} /BitsPerComponent 8 /Filter /DCTDecode", image),
        stream("/Type /XObject /Subtype /Form /FormType 1 /BBox [0 0 150 45] /Resources << /Font << /F1 5 0 R >> /XObject << /Im1 6 0 R >> >>", form),
        stream("", page_content(1)),
        stream("", page_content(2)),
        b"<< /Title (Ordinary native import editing fixture) /Producer (office-viewer authored test fixture) >>",
    ]
    if signature_marker:
        objects.extend([
            b"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /ByteRange [0 0 0 0] /Contents <00> >>",
            b"<< /FT /Sig /T (Invalid signature marker) /V 11 0 R >>",
            b"<< /Fields [12 0 R] /SigFlags 3 >>",
        ])
    output = bytearray(b"%PDF-1.7\n%\xe2\xe3\xcf\xd3\n")
    offsets = [0]
    for index, value in enumerate(objects, 1):
        offsets.append(len(output))
        output.extend(f"{index} 0 obj\n".encode("ascii") + value + b"\nendobj\n")
    xref = len(output)
    output.extend(f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode("ascii"))
    for offset in offsets[1:]:
        output.extend(f"{offset:010d} 00000 n \n".encode("ascii"))
    output.extend(f"trailer\n<< /Size {len(offsets)} /Root 1 0 R /Info 10 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode("ascii"))
    return bytes(output)


if __name__ == "__main__":
    for marker, filename in [(False, "native-import.pdf"), (True, "native-import-signature-marker.pdf")]:
        payload = build(marker)
        (DIRECTORY / filename).write_bytes(payload)
        print(f"{filename}: {len(payload)} bytes, SHA-256 {sha256(payload).hexdigest()}")
