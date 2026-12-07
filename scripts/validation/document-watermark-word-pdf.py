"""Verify actual Word-rendered watermark images on every physical PDF page."""
import argparse
import hashlib
import json
import re
from pathlib import Path

import fitz


def normalized_page_text(page):
    lines = []
    text = page.get_text("dict", flags=fitz.TEXTFLAGS_DICT & ~fitz.TEXT_PRESERVE_IMAGES)
    for block in text["blocks"]:
        for line in block.get("lines", []):
            spans = line["spans"]
            if len(spans) > 1:
                marker, body = spans[:2]
                # Word may attach the raised note number to the first body word.
                if (re.fullmatch(r"[0-9]+|[ivxlcdm]+", marker["text"].strip(), re.I)
                        and marker["size"] < body["size"] and marker["origin"][1] < body["origin"][1]):
                    lines.append(marker["text"] + " " + "".join(span["text"] for span in spans[1:]))
                    continue
            lines.append("".join(span["text"] for span in spans))
    return " ".join(" ".join(lines).split())


def inspect(case):
    contract = json.loads(Path(case["contractPath"]).read_text(encoding="utf-8"))
    result = {"id": case["id"], "status": "failed", "coveredPages": contract["coveredPages"]}
    try:
        pdf_path = Path(case["pdfPath"])
        result["pdfPath"] = str(pdf_path)
        result["pdfSha256"] = hashlib.sha256(pdf_path.read_bytes()).hexdigest()
        with fitz.open(pdf_path) as pdf:
            pages = []
            page_text = []
            for index, page in enumerate(pdf):
                page_text.append(normalized_page_text(page))
                images = page.get_image_info(hashes=True, xrefs=True)
                pages.append({"physicalPage": index + 1, "imageCount": len(images),
                              "images": [{"bbox": list(image["bbox"]), "width": image["width"],
                                          "height": image["height"], "digest": image["digest"].hex()}
                                         for image in images]})
                page.get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False).save(
                    pdf_path.with_name(f'{case["id"]}-page-{index + 1}.png'))
            result["pages"] = pages
            actual = [page["physicalPage"] for page in pages if page["imageCount"]]
            result["actualWatermarkPages"] = actual
            if len(pages) != len(contract["pages"]):
                raise AssertionError("Word PDF physical page count differs from the real editor layout")
            if actual != contract["coveredPages"]:
                raise AssertionError(f'Word rendered images on {actual}, expected {contract["coveredPages"]}')
            note_text = []
            for expected in contract.get('expectedNoteTextPages', []):
                pattern = re.compile(r'(?<!\w)' + re.escape(' '.join(expected['text'].split())) + r'(?!\w)')
                actual_pages = [index + 1 for index, text in enumerate(page_text) if pattern.search(text)]
                note_text.append({**expected, 'actualPhysicalPages': actual_pages})
            result['noteTextPages'] = note_text
            misplaced = [value for value in note_text if value['physicalPage'] not in value['actualPhysicalPages']]
            if misplaced:
                raise AssertionError(f'Word moved authored note text from its real layout page: {misplaced}')
        with fitz.open(case["baselinePdfPath"]) as baseline:
            baseline_images = [len(page.get_image_info()) for page in baseline]
            result["baselineImageCounts"] = baseline_images
            if any(baseline_images):
                raise AssertionError("An authored baseline image would make this watermark-only matrix ambiguous")
        result["status"] = "passed"
    except Exception as error:
        result["error"] = str(error)
    return result


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("report", type=Path)
    parser.add_argument("--output", type=Path,
                        default=Path("test-results/document-watermark-office/word-pdf.json"))
    args = parser.parse_args()
    report = json.loads(args.report.read_text(encoding="utf-8"))
    results = [inspect(case) for case in report["cases"]]
    output = {"word": report["applications"], "pdfEngine": fitz.version, "cases": results}
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(output, ensure_ascii=False, indent=2), encoding="utf-8")
    for case in results:
        print(f'{case["status"]}: {case["id"]}' + (f' - {case["error"]}' if "error" in case else ""))
    return 1 if any(case["status"] != "passed" for case in results) else 0


if __name__ == "__main__":
    raise SystemExit(main())
