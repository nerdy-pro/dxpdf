#!/usr/bin/env python3
"""Compare the CLI's drop-cap output with PDF goldens in the pinned container."""

import argparse
from dataclasses import dataclass
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile

from PIL import Image, ImageChops


DPI = 150
ANCHORED = "drop-cap-effects-probe"
UNANCHORED = "drop-cap-effects-word"
WORD_PAGINATION = (3, 5)  # dxpdf and Microsoft Word, respectively
# The exact DOCX input and the reviewed Word for Mac 16.115.3 export.
WORD_INPUT_SHA256 = "eff6d9eaa7bef0e2d5e32fed958d9c168abdedd017f2c2719cc77216917ab7e9"
WORD_GOLDEN_SHA256 = "cf1a1598d9e724c8fa2d79cc8c1d929cb77e550e8faef44a9825589e0cbf9b14"


@dataclass
class Page:
    png: Path
    points: tuple[Decimal, Decimal]
    pixels: tuple[int, int]


def run(command, *, pdf_tool=False):
    result = subprocess.run(command, capture_output=True, text=True)
    # Poppler can recover from malformed PDFs and still return success.
    if result.returncode or (pdf_tool and result.stderr):
        details = result.stderr.strip() or result.stdout.strip()
        raise ValueError(f"{command[0]} exited {result.returncode}: {details}")
    return result.stdout


def rasterize(pdf, prefix):
    if not pdf.is_file() or pdf.stat().st_size == 0:
        raise ValueError(f"missing or empty PDF: {pdf}")

    info = run(["pdfinfo", "-f", "1", "-l", "2147483647", pdf], pdf_tool=True)
    count = re.search(r"^Pages:\s+(\d+)$", info, re.MULTILINE)
    if count is None or int(count[1]) == 0:
        raise ValueError(f"{pdf}: pdfinfo reported no pages")
    count = int(count[1])
    dimensions = re.findall(
        r"^Page\s+(\d+) size:\s+([\d.]+) x ([\d.]+) pts", info, re.MULTILINE
    )
    if [int(number) for number, _, _ in dimensions] != list(range(1, count + 1)):
        raise ValueError(f"{pdf}: pdfinfo omitted page sizes")

    run(["pdftoppm", "-r", str(DPI), "-png", pdf, prefix], pdf_tool=True)
    images = sorted(prefix.parent.glob(f"{prefix.name}-*.png"))
    if len(images) != count:
        raise ValueError(f"{pdf}: expected {count} page images, found {len(images)}")

    pages = []
    for (number, width, height), png in zip(dimensions, images, strict=True):
        if int(png.stem.rsplit("-", 1)[1]) != int(number):
            raise ValueError(f"{pdf}: missing image for page {number}")
        with Image.open(png) as image:
            image.load()
            if image.mode != "RGB":
                raise ValueError(f"{png}: expected RGB, found {image.mode}")
            pages.append(Page(png, (Decimal(width), Decimal(height)), image.size))
    return pages


def compare(actual, expected, label, difference_prefix):
    matches = len(actual) == len(expected)
    if not matches:
        print(f"{label}: page count differs (actual {len(actual)}, expected {len(expected)})")
    for number, (actual_page, expected_page) in enumerate(zip(actual, expected), start=1):
        if (actual_page.points, actual_page.pixels) != (expected_page.points, expected_page.pixels):
            actual_size = " x ".join(map(str, actual_page.points))
            expected_size = " x ".join(map(str, expected_page.points))
            print(
                f"{label} page {number}: dimensions differ "
                f"(actual {actual_size} pt, {actual_page.pixels} px; "
                f"expected {expected_size} pt, {expected_page.pixels} px)"
            )
            matches = False
        if actual_page.pixels != expected_page.pixels:
            continue
        with (
            Image.open(actual_page.png) as actual_image,
            Image.open(expected_page.png) as expected_image,
        ):
            difference = ImageChops.difference(actual_image, expected_image)
            bounds = difference.getbbox()
            if bounds is not None:
                print(f"{label} page {number}: changed RGB bounds {bounds} px")
                difference.save(difference_prefix.parent / f"{difference_prefix.name}-{number}.png")
                matches = False
    if matches:
        print(f"{label}: {len(actual)} pages match exactly at {DPI} DPI")
    return matches


def render(dxpdf, stem, directory):
    fixture = Path("test-files") / f"{stem}.docx"
    if not fixture.is_file():
        raise ValueError(f"missing input DOCX: {fixture}")
    if stem == UNANCHORED and sha256(fixture.read_bytes()).hexdigest() != WORD_INPUT_SHA256:
        raise ValueError(f"{fixture} has changed; re-export its Word golden and update both digests")
    pdf = directory / "actual.pdf"
    run([dxpdf, fixture, "-o", pdf])
    return pdf, rasterize(pdf, directory / "actual")


def reference(golden, directory, name):
    pages = rasterize(golden, directory / name)
    shutil.copyfile(golden, directory / f"{name}.pdf")
    return pages


def replace_goldens(candidates, golden_dir):
    golden_dir.mkdir(parents=True, exist_ok=True)
    # Stage all copies on the destination filesystem before replacing any PDF.
    with tempfile.TemporaryDirectory(prefix=".update-", dir=golden_dir) as temporary:
        replacements = []
        for source, destination in candidates:
            staged = Path(temporary) / destination.name
            shutil.copyfile(source, staged)
            replacements.append((staged, destination))
        for staged, destination in replacements:
            staged.replace(destination)
            print(f"Updated {destination}")


def run_suite(args, work):
    passed = True
    candidates = []
    for stem in (ANCHORED, UNANCHORED):
        directory = work / stem
        directory.mkdir()
        expected_known_failure = False
        try:
            actual_pdf, actual = render(args.dxpdf, stem, directory)
            dxpdf_name = f"{stem}.pdf"
            if stem == UNANCHORED:
                word_pdf = args.golden_dir / f"{stem}.pdf"
                if (
                    word_pdf.is_file()
                    and sha256(word_pdf.read_bytes()).hexdigest() != WORD_GOLDEN_SHA256
                ):
                    raise ValueError(f"{word_pdf} does not match the reviewed Word export")
                word = reference(word_pdf, directory, "word")
                word_matches = compare(actual, word, f"{stem} vs Word", directory / "word-diff")
                if not (args.update or args.expect_word_pagination_mismatch):
                    passed &= word_matches
                    continue
                counts = (len(actual), len(word))
                if counts != WORD_PAGINATION:
                    print(
                        f"{stem}: expected the known 3 vs 5 page difference, "
                        f"found {counts[0]} vs {counts[1]}. Review Word pagination."
                    )
                    passed = False
                    continue
                dxpdf_name = f"{stem}.dxpdf.pdf"
                expected_known_failure = True

            golden = args.golden_dir / dxpdf_name
            matches = False
            if golden.exists() or not args.update:
                expected = reference(golden, directory, "dxpdf")
                matches = compare(actual, expected, f"{stem} vs dxpdf", directory / "dxpdf-diff")
            if args.update and not matches:
                candidates.append((actual_pdf, golden))
            if not args.update:
                passed &= matches
                if expected_known_failure and matches:
                    print(f"KNOWN FAILURE: {stem} has 3 dxpdf pages and 5 Word pages")
        except (OSError, ValueError) as error:
            print(f"{stem}: {error}", file=sys.stderr)
            passed = False
    if args.update and passed:
        replace_goldens(candidates, args.golden_dir)
    return passed


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--update", action="store_true", help="replace dxpdf baselines explicitly")
    mode.add_argument(
        "--expect-word-pagination-mismatch",
        action="store_true",
        help="require the known 3 vs 5 page split and check against the dxpdf regression baseline",
    )
    parser.add_argument("--dxpdf", type=Path, required=True)
    parser.add_argument("--golden-dir", type=Path, default=Path("test-files/goldens"))
    parser.add_argument("--artifacts-dir", type=Path, default=Path("output/pdf-goldens"))
    args = parser.parse_args()
    args.dxpdf = args.dxpdf.resolve()

    args.artifacts_dir.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="run-", dir=args.artifacts_dir))
    try:
        passed = run_suite(args, work)
    except OSError as error:
        print(error, file=sys.stderr)
        passed = False
    if passed and not args.expect_word_pagination_mismatch:
        shutil.rmtree(work)
    else:
        print(f"PDFs, page images and RGB differences: {work}")
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main())
