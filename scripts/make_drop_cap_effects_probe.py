#!/usr/bin/env python3
"""Build the two drop-cap effects fixtures. The effects (`w:shadow` §17.3.2.31,
`w:outline` §17.3.2.23, `w:emboss` §17.3.2.13, `w:imprint` §17.3.2.18) reach
the glyph in its drop-cap frame (§17.3.1.11) under the general run rules.
`drop-cap-effects-probe.docx` uses anchored frames and occupies three pages.
`drop-cap-effects-word.docx` reproduces the input without explicit anchors behind the
five-page Word export `drop-cap-effects-probe.pdf`. Both files repeat the
same cases in drop mode, margin mode, and ordinary text.
"""

import pathlib
import zipfile

ROOT = pathlib.Path(__file__).resolve().parent.parent
OUT = ROOT / "test-files"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>
"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"""

#: (letter, rPr effects on that letter, label)
CASES = [
    ("P", "", "plain"),
    ("S", "<w:shadow/>", "shadow"),
    ("O", "<w:outline/>", "outline"),
    ("E", "<w:emboss/>", "emboss"),
    ("I", "<w:imprint/>", "imprint"),
    ("C", "<w:outline/><w:shadow/>", "combined"),
]


def sample_run(letter: str, r_pr: str) -> str:
    return (
        '<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>'
        f'{r_pr}<w:sz w:val="80"/></w:rPr><w:t>{letter}</w:t></w:r>'
    )


def drop_cap_case(mode: str, letter: str, r_pr: str, label: str, *, anchored: bool) -> str:
    keep_next = "<w:keepNext/>" if anchored else ""
    frame_position = ' w:wrap="around" w:vAnchor="text" w:hAnchor="text"' if anchored else ""
    text_alignment = '<w:textAlignment w:val="baseline"/>' if anchored else ""
    return (
        f'<w:p><w:pPr>{keep_next}<w:framePr w:dropCap="{mode}" w:lines="2"'
        f' w:hSpace="160"{frame_position}/>'
        '<w:spacing w:line="960" w:lineRule="exact"/>'
        f'{text_alignment}</w:pPr>'
        + sample_run(letter, r_pr)
        + "</w:p>"
        '<w:p><w:pPr><w:spacing w:line="480" w:lineRule="exact" w:after="240"/></w:pPr>'
        f'<w:r><w:t>{label} body</w:t><w:br/><w:t>Second line</w:t></w:r></w:p>'
    )


def ordinary_case(letter: str, r_pr: str, label: str) -> str:
    return (
        '<w:p><w:pPr><w:spacing w:line="960" w:lineRule="exact" w:after="240"/></w:pPr>'
        + sample_run(letter, r_pr)
        + f'<w:r><w:t xml:space="preserve">  {label} run</w:t></w:r></w:p>'
    )


def heading(title: str, new_page: bool = False) -> str:
    page_break = "<w:pageBreakBefore/>" if new_page else ""
    return f'<w:p><w:pPr>{page_break}</w:pPr><w:r><w:t>{title}</w:t></w:r></w:p>'


def document(*, anchored: bool) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>"
        + heading("Drop caps in the text")
        + "".join(drop_cap_case("drop", *case, anchored=anchored) for case in CASES)
        + heading("Drop caps in the margin", new_page=True)
        + "".join(drop_cap_case("margin", *case, anchored=anchored) for case in CASES)
        + heading("Ordinary text controls", new_page=True)
        + "".join(ordinary_case(*case) for case in CASES)
        + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"'
        ' w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
        "</w:body></w:document>"
    )


def write_fixture(target: pathlib.Path, *, anchored: bool) -> None:
    # Fixed timestamps so regenerating an unchanged fixture produces
    # identical bytes and does not show up as a diff.
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in (
            ("[Content_Types].xml", CONTENT_TYPES),
            ("_rels/.rels", ROOT_RELS),
            ("word/document.xml", document(anchored=anchored)),
        ):
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, data)
    print(f"wrote {target.relative_to(ROOT)} ({target.stat().st_size} bytes)")


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    write_fixture(OUT / "drop-cap-effects-probe.docx", anchored=True)
    write_fixture(OUT / "drop-cap-effects-word.docx", anchored=False)


if __name__ == "__main__":
    main()
