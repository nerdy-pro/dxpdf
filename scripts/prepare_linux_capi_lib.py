#!/usr/bin/env python3
"""Package Linux C ABI archives as native objects for cgo (issue #263)."""

import argparse
import os
import re
import subprocess
from collections.abc import Iterator
from pathlib import Path

# Skia's prebuilt objects carry empty ELF linker metadata. Rust's prebuilt
# standard library also carries LLVM bitcode alongside native code. Cargo
# flags cannot change either prebuilt input.
LINKER_SECTIONS = {".linker-options", ".deplibs"}
LINKER_TYPES = {"LLVM_LINKER_OPTIONS", "LLVM_DEPENDENT_LIBRARIES"}
BITCODE_SECTIONS = {".llvmbc", ".llvmcmd"}
SECTION_HEADER = re.compile(r"^\s*\[\s*\d+\]\s+(\S+)\s+(\S+)\s+\S+\s+\S+\s+([0-9a-fA-F]+)\s+")


def metadata_sections(archive: Path) -> Iterator[tuple[str, str, int]]:
    headers = subprocess.check_output(
        ["readelf", "--wide", "--section-headers", archive],
        text=True,
        env={**os.environ, "LC_ALL": "C"},
    )
    for line in headers.splitlines():
        match = SECTION_HEADER.match(line)
        if match:
            name, kind, size = match.groups()
            if name in LINKER_SECTIONS or kind in LINKER_TYPES or name in BITCODE_SECTIONS:
                yield name, kind, int(size, 16)


def prepare(archive: Path, check_only: bool) -> None:
    sections = set(metadata_sections(archive))
    names = sorted({name for name, _, _ in sections})
    if sections and not check_only:
        for name, kind, size in sections:
            if (name in LINKER_SECTIONS or kind in LINKER_TYPES) and size:
                raise SystemExit(f"{archive}: {name} has linker directives; review its dependencies")
        # objcopy also rebuilds the archive's symbol index. No code, symbols
        # or relocations are selected for removal.
        remove_sections = [f"--remove-section={name}" for name in names]
        subprocess.run(["objcopy", *remove_sections, archive], check=True)
        sections = set(metadata_sections(archive))
    if sections:
        remaining = ", ".join(sorted({name for name, _, _ in sections}))
        raise SystemExit(f"{archive}: unexpected linker metadata or LLVM bitcode: {remaining}")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="check the archives without rewriting them")
    parser.add_argument("archives", type=Path, nargs="+")
    args = parser.parse_args()
    for archive in args.archives:
        prepare(archive, args.check)


if __name__ == "__main__":
    main()
