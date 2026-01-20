#!/usr/bin/env python3
"""
Test round-trip functionality on all sample files.
"""

import sys
import os
from pathlib import Path

# Add src to path
sys.path.insert(0, str(Path(__file__).parent.parent / "src"))

from docx_as_code.decompose import decompose_docx
from docx_as_code.compile import compile_docx

SAMPLES_DIR = Path(__file__).parent.parent / "samples"
OUTPUT_DIR = SAMPLES_DIR / "roundtrip"


def test_roundtrip(docx_file: Path) -> tuple[bool, str]:
    """
    Test round-trip on a single file.

    Returns (success, message)
    """
    try:
        # Create output directory
        OUTPUT_DIR.mkdir(exist_ok=True)

        # Decompose
        yaml_file = OUTPUT_DIR / f"{docx_file.stem}.yaml"
        data = decompose_docx(docx_file, yaml_file)

        # Compile
        output_docx = OUTPUT_DIR / f"{docx_file.stem}-roundtrip.docx"
        compile_docx(data, output_docx)

        # Verify output exists and is valid
        if not output_docx.exists():
            return False, "Output file not created"

        if output_docx.stat().st_size < 100:
            return False, f"Output file too small ({output_docx.stat().st_size} bytes)"

        # Check it's a valid ZIP (DOCX)
        import zipfile
        if not zipfile.is_zipfile(output_docx):
            return False, "Output is not a valid ZIP/DOCX file"

        # Check required parts exist
        with zipfile.ZipFile(output_docx, 'r') as zf:
            names = zf.namelist()
            required = ['word/document.xml', 'word/styles.xml', '[Content_Types].xml']
            for req in required:
                if req not in names:
                    return False, f"Missing required part: {req}"

        return True, f"OK (YAML: {yaml_file.stat().st_size:,} bytes, DOCX: {output_docx.stat().st_size:,} bytes)"

    except Exception as e:
        return False, f"Error: {e}"


def main():
    print("=" * 60)
    print("DOCX Round-Trip Test")
    print("=" * 60)
    print()

    # Find all DOCX files in samples directory
    docx_files = sorted(SAMPLES_DIR.glob("*.docx"))

    if not docx_files:
        print("No DOCX files found in samples directory!")
        return 1

    results = []
    for docx_file in docx_files:
        print(f"Testing: {docx_file.name}...", end=" ", flush=True)
        success, message = test_roundtrip(docx_file)
        results.append((docx_file.name, success, message))
        status = "✓" if success else "✗"
        print(f"{status} {message}")

    print()
    print("-" * 60)

    # Summary
    passed = sum(1 for _, success, _ in results if success)
    total = len(results)

    print(f"Results: {passed}/{total} passed")

    if passed < total:
        print("\nFailed tests:")
        for name, success, message in results:
            if not success:
                print(f"  - {name}: {message}")
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
