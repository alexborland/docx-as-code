#!/usr/bin/env python3
"""
Command-line interface for docx-as-code.
"""

import argparse
import sys
from pathlib import Path

from .decompose import decompose_docx
from .compile import compile_docx


def cmd_decompose(args):
    """Decompose a DOCX file to YAML."""
    input_path = Path(args.input)

    if not input_path.exists():
        print(f"Error: File not found: {input_path}", file=sys.stderr)
        return 1

    # Determine output path
    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.with_suffix('.yaml')

    try:
        decompose_docx(input_path, output_path)
        print(f"Decomposed: {input_path} -> {output_path}")
        return 0
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1


def cmd_compile(args):
    """Compile a YAML file to DOCX."""
    input_path = Path(args.input)

    if not input_path.exists():
        print(f"Error: File not found: {input_path}", file=sys.stderr)
        return 1

    # Determine output path
    if args.output:
        output_path = Path(args.output)
    else:
        output_path = input_path.with_suffix('.docx')

    try:
        compile_docx(input_path, output_path)
        print(f"Compiled: {input_path} -> {output_path}")
        return 0
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1


def cmd_roundtrip(args):
    """Test round-trip: DOCX -> YAML -> DOCX."""
    input_path = Path(args.input)

    if not input_path.exists():
        print(f"Error: File not found: {input_path}", file=sys.stderr)
        return 1

    # Determine output paths
    if args.output:
        output_docx = Path(args.output)
        yaml_path = output_docx.with_suffix('.yaml')
    else:
        yaml_path = input_path.with_suffix('.yaml')
        output_docx = input_path.with_stem(input_path.stem + '-roundtrip')

    try:
        # Decompose
        print(f"Decomposing: {input_path} -> {yaml_path}")
        data = decompose_docx(input_path, yaml_path)

        # Compile
        print(f"Compiling: {yaml_path} -> {output_docx}")
        compile_docx(data, output_docx)

        print(f"Round-trip complete: {output_docx}")
        return 0
    except Exception as e:
        print(f"Error: {e}", file=sys.stderr)
        return 1


def main():
    parser = argparse.ArgumentParser(
        prog='docx-as-code',
        description='Define Word documents as YAML, with round-trip DOCX support'
    )
    parser.add_argument('--version', action='version', version='%(prog)s 0.1.0')

    subparsers = parser.add_subparsers(dest='command', required=True)

    # decompose command
    decompose_parser = subparsers.add_parser(
        'decompose',
        help='Convert a DOCX file to YAML',
        aliases=['d']
    )
    decompose_parser.add_argument('input', help='Input DOCX file')
    decompose_parser.add_argument('-o', '--output', help='Output YAML file (default: same name with .yaml extension)')
    decompose_parser.set_defaults(func=cmd_decompose)

    # compile command
    compile_parser = subparsers.add_parser(
        'compile',
        help='Convert a YAML file to DOCX',
        aliases=['c']
    )
    compile_parser.add_argument('input', help='Input YAML file')
    compile_parser.add_argument('-o', '--output', help='Output DOCX file (default: same name with .docx extension)')
    compile_parser.set_defaults(func=cmd_compile)

    # roundtrip command
    roundtrip_parser = subparsers.add_parser(
        'roundtrip',
        help='Test round-trip: DOCX -> YAML -> DOCX',
        aliases=['rt']
    )
    roundtrip_parser.add_argument('input', help='Input DOCX file')
    roundtrip_parser.add_argument('-o', '--output', help='Output DOCX file')
    roundtrip_parser.set_defaults(func=cmd_roundtrip)

    args = parser.parse_args()
    return args.func(args)


if __name__ == '__main__':
    sys.exit(main())
