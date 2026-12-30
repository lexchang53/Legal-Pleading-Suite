#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SKILL_DIR = Path(__file__).resolve().parents[1]
DRAFT_PLEADING = SKILL_DIR.parent / "draft-pleading"
sys.path.insert(0, str(DRAFT_PLEADING / "scripts"))

import output_format


def run_step(command):
    subprocess.run(command, check=True)


def existing_path(path, label):
    if not path.exists():
        raise FileNotFoundError(f"{label} not found: {path}")
    return path


def fix_odt_numbering(odt_path):
    """Restart level-1 numbering after each section heading; False on failure."""
    script = SKILL_DIR / "scripts" / "fix_odt_output.py"
    if not script.exists():
        return True
    return subprocess.run([sys.executable, str(script), str(odt_path)]).returncode == 0


def main():
    parser = argparse.ArgumentParser(
        description="Build a constitutional court pleading (DOCX and/or ODT) from Markdown."
    )
    parser.add_argument("draft", help="Input Markdown draft path.")
    parser.add_argument(
        "--docx",
        help="Output DOCX path. Defaults to the draft path with a .docx suffix.",
    )
    parser.add_argument(
        "--odt",
        help="Output ODT path. Defaults to the DOCX path with a .odt suffix.",
    )
    parser.add_argument(
        "--format",
        dest="fmt",
        choices=output_format.FORMATS,
        default=None,
        help="Output format. When omitted: both if --docx or --odt is given; otherwise "
             "the draft-pleading preference (output_format), or docx if not set.",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=180,
        help="Timeout, in seconds, for the DOCX to ODT conversion step.",
    )
    args = parser.parse_args()

    draft = existing_path(Path(args.draft).expanduser().resolve(), "Draft")
    docx = Path(args.docx).expanduser().resolve() if args.docx else draft.with_suffix(".docx")
    odt = Path(args.odt).expanduser().resolve() if args.odt else docx.with_suffix(".odt")

    # Giving either output path explicitly keeps the original behaviour: both files.
    fmt = output_format.choose_format(args.fmt or ("both" if args.docx or args.odt else None))

    build_pleading = existing_path(
        DRAFT_PLEADING / "scripts" / "build_pleading.py",
        "draft-pleading build script",
    )
    template = existing_path(
        DRAFT_PLEADING / "assets" / "pleading-tmpl.docx",
        "draft-pleading template",
    )

    temp_dir = Path(tempfile.mkdtemp(prefix="const-pleading-"))
    try:
        if fmt == "odt":
            # The DOCX is only an intermediate file; never touch one in the working folder.
            docx = temp_dir / docx.name
        docx.parent.mkdir(parents=True, exist_ok=True)

        run_step([
            sys.executable,
            str(build_pleading),
            str(draft),
            "--template",
            str(template),
            "--output",
            str(docx),
            "--format",
            "docx",
        ])

        if fmt != "docx" and not output_format.convert_to_odt(
            docx,
            odt,
            extra_args=("--timeout", str(args.timeout)),
            post_process=fix_odt_numbering,
        ):
            sys.exit(1)
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)

    if fmt != "odt":
        print(f"[OK] DOCX: {docx}")
    if fmt != "docx":
        print(f"[OK] ODT: {odt}")


if __name__ == "__main__":
    main()
