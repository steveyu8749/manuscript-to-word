# /// script
# requires-python = ">=3.10"
# dependencies = ["pywin32; sys_platform == 'win32'", "olefile"]
# ///
"""Build a separate Word document of editable 10 pt MathType equations."""

import argparse
import io
import re
import sys
import tempfile
import zipfile
from contextlib import ExitStack
from pathlib import Path
from xml.etree import ElementTree as ET


def default_prefs():
    import winreg

    root = winreg.HKEY_CLASSES_ROOT
    try:
        clsid = winreg.QueryValue(root, r"Equation.DSMT4\CLSID")
        server = winreg.QueryValue(root, rf"CLSID\{clsid}\LocalServer32")
    except FileNotFoundError as exc:
        raise ValueError("MathType is not registered. Check the installation or supply --prefs.") from exc
    match = re.match(r'(?i)^"?(.+?\.exe)', server)
    if not match:
        raise ValueError("Cannot locate MathType. Specify --prefs.")
    return Path(match[1]).parent / "Preferences" / "Times+Symbol 10.eqp"


# The Word TeX macro can silently render raw Unicode as ANSI characters.
SYMBOLS = str.maketrans({
    "−": "-", "×": r"\times ", "÷": r"\div ", "±": r"\pm ", "·": r"\cdot ",
    "≤": r"\leq ", "≥": r"\geq ", "≠": r"\neq ", "≈": r"\approx ",
    "α": r"\alpha ", "β": r"\beta ", "γ": r"\gamma ",
})


def equations_from(text):
    """Read raw single lines or delimited blocks, not a whole manuscript."""
    pairs = {"$$": "$$", r"\[": r"\]", "$": "$", r"\(": r"\)"}
    lines = iter(enumerate(text.splitlines(), 1))
    for line, raw in lines:
        eq = raw.strip()
        if not eq:
            continue
        for start, end in pairs.items():
            if not eq.startswith(start):
                continue
            eq = eq[len(start):]
            if start in ("$$", r"\["):
                while not eq.endswith(end):
                    more = next(lines, None)
                    if more is None:
                        raise ValueError(f"Line {line}: missing closing {end}")
                    eq += " " + more[1].strip()
            if not eq.endswith(end):
                raise ValueError(f"Line {line}: missing closing {end}")
            eq = eq[:-len(end)]
            break
        eq = re.sub(r"\\tag\*?\s*\{[^{}]*\}\s*$", "", eq).strip()
        if not eq or re.search(r"(?<!\\)(?:\$|\\(?:tag\b|[\[\]()]))", eq):
            raise ValueError(f"Line {line}: expected one equation with an optional trailing tag.")
        eq = eq.translate(SYMBOLS).strip()
        if not eq.isascii():
            other = next(c for c in eq if not c.isascii())
            raise ValueError(f"Line {line}: write {other!r} as a LaTeX command to avoid encoding errors.")
        yield eq


def read_native(data):
    """Extract stored TeX, full size in points, and equation records from MathType 7."""
    # MTEF 5 record layout: https://rtf2latex2e.sourceforge.net/MTEF5.html
    header = int.from_bytes(data[:2], "little")
    length = int.from_bytes(data[8:12], "little")
    if header != 28 or len(data) != header + length or data[header] != 5:
        raise ValueError("Invalid or unsupported Equation Native header.")
    pos = data.index(0, header + 5) + 2  # application key and equation options
    source = None

    def uint():
        nonlocal pos
        n = data[pos]
        pos += 1
        if n == 255:
            n = int.from_bytes(data[pos:pos + 2], "little")
            pos += 2
        return n

    while True:
        kind = data[pos]
        pos += 1
        if kind == 18:  # EQN_PREFS
            pos += 1
            break
        if kind in (17, 19):  # FONT_DEF, ENCODING_DEF
            if kind == 17:
                uint()
            pos = data.index(0, pos) + 1
        elif kind >= 100:  # length-prefixed extensions, including TeX input
            length = uint()
            block = data[pos:pos + length]
            if block.startswith(b"TeX Input Language\0"):
                source = block.split(b"\0")[1]
            pos += length
        else:
            raise ValueError(f"Unexpected MTEF record {kind} before preferences.")

    # Size and spacing arrays pack two nibbles per byte. F terminates each value.
    def dimensions():
        nonlocal pos
        count = data[pos]
        parts = data[pos + 1:].hex().split("f", count)
        if len(parts) != count + 1:
            raise ValueError("Truncated MathType dimensions.")
        values = parts[:-1]
        pos += 1 + (sum(len(v) + 1 for v in values) + 1) // 2
        return values

    sizes = dimensions()
    dimensions()  # spacing
    if not sizes:
        raise ValueError("Missing MathType full size.")
    # The first digit is the unit (2 = points), A is the decimal point.
    full = float(sizes[0][1:].replace("a", ".")) if sizes[0].startswith("2") else None
    for _ in range(uint()):  # styles: font index, then flags if used
        if uint():
            pos += 1
    if pos >= len(data) or data[pos] == 0:
        raise ValueError("Missing MathType equation data.")
    return source, full, data[pos:]


def verify(docx, equations, before=None):
    """Follow each object's relationship in display order, not ZIP order."""
    import olefile

    bodies = []
    seen = set()
    with zipfile.ZipFile(docx) as z:
        objects = ET.fromstring(z.read("word/document.xml")).findall(".//{*}OLEObject")
        rels = ET.fromstring(z.read("word/_rels/document.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels
                   if r.get("Type", "").endswith("/oleObject") and r.get("TargetMode") != "External"}
        if len(objects) != len(equations):
            raise ValueError(f"Expected {len(equations)} equations, found {len(objects)}.")
        for n, (obj, eq) in enumerate(zip(objects, equations), 1):
            rid = obj.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            target = targets.get(rid, "")
            try:
                if (obj.get("ProgID") != "Equation.DSMT4" or obj.get("Type") != "Embed"
                        or not target.startswith("embeddings/")):
                    raise ValueError("Missing or invalid embedded MathType object.")
                if target in seen:
                    raise ValueError("This equation shares an embedded object with another equation.")
                seen.add(target)
                with olefile.OleFileIO(io.BytesIO(z.read("word/" + target))) as ole:
                    tex, full, body = read_native(ole.openstream("Equation Native").read())
                if before is None:
                    if tex != eq.encode("ascii"):
                        raise ValueError("Stored TeX missing or different from input.")
                else:
                    if full != 10:
                        actual = f"{full:g} pt" if full is not None else "a different unit"
                        raise ValueError(f"Expected 10 pt, got {actual}.")
                    if body != before[n - 1]:
                        raise ValueError("Equation changed or moved during formatting.")
                bodies.append(body)
            except (KeyError, IndexError, OSError, ValueError) as exc:
                raise ValueError(f"Equation {n}: {exc}") from exc
    return bodies


def convert(equations, output, prefs):
    from win32com.client import DispatchEx

    # MathType macros operate on the active document and selection.
    with ExitStack() as cleanup:
        app = DispatchEx("Word.Application")
        cleanup.callback(app.Quit, 0)
        doc = app.Documents.Add()
        cleanup.callback(doc.Close, 0)
        doc.Content.Text = "\r".join("$" + eq + "$" for eq in equations)
        doc.Content.Select()
        app.Run("MTCommand_TeXToggle")
        rows = doc.Content.Text.splitlines()
        for n, row in enumerate(rows, 1):
            if row != "\x01":
                raise ValueError(f"Equation {n}: incomplete conversion. Check the TeX.")
        # Formatting removes the stored TeX. Match it now and retain the equation bodies.
        doc.SaveAs2(str(output), 16, AddToRecentFiles=False)
        before = verify(output, equations)
        if not app.Run("UILib.IsDLLVersionOK"):
            raise RuntimeError("MathType API initialization failed.")
        # IsDLLVersionOK starts an API session. Closing Word alone can exhaust the pool.
        try:
            app.Run("MTFormatEquations.DoFormatEquations", False, 4, str(prefs), False, False, 0)
        finally:
            app.Run("MTTermAPI")
        doc.Save()
    verify(output, equations, before)


def main():
    parser = argparse.ArgumentParser(
        description=__doc__,
        epilog=r"Use one expression per line or $...$ / \[...\] blocks. A trailing \tag{...} is removed.",
    )
    parser.add_argument("source", type=Path, help="UTF-8 equations only: raw TeX lines or display math blocks")
    parser.add_argument("output", type=Path, help="New .docx file")
    parser.add_argument("--prefs", type=Path, help="Path to Times+Symbol 10.eqp")
    args = parser.parse_args()
    if sys.platform != "win32":
        parser.error("Requires Windows, desktop Word and the MathType Word add-in.")
    from pywintypes import com_error

    output = args.output.resolve()
    if output.suffix.lower() != ".docx" or output.exists():
        parser.error("Choose a new .docx path. Existing documents will not be overwritten.")
    try:
        equations = list(equations_from(args.source.read_text(encoding="utf-8-sig")))
        if not equations:
            parser.error("No equations found.")
        prefs = (args.prefs or default_prefs()).resolve()
        if not prefs.is_file():
            parser.error("Cannot locate Times+Symbol 10.eqp. Specify --prefs.")
        with tempfile.TemporaryDirectory(dir=output.parent) as folder:
            tmp = Path(folder) / "equations.docx"
            convert(equations, tmp, prefs)
            tmp.rename(output)
    except com_error as exc:
        parser.error(f"Word automation failed. Check the MathType add-in: {exc}")
    except (ValueError, OSError, RuntimeError, zipfile.BadZipFile) as exc:
        parser.error(str(exc))
    print(f"Verified {len(equations)} MathType equations at 10 pt in {output}")


if __name__ == "__main__":
    main()
