# /// script
# requires-python = ">=3.10"
# dependencies = ["pywin32; sys_platform == 'win32'", "olefile"]
# ///
"""Build a separate Word document of editable 10 pt MathType equations."""
import argparse, io, re, sys, tempfile, zipfile
from contextlib import ExitStack
from pathlib import Path
from xml.etree import ElementTree as ET

SYMBOLS = str.maketrans({"−": "-", "×": r"\times ", "÷": r"\div ", "±": r"\pm ",
                         "·": r"\cdot ", "≤": r"\leq ", "≥": r"\geq ", "≠": r"\neq ",
                         "≈": r"\approx ", "α": r"\alpha ", "β": r"\beta ", "γ": r"\gamma "})

def default_prefs():
    import winreg
    try:
        clsid = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, r"Equation.DSMT4\CLSID")
        server = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32")
    except FileNotFoundError: raise ValueError("MathType is not registered. Specify --prefs.") from None
    match = re.match(r'(?i)^"?(.+?\.exe)', server)
    if not match: raise ValueError("Cannot locate MathType. Specify --prefs.")
    return Path(match[1]).parent / "Preferences" / "Times+Symbol 10.eqp"

def equations_from(text):
    pairs = {"$$": "$$", r"\[": r"\]", "$": "$", r"\(": r"\)"}
    lines = enumerate(map(str.strip, text.splitlines()), 1)
    for line, eq in lines:
        if not eq: continue
        for start, end in pairs.items():
            if not eq.startswith(start): continue
            eq = eq[len(start):]
            while start in ("$$", r"\[") and not eq.endswith(end) and (more := next(lines, None)):
                eq += " " + more[1]
            if not eq.endswith(end): raise ValueError(f"Line {line}: missing closing {end}")
            eq = eq[:-len(end)]
            break
        eq = re.sub(r"\\tag\*?\s*\{[^{}]*\}\s*$", "", eq).strip()
        if not eq or re.search(r"(?<!\\)(?:\$|\\(?:tag\b|[\[\]()]))", eq):
            raise ValueError(f"Line {line}: expected one equation with an optional trailing tag.")
        eq = eq.translate(SYMBOLS).strip()
        if other := re.search(r"[^\x00-\x7f]", eq):
            raise ValueError(f"Line {line}: write {other[0]!r} as a LaTeX command to avoid encoding errors.")
        yield eq

def read_native(data):  # MTEF 5: https://rtf2latex2e.sourceforge.net/MTEF5.html
    if data[:2] != b"\x1c\0" or len(data) != 28 + int.from_bytes(data[8:12], "little") or data[28] != 5:
        raise ValueError("Invalid or unsupported Equation Native header.")
    stream, source = io.BytesIO(data), None
    stream.seek(data.index(0, 33) + 2)  # skip application key and options
    def byte(): return stream.read(1)[0]
    def uint(): return n if (n := byte()) < 255 else int.from_bytes(stream.read(2), "little")
    while (kind := byte()) != 18:  # EQN_PREFS
        if kind in (17, 19):
            if kind == 17: uint()
            stream.seek(data.index(0, stream.tell()) + 1)
        elif kind >= 100:
            block = stream.read(uint())
            if block.startswith(b"TeX Input Language\0"): source = block.split(b"\0")[1]
        else: raise ValueError(f"Unexpected MTEF record {kind} before preferences.")
    def dimensions():
        count = byte()
        parts = data[stream.tell():].hex().split("f", count)
        if len(parts) != count + 1: raise ValueError("Truncated MathType dimensions.")
        stream.seek(len(data) - len(parts.pop()) // 2)  # discard a trailing half-byte
        return parts
    byte()  # preference flags
    sizes, _ = dimensions(), dimensions()  # sizes, then spacing
    if not sizes: raise ValueError("Missing MathType full size.")
    full = float(sizes[0][1:].replace("a", ".")) if sizes[0].startswith("2") else None
    for _ in range(uint()):
        if uint(): byte()  # style flags
    body = stream.read()
    if not body or not body[0]: raise ValueError("Missing MathType equation data.")
    return source, full, body

def verify(docx, equations, before=None):
    import olefile
    bodies = {}  # keyed by target, in document order
    with zipfile.ZipFile(docx) as z:
        objects = ET.fromstring(z.read("word/document.xml")).findall(".//{*}OLEObject")
        rels = ET.fromstring(z.read("word/_rels/document.xml.rels"))
        targets = {r.get("Id"): r.get("Target") for r in rels if r.get("Target", "").startswith("embeddings/")
                   and r.get("Type", "").endswith("/oleObject") and r.get("TargetMode") != "External"}
        if len(objects) != len(equations):
            raise ValueError(f"Expected {len(equations)} equations, found {len(objects)}.")
        for n, (obj, eq) in enumerate(zip(objects, equations), 1):
            rid = obj.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            target = targets.get(rid, "")
            try:
                if not target or obj.get("ProgID") != "Equation.DSMT4" or obj.get("Type") != "Embed":
                    raise ValueError("Missing or invalid embedded MathType object.")
                if target in bodies: raise ValueError("Equation shares an embedded object.")
                with olefile.OleFileIO(io.BytesIO(z.read("word/" + target))) as ole:
                    tex, full, body = read_native(ole.openstream("Equation Native").read())
                if before is None and tex != eq.encode("ascii"): raise ValueError("Stored TeX missing or changed.")
                if before is not None and full != 10:
                    actual = f"{full:g} pt" if full is not None else "a different unit"
                    raise ValueError(f"Expected 10 pt, got {actual}.")
                if before is not None and body != before[n - 1]: raise ValueError("Equation changed or moved.")
                bodies[target] = body
            except (KeyError, IndexError, OSError, ValueError) as exc:
                raise ValueError(f"Equation {n}: {exc}") from exc
    return list(bodies.values())

def convert(equations, output, prefs):
    from win32com.client import DispatchEx
    with ExitStack() as cleanup:
        app = DispatchEx("Word.Application")
        cleanup.callback(app.Quit, 0)
        doc = app.Documents.Add()
        cleanup.callback(doc.Close, 0)
        doc.Content.Text = "\r".join("$" + eq + "$" for eq in equations)
        doc.Content.Select()
        app.Run("MTCommand_TeXToggle")
        for n, row in enumerate(doc.Content.Text.splitlines(), 1):
            if row != "\x01": raise ValueError(f"Equation {n}: incomplete conversion. Check the TeX.")
        doc.SaveAs2(str(output), 16, AddToRecentFiles=False)
        before = verify(output, equations)  # formatting removes the original TeX
        if not app.Run("UILib.IsDLLVersionOK"): raise RuntimeError("MathType API initialization failed.")
        try:
            app.Run("MTFormatEquations.DoFormatEquations", False, 4, str(prefs), False, False, 0)
        finally: app.Run("MTTermAPI")  # IsDLLVersionOK opened an API session
        doc.Save()
    verify(output, equations, before)

def main():
    parser = argparse.ArgumentParser(description=__doc__, epilog=r"Trailing \tag{...} is removed.")
    parser.add_argument("source", type=Path, help=r"UTF-8 TeX lines or $$...$$ / \[...\] blocks")
    parser.add_argument("output", type=Path, help="New .docx file")
    parser.add_argument("--prefs", type=Path, help="Path to Times+Symbol 10.eqp")
    args = parser.parse_args()
    if sys.platform != "win32": parser.error("Requires Windows, desktop Word and the MathType Word add-in.")
    from pywintypes import com_error
    output = args.output.resolve()
    if output.suffix.lower() != ".docx" or output.exists(): parser.error("Supply a new .docx path. Overwrite disabled.")
    try:
        equations = list(equations_from(args.source.read_text(encoding="utf-8-sig")))
        if not equations: parser.error("No equations found.")
        prefs = (args.prefs or default_prefs()).resolve()
        if not prefs.is_file(): parser.error("Cannot locate Times+Symbol 10.eqp. Specify --prefs.")
        with tempfile.TemporaryDirectory(dir=output.parent) as folder:
            tmp = Path(folder) / "equations.docx"
            convert(equations, tmp, prefs)
            tmp.rename(output)
    except com_error as exc: parser.error(f"Word automation failed. Check the MathType add-in: {exc}")
    except (ValueError, OSError, RuntimeError, zipfile.BadZipFile) as exc: parser.error(str(exc))
    print(f"Verified {len(equations)} MathType equations at 10 pt in {output}")

if __name__ == "__main__": main()
