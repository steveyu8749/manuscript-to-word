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
from pathlib import Path
from xml.etree import ElementTree as ET


def default_prefs():
    import winreg

    root = winreg.HKEY_CLASSES_ROOT
    clsid = winreg.QueryValue(root, r"Equation.DSMT4\CLSID")
    server = winreg.QueryValue(root, rf"CLSID\{clsid}\LocalServer32")
    exe = re.match(r'(?i)^"?(.+?\.exe)', server).group(1)
    return Path(exe).parent / "Preferences" / "Times+Symbol 10.eqp"


def verify(docx, count):
    import olefile

    with zipfile.ZipFile(docx) as z:
        body = ET.fromstring(z.read("word/document.xml"))
        objects = body.findall(".//{*}OLEObject")
        files = [p for p in z.namelist() if p.startswith("word/embeddings/") and p.endswith(".bin")]
        if len(objects) != count or len(files) != count or any(
            obj.get("ProgID") != "Equation.DSMT4" for obj in objects
        ):
            raise ValueError("Expected one embedded MathType object per equation.")
        for name in files:
            with olefile.OleFileIO(io.BytesIO(z.read(name))) as ole:
                data = ole.openstream("Equation Native").read()
            # MTEF 5 EQN_PREFS, 8 sizes, first dimension in points (2,1,0,F).
            if bytes.fromhex("12 00 08 21 0f") not in data:
                raise ValueError(f"Cannot confirm 10 pt MathType size in {name}.")


def convert(equations, output, prefs):
    from win32com.client import DispatchEx

    # MathType macros operate on the active document and selection.
    app = DispatchEx("Word.Application")
    try:
        doc = app.Documents.Add()
        doc.Content.Text = "\r".join("$" + eq + "$" for eq in equations)
        doc.Content.Select()
        app.Run("MTCommand_TeXToggle")
        if doc.Content.Text.splitlines() != ["\x01"] * len(equations):
            raise ValueError("Incomplete conversion. Check the TeX and MathType add-in.")
        if not app.Run("UILib.IsDLLVersionOK"):
            raise RuntimeError("MathType API initialization failed.")
        app.Run("MTFormatEquations.DoFormatEquations", False, 4, str(prefs), False, False, 0)
        doc.SaveAs2(str(output), 16, AddToRecentFiles=False)
    finally:
        app.Quit(0)
    verify(output, len(equations))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="UTF-8 file, one unnumbered TeX expression per line")
    parser.add_argument("output", type=Path, help="New .docx file")
    parser.add_argument("--prefs", type=Path, help="Path to Times+Symbol 10.eqp")
    args = parser.parse_args()
    if sys.platform != "win32":
        parser.error("Requires Windows, desktop Word and the MathType Word add-in.")
    output = args.output.resolve()
    if output.suffix.lower() != ".docx" or output.exists():
        parser.error("Choose a new .docx path. Existing documents will not be overwritten.")
    lines = args.source.read_text(encoding="utf-8-sig").splitlines()
    equations = [line.strip() for line in lines if line.strip()]
    if not equations or any(re.search(r"\$|\\(?:tag\b|[\[\]()])", eq) for eq in equations):
        parser.error("Supply one TeX expression per line without delimiters or tags.")
    prefs = (args.prefs or default_prefs()).resolve()
    if not prefs.is_file():
        parser.error("Cannot locate Times+Symbol 10.eqp. Specify --prefs.")
    with tempfile.TemporaryDirectory(dir=output.parent) as folder:
        tmp = Path(folder) / "equations.docx"
        convert(equations, tmp, prefs)
        tmp.rename(output)
    print(f"Verified {len(equations)} MathType equations at 10 pt in {output}")


if __name__ == "__main__":
    main()
