"""Merge an explicit sequence of PDF sheets; never overwrite an existing file."""
import argparse
from pathlib import Path
from pypdf import PdfReader, PdfWriter

def merge(inputs, output):
    files = [Path(p).resolve(strict=True) for p in inputs]
    out = Path(output).resolve()
    if out in files or out.exists():
        raise FileExistsError(out)
    if len(set(files)) != len(files):
        raise ValueError("Duplicate input")
    writer = PdfWriter()
    for f in files:
        if f.suffix.lower() != ".pdf":
            raise ValueError(f"Not a PDF: {f}")
        reader = PdfReader(f)
        if reader.is_encrypted:
            raise ValueError(f"Encrypted PDF: {f}")
        if not reader.pages:
            raise ValueError(f"No pages: {f}")
        writer.append(reader)
    # Exclusive creation prevents clobbering an existing output.
    try:
        with out.open("xb") as result:
            try:
                writer.write(result)
            except BaseException:
                result.close()
                out.unlink(missing_ok=True)
                raise
    finally:
        writer.close()
    return out

if __name__ == "__main__":
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("output")
    p.add_argument("inputs", nargs="+")
    a=p.parse_args()
    print(merge(a.inputs,a.output))
