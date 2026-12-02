#!/usr/bin/env python3
"""
Cross-platform PPTX -> PNG slide preview exporter for visual QA.
Priority:
  1. Windows Microsoft PowerPoint COM (exact native fidelity)
  2. LibreOffice (soffice --headless) -> PDF -> pdftoppm / PyMuPDF -> PNG
"""
import argparse
import os
import platform
import shutil
import subprocess
import sys
import tempfile

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def find_soffice():
    for name in ["soffice", "libreoffice"]:
        p = shutil.which(name)
        if p:
            return p
    if platform.system() == "Windows":
        for cand in [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]:
            if os.path.isfile(cand):
                return cand
    elif platform.system() == "Darwin":
        cand = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if os.path.isfile(cand):
            return cand
    return None


def export_via_powerpoint_com(pptx_path, out_dir, slides=None, width=1600, height=900):
    shell = shutil.which("pwsh") or shutil.which("powershell")
    if not shell:
        return False, "PowerShell not found"

    abs_ppt = os.path.abspath(pptx_path).replace("'", "''")
    abs_out = os.path.abspath(out_dir).replace("'", "''")

    if slides:
        slide_list = "@(" + ",".join(str(s) for s in slides) + ")"
        loop_code = (
            f"foreach ($i in {slide_list}) {{\n"
            f"  if ($i -ge 1 -and $i -le $pres.Slides.Count) {{\n"
            f"    $fname = Join-Path '{abs_out}' ('slide_{{0:D2}}.png' -f $i)\n"
            f"    $pres.Slides.Item($i).Export($fname, 'PNG', {width}, {height})\n"
            f"    $exported++\n"
            f"  }}\n"
            f"}}"
        )
    else:
        loop_code = (
            f"for ($i = 1; $i -le $pres.Slides.Count; $i++) {{\n"
            f"  $fname = Join-Path '{abs_out}' ('slide_{{0:D2}}.png' -f $i)\n"
            f"  $pres.Slides.Item($i).Export($fname, 'PNG', {width}, {height})\n"
            f"  $exported++\n"
            f"}}"
        )

    ps = f"""
$ErrorActionPreference = 'Stop'
$pp = $null
$pres = $null
try {{
  $pp = New-Object -ComObject PowerPoint.Application
  $pres = $pp.Presentations.Open('{abs_ppt}', $true, $false, $false)
  $exported = 0
  {loop_code}
  Write-Output "EXPORTED_COUNT=$exported"
}} finally {{
  if ($pres -ne $null) {{ $pres.Close(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pres) | Out-Null }}
  if ($pp -ne $null) {{ $pp.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pp) | Out-Null }}
}}
"""
    res = subprocess.run(
        [shell, "-NoProfile", "-Command", ps],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=120,
    )
    if res.returncode == 0 and "EXPORTED_COUNT=" in res.stdout:
        return True, res.stdout.strip()
    return False, (res.stderr or res.stdout).strip()


def export_via_libreoffice(pptx_path, out_dir, slides=None, dpi=150):
    soffice = find_soffice()
    if not soffice:
        return False, "LibreOffice (soffice) not installed"

    with tempfile.TemporaryDirectory() as tmpdir:
        res = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpdir, os.path.abspath(pptx_path)],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=120,
        )
        if res.returncode != 0:
            return False, f"LibreOffice PDF conversion failed: {res.stderr}"

        pdfs = [os.path.join(tmpdir, f) for f in os.listdir(tmpdir) if f.lower().endswith(".pdf")]
        if not pdfs:
            return False, "No PDF produced by LibreOffice"
        pdf_path = pdfs[0]

        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            prefix = os.path.join(tmpdir, "page")
            r2 = subprocess.run(
                [pdftoppm, "-png", "-r", str(dpi), pdf_path, prefix],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                timeout=120,
            )
            if r2.returncode != 0:
                return False, f"pdftoppm failed: {r2.stderr}"
            pages = sorted(
                [f for f in os.listdir(tmpdir) if f.startswith("page-") and f.endswith(".png")],
                key=lambda x: int(x.split("-")[-1].split(".")[0]),
            )
            count = 0
            for idx, fn in enumerate(pages, 1):
                if slides and idx not in slides:
                    continue
                shutil.copy2(os.path.join(tmpdir, fn), os.path.join(out_dir, f"slide_{idx:02d}.png"))
                count += 1
            return True, f"EXPORTED_COUNT={count} (via LibreOffice + pdftoppm)"

        # Fallback: PyMuPDF (fitz)
        try:
            import fitz  # type: ignore

            doc = fitz.open(pdf_path)
            zoom = dpi / 72.0
            mat = fitz.Matrix(zoom, zoom)
            count = 0
            for idx, page in enumerate(doc, 1):
                if slides and idx not in slides:
                    continue
                pix = page.get_pixmap(matrix=mat)
                pix.save(os.path.join(out_dir, f"slide_{idx:02d}.png"))
                count += 1
            doc.close()
            return True, f"EXPORTED_COUNT={count} (via LibreOffice + PyMuPDF)"
        except ImportError:
            return False, "Neither pdftoppm (poppler) nor PyMuPDF (fitz) is installed"


def main():
    parser = argparse.ArgumentParser(description="Export PPTX slides to PNG images for visual QA.")
    parser.add_argument("pptx", help="Path to input .pptx file")
    parser.add_argument("outdir", help="Directory to save slide_XX.png images")
    parser.add_argument("--slides", help="Optional comma-separated 1-based slide numbers (e.g. 1,2,25)")
    parser.add_argument("--width", type=int, default=1600, help="PNG width for PowerPoint COM export")
    parser.add_argument("--height", type=int, default=900, help="PNG height for PowerPoint COM export")
    args = parser.parse_args()

    if not os.path.isfile(args.pptx):
        print(f"ERROR: File not found: {args.pptx}", file=sys.stderr)
        sys.exit(1)

    os.makedirs(args.outdir, exist_ok=True)
    slide_filter = None
    if args.slides:
        slide_filter = {int(x.strip()) for x in args.slides.split(",") if x.strip().isdigit()}

    if platform.system() == "Windows":
        ok, msg = export_via_powerpoint_com(args.pptx, args.outdir, slide_filter, args.width, args.height)
        if ok:
            print(f"OK [PowerPoint COM]: {msg} -> {os.path.abspath(args.outdir)}")
            return
        print(f"Note: PowerPoint COM unavailable ({msg}); falling back to LibreOffice...", file=sys.stderr)

    ok, msg = export_via_libreoffice(args.pptx, args.outdir, slide_filter)
    if ok:
        print(f"OK [LibreOffice]: {msg} -> {os.path.abspath(args.outdir)}")
        return

    print(
        f"FAILED: Could not render slides automatically ({msg}).\n"
        "Tip: Install LibreOffice + poppler (pdftoppm), or open the PPTX locally to visually inspect.",
        file=sys.stderr,
    )
    sys.exit(2)


if __name__ == "__main__":
    main()
