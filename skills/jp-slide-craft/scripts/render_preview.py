#!/usr/bin/env python3
"""Cross-platform slide-to-PNG preview exporter for jp-slide-craft.

Backends:
  - Windows (default): Desktop Microsoft PowerPoint via COM with
    Presentations.Open(path, ReadOnly=-1, Untitled=-1, WithWindow=0)
    so PowerPoint's Recent Files (MRU) is NEVER polluted. Also exports text.json
    with actual PowerPoint line counts, bounding boxes, and table tail-wrap checks.
  - macOS / Linux (or Windows fallback without PowerPoint):
    LibreOffice headless (soffice --convert-to pdf) + pdftoppm (or PyMuPDF).
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

PS_EXPORT_SCRIPT = r"""
param(
  [Parameter(Mandatory)][string]$DocPath,
  [Parameter(Mandatory)][string]$OutDir,
  [int]$Width = 1600
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Invoke-ComRetry([scriptblock]$Action, [int]$Retries = 12, [int]$DelayMs = 500) {
  for ($i = 0; $i -lt $Retries; $i++) {
    try { return & $Action }
    catch {
      if ($i -eq ($Retries - 1)) { throw }
      Start-Sleep -Milliseconds $DelayMs
    }
  }
}

$doc = (Resolve-Path -LiteralPath $DocPath).Path
if (!(Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }

$app = Invoke-ComRetry { New-Object -ComObject PowerPoint.Application }
# ReadOnly=-1, Untitled=-1, WithWindow=0 keeps PowerPoint Recent Files (MRU) completely clean
$deck = Invoke-ComRetry { $app.Presentations.Open($doc, -1, -1, 0) }
try {
  $count = $deck.Slides.Count
  $height = [int][Math]::Round($Width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
  $log = [System.Collections.Generic.List[object]]::new()

  foreach ($s in $deck.Slides) {
    $idx = $s.SlideIndex
    $png = Join-Path $OutDir ("slide-{0:D2}.png" -f $idx)
    Invoke-ComRetry { $s.Export($png, 'PNG', $Width, $height) }
    if (!(Test-Path -LiteralPath $png)) { throw "Failed to export $png" }

    foreach ($shape in $s.Shapes) {
      if ($shape.HasTable -eq -1) {
        $tbl = $shape.Table
        for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
          for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
            $cell = $tbl.Cell($r, $c).Shape.TextFrame.TextRange
            $lines = $cell.Lines().Count
            if ($lines -gt 1 -and $cell.Text -notmatch '[\r\n\v]') {
              $tail = $cell.Lines($lines, 1).Text.Trim()
              if ($tail.Length -eq 1 -and $tail -match '[\p{L}\p{P}]') {
                $log.Add([pscustomobject]@{
                  page = $idx
                  name = $shape.Name
                  table_tail_wrap = ("row={0}, col={1}: {2}" -f $r, $c, $cell.Text)
                })
              }
            }
          }
        }
        continue
      }
      if ($shape.HasTextFrame -ne -1 -or $shape.TextFrame.HasText -ne -1) { continue }
      $tr = $shape.TextFrame.TextRange
      $tr2 = $shape.TextFrame2.TextRange
      $log.Add([pscustomobject]@{
        page = $idx
        name = $shape.Name
        font = $tr.Font.NameFarEast
        pt = [double]$tr.Font.Size
        lines = [int]$tr.Lines().Count
        text = $tr.Text
        left = [double]$shape.Left
        top = [double]$shape.Top
        w = [double]$shape.Width
        h = [double]$shape.Height
        bw = [double]$tr2.BoundWidth
        bh = [double]$tr2.BoundHeight
      })
    }
  }
  $jsonPath = Join-Path $OutDir 'text.json'
  $json = ConvertTo-Json -InputObject @($log) -Depth 4
  [IO.File]::WriteAllText($jsonPath, $json, [Text.UTF8Encoding]::new($false))
  Write-Output ("POWERPOINT_EXPORT_OK slides={0} dir={1}" -f $count, $OutDir)
} finally {
  if ($deck) { Invoke-ComRetry { $deck.Close() } }
}
"""


def find_soffice() -> str | None:
    for candidate in ("soffice", "libreoffice"):
        found = shutil.which(candidate)
        if found:
            return found
    mac_path = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if mac_path.is_file():
        return str(mac_path)
    win_paths = [
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
    ]
    for p in win_paths:
        if p.is_file():
            return str(p)
    return None


def export_via_powerpoint(pptx_path: Path, out_dir: Path, width: int) -> None:
    shell = shutil.which("powershell") or shutil.which("pwsh")
    if not shell:
        raise RuntimeError("PowerShell not found for PowerPoint COM export.")
    with tempfile.TemporaryDirectory(prefix="jpsc_ps_") as td:
        script_path = Path(td) / "export_preview.ps1"
        script_path.write_text(PS_EXPORT_SCRIPT, encoding="utf-8-sig")
        cmd = [
            shell,
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(script_path),
            "-DocPath",
            str(pptx_path.resolve()),
            "-OutDir",
            str(out_dir.resolve()),
            "-Width",
            str(width),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if proc.stdout.strip():
            print(proc.stdout.strip())
        if proc.returncode != 0:
            raise RuntimeError(proc.stderr.strip() or f"PowerPoint export failed (exit {proc.returncode})")


def export_via_libreoffice(pptx_path: Path, out_dir: Path, width: int) -> None:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError(
            "LibreOffice (soffice) was not found. Install LibreOffice + poppler (pdftoppm) to render previews on macOS/Linux."
        )
    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="jpsc_lo_") as td:
        td_path = Path(td)
        cmd = [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(td_path), str(pptx_path.resolve())]
        proc = subprocess.run(cmd, capture_output=True, text=True)
        if proc.returncode != 0:
            raise RuntimeError(f"LibreOffice PDF conversion failed: {proc.stderr.strip()}")
        pdfs = list(td_path.glob("*.pdf"))
        if not pdfs:
            raise RuntimeError("LibreOffice produced no PDF output.")
        pdf_path = pdfs[0]

        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            dpi = max(96, round(width / 13.3333))
            raw_prefix = td_path / "page"
            proc2 = subprocess.run(
                [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(raw_prefix)],
                capture_output=True,
                text=True,
            )
            if proc2.returncode != 0:
                raise RuntimeError(f"pdftoppm failed: {proc2.stderr.strip()}")
            pages = sorted(td_path.glob("page-*.png"))
            for idx, page_png in enumerate(pages, 1):
                shutil.copy2(page_png, out_dir / f"slide-{idx:02d}.png")
            print(f"LIBREOFFICE_EXPORT_OK slides={len(pages)} dir={out_dir}")
            return

        # Fallback to PyMuPDF (fitz) if pdftoppm is absent
        try:
            import fitz  # type: ignore
        except ImportError as exc:
            raise RuntimeError(
                "Neither pdftoppm (poppler) nor PyMuPDF (pymupdf) is installed to convert PDF pages to PNG."
            ) from exc
        doc = fitz.open(str(pdf_path))
        zoom = width / (doc[0].rect.width if len(doc) else 960.0)
        mat = fitz.Matrix(zoom, zoom)
        for idx, page in enumerate(doc, 1):
            pix = page.get_pixmap(matrix=mat, alpha=False)
            pix.save(str(out_dir / f"slide-{idx:02d}.png"))
        print(f"LIBREOFFICE_EXPORT_OK slides={len(doc)} dir={out_dir}")


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Render all slides of a PPTX into PNG images cleanly without polluting PowerPoint MRU."
    )
    parser.add_argument("pptx", type=Path, help="Path to target .pptx file")
    parser.add_argument("out_dir", type=Path, help="Output directory for slide-XX.png previews")
    parser.add_argument("--width", type=int, default=1600, help="Output PNG width in pixels (default: 1600)")
    parser.add_argument(
        "--backend",
        choices=("auto", "powerpoint", "libreoffice"),
        default="auto",
        help="Rendering backend (default: auto)",
    )
    args = parser.parse_args()

    if not args.pptx.is_file():
        print(f"ERROR: File not found: {args.pptx}", file=sys.stderr)
        return 1

    args.out_dir.mkdir(parents=True, exist_ok=True)
    for old_png in args.out_dir.glob("slide-*.png"):
        old_png.unlink()

    if args.backend == "powerpoint":
        export_via_powerpoint(args.pptx, args.out_dir, args.width)
        return 0
    if args.backend == "libreoffice":
        export_via_libreoffice(args.pptx, args.out_dir, args.width)
        return 0

    if sys.platform == "win32":
        try:
            export_via_powerpoint(args.pptx, args.out_dir, args.width)
            return 0
        except Exception as exc:
            print(f"PowerPoint COM unavailable ({exc}); falling back to LibreOffice...", file=sys.stderr)
            export_via_libreoffice(args.pptx, args.out_dir, args.width)
            return 0
    else:
        export_via_libreoffice(args.pptx, args.out_dir, args.width)
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
