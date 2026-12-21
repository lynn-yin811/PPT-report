"""Render a PDF page or a panel selected on the displayed page to a PNG."""

import argparse
from pathlib import Path
from tempfile import NamedTemporaryFile


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf", type=Path, help="Paper or supplementary PDF")
    parser.add_argument("--page", required=True, type=int, help="PDF page number, starting at 1")
    parser.add_argument(
        "--box", nargs=4, type=float, metavar=("LEFT", "TOP", "RIGHT", "BOTTOM"),
        help="Fractions of the displayed page, measured from its top left (default: whole page)",
    )
    parser.add_argument("--dpi", type=int, help="Resolution (default: 120 for preview, 320 for a crop)")
    parser.add_argument("--output", required=True, type=Path, help="Destination PNG path")
    args = parser.parse_args()

    try:
        import pymupdf
    except ImportError:
        parser.exit(1, 'Install PyMuPDF with: python -m pip install "PyMuPDF>=1.24.3"\n')

    dpi = args.dpi if args.dpi is not None else (320 if args.box else 120)
    if dpi < 1:
        parser.error("--dpi must be a positive integer")
    if args.output.suffix.lower() != ".png":
        parser.error("--output must end in .png")
    if args.pdf.resolve() == args.output.resolve():
        parser.error("input and output must be different files")
    left, top, right, bottom = args.box or (0, 0, 1, 1)
    if not (0 <= left < right <= 1 and 0 <= top < bottom <= 1):
        parser.error("--box requires 0 <= LEFT < RIGHT <= 1 and 0 <= TOP < BOTTOM <= 1")

    try:
        with pymupdf.open(args.pdf) as doc:
            if not doc.is_pdf or doc.needs_pass:
                parser.error("provide a readable, unlocked PDF")
            if not 1 <= args.page <= len(doc):
                parser.error(f"--page must be between 1 and {len(doc)}")
            page = doc[args.page - 1]
            # page.rect and get_pixmap(clip=...) use the visibly rotated page.
            bounds = page.rect
            region = pymupdf.Rect(
                bounds.x0 + bounds.width * left, bounds.y0 + bounds.height * top,
                bounds.x0 + bounds.width * right, bounds.y0 + bounds.height * bottom,
            )
            image = page.get_pixmap(dpi=dpi, clip=region, colorspace=pymupdf.csRGB, alpha=False)
        args.output.parent.mkdir(parents=True, exist_ok=True)
        with NamedTemporaryFile(dir=args.output.parent, suffix=".png", delete=False) as tmp:
            temp_path = Path(tmp.name)
        try:
            image.save(str(temp_path))
            temp_path.replace(args.output)
        finally:
            temp_path.unlink(missing_ok=True)
    except (OSError, RuntimeError, ValueError) as exc:
        parser.exit(1, f"Could not render PDF: {exc}\n")

    print(f"{args.output} ({image.width} x {image.height} px, {dpi} dpi, PDF page {args.page})")


if __name__ == "__main__":
    main()
