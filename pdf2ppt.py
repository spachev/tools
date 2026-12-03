import argparse
import io
from pathlib import Path
import pypdfium2 as pdfium
from pptx import Presentation
from pptx.util import Inches


def pdf_to_pptx_slides(pdf_path: Path, pptx_path: Path, dpi: int = 150) -> None:
    scale = dpi / 72.0
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    pdf = pdfium.PdfDocument(str(pdf_path))
    try:
        for page in pdf:
            bitmap = page.render(scale=scale)
            pil_image = bitmap.to_pil()

            buf = io.BytesIO()
            pil_image.save(buf, format="PNG")
            buf.seek(0)

            slide = prs.slides.add_slide(blank_layout)
            slide.shapes.add_picture(
                buf,
                Inches(0),
                Inches(0),
                width=prs.slide_width,
                height=prs.slide_height,
            )

            pil_image.close()
            bitmap.close()
            page.close()
    finally:
        pdf.close()

    prs.save(str(pptx_path))


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Render each PDF page as a slide image in a PPTX presentation."
    )
    parser.add_argument("input_pdf", type=Path, help="Path to the source PDF file.")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("output.pptx"),
        help="Path for the output PPTX file (default: output.pptx).",
    )
    parser.add_argument(
        "--dpi",
        type=int,
        default=150,
        help="Render resolution in DPI (default: 150).",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    if args.dpi <= 0:
        raise SystemExit("--dpi must be a positive integer.")
    pdf_to_pptx_slides(args.input_pdf, args.output, dpi=args.dpi)


if __name__ == "__main__":
    main()
