"""
Convert each page of a PDF to PNG using macOS Quartz (PyObjC).
No external dependencies beyond what's built into macOS + PyObjC.

Usage:
    python3 tests/pdf_to_png.py input.pdf /tmp/output_dir/
"""
import os
import sys

from Foundation import NSURL, NSData
from Quartz import (
    PDFDocument,
    CGColorSpaceCreateDeviceRGB,
    CGBitmapContextCreate,
    CGContextDrawPDFPage,
    CGBitmapContextCreateImage,
    CGImageDestinationCreateWithURL,
    CGImageDestinationAddImage,
    CGImageDestinationFinalize,
    kCGBitmapByteOrderDefault,
    kCGImageAlphaPremultipliedLast,
)
from CoreFoundation import CFURLCreateFromFileSystemRepresentation


DPI = 144  # 1.5× retina equivalent — enough for Claude to read text


def pdf_pages_to_png(pdf_path, out_dir):
    """Render every PDF page to a PNG. Returns sorted list of PNG paths."""
    os.makedirs(out_dir, exist_ok=True)

    url  = NSURL.fileURLWithPath_(os.path.abspath(pdf_path))
    doc  = PDFDocument.alloc().initWithURL_(url)
    if doc is None:
        raise RuntimeError(f"Cannot open PDF: {pdf_path}")

    n_pages = doc.pageCount()
    scale   = DPI / 72.0
    paths   = []

    for i in range(n_pages):
        page     = doc.pageAtIndex_(i)
        bounds   = page.boundsForBox_(0)   # kPDFDisplayBoxMediaBox = 0
        w_pts    = bounds.size.width
        h_pts    = bounds.size.height
        w_px     = int(w_pts * scale)
        h_px     = int(h_pts * scale)

        cs  = CGColorSpaceCreateDeviceRGB()
        ctx = CGBitmapContextCreate(
            None, w_px, h_px, 8, w_px * 4, cs,
            kCGBitmapByteOrderDefault | kCGImageAlphaPremultipliedLast,
        )

        # White background
        from Quartz import CGContextSetRGBFillColor, CGContextFillRect, CGRectMake
        CGContextSetRGBFillColor(ctx, 1.0, 1.0, 1.0, 1.0)
        CGContextFillRect(ctx, CGRectMake(0, 0, w_px, h_px))

        # Scale and flip for PDF coordinate system
        from Quartz import CGContextScaleCTM, CGContextTranslateCTM  # noqa
        CGContextScaleCTM(ctx, scale, scale)
        CGContextTranslateCTM(ctx, 0, 0)

        # Draw the PDF page
        pdf_page = page.pageRef()
        CGContextDrawPDFPage(ctx, pdf_page)

        # Save to PNG
        img      = CGBitmapContextCreateImage(ctx)
        png_path = os.path.join(out_dir, f"slide_{i+1:03d}.png")
        out_url  = NSURL.fileURLWithPath_(os.path.abspath(png_path))
        dest     = CGImageDestinationCreateWithURL(out_url, "public.png", 1, None)
        CGImageDestinationAddImage(dest, img, None)
        CGImageDestinationFinalize(dest)

        paths.append(png_path)

    return paths


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python3 pdf_to_png.py <pdf> <out_dir>")
        sys.exit(1)
    result = pdf_pages_to_png(sys.argv[1], sys.argv[2])
    print(f"Converted {len(result)} pages → {sys.argv[2]}")
