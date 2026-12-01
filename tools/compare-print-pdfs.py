"""Compare two synthetic worksheet PDFs rendered with the same Poppler build."""

import argparse
import subprocess
from pathlib import Path

import numpy as np
from PIL import Image, ImageChops


def render(pdf, prefix, dpi):
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pdf), str(prefix)], check=True)
    return sorted(
        prefix.parent.glob(prefix.name + "-*.png"),
        key=lambda page: int(page.stem.rsplit("-", 1)[1]),
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("excel", type=Path)
    parser.add_argument("open_xml", type=Path)
    parser.add_argument("directory", type=Path)
    parser.add_argument("--dpi", type=int, default=96)
    args = parser.parse_args()
    args.directory.mkdir(parents=True, exist_ok=True)
    reference = render(args.excel, args.directory / "excel", args.dpi)
    candidate = render(args.open_xml, args.directory / "openxml", args.dpi)
    if len(reference) != len(candidate) or not reference:
        raise SystemExit(f"Raster page counts differ: {len(reference)} vs {len(candidate)}")
    for number, (ref, actual) in enumerate(zip(reference, candidate), 1):
        with Image.open(ref) as ref_image, Image.open(actual) as actual_image:
            expected = ref_image.convert("RGB")
            rendered = actual_image.convert("RGB")
            if max(abs(a - b) for a, b in zip(expected.size, rendered.size)) > 2:
                raise SystemExit(f"Page {number} raster sizes differ: {expected.size} vs {rendered.size}")
            # Preserve the physical origin. Ignore the final edge pixel from fractional PDF point rounding.
            box = (0, 0, min(expected.width, rendered.width), min(expected.height, rendered.height))
            delta = ImageChops.difference(expected.crop(box), rendered.crop(box))
            delta.save(args.directory / f"diff-{number}.png")
            errors = np.asarray(delta).max(axis=2)
            altered = np.mean(errors > 32) * 100
            union = np.logical_or(np.asarray(expected.crop(box)).min(axis=2) < 225,
                                  np.asarray(rendered.crop(box)).min(axis=2) < 225)
            ink_altered = np.mean((errors > 32)[union]) * 100 if np.any(union) else 0
            print(f"Page {number}: {expected.size} vs {rendered.size}, "
                  f"{altered:.2f}% of page pixels and {ink_altered:.2f}% of nonwhite pixels differ by >32/255.")


if __name__ == "__main__":
    main()
