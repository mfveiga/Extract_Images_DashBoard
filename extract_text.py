import csv
import os
import sys
import argparse
from pathlib import Path
from PIL import Image
import easyocr


def find_images(source_dir: Path) -> list[Path]:
    """Find all image files recursively in source directory."""
    extensions = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff"}
    images = []
    for root, dirs, files in os.walk(source_dir):
        for f in files:
            if Path(f).suffix.lower() in extensions:
                images.append(Path(root) / f)
    return images


def detect_coordinate_mode(values: list[float]) -> str:
    """Auto-detect if coordinates are pixels or percentages."""
    if all(0 < v <= 1 for v in values):
        return "percent"
    return "pixels"


def crop_region(
    img: Image.Image,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    mode: str
) -> Image.Image:
    """Crop region from image."""
    img_w, img_h = img.size

    if mode == "percent":
        px1 = int(x1 * img_w)
        py1 = int(y1 * img_h)
        px2 = int(x2 * img_w)
        py2 = int(y2 * img_h)
    else:
        px1 = int(x1)
        py1 = int(y1)
        px2 = int(x2)
        py2 = int(y2)

    box = (px1, py1, px2, py2)
    return img.crop(box)


def load_csv(csv_path: Path) -> list[dict]:
    """Load CSV with columns: x1, y1, x2, y2, label."""
    rows = []
    with open(csv_path, "r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append({
                "x1": float(row["x1"]),
                "y1": float(row["y1"]),
                "x2": float(row["x2"]),
                "y2": float(row["y2"]),
                "label": row["label"].strip(),
            })
    return rows


def main():
    parser = argparse.ArgumentParser(
        description="Extract text from images using OCR"
    )
    script_dir = Path(__file__).parent
    parser.add_argument(
        "--csv",
        default=str(script_dir / "ocr_coords.csv"),
        help="Path to CSV file (columns: x1,y1,x2,y2,label)"
    )
    parser.add_argument(
        "--source",
        default=str(script_dir / "Dash_D_P_images"),
        help="Source directory containing images"
    )
    parser.add_argument(
        "--output",
        default=str(script_dir / "ocr_results.csv"),
        help="Output CSV file for results"
    )
    args = parser.parse_args()

    csv_path = Path(args.csv)
    source_dir = Path(args.source)
    output_path = Path(args.output)

    if not csv_path.exists():
        print(f"Error: CSV file not found: {csv_path}")
        sys.exit(1)

    if not source_dir.exists():
        print(f"Error: Source directory not found: {source_dir}")
        sys.exit(1)

    rows = load_csv(csv_path)
    images = find_images(source_dir)

    print(f"Loaded {len(rows)} regions from CSV")
    print(f"Found {len(images)} images in source")
    print("Initializing OCR reader...")

    reader = easyocr.Reader(["en"], gpu=False)

    results = []
    success = 0
    errors = 0

    for img_path in images:
        parent_folder = img_path.parent.name
        img_name = img_path.stem

        try:
            img = Image.open(img_path)
        except Exception as e:
            print(f"ERROR: Cannot open {img_path.name} - {e}")
            errors += 1
            continue

        for i, row in enumerate(rows, 1):
            label = row["label"]

            values = [row["x1"], row["y1"], row["x2"], row["y2"]]
            mode = detect_coordinate_mode(values)

            try:
                cropped = crop_region(img, row["x1"], row["y1"], row["x2"], row["y2"], mode)

                import numpy as np
                img_array = np.array(cropped)

                ocr_result = reader.readtext(img_array)
                extracted_text = " ".join([r[1] for r in ocr_result]) if ocr_result else ""

                results.append({
                    "directory": parent_folder,
                    "image": img_name,
                    "label": label,
                    "x1": row["x1"],
                    "y1": row["y1"],
                    "x2": row["x2"],
                    "y2": row["y2"],
                    "mode": mode,
                    "text": extracted_text,
                })

                print(f"OK: {parent_folder}/{img_name} [{label}] -> '{extracted_text}'")
                success += 1

            except Exception as e:
                print(f"ERROR: {parent_folder}/{img_name} [{label}] - {e}")
                errors += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)

    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["directory", "image", "label", "x1", "y1", "x2", "y2", "mode", "text"])
        writer.writeheader()
        writer.writerows(results)

    print(f"\nDone: {success} success, {errors} errors")
    print(f"Results saved to: {output_path}")


if __name__ == "__main__":
    main()
