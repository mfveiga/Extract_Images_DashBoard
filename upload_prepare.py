import csv
import os
import re
import sys
import argparse
from pathlib import Path
from PIL import Image
import numpy as np
import easyocr


def extract_cw_lp(text: str) -> str:
    cw_matches = list(dict.fromkeys(re.findall(r'CW\d{4}', text)))
    lp_matches = re.findall(r'I[A-Z]\d{2}', text)
    parts = []
    if cw_matches:
        parts.extend(cw_matches)
    if lp_matches:
        parts.append(lp_matches[0])
    return "_".join(parts) if parts else ""


def find_images(source_dir: Path) -> list[Path]:
    extensions = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff"}
    images = []
    for root, dirs, files in os.walk(source_dir):
        for f in files:
            if Path(f).suffix.lower() in extensions:
                images.append(Path(root) / f)
    return images


def detect_coordinate_mode(values: list[float]) -> str:
    if all(0 < v <= 1 for v in values):
        return "percent"
    return "pixels"


def crop_image(img: Image.Image, x1, y1, x2, y2, mode: str) -> Image.Image:
    img_w, img_h = img.size
    if mode == "percent":
        px1, py1 = int(x1 * img_w), int(y1 * img_h)
        px2, py2 = int(x2 * img_w), int(y2 * img_h)
    else:
        px1, py1, px2, py2 = int(x1), int(y1), int(x2), int(y2)
    return img.crop((px1, py1, px2, py2))


def load_csv(csv_path: Path) -> list[dict]:
    rows = []
    with open(csv_path, "r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append({
                "x1": float(row["x1"]),
                "y1": float(row["y1"]),
                "x2": float(row["x2"]),
                "y2": float(row["y2"]),
                "name": row["name"].strip(),
            })
    return rows


LP_PATTERN = re.compile(r'^I[A-Z]\d{2}(&I[A-Z]\d{2})*$')


def validate_lp(text: str) -> bool:
    return bool(LP_PATTERN.match(text))


def ocr_region(reader, img: Image.Image, x1, y1, x2, y2, mode: str, region_name: str = "") -> tuple[str, str]:
    cropped = crop_image(img, x1, y1, x2, y2, mode)
    img_array = np.array(cropped)

    for attempt in range(3):
        result = reader.readtext(img_array)
        full_text = " ".join([r[1] for r in result]) if result else ""
        processed = extract_cw_lp(full_text)

        if region_name == "lp_area":
            if validate_lp(full_text):
                return processed, full_text
            print(f"    LP OCR attempt {attempt+1} invalid: '{full_text}' - retrying...")
        else:
            return processed, full_text

    print(f"    WARNING: LP OCR failed validation after 3 attempts: '{full_text}'")
    print(f"    Expected format: I[A-Z]{{2}}\\d{{2}} (e.g. IG85) or I[A-Z]{{2}}\\d{{2}}&I[A-Z]{{2}}\\d{{2}} (e.g. IG85&IG86)")
    user_input = input(f"    Enter correct LP code(s) for this slide, or press Enter to skip: ").strip()
    if user_input and validate_lp(user_input):
        print(f"    Using user-provided LP: '{user_input}'")
        return extract_cw_lp(user_input), user_input
    elif user_input:
        print(f"    Invalid format: '{user_input}' - skipping this slide")
        return "", ""
    return processed, full_text


def main():
    parser = argparse.ArgumentParser(description="Prepare OCR and crops for SharePoint upload")
    parser.add_argument("--csv", required=True, help="OCR coordinates CSV")
    parser.add_argument("--crop-csv", required=True, help="Crop coordinates CSV")
    parser.add_argument("--source", required=True, help="Source images directory")
    parser.add_argument("--output", required=True, help="Output temp directory")
    args = parser.parse_args()

    ocr_csv = Path(args.csv)
    crop_csv = Path(args.crop_csv)
    source_dir = Path(args.source)
    output_dir = Path(args.output)

    if not ocr_csv.exists():
        print(f"Error: {ocr_csv} not found")
        sys.exit(1)
    if not source_dir.exists():
        print(f"Error: {source_dir} not found")
        sys.exit(1)

    ocr_rows = load_csv(ocr_csv)
    crop_rows = load_csv(crop_csv)
    images = find_images(source_dir)

    print(f"OCR regions: {[r['name'] for r in ocr_rows]}")
    print(f"Crop regions: {[r['name'] for r in crop_rows]}")
    print(f"Images: {len(images)}")
    print("Initializing OCR...")
    reader = easyocr.Reader(["en"], gpu=False)

    for img_path in images:
        slide_name = img_path.stem
        print(f"\nProcessing: {slide_name}")

        try:
            img = Image.open(img_path)
        except Exception as e:
            print(f"  ERROR opening image: {e}")
            continue

        slide_dir = output_dir / slide_name
        slide_dir.mkdir(parents=True, exist_ok=True)

        for row in ocr_rows:
            name = row["name"]
            values = [row["x1"], row["y1"], row["x2"], row["y2"]]
            mode = detect_coordinate_mode(values)
            try:
                processed, raw = ocr_region(reader, img, row["x1"], row["y1"], row["x2"], row["y2"], mode, name)
                txt_file = slide_dir / f"{name}.txt"
                txt_file.write_text(raw)
                print(f"  OCR {name}: '{processed}' (raw: '{raw}')")
            except Exception as e:
                print(f"  OCR {name}: ERROR - {e}")

        lp_txt = slide_dir / "lp_area.txt"
        lp_text = lp_txt.read_text().strip() if lp_txt.exists() else ""
        lp_codes = []
        if "&" in lp_text:
            lp_codes = [c.strip() for c in lp_text.split("&") if c.strip()]

        for crop_row in crop_rows:
            col_name = crop_row["name"]
            values = [crop_row["x1"], crop_row["y1"], crop_row["x2"], crop_row["y2"]]
            mode = detect_coordinate_mode(values)
            try:
                cropped = crop_image(img, crop_row["x1"], crop_row["y1"], crop_row["x2"], crop_row["y2"], mode)

                if col_name == "LP":
                    if lp_codes:
                        for code in lp_codes:
                            out_file = slide_dir / f"LP_{code}.png"
                            cropped.save(out_file, "PNG")
                            print(f"  Crop LP_{code}: {cropped.size}")
                    else:
                        out_file = slide_dir / f"LP.png"
                        cropped.save(out_file, "PNG")
                        print(f"  Crop LP: {cropped.size}")
                elif lp_codes:
                    for code in lp_codes:
                        out_file = slide_dir / f"{col_name}_{code}.png"
                        cropped.save(out_file, "PNG")
                        print(f"  Crop {col_name}_{code}: {cropped.size}")
                else:
                    out_file = slide_dir / f"{col_name}.png"
                    cropped.save(out_file, "PNG")
                    print(f"  Crop {col_name}: {cropped.size}")
            except Exception as e:
                print(f"  Crop {col_name}: ERROR - {e}")

    print(f"\nDone! Output: {output_dir}")


if __name__ == "__main__":
    main()
