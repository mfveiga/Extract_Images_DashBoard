import csv
import os
import re
import sys
import subprocess
import argparse
from pathlib import Path
from PIL import Image
import numpy as np
import easyocr


CATEGORIES = ["D&P", "E&E", "NVH"]

CATEGORY_CROP_CSV = {
    "D&P": "D_P_sample_coords.csv",
    "E&E": "E_E_sample_coords.csv",
    "NVH": "NVH_sample_coords.csv",
}

DEFAULT_CROP_CSV = "sample_coords.csv"


def detect_category(text: str) -> str:
    upper = text.upper()
    for cat in CATEGORIES:
        if cat in text or cat.upper() in upper:
            return cat
    return ""


def extract_cw_lp(text: str) -> str:
    """Extract CW/LP patterns from OCR text.
    
    CW: CW + 4 digits, calendar week (e.g. CW2627)
    LP: I + letter + 2 digits (e.g. IB71, IA25, IG85)
    """
    cw_matches = list(dict.fromkeys(re.findall(r'CW\d{4}', text)))
    lp_matches = re.findall(r'I[A-Z]\d{2}', text)
    
    parts = []
    if cw_matches:
        parts.extend(cw_matches)
    if lp_matches:
        parts.append(lp_matches[0])
    
    return "_".join(parts) if parts else ""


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


def crop_image(
    img: Image.Image,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    mode: str
) -> Image.Image:
    """Crop image based on two corner coordinates and mode."""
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
    """Load CSV with columns: x1, y1, x2, y2, name."""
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


def load_suffix_csv(csv_path: Path) -> list[str]:
    """Load name column from CSV as suffixes."""
    suffixes = []
    with open(csv_path, "r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        for row in reader:
            suffixes.append(row["name"].strip())
    return suffixes


LP_PATTERN = re.compile(r'^I[A-Z]\d{2}(&I[A-Z]\d{2})*$')


def validate_lp(text: str) -> bool:
    return bool(LP_PATTERN.match(text))


def ocr_region(reader, img: Image.Image, x1, y1, x2, y2, mode: str, region_name: str = "") -> tuple[str, str]:
    """OCR a region of the image and return processed CW/LP text and raw OCR text."""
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
    parser = argparse.ArgumentParser(
        description="Snip images with OCR-based filenames"
    )
    script_dir = Path(__file__).parent
    parser.add_argument(
        "--csv",
        default=str(script_dir / "ocr_coords.csv"),
        help="Path to OCR CSV file (columns: x1,y1,x2,y2,name with cw_area and lp_area rows)"
    )
    parser.add_argument(
        "--suffix-csv",
        default=str(script_dir / "sample_coords.csv"),
        help="Path to suffix CSV file (columns: x1,y1,x2,y2,name - uses name as suffix)"
    )
    parser.add_argument(
        "--source",
        default=str(script_dir / "Dash_images"),
        help="Source directory containing images"
    )
    parser.add_argument(
        "--output",
        default=str(script_dir / "snipped_output"),
        help="Output directory for snipped images"
    )
    args = parser.parse_args()

    csv_path = Path(args.csv)
    suffix_csv_path = Path(args.suffix_csv)
    source_dir = Path(args.source)
    output_dir = Path(args.output)

    if not csv_path.exists():
        print(f"Error: CSV file not found: {csv_path}")
        sys.exit(1)

    if not source_dir.exists():
        print(f"Error: Source directory not found: {source_dir}")
        sys.exit(1)

    output_dir.mkdir(parents=True, exist_ok=True)

    convert = input("Convert PPTX to PNG first? (Y/N): ").strip()
    if convert in ("Y", "y"):
        from convert_pptx import convert_pptx_to_png
        converted = convert_pptx_to_png(source_dir)
        print(f"Converted {converted} PPTX file(s)")

    rows = load_csv(csv_path)
    images = find_images(source_dir)

    print(f"Loaded {len(rows)} rows from OCR CSV")
    print(f"Found {len(images)} images in source")
    print("Initializing OCR reader...")

    reader = easyocr.Reader(["en"], gpu=False)

    success = 0
    errors = 0

    for img_path in images:
        parent_folder = img_path.parent.name

        try:
            img = Image.open(img_path)
        except Exception as e:
            print(f"ERROR: Cannot open {img_path.name} - {e}")
            errors += 1
            continue

        ocr_texts = {}
        ocr_raw = {}
        for row in rows:
            name = row["name"]
            values = [row["x1"], row["y1"], row["x2"], row["y2"]]
            mode = detect_coordinate_mode(values)

            try:
                processed, raw = ocr_region(reader, img, row["x1"], row["y1"], row["x2"], row["y2"], mode, name)
                ocr_texts[name] = processed.replace(" ", "_")
                ocr_raw[name] = raw
                print(f"  OCR {name}: '{processed}' (raw: '{raw}')")
            except Exception as e:
                print(f"  OCR {name}: ERROR - {e}")
                ocr_texts[name] = ""
                ocr_raw[name] = ""

        category = detect_category(ocr_raw.get("info_title", ""))

        crop_csv_name = CATEGORY_CROP_CSV.get(category, DEFAULT_CROP_CSV)
        crop_csv_path = script_dir / crop_csv_name
        crop_rows = load_csv(crop_csv_path)
        print(f"  Category: {category or 'none'} -> using {crop_csv_name} ({len(crop_rows)} regions)")

        lp_raw = ocr_raw.get("lp_area", "")
        lp_codes = [lp_raw] if "&" not in lp_raw else [c.strip() for c in lp_raw.split("&") if c.strip()]

        for lp_code in lp_codes:
            try:
                base_parts = [parent_folder]
                if category:
                    base_parts.append(category)
                for n in rows:
                    if n["name"] == "lp_area":
                        base_parts.append(lp_code)
                    elif n["name"] != "info_title":
                        base_parts.append(ocr_texts.get(n["name"], ""))

                for crop_row in crop_rows:
                    suffix = crop_row["name"]
                    crop_values = [crop_row["x1"], crop_row["y1"], crop_row["x2"], crop_row["y2"]]
                    crop_mode = detect_coordinate_mode(crop_values)

                    cropped = crop_image(img, crop_row["x1"], crop_row["y1"], crop_row["x2"], crop_row["y2"], crop_mode)
                    out_name = "_".join(base_parts) + f"_{suffix}.png"
                    out_path = output_dir / out_name

                    cropped.save(out_path, "PNG")
                    print(f"OK: {out_name} (crop={crop_mode})")
                    success += 1

            except Exception as e:
                print(f"ERROR: {parent_folder} LP={lp_code} - {e}")
                errors += 1

    print(f"\nDone: {success} success, {errors} errors")

    run_ps = input("\nExecute PowerShell upload script? (Y/N): ").strip()
    if run_ps in ("Y", "y"):
        ps1_path = Path(__file__).parent / "upload_sharepoint.ps1"
        print(f"Running: {ps1_path}")
        result = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", str(ps1_path), "-Action", "add"])

        if result.returncode == 0:
            print("\nCleaning up snipped output files...")
            if output_dir.exists():
                import time
                for attempt in range(3):
                    try:
                        subprocess.run(["rmdir", "/s", "/q", str(output_dir)], shell=True, check=True)
                        print(f"Removed: {output_dir}")
                        break
                    except subprocess.CalledProcessError:
                        if attempt < 2:
                            time.sleep(2)
                        else:
                            print(f"Warning: Could not remove {output_dir}. Please delete manually.")
            print("Cleanup done.")
        else:
            print(f"\nUpload had errors (exit code {result.returncode}). Files kept in: {output_dir}")


if __name__ == "__main__":
    main()
