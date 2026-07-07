import io
import csv
import os
import re
import sys
import subprocess
from pathlib import Path
from PIL import Image
import numpy as np
import easyocr
import msal
import requests


SITE_URL = "https://horsepowertrain.sharepoint.com/sites/CustomerPerformanceM9LATAMGOM"
SITE_BASE = "https://horsepowertrain.sharepoint.com"
SITE_PATH = "/sites/CustomerPerformanceM9LATAMGOM"
LIST_NAME = "Data Dashboard"
USER_EMAIL = "marcio.ferreira-veiga-extern@horse.tech"
CACHE_FILE = Path(__file__).parent / ".token_cache.json"

CLIENT_ID = "00000003-0000-0ff1-ce00-000000000000"
AUTHORITY = "https://login.microsoftonline.com/organizations"
SCOPES = [f"{SITE_BASE}/.default"]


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


def ocr_region(reader, img: Image.Image, x1, y1, x2, y2, mode: str) -> str:
    cropped = crop_image(img, x1, y1, x2, y2, mode)
    img_array = np.array(cropped)
    result = reader.readtext(img_array)
    full_text = " ".join([r[1] for r in result]) if result else ""
    return extract_cw_lp(full_text)


def image_to_bytes(img: Image.Image) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf.read()


def get_access_token() -> str:
    cache = msal.SerializableTokenCache()
    if CACHE_FILE.exists():
        cache.deserialize(CACHE_FILE.read_text())

    app = msal.PublicClientApplication(
        CLIENT_ID,
        authority=AUTHORITY,
        token_cache=cache,
    )

    accounts = app.get_accounts()
    result = None
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])

    if not result:
        flow = app.initiate_device_flow(scopes=SCOPES)
        if "user_code" not in flow:
            raise Exception(f"Device flow failed: {flow}")
        print(f"\n{'='*60}")
        print(f"To sign in, use a web browser to open the page:")
        print(f"  {flow['verification_uri']}")
        print(f"and enter code:")
        print(f"  {flow['user_code']}")
        print(f"{'='*60}\n")
        result = app.acquire_token_by_device_flow(flow)

    if "access_token" in result:
        CACHE_FILE.write_text(cache.serialize())
        print("Authenticated successfully!")
        return result["access_token"]
    else:
        raise Exception(f"Auth failed: {result.get('error_description', result)}")


def upload_to_sharepoint(token: str, cw_text: str, lp_text: str, crops: dict, category: str = ""):
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/json;odata=verbose",
        "Content-Type": "application/json;odata=verbose",
    }

    unique_id = f"{category}_{cw_text}_{lp_text}" if category else f"{cw_text}_{lp_text}"

    list_url = f"{SITE_BASE}{SITE_PATH}/_api/web/lists/getbytitle('{LIST_NAME}')"
    item_data = {
        "__metadata": {"type": "SP.Data.DataDashboardListItem"},
        "Title": unique_id,
        "Teams": category,
        "CW": cw_text,
        "LP": lp_text,
    }

    resp = requests.post(f"{list_url}/items", headers=headers, json=item_data)
    if resp.status_code not in (200, 201):
        raise Exception(f"Create item failed: {resp.status_code} {resp.text}")

    item = resp.json()["d"]
    item_id = item["Id"]
    print(f"  Created list item #{item_id}: {unique_id}")

    for col_name, img in crops.items():
        img_bytes = image_to_bytes(img)
        attach_url = f"{SITE_BASE}{SITE_PATH}/_api/web/lists/getbytitle('{LIST_NAME}')/items({item_id})/AttachmentFiles/addbyfilename(FileName='{col_name}.png')"

        attach_headers = {
            "Authorization": f"Bearer {token}",
            "Accept": "application/json;odata=verbose",
            "Content-Type": "image/png",
        }
        resp = requests.post(attach_url, headers=attach_headers, data=img_bytes)
        if resp.status_code in (200, 201):
            print(f"  Attached: {col_name}.png")
        else:
            print(f"  ATTACH ERROR {col_name}: {resp.status_code} {resp.text}")


def main():
    script_dir = Path(__file__).parent
    ocr_csv = script_dir / "ocr_coords.csv"
    source_dir = script_dir / "Dash_images"

    if not ocr_csv.exists():
        print(f"Error: {ocr_csv} not found")
        sys.exit(1)
    if not source_dir.exists():
        print(f"Error: {source_dir} not found")
        sys.exit(1)

    convert = input("Convert PPTX to PNG first? (Y/N): ").strip()
    if convert in ("Y", "y"):
        from convert_pptx import convert_pptx_to_png
        converted = convert_pptx_to_png(source_dir)
        print(f"Converted {converted} PPTX file(s)")

    ocr_rows = load_csv(ocr_csv)
    images = find_images(source_dir)

    print(f"OCR regions: {[r['name'] for r in ocr_rows]}")
    print(f"Images: {len(images)}")
    print("Initializing OCR...")
    reader = easyocr.Reader(["en"], gpu=False)

    print("Authenticating to SharePoint...")
    token = get_access_token()

    success = 0
    errors = 0

    for img_path in images:
        slide_name = img_path.stem
        print(f"\nProcessing: {slide_name}")

        try:
            img = Image.open(img_path)
        except Exception as e:
            print(f"  ERROR opening image: {e}")
            errors += 1
            continue

        ocr_texts = {}
        for row in ocr_rows:
            name = row["name"]
            values = [row["x1"], row["y1"], row["x2"], row["y2"]]
            mode = detect_coordinate_mode(values)
            try:
                text = ocr_region(reader, img, row["x1"], row["y1"], row["x2"], row["y2"], mode)
                ocr_texts[name] = text
                print(f"  OCR {name}: '{text}'")
            except Exception as e:
                print(f"  OCR {name}: ERROR - {e}")
                ocr_texts[name] = ""

        cw_text = ocr_texts.get("cw_area", "")
        lp_text = ocr_texts.get("lp_area", "")
        category = detect_category(ocr_texts.get("info_title", ""))

        crop_csv_name = CATEGORY_CROP_CSV.get(category, DEFAULT_CROP_CSV)
        crop_csv_path = script_dir / crop_csv_name
        crop_rows = load_csv(crop_csv_path)
        print(f"  Category: {category or 'none'} -> using {crop_csv_name}")

        crops = {}
        for crop_row in crop_rows:
            col_name = crop_row["name"]
            values = [crop_row["x1"], crop_row["y1"], crop_row["x2"], crop_row["y2"]]
            mode = detect_coordinate_mode(values)
            try:
                cropped = crop_image(img, crop_row["x1"], crop_row["y1"], crop_row["x2"], crop_row["y2"], mode)
                crops[col_name] = cropped
                print(f"  Crop {col_name}: {cropped.size}")
            except Exception as e:
                print(f"  Crop {col_name}: ERROR - {e}")

        try:
            upload_to_sharepoint(token, cw_text, lp_text, crops, category)
            success += 1
        except Exception as e:
            print(f"  UPLOAD ERROR: {e}")
            errors += 1

    print(f"\nDone: {success} success, {errors} errors")

    run_ps = input("\nExecute PowerShell upload script? (Y/N): ").strip()
    if run_ps in ("Y", "y"):
        ps1_path = script_dir / "upload_sharepoint.ps1"
        print(f"Running: {ps1_path}")
        result = subprocess.run(["powershell", "-ExecutionPolicy", "Bypass", "-File", str(ps1_path), "-Action", "add"])

        if result.returncode == 0:
            print("\nCleaning up snipped output files...")
            output_dir = script_dir / "snipped_output"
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
