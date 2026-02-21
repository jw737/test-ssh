import requests
import pandas as pd
import json
import time
from pathlib import Path
from datetime import datetime

# =====================================================
# CONFIG
# =====================================================

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = BASE_DIR / "rugway_feed_maker_bop.xlsx"
SHEET_NAME = "product_full_extended_autofill"
TOKEN_FILE = BASE_DIR / "token.txt"

BASE_URL = "https://stage.login.carpetmanager.com/api/internal/products"

MAX_RETRIES = 3
TIMEOUT = 60

# =====================================================
# TOKEN
# =====================================================

with open(TOKEN_FILE, "r", encoding="utf-8") as f:
    TOKEN = f.read().strip()

HEADERS = {
    "Authorization": f"Bearer {TOKEN}"
}

# =====================================================
# HELPER FUNCTIONS
# =====================================================

def safe_int(value):
    try:
        return int(float(value))
    except:
        return None


def safe_float_2(value):
    try:
        return round(float(value), 2)
    except:
        return None


def bool_to_int(value):
    if pd.isna(value):
        return None
    return 1 if bool(value) else 0


def format_knots(value):
    try:
        number = int(float(value))
        return f"{number:,}".replace(",", ".")
    except:
        return None


def clean_payload(data):
    cleaned = {}
    for k, v in data.items():
        if pd.isna(v):
            continue
        if isinstance(v, str) and v.strip() in ["", "#NV", "#BEZUG!"]:
            continue
        cleaned[k] = v
    return cleaned


def get_existing_product(product_id):
    r = requests.get(f"{BASE_URL}/{product_id}", headers=HEADERS, timeout=TIMEOUT)
    if r.status_code == 200:
        return r.json()
    if r.status_code == 404:
        return None
    print("⚠ GET Fehler:", r.status_code, r.text)
    return None


def has_product_changes(api_data, payload):
    for key, value in payload.items():
        if key not in api_data:
            continue
        if str(api_data.get(key)) != str(value):
            return True
    return False


def get_remote_filesize(url):
    try:
        r = requests.head(url, timeout=10)
        return int(r.headers.get("Content-Length", 0))
    except:
        return 0


def images_changed(api_data, local_main, local_gallery):
    api_main = api_data.get("mainImage")
    if not api_main:
        return True

    if Path(local_main).stat().st_size != get_remote_filesize(api_main):
        return True

    api_images = api_data.get("images", [])
    if len(api_images) != len(local_gallery):
        return True

    for api_url, local_path in zip(api_images, local_gallery):
        if Path(local_path).stat().st_size != get_remote_filesize(api_url):
            return True

    return False


def send_update(product_id, payload, main_image, gallery_images):
    files = []

    files.append(("payload", (None, json.dumps(payload))))
    files.append(("mainImage", open(main_image, "rb")))

    for img in gallery_images:
        files.append(("images[]", open(img, "rb")))

    attempt = 1
    success = False

    while attempt <= MAX_RETRIES and not success:
        print(f"🔄 Versuch {attempt}/{MAX_RETRIES}")
        r = requests.post(
            f"{BASE_URL}/{product_id}",
            headers=HEADERS,
            files=files,
            timeout=TIMEOUT
        )

        print("Status:", r.status_code)
        try:
            print("Response:", r.json())
        except:
            print("Response:", r.text)

        if r.status_code in [200, 201]:
            success = True
        elif r.status_code >= 500:
            time.sleep(2)
        else:
            break

        attempt += 1

    for _, f in files:
        try:
            f.close()
        except:
            pass

    return success


# =====================================================
# LOAD EXCEL
# =====================================================

df = pd.read_excel(EXCEL_FILE, sheet_name=SHEET_NAME)
df.columns = df.columns.str.strip()

total = len(df)
results = []

print(f"\nStarte Sync für {total} Produkte\n")

# =====================================================
# LOOP
# =====================================================

for index, row in df.iterrows():

    print(f"\n[{index+1}/{total}] Produkt")

    product_id = safe_int(row.get("sup_product_id"))
    user_id = safe_int(row.get("user"))

    if not product_id or not user_id:
        print("❌ Ungültige Produkt-ID oder User")
        continue

    main_image = row.get("photo_main")

    if pd.isna(main_image) or not Path(main_image).exists():
        print("❌ Main Image fehlt")
        continue

    raw_payload = {
        "user": user_id,
        "status": safe_int(row.get("status")),
        "sort": safe_int(row.get("sort")),
        "sellingPrice": safe_float_2(row.get("selling_price")),
        "absMinSellingPrice": safe_int(row.get("abs_min_selling_price")),
        "buyingPrice": safe_float_2(row.get("buying_price")),
        "isSqPrice": bool_to_int(row.get("is_sq_price")),
        "length": safe_int(row.get("length")),
        "width": safe_int(row.get("width")),
        "archived": bool_to_int(row.get("archived")),
        "comment": row.get("comment"),
        "propertyName": row.get("property_name"),
        "propertyOrigin": row.get("property_origin"),
        "propertyShape": row.get("property_shape"),
        "propertyAge": row.get("property_age"),
        "propertyCondition": row.get("property_condition"),
        "propertyProcessing": row.get("property_processing"),
        "propertyFlor": row.get("property_flor"),
        "propertyChain": row.get("property_chain"),
        "propertyKnots": format_knots(row.get("property_knots")),
        "propertyHeight": row.get("property_height"),
        "internalProperties": 0
    }

    payload = clean_payload(raw_payload)

    print("📦 Payload:", payload)

    existing = get_existing_product(product_id)

    gallery = []
    for i in range(1, 16):
        col = f"photo_{i}"
        val = row.get(col)
        if pd.notna(val) and Path(val).exists():
            gallery.append(val)

    if existing is None:
        print("🆕 Neues Produkt → wird erstellt")
        success = send_update(product_id, payload, main_image, gallery)

    else:
        product_diff = has_product_changes(existing, payload)

        if product_diff:
            print("✏ Produktdaten geändert → Update")
            success = send_update(product_id, payload, main_image, gallery)

        else:
            image_diff = images_changed(existing, main_image, gallery)

            if image_diff:
                print("🖼 Bilder geändert → Update")
                success = send_update(product_id, payload, main_image, gallery)
            else:
                print("✅ Keine Änderungen → übersprungen")
                success = True

    results.append({
        "product_id": product_id,
        "status": "Success" if success else "Failed"
    })

# =====================================================
# REPORT
# =====================================================

report_file = BASE_DIR / f"sync_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
pd.DataFrame(results).to_excel(report_file, index=False)

print("\n======================================")
print("Sync abgeschlossen")
print("Report:", report_file)
print("======================================\n")