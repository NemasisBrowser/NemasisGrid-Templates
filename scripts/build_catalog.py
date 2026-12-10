import json
from pathlib import Path

USERNAME = "NemesisBrowser"
REPO = "NemasisGrid-Templates"
BASE_RAW = "https://raw.githubusercontent.com/NemasisBrowser/NemasisGrid-Templates/main"
TEMPLATES_DIR = Path("templates")

catalog = {"categories": [], "templates": []}

for cat_dir in sorted(TEMPLATES_DIR.iterdir()):
    if not cat_dir.is_dir():
        continue
    cat_id = cat_dir.name
    cat_label = cat_id.replace("_", " ").title().replace("And", "&")
    files = sorted(cat_dir.glob("*.xlsx"))
    
    catalog["categories"].append({
        "id": cat_id,
        "name": cat_label,
        "count": len(files)
    })
    
    for f in files:
        title = f.stem.replace("_", " ").title()
        catalog["templates"].append({
            "id": f"{cat_id}_{f.stem}",
            "category": cat_id,
            "category_name": cat_label,
            "title": title,
            "filename": f.name,
            "download_url": f"{BASE_RAW}/templates/{cat_id}/{f.name}"
        })

with open("catalog.json", "w", encoding="utf-8") as out:
    json.dump(catalog, out, indent=2)

print(f"Indexed {len(catalog['templates'])} templates across {len(catalog['categories'])} categories.")
