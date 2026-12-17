#!/usr/bin/env python3
"""
Sync price catalog from /Users/sorn/Documents/Desktop - MacBook Air ของ Sorn /หอไตร
into:
- ~/.agents/skills/hortrai-billing/references/price-catalog.{json,md}
- <project>/data/catalog.json
- <project>/data/catalog.js (embedded fallback for local file:// preview)
- /Users/sorn/Documents/Desktop - MacBook Air ของ Sorn /หอไตร/ราคาสินค้า หอไตรการพิมพ์ (Offline).html

Pass --push to git commit & push to GitHub Pages automatically.
"""
import argparse
import json
import os
import subprocess
import sys

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SKILL_REBUILD = "/Users/sorn/.agents/skills/hortrai-billing/scripts/rebuild_catalog.py"
SKILL_JSON = "/Users/sorn/.agents/skills/hortrai-billing/references/price-catalog.json"
OUT_JSON = os.path.join(PROJECT_DIR, "data", "catalog.json")
OUT_JS = os.path.join(PROJECT_DIR, "data", "catalog.js")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--push", action="store_true", help="Commit & push updated catalog to GitHub Pages")
    parser.add_argument("-m", "--message", default="Update หอไตรการพิมพ์ price catalog", help="Git commit message")
    args = parser.parse_args()

    # 1. Run master rebuild from หอไตร folder
    subprocess.run([sys.executable, SKILL_REBUILD], check=True)

    # 2. Copy into project data/catalog.json & data/catalog.js
    with open(SKILL_JSON, "r", encoding="utf-8") as f:
        data = json.load(f)

    os.makedirs(os.path.dirname(OUT_JSON), exist_ok=True)
    with open(OUT_JSON, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    js_payload = json.dumps(data, ensure_ascii=False).replace("</", "<\\/")
    with open(OUT_JS, "w", encoding="utf-8") as f:
        f.write(f"window.__EMBEDDED_CATALOG__ = {js_payload};\n")

    print(f"Synced {len(data['items'])} items & {len(data['docs'])} docs -> {OUT_JSON} & {OUT_JS}")

    if args.push:
        subprocess.run(["git", "-C", PROJECT_DIR, "add", "data/catalog.json", "data/catalog.js"], check=True)
        diff = subprocess.run(["git", "-C", PROJECT_DIR, "diff", "--cached", "--quiet"])
        if diff.returncode == 0:
            print("No catalog changes to push.")
        else:
            subprocess.run(["git", "-C", PROJECT_DIR, "commit", "-m", args.message], check=True)
            subprocess.run(["git", "-C", PROJECT_DIR, "push"], check=True)
            print("Pushed to GitHub Pages.")


if __name__ == "__main__":
    main()
