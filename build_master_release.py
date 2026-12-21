import argparse
import datetime
import hashlib
import json
import os
import shutil

from build_clean_release import DIST_XLSM, PROJECT_DIR, SRC_XLSM, build_release

VERSION_JSON_PATH = os.path.join(PROJECT_DIR, "version.json")


def sha256_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def main() -> None:
    parser = argparse.ArgumentParser(description="Build versioned BuildX OTM PRO Master Release.")
    parser.add_argument("--version", required=True, help="Semantic version without 'v' prefix (e.g. 3.4.0)")
    parser.add_argument("--notes", default="", help="Optional changelog text for version.json")
    args = parser.parse_args()

    ver = args.version.strip().lstrip("vV")
    release_dir = os.path.join(PROJECT_DIR, "Releases", f"v{ver}")
    os.makedirs(release_dir, exist_ok=True)

    release_xlsm = os.path.join(release_dir, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
    build_release(src_path=SRC_XLSM, out_path=release_xlsm)

    os.makedirs(os.path.dirname(DIST_XLSM), exist_ok=True)
    shutil.copy2(release_xlsm, DIST_XLSM)

    digest = sha256_file(release_xlsm)
    sums_path = os.path.join(release_dir, "SHA256SUMS.txt")
    with open(sums_path, "w", encoding="utf-8") as f:
        f.write(f"{digest}  BuildX_OTM_Tender_Evaluation_PRO_250.xlsm\n")

    existing_notes = ""
    if os.path.exists(VERSION_JSON_PATH):
        with open(VERSION_JSON_PATH, "r", encoding="utf-8") as f:
            existing_notes = json.load(f).get("changelog", "")

    notes = args.notes.strip() if args.notes.strip() else existing_notes
    version_data = {
        "version": ver,
        "download_url": f"https://github.com/buildxit/buildx-otm/releases/download/v{ver}/BuildX_OTM_Tender_Evaluation_PRO_250.xlsm",
        "release_date": datetime.date.today().isoformat(),
        "changelog": notes,
    }
    with open(VERSION_JSON_PATH, "w", encoding="utf-8") as f:
        json.dump(version_data, f, indent=2)
        f.write("\n")

    print(f"Release v{ver} ready:")
    print(f"  Versioned XLSM: {release_xlsm} ({os.path.getsize(release_xlsm)} bytes)")
    print(f"  Dist XLSM:      {DIST_XLSM} ({os.path.getsize(DIST_XLSM)} bytes)")
    print(f"  SHA256SUMS:     {sums_path} ({digest[:16]}...)")
    print(f"  version.json:   {VERSION_JSON_PATH} (version={ver})")


if __name__ == "__main__":
    main()
