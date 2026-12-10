import os
import shutil
import zipfile
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent.parent
OUTPUT_DIR = PROJECT_ROOT / "data/outputs/harbor_health"
PACKAGE_ROOT = OUTPUT_DIR / "Harbor_Health_2027_Review_Deliverables"

PLANS = [
    {
        'folder_name': '01_Gold_1AS',
        'code': 'Gold_1AS',
        'include_patterns': ['Gold_1AS', 'Gold 1AS'],
        'exclude_patterns': []
    },
    {
        'folder_name': '02_Gold_1A',
        'code': 'Gold_1A',
        'include_patterns': ['Gold_1A', 'Gold 1A'],
        'exclude_patterns': ['Gold_1AS', 'Gold 1AS']
    },
    {
        'folder_name': '03_Silver_4A',
        'code': 'Silver_4A',
        'include_patterns': ['Silver_4A', 'Silver 4A'],
        'exclude_patterns': []
    },
    {
        'folder_name': '04_Silver_6x',
        'code': 'Silver_6x',
        'include_patterns': ['Silver_6x', 'Silver 6x'],
        'exclude_patterns': ['Silver_6xs', 'Silver 6xs']
    },
    {
        'folder_name': '05_Silver_6xs',
        'code': 'Silver_6xs',
        'include_patterns': ['Silver_6xs', 'Silver 6xs'],
        'exclude_patterns': []
    },
    {
        'folder_name': '06_Silver_5x',
        'code': 'Silver_5x',
        'include_patterns': ['Silver_5x', 'Silver 5x'],
        'exclude_patterns': ['Silver_5xs', 'Silver 5xs']
    },
    {
        'folder_name': '07_Silver_5xs',
        'code': 'Silver_5xs',
        'include_patterns': ['Silver_5xs', 'Silver 5xs'],
        'exclude_patterns': []
    }
]

def package_deliverables():
    print(f"\n[Packager] Creating deliverables directory at: {PACKAGE_ROOT}")
    if PACKAGE_ROOT.exists():
        shutil.rmtree(PACKAGE_ROOT)
    PACKAGE_ROOT.mkdir(parents=True, exist_ok=True)
    
    all_output_files = list(OUTPUT_DIR.glob("*.xlsx"))
    packaged_summary = {}

    for p in PLANS:
        p_folder = PACKAGE_ROOT / p['folder_name']
        p_folder.mkdir(parents=True, exist_ok=True)
        copied = []
        
        # Match files for this plan
        for f in all_output_files:
            fname = f.name
            matches_inc = any(c in fname for c in p['include_patterns'])
            matches_exc = any(c in fname for c in p['exclude_patterns'])
            if matches_inc and not matches_exc:
                dest_file = p_folder / fname
                shutil.copy2(f, dest_file)
                copied.append(fname)
                
        packaged_summary[p['folder_name']] = copied
        print(f"  -> {p['folder_name']}: Packaged {len(copied)} files: {copied}")

    # Create Master Zip Archive of the root folder
    zip_path = OUTPUT_DIR / "Harbor_Health_2027_7_Plans_Review_Deliverables.zip"
    print(f"\n[Packager] Compressing all plan folders into: {zip_path}")
    
    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for root, dirs, files in os.walk(PACKAGE_ROOT):
            for file in files:
                abs_file = Path(root) / file
                rel_path = abs_file.relative_to(PACKAGE_ROOT)
                zipf.write(abs_file, arcname=str(rel_path))
                
    print(f"[Packager] Successfully created Master Zip Archive: {zip_path}")
    print(f"  Total archive size: {zip_path.stat().st_size / (1024*1024):.2f} MB")
    return str(zip_path), packaged_summary

if __name__ == '__main__':
    package_deliverables()
