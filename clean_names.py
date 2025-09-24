import pandas as pd
import re
import shutil
from pathlib import Path

# === Configuration ===
INPUT_FILE = "Palm Beach People.xlsx"      # Excel file to clean
COLUMN_NAME = "Full Name"                # Column in Excel that contains full names
BACKUP_SUFFIX = "_backup"                # Suffix for backup file

# Titles to remove (now primarily for filtering, common suffixes handled in the function)
TITLES = {"mr", "mrs", "ms", "miss", "dr", "doctor", "prof", "sir", "madam"}

# --- Expanded set for filtering titles, middle names, and suffixes ---
TITLES_AND_SUFFIXES = TITLES.union({
    "jr", "sr", "ii", "iii", "iv", "v",  # Roman numerals and Jr/Sr
    "phd", "esq", "md", "jd", "cpa",     # Professional suffixes
    "i", # Catches single-letter initials if they are accidentally filtered
})
# Note: This global set is used for the filtering logic inside the function.

def clean_and_split_name(full_name):
    """Remove titles, middle names, and suffixes, returning only first and last."""
    if pd.isna(full_name):
        return "", ""

    # 1. Clean punctuation and split: Replace periods/commas with a space to separate parts
    name_str = re.sub(r"[.,]", " ", str(full_name).strip()) 
    name_parts = re.split(r"\s+", name_str)

    # 2. Filter out titles and suffixes (case-insensitive)
    filtered_parts = [p for p in name_parts if p.lower() not in TITLES_AND_SUFFIXES and p.strip() != ""]

    if len(filtered_parts) == 0:
        return "", ""
    elif len(filtered_parts) == 1:
        # If only one word remains, it's the first name
        return filtered_parts[0], ""
    else:
        # First name is the first element
        first_name = filtered_parts[0]
        # Last name is the last element (after titles/middle names/suffixes are removed)
        last_name = filtered_parts[-1]
        
        return first_name, last_name

def backup_file(file_path):
    """Create a backup of the original file, skip if it already exists."""
    path = Path(file_path)
    backup_path = path.with_name(f"{path.stem}{BACKUP_SUFFIX}{path.suffix}")
    if backup_path.exists():
        print(f"⚠️ Backup already exists: {backup_path}, skipping backup creation.")
    else:
        shutil.copy(file_path, backup_path)
        print(f"📂 Backup created: {backup_path}")

def main():
    # Create a backup before overwriting
    try:
        backup_file(INPUT_FILE)
    except FileNotFoundError:
        print(f"❌ Error: Input file '{INPUT_FILE}' not found. Please check the file name and path.")
        return

    # Load the Excel file
    df = pd.read_excel(INPUT_FILE)

    if COLUMN_NAME not in df.columns:
        raise ValueError(f"Column '{COLUMN_NAME}' not found in {INPUT_FILE}")

    # Clean and split names
    df["FirstName"], df["LastName"] = zip(*df[COLUMN_NAME].apply(clean_and_split_name))

    # Overwrite the original file
    df.to_excel(INPUT_FILE, index=False)
    print(f"✅ Cleaned names saved to '{INPUT_FILE}' (backup handled)")

if __name__ == "__main__":
    main()