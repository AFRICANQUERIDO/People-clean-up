import pandas as pd
import re
import shutil
from pathlib import Path

# === Configuration ===
INPUT_FILE = "Palm Beach People.xlsx"
COLUMN_NAME = "Full Name"
BACKUP_SUFFIX = "_backup"

# Output files
UNIQUE_FILE = "Palm_Beach_People_Unique.xlsx"
DUPLICATE_FILE = "Palm_Beach_People_Duplicates.xlsx"

# Titles/Suffixes (using the expanded list for robust cleaning)
TITLES = {"mr", "mrs", "ms", "miss", "dr", "doctor", "prof", "sir", "madam"}
TITLES_AND_SUFFIXES = TITLES.union({
    "jr", "sr", "ii", "iii", "iv", "v",
    "phd", "esq", "md", "jd", "cpa",
    "i",
})

# --- Name Cleaning Function (kept for cleaning before duplicate check) ---
def clean_and_split_name(full_name):
    """Remove titles, middle names, and suffixes, returning only first and last."""
    if pd.isna(full_name):
        return "", ""

    name_str = re.sub(r"[.,]", " ", str(full_name).strip()) 
    name_parts = re.split(r"\s+", name_str)

    filtered_parts = [
        p for p in name_parts 
        if p.lower() not in TITLES_AND_SUFFIXES and p.strip() != ""
    ]

    if len(filtered_parts) == 0:
        return "", ""
    elif len(filtered_parts) == 1:
        return filtered_parts[0], ""
    else:
        # First and Last names are based on the cleaned parts
        return filtered_parts[0], filtered_parts[-1]

# --- Backup Function (kept as a safeguard) ---
def backup_file(file_path):
    """Create a backup of the original file, skip if it already exists."""
    path = Path(file_path)
    backup_path = path.with_name(f"{path.stem}{BACKUP_SUFFIX}{path.suffix}")
    if backup_path.exists():
        print(f"⚠️ Backup already exists: {backup_path}, skipping backup creation.")
    else:
        shutil.copy(file_path, backup_path)
        print(f"📂 Backup created: {backup_path}")

# =========================================================================
# --- MAIN EXECUTION LOGIC ---
# =========================================================================
def main():
    # 1. Setup and Load
    try:
        backup_file(INPUT_FILE)
        df = pd.read_excel(INPUT_FILE)
    except FileNotFoundError:
        print(f"❌ Error: Input file '{INPUT_FILE}' not found. Please check the file name and path.")
        return
    
    if COLUMN_NAME not in df.columns:
        raise ValueError(f"Column '{COLUMN_NAME}' not found in {INPUT_FILE}")

    # 2. Clean Names
    # Ensure all names are standardized BEFORE checking for duplicates
    df["FirstName"], df["LastName"] = zip(*df[COLUMN_NAME].apply(clean_and_split_name))
    
    # 3. Identify Duplicates
    # Use the cleaned names for the duplicate check
    # keep=False marks ALL duplicates (the first occurrence AND subsequent ones) as True
    is_duplicate = df.duplicated(subset=['FirstName', 'LastName'], keep=False)
    
    # 4. Separate DataFrames
    # Records where is_duplicate is True
    df_duplicates = df[is_duplicate] 
    
    # Records where is_duplicate is False (the unique first occurrences)
    # We use keep='first' here to ensure we only get ONE copy of the unique name
    df_unique = df.drop_duplicates(subset=['FirstName', 'LastName'], keep='first')
    
    # 5. Save Files
    
    # Save the file with only ONE copy of each unique name
    df_unique.to_excel(UNIQUE_FILE, index=False)
    print(f"\n✅ Unique records saved to '{UNIQUE_FILE}' ({len(df_unique)} rows)")

    # Save the file with ALL records that are duplicates
    df_duplicates.to_excel(DUPLICATE_FILE, index=False)
    print(f"✅ All duplicate records saved to '{DUPLICATE_FILE}' ({len(df_duplicates)} rows)")
    
    print("\n💡 Note: Duplicates are identified based on the cleaned 'FirstName' and 'LastName' columns.")

if __name__ == "__main__":
    main()