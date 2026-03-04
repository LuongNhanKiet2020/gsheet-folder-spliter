import openpyxl
import os
import re
import shutil
import unicodedata

# ── Config ──────────────────────────────────────────────
EXCEL_FILE = 'Find University Practice.xlsx'
SHEET_NAME = 'Chọn tên học sinh'
OUTPUT_DIR = 'result'
FOLDER_COL = 2  # Column B = folder name


# ── Utility functions ──────────────────────────────────
def remove_diacritics(text):
    """Remove Vietnamese diacritics from text."""
    text = unicodedata.normalize('NFD', text)
    text = ''.join(char for char in text if unicodedata.category(char) != 'Mn')
    text = text.replace('đ', 'd').replace('Đ', 'D')
    return text


def sanitize_name(text, max_length=80):
    """Sanitize text to be a valid file/folder name."""
    if text is None:
        return ''
    text = str(text).strip()
    text = remove_diacritics(text)
    text = re.sub(r'[\n\r\t]+', '_', text)
    text = re.sub(r'[\\/:*?"<>|]', '', text)
    text = text.replace(' ', '_')
    text = re.sub(r'_+', '_', text)
    text = text.strip('_')
    if len(text) > max_length:
        text = text[:max_length].rstrip('_')
    return text


def make_label(header, data):
    """Create a label from header and data: Header_Data."""
    h = sanitize_name(header)
    d = sanitize_name(data)
    if d:
        return f"{h}_{d}"
    return h


# ── Excel helpers ──────────────────────────────────────
def load_worksheet(excel_file, sheet_name):
    """Load and return a worksheet from an Excel file."""
    print(f"Reading '{excel_file}', sheet '{sheet_name}'...")
    wb = openpyxl.load_workbook(excel_file, data_only=True)
    ws = wb[sheet_name]
    print(f"Total rows: {ws.max_row}, Total cols: {ws.max_column}")
    return ws


def get_headers(ws):
    """Read headers from row 1 of the worksheet."""
    headers = {}
    for col_index in range(1, ws.max_column + 1):
        val = ws.cell(1, col_index).value
        if val is not None and str(val).strip():
            headers[col_index] = str(val).strip()
    return headers


def get_md_columns(headers, folder_col):
    """Determine which columns should generate .md files."""
    return [col for col in sorted(headers.keys()) if col > folder_col]


# ── Core actions ───────────────────────────────────────
def create_folder_for_row(ws, row, headers, folder_col, output_dir):
    """Create a subfolder for a single row. Returns (folder_path, success)."""
    folder_data = ws.cell(row, folder_col).value
    if folder_data is None or str(folder_data).strip() == '':
        return None, False

    folder_name = make_label(headers[folder_col], folder_data)
    folder_path = os.path.join(output_dir, folder_name)
    os.makedirs(folder_path, exist_ok=True)
    return folder_path, True


def create_md_files_for_row(ws, row, headers, md_cols, folder_path):
    """Create .md files inside a folder for a single row. Returns count of files created."""
    count = 0
    for col in md_cols:
        cell_data = ws.cell(row, col).value
        if cell_data is None or str(cell_data).strip() == '':
            continue

        file_name = sanitize_name(headers[col]) + '.md'
        file_path = os.path.join(folder_path, file_name)

        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(str(cell_data).strip())

        count += 1
    return count


def generate_all(excel_file, sheet_name, output_dir, folder_col):
    """Read Excel and generate the full folder + .md structure."""
    ws = load_worksheet(excel_file, sheet_name)
    headers = get_headers(ws)
    md_cols = get_md_columns(headers, folder_col)

    print(f"Headers found: {headers}")
    print(f"Folder column: {folder_col} ({headers.get(folder_col, 'N/A')})")
    print(f"MD file columns: {[(c, headers[c]) for c in md_cols]}")

    os.makedirs(output_dir, exist_ok=True)

    created_folders = 0
    created_files = 0
    skipped_rows = 0

    for row in range(2, ws.max_row + 1):
        folder_path, success = create_folder_for_row(ws, row, headers, folder_col, output_dir)

        if not success:
            skipped_rows += 1
            continue

        created_folders += 1
        created_files += create_md_files_for_row(ws, row, headers, md_cols, folder_path)

        if created_folders % 50 == 0:
            print(f"  Progress: {created_folders} folders created...")

    print(f"\n{'='*50}")
    print(f"Done!")
    print(f"  Folders created: {created_folders}")
    print(f"  Files created:   {created_files}")
    print(f"  Rows skipped:    {skipped_rows}")
    print(f"  Output dir:      {os.path.abspath(output_dir)}")


def delete_all(output_dir):
    """Delete the entire output directory after user confirmation."""
    abs_path = os.path.abspath(output_dir)

    if not os.path.exists(output_dir):
        print(f"Nothing to delete — '{abs_path}' does not exist.")
        return

    # Count what will be deleted
    total_files = sum(len(files) for _, _, files in os.walk(output_dir))
    total_dirs = sum(len(dirs) for _, dirs, _ in os.walk(output_dir))

    print(f"\n⚠️  WARNING: This will delete everything inside '{abs_path}'")
    print(f"   {total_dirs} folders, {total_files} files")

    confirm = input("Are you sure? (y/n): ").strip().lower()
    if confirm == 'y':
        shutil.rmtree(output_dir)
        print("✅ Deleted successfully!")
    else:
        print("❌ Cancelled.")


# ── Menu ───────────────────────────────────────────────
def show_menu():
    """Display the action menu and return user choice."""
    print("\n" + "=" * 50)
    print("  FOLDER GENERATOR FROM EXCEL")
    print("=" * 50)
    print("  1. Generate all folders & files")
    print("  2. Delete all (with confirmation)")
    print("  0. Exit")
    print("=" * 50)
    return input("Choose an option: ").strip()


def main():
    while True:
        choice = show_menu()

        if choice == '1':
            generate_all(EXCEL_FILE, SHEET_NAME, OUTPUT_DIR, FOLDER_COL)
        elif choice == '2':
            delete_all(OUTPUT_DIR)
        elif choice == '0':
            print("Bye!")
            break
        else:
            print("❌ Invalid option. Please try again.")


if __name__ == '__main__':
    main()
