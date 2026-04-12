from docx import Document
from docx.shared import Pt, RGBColor
import os
import re
from pathlib import Path
import zipfile
import shutil
import subprocess
import sys
import time

def copy_to_clipboard(text):
    """Copy text to clipboard using ClipClip (with fallback to standard clipboard)"""
    try:
        subprocess.run(['ClipClip', '-copy', text], check=True, capture_output=True)
        return True, "ClipClip"
    except (subprocess.CalledProcessError, FileNotFoundError):
        try:
            if sys.platform == 'win32':
                subprocess.run(['clip'], input=text.encode('utf-8'), check=True)
                return True, "Windows"
            elif sys.platform == 'darwin':
                subprocess.run(['pbcopy'], input=text.encode('utf-8'), check=True)
                return True, "Mac"
            else:
                subprocess.run(['xclip', '-selection', 'clipboard'], input=text.encode('utf-8'), check=True)
                return True, "Linux"
        except:
            return False, None

def is_valid_docx(file_path):
    """Check if file is a valid DOCX file"""
    try:
        with zipfile.ZipFile(file_path, 'r') as zip_ref:
            if 'word/document.xml' in zip_ref.namelist():
                return True
    except:
        return False
    return False

def strip_existing_suffix(title: str) -> str:
    suffix_patterns = [
        r'Graded\s+A\+\s*\|?\s*',
        r'Reliable\s+A\+\s*\|?\s*',
    ]
    cleaned = title.strip()
    for pattern in suffix_patterns:
        cleaned = re.sub(pattern, '', cleaned, flags=re.IGNORECASE).strip()
    return cleaned


def change_docx_title_last_words(input_docx, output_docx, title_ending):
    """
    Strip any existing grading/success suffix from the title,
    then append the specified title_ending in the correct format.
    """
    try:
        doc = Document(input_docx)
    except Exception as e:
        print(f"  ❌ Cannot open file: {e}")
        return False, None, None

    original_title = ""
    new_title = ""

    if not doc.paragraphs:
        print(f"  ⚠ No paragraphs found")
        return False, original_title, new_title

    para = doc.paragraphs[0]
    original_title = para.text

    if not original_title.strip():
        print(f"  ⚠ First paragraph is empty")
        return False, original_title, new_title

    # --- Step 1: Remove existing suffix phrases ---
    cleaned = strip_existing_suffix(original_title)

    # --- Step 2: Also remove any stray lone "A+" words left at the tail ---
    words = cleaned.split()
    simple_junk = {"success", "guaranteed", "succes", "guanteed", "guaranted"}
    while words and words[-1].lower().rstrip('|,;') in simple_junk:
        words.pop()
    # Remove any stray "A+" tokens anywhere in the remaining words
    words = [w for w in words if re.sub(r'[|,;]', '', w).upper() != "A+"]

    if not words:
        print(f"  ⚠ Title became empty after cleanup")
        return False, original_title, new_title

    # --- Step 3: Build new title ---
    new_title = " ".join(words) + f" {title_ending}"

    # --- Step 4: Write back with formatting ---
    para.clear()
    run = para.add_run(new_title)
    run.font.name = 'Times New Roman'
    run.font.color.rgb = RGBColor(255, 0, 0)
    run.font.underline = True
    run.font.size = Pt(36)

    try:
        doc.save(output_docx)
        return True, original_title, new_title
    except Exception as e:
        print(f"  ❌ Error saving: {e}")
        return False, original_title, new_title


def process_folder(folder_path, title_ending, overwrite_original=False, sort_by="modified", sort_order="oldest"):
    """
    Process all DOCX files in a folder.
    Strips any existing grade/success suffix and appends the user's chosen title ending.
    """
    folder_path = Path(folder_path)

    if not folder_path.exists():
        print(f"❌ Folder not found: {folder_path}")
        return

    print("=" * 70)
    print(f"📝 DOCX TITLE EDITOR - {title_ending.upper()}")
    print(f"Removes existing grade/success suffixes, then appends: {title_ending}")
    print("Formats: Times New Roman | Red | Underlined")
    print("📋 Copies each title to clipboard immediately")
    print("=" * 70)

    print(f"\n📁 Searching in: {folder_path}")

    docx_files = list(folder_path.glob("*.docx"))

    if not docx_files:
        print(f"\n❌ No DOCX files found")
        return

    # Sort files
    if sort_by == "modified":
        docx_files_with_time = [(f, f.stat().st_mtime) for f in docx_files]
        docx_files_with_time.sort(key=lambda x: x[1], reverse=(sort_order == "newest"))
        docx_files = [f for f, _ in docx_files_with_time]
        label = "Oldest to Newest" if sort_order == "oldest" else "Newest to Oldest"
        print(f"\n📅 Sorting: {label} (by date modified)")
    else:
        docx_files.sort()
        print(f"\n📅 Sorting: Alphabetical (A to Z)")

    print(f"\n📄 Found {len(docx_files)} DOCX file(s):")
    for i, docx in enumerate(docx_files, 1):
        mod_time = time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(docx.stat().st_mtime))
        print(f"  {i}. {docx.name} (Modified: {mod_time})")

    # Setup folders
    backup_folder = None
    if overwrite_original:
        backup_folder = folder_path / "original_backup"
        backup_folder.mkdir(exist_ok=True)

    print(f"\n🔧 New title ending: {title_ending}")
    print("🎨 Formatting: Times New Roman, Red color, Underlined")
    print("🚀 Auto-processing all files...")
    print("=" * 70)

    successful = 0
    skipped = 0
    failed = 0
    copied_success = 0
    copied_failed = 0
    all_titles = []

    for i, docx_file in enumerate(docx_files):
        print(f"\n📝 Processing ({i+1}/{len(docx_files)}): {docx_file.name}")

        if not is_valid_docx(docx_file):
            print(f"  ⚠ Skipped: File is not a valid DOCX")
            skipped += 1
            continue

        if overwrite_original:
            if backup_folder:
                backup_file = backup_folder / docx_file.name
                if not backup_file.exists():
                    shutil.copy2(docx_file, backup_file)
            output_file = docx_file
        else:
            output_folder = folder_path / "modified_docx"
            output_folder.mkdir(exist_ok=True)
            output_file = output_folder / docx_file.name

        try:
            result, original_title, new_title = change_docx_title_last_words(
                docx_file, output_file, title_ending
            )
            if result:
                successful += 1
                print(f"  ✅ Title changed successfully")
                print(f"     📜 Original: {original_title[:80]}{'...' if len(original_title) > 80 else ''}")
                print(f"     ✨ New:      {new_title[:80]}{'...' if len(new_title) > 80 else ''}")

                all_titles.append({
                    'file': docx_file.name,
                    'original': original_title,
                    'new': new_title,
                    'modified_time': time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(docx_file.stat().st_mtime))
                })

                copied, method = copy_to_clipboard(new_title)
                if copied:
                    copied_success += 1
                    print(f"     📋 Copied to {method} ({copied_success}/{successful})")
                    print(f"        💡 You can paste it now with Ctrl+V")
                    time.sleep(1.0)  # Give clipboard manager time to register
                else:
                    copied_failed += 1
                    print(f"     ⚠ Could not copy to clipboard")
            else:
                failed += 1
                print(f"  ❌ Failed to change title")

        except Exception as e:
            failed += 1
            print(f"  ❌ Error: {e}")

    # FINAL SUMMARY
    print("\n" + "=" * 70)
    print(f"📊 FINAL SUMMARY - {title_ending.upper()}")
    print("=" * 70)
    print(f"\n📄 Total Documents Found: {len(docx_files)}")
    print(f"   ✅ Titles Changed: {successful}")
    print(f"   ⚠ Skipped (Invalid): {skipped}")
    print(f"   ❌ Failed: {failed}")
    print(f"\n📋 Clipboard Copy Results:")
    print(f"   ✅ Copied to Clipboard: {copied_success}")
    print(f"   ❌ Copy Failed: {copied_failed}")
    print(f"\n📝 New Title Ending: {title_ending}")
    print("=" * 70)

    if all_titles:
        summary_file = folder_path / "title_changes_summary.txt"
        with open(summary_file, 'w', encoding='utf-8') as f:
            f.write("=" * 70 + "\n")
            f.write(f"TITLE CHANGES SUMMARY - {title_ending.upper()}\n")
            f.write(f"Generated: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write("=" * 70 + "\n\n")
            f.write(f"Total Documents Processed: {len(docx_files)}\n")
            f.write(f"Titles Changed Successfully: {successful}\n")
            f.write(f"New Title Ending: {title_ending}\n")
            f.write(f"Copied to Clipboard: {copied_success}\n")
            f.write("-" * 70 + "\n\n")
            for i, change in enumerate(all_titles, 1):
                f.write(f"{i}. File: {change['file']}\n")
                f.write(f"   New Title: {change['new']}\n")
                f.write(f"   Original:  {change['original']}\n")
                f.write("-" * 70 + "\n\n")
            f.write("\n" + "=" * 70 + "\n")
            f.write("ALL NEW TITLES (In Order):\n")
            f.write("=" * 70 + "\n\n")
            for i, change in enumerate(all_titles, 1):
                f.write(f"{i}. {change['new']}\n")

        print(f"\n📄 Detailed summary saved to: {summary_file}")

        titles_file = folder_path / "all_new_titles.txt"
        with open(titles_file, 'w', encoding='utf-8') as f:
            for change in all_titles:
                f.write(change['new'] + "\n")
        print(f"📄 All {successful} titles saved to: {titles_file}")

        csv_file = folder_path / "titles_list.csv"
        with open(csv_file, 'w', encoding='utf-8') as f:
            f.write("Number,Filename,New_Title\n")
            for i, change in enumerate(all_titles, 1):
                f.write(f"{i},{change['file']},{change['new']}\n")
        print(f"📄 CSV file saved to: {csv_file}")

    print("\n" + "🎉" * 35)
    if successful == len(docx_files):
        print("   ✅ ALL DOCUMENTS PROCESSED SUCCESSFULLY!")
    else:
        print(f"   ✅ {successful} out of {len(docx_files)} documents processed successfully")
    print(f"   📋 New Title Ending: {title_ending}")
    print("🎉" * 35)

    if overwrite_original:
        print(f"\n📁 Original files backed up to: {backup_folder}")
    else:
        print(f"\n📁 Modified files saved to: {folder_path / 'modified_docx'}")


def main():
    print("\n📂 Enter folder path with DOCX files:")
    print("   (Example: C:\\Users\\YourName\\Downloads\\tasty)")
    folder_path = input("➡️  ").strip().strip('"').strip("'")

    if not os.path.exists(folder_path):
        print(f"\n❌ Folder not found: {folder_path}")
        return

    print("\n" + "-" * 40)
    print("Sort files by:")
    print("  1) Oldest first (by date modified)")
    print("  2) Newest first (by date modified)")
    print("  3) Alphabetical (A to Z)")
    print("-" * 40)
    sort_choice = input("Enter 1, 2, or 3 (default 1): ").strip()

    if sort_choice == "2":
        sort_by, sort_order = "modified", "newest"
    elif sort_choice == "3":
        sort_by, sort_order = "name", "alphabetical"
    else:
        sort_by, sort_order = "modified", "oldest"

    print("\n" + "-" * 40)
    print("How to save modified files?")
    print("  1) Save to 'modified_docx' folder (originals kept)")
    print("  2) Overwrite originals (backup created)")
    print("-" * 40)
    s_choice = input("Enter 1 or 2 (default 1): ").strip()
    overwrite = (s_choice == "2")

    print("\n" + "-" * 40)
    print("What title ending do you want to append?")
    print("  (e.g., A+ Success Guaranteed, A+ Secured Pass)")
    print("-" * 40)
    title_ending = input("➡️  ").strip()
    if not title_ending:
        title_ending = "A+ Success Guaranteed"

    print("\n" + "=" * 70)
    print("📋 READY TO PROCESS:")
    print(f"   Folder: {folder_path}")
    print(f"   New Title Ending: {title_ending}")
    print(f"   Format: Times New Roman, Red, Underlined")
    if sort_by == "modified":
        print(f"   Sort: {'Oldest to Newest' if sort_order == 'oldest' else 'Newest to Oldest'} (by date modified)")
    else:
        print(f"   Sort: Alphabetical")
    print("=" * 70)

    confirm = input("\n✅ Continue? (y/n): ").strip().lower()
    if confirm == 'y':
        process_folder(folder_path, title_ending, overwrite, sort_by, sort_order)
    else:
        print("❌ Cancelled.")


if __name__ == "__main__":
    main()