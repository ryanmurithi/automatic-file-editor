from docx import Document
from docx.shared import Pt, RGBColor
import os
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

def change_docx_title_last_words(input_docx, output_docx):
    """
    Change the last two words to 'A+ Success Guaranteed'
    """
    try:
        doc = Document(input_docx)
    except Exception as e:
        print(f"  ❌ Cannot open file: {e}")
        return False, None, None
    
    modified = False
    original_title = ""
    new_title = ""
    new_last_two_words = "Success Guaranteed"
    add_a_plus = True  # Always add A+
    
    if len(doc.paragraphs) > 0:
        para = doc.paragraphs[0]
        original_title = para.text
        
        if original_title.strip():
            words = original_title.strip().split()
            
            if len(words) >= 2:
                before_last_two = " ".join(words[:-2])
                
                # Always add A+
                final_last_two = f"A+ {new_last_two_words}"
                
                if before_last_two:
                    new_title = before_last_two + " " + final_last_two
                else:
                    new_title = final_last_two
                
                para.clear()
                run = para.add_run(new_title)
                run.font.name = 'Times New Roman'
                run.font.color.rgb = RGBColor(255, 0, 0)
                run.font.underline = True
                run.font.size = Pt(36)
                
                modified = True
            else:
                print(f"  ⚠ First paragraph has fewer than 2 words")
                return False, original_title, new_title
        else:
            print(f"  ⚠ First paragraph is empty")
            return False, original_title, new_title
    else:
        print(f"  ⚠ No paragraphs found")
        return False, original_title, new_title
    
    if modified:
        try:
            doc.save(output_docx)
            return True, original_title, new_title
        except Exception as e:
            print(f"  ❌ Error saving: {e}")
            return False, original_title, new_title
    
    return False, original_title, new_title

def process_folder(folder_path, overwrite_original=False, sort_by="modified", sort_order="oldest"):
    """
    Process all DOCX files in a folder
    Changes last two words to: A+ Success Guaranteed
    """
    folder_path = Path(folder_path)
    
    if not folder_path.exists():
        print(f"❌ Folder not found: {folder_path}")
        return
    
    print("=" * 70)
    print("📝 DOCX TITLE EDITOR - A+ SUCCESS GUARANTEED")
    print("Changes last two words to: A+ Success Guaranteed")
    print("Formats: Times New Roman | Red | Underlined")
    print("📋 Copies each title to clipboard immediately")
    print("=" * 70)
    
    print(f"\n📁 Searching in: {folder_path}")
    
    # Get all DOCX files
    docx_files = list(folder_path.glob("*.docx"))
    
    if not docx_files:
        print(f"\n❌ No DOCX files found")
        return
    
    # Sort files by date modified
    if sort_by == "modified":
        docx_files_with_time = [(f, f.stat().st_mtime) for f in docx_files]
        docx_files_with_time.sort(key=lambda x: x[1], reverse=(sort_order == "newest"))
        docx_files = [f for f, _ in docx_files_with_time]
        
        if sort_order == "oldest":
            print(f"\n📅 Sorting: Oldest to Newest (by date modified)")
        else:
            print(f"\n📅 Sorting: Newest to Oldest (by date modified)")
    else:
        docx_files.sort()
        print(f"\n📅 Sorting: Alphabetical (A to Z)")
    
    print(f"\n📄 Found {len(docx_files)} DOCX file(s):")
    for i, docx in enumerate(docx_files, 1):
        mod_time = time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(docx.stat().st_mtime))
        print(f"  {i}. {docx.name} (Modified: {mod_time})")
    
    # Setup folders
    backup_folder = None
    if not overwrite_original:
        backup_folder = folder_path / "original_backup"
        backup_folder.mkdir(exist_ok=True)
    
    print(f"\n🔧 Changing last two words to: A+ Success Guaranteed")
    print("🎨 Formatting: Times New Roman, Red color, Underlined")
    print("🚀 Auto-processing all files...")
    print("=" * 70)
    
    # Track statistics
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
            backup_file = backup_folder / docx_file.name if backup_folder else None
            if backup_file and not backup_file.exists():
                shutil.copy2(docx_file, backup_file)
            output_file = docx_file
        else:
            output_folder = folder_path / "modified_docx"
            output_folder.mkdir(exist_ok=True)
            output_file = output_folder / docx_file.name
        
        try:
            result, original_title, new_title = change_docx_title_last_words(
                docx_file, output_file
            )
            if result:
                successful += 1
                print(f"  ✅ Title changed successfully")
                print(f"     📜 Original: {original_title[:80]}{'...' if len(original_title) > 80 else ''}")
                print(f"     ✨ New:      {new_title[:80]}{'...' if len(new_title) > 80 else ''}")
                
                # Store for summary
                all_titles.append({
                    'file': docx_file.name,
                    'original': original_title,
                    'new': new_title,
                    'modified_time': time.strftime('%Y-%m-%d %H:%M:%S', time.localtime(docx_file.stat().st_mtime))
                })
                
                # Copy to clipboard immediately
                copied, method = copy_to_clipboard(new_title)
                if copied:
                    copied_success += 1
                    print(f"     📋 Copied to {method} ({copied_success}/{successful})")
                    print(f"        💡 You can paste it now with Ctrl+V")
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
    print("📊 FINAL SUMMARY - A+ SUCCESS GUARANTEED")
    print("=" * 70)
    print(f"\n📄 Total Documents Found: {len(docx_files)}")
    print(f"   ✅ Titles Changed: {successful}")
    print(f"   ⚠ Skipped (Invalid): {skipped}")
    print(f"   ❌ Failed: {failed}")
    print(f"\n📋 Clipboard Copy Results:")
    print(f"   ✅ Copied to Clipboard: {copied_success}")
    print(f"   ❌ Copy Failed: {copied_failed}")
    print(f"\n📝 New Last Two Words: A+ Success Guaranteed")
    print("=" * 70)
    
    # Save summary files
    if all_titles:
        # Summary file
        summary_file = folder_path / "title_changes_summary.txt"
        with open(summary_file, 'w', encoding='utf-8') as f:
            f.write("=" * 70 + "\n")
            f.write("TITLE CHANGES SUMMARY - A+ SUCCESS GUARANTEED\n")
            f.write(f"Generated: {time.strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write("=" * 70 + "\n\n")
            f.write(f"Total Documents Processed: {len(docx_files)}\n")
            f.write(f"Titles Changed Successfully: {successful}\n")
            f.write(f"New Last Two Words: A+ Success Guaranteed\n")
            f.write(f"Copied to Clipboard: {copied_success}\n")
            f.write("-" * 70 + "\n\n")
            
            for i, change in enumerate(all_titles, 1):
                f.write(f"{i}. File: {change['file']}\n")
                f.write(f"   New Title: {change['new']}\n")
                f.write(f"   Original: {change['original']}\n")
                f.write("-" * 70 + "\n\n")
            
            f.write("\n" + "=" * 70 + "\n")
            f.write("ALL NEW TITLES (In Order):\n")
            f.write("=" * 70 + "\n\n")
            for i, change in enumerate(all_titles, 1):
                f.write(f"{i}. {change['new']}\n")
        
        print(f"\n📄 Detailed summary saved to: {summary_file}")
        
        # Simple titles file
        titles_file = folder_path / "all_new_titles.txt"
        with open(titles_file, 'w', encoding='utf-8') as f:
            for change in all_titles:
                f.write(change['new'] + "\n")
        
        print(f"📄 All {successful} titles saved to: {titles_file}")
        
        # CSV file
        csv_file = folder_path / "titles_list.csv"
        with open(csv_file, 'w', encoding='utf-8') as f:
            f.write("Number,Filename,New_Title\n")
            for i, change in enumerate(all_titles, 1):
                f.write(f"{i},{change['file']},{change['new']}\n")
        
        print(f"📄 CSV file saved to: {csv_file}")
    
    # Success message
    print("\n" + "🎉" * 35)
    if successful == len(docx_files):
        print("   ✅ ALL DOCUMENTS PROCESSED SUCCESSFULLY!")
    else:
        print(f"   ✅ {successful} out of {len(docx_files)} documents processed successfully")
    print(f"   📋 New Title Ending: A+ Success Guaranteed")
    print("🎉" * 35)
    
    if overwrite_original:
        print(f"\n📁 Original files backed up to: {backup_folder}")
    else:
        print(f"\n📁 Modified files saved to: {folder_path / 'modified_docx'}")

def main():
    # Folder path - only input needed
    print("\n📂 Enter folder path with DOCX files:")
    print("   (Example: C:\\Users\\YourName\\Downloads\\tasty)")
    folder_path = input("➡️  ").strip().strip('"').strip("'")
    
    if not os.path.exists(folder_path):
        print(f"\n❌ Folder not found: {folder_path}")
        return
    
    # Sort order (quick choice)
    print("\n" + "-" * 40)
    print("Sort files by:")
    print("  1) Oldest first (by date modified)")
    print("  2) Newest first (by date modified)")
    print("  3) Alphabetical (A to Z)")
    print("-" * 40)
    sort_choice = input("Enter 1, 2, or 3 (default 1): ").strip()
    
    if sort_choice == "2":
        sort_by = "modified"
        sort_order = "newest"
    elif sort_choice == "3":
        sort_by = "name"
        sort_order = "alphabetical"
    else:
        sort_by = "modified"
        sort_order = "oldest"
    
    # Save option
    print("\n" + "-" * 40)
    print("How to save modified files?")
    print("  1) Save to 'modified_docx' folder (originals kept)")
    print("  2) Overwrite originals (backup created)")
    print("-" * 40)
    s_choice = input("Enter 1 or 2 (default 1): ").strip()
    overwrite = (s_choice == "2")
    
    # Confirm and run
    print("\n" + "=" * 70)
    print("📋 READY TO PROCESS:")
    print(f"   Folder: {folder_path}")
    print(f"   New Last Two Words: A+ Success Guaranteed")
    print(f"   Format: Times New Roman, Red, Underlined")
    if sort_by == "modified":
        print(f"   Sort: {'Oldest to Newest' if sort_order == 'oldest' else 'Newest to Oldest'} (by date modified)")
    else:
        print(f"   Sort: Alphabetical")
    print("=" * 70)
    
    confirm = input("\n✅ Continue? (y/n): ").strip().lower()
    
    if confirm == 'y':
        process_folder(folder_path, overwrite, sort_by, sort_order)
    else:
        print("❌ Cancelled.")

if __name__ == "__main__":
    main()