import time
import subprocess
import sys
from pathlib import Path

def main():
    print("=" * 60)
    print("Colour Shortname Generator - Demo Runner")
    print("=" * 60)
    print()
    print("This is a batch processing tool that generates unique")
    print("3-4 letter shortnames for colours using Gemini AI.")
    print()
    print("To process Excel files:")
    print("  1. Place Excel files in the 'source' folder")
    print("  2. Run: python process_colours.py")
    print()
    print("Folder structure:")
    print("  source/ - Input Excel files")
    print("  output/ - Processed files with generated shortnames")
    print("  processed/ - Original files after processing")
    print()
    
    source_files = list(Path('source').glob('*.xlsx'))
    
    if source_files:
        print(f"✓ Found {len(source_files)} Excel file(s) in source folder:")
        for f in source_files:
            print(f"  - {f.name}")
        print()
        print("To process these files, run:")
        print("  python process_colours.py")
    else:
        print("⚠ No Excel files found in source folder.")
        print()
        print("Ready to process files when you add them to the source folder.")
    
    print()
    print("=" * 60)
    print("Demo runner will continue to monitor...")
    print("Press Ctrl+C in the console to stop.")
    print("=" * 60)
    
    while True:
        time.sleep(10)
        current_files = list(Path('source').glob('*.xlsx'))
        if len(current_files) != len(source_files):
            source_files = current_files
            if current_files:
                print(f"\n⚠ {len(current_files)} file(s) ready for processing")
                print("Run: python process_colours.py")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\nDemo runner stopped.")
        sys.exit(0)
