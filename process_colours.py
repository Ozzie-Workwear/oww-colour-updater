import os
import sys
from pathlib import Path
import shutil
from openpyxl import load_workbook
import google.generativeai as genai
from datetime import datetime

def load_env():
    env_file = Path('.env')
    if env_file.exists():
        with open(env_file) as f:
            for line in f:
                line = line.strip()
                if line and not line.startswith('#') and '=' in line:
                    key, value = line.split('=', 1)
                    os.environ[key.strip()] = value.strip()

def setup_gemini():
    load_env()
    api_key = os.getenv('GEMINI_API_KEY')
    if not api_key:
        raise ValueError("GEMINI_API_KEY environment variable not set")
    genai.configure(api_key=api_key)
    return genai.GenerativeModel('gemini-2.5-flash')

def get_existing_shortnames(worksheet):
    existing_shortnames = set()
    
    headers = [cell.value for cell in worksheet[1]]
    try:
        shortname_col_idx = headers.index('short_name')
    except ValueError:
        print("Warning: 'short_name' column not found. Will create new shortnames.")
        return existing_shortnames
    
    for row in worksheet.iter_rows(min_row=2, values_only=True):
        if row[shortname_col_idx] and str(row[shortname_col_idx]).strip():
            existing_shortnames.add(str(row[shortname_col_idx]).strip().upper())
    
    return existing_shortnames

def generate_shortname(model, colour_name, existing_shortnames, max_retries=5):
    shortnames_list = ", ".join(sorted(existing_shortnames)) if existing_shortnames else "None"
    
    prompt = f"""Generate a unique 3 or 4 letter shortname in ALL CAPS for the color: "{colour_name}"

Requirements:
- Must be 3 or 4 letters long
- Must be ALL CAPS
- Must be derived from the color name
- Must NOT be any of these existing shortnames: {shortnames_list}
- Should be intuitive and recognizable

Respond with ONLY the shortname, nothing else."""

    for attempt in range(max_retries):
        try:
            response = model.generate_content(prompt)
            shortname = response.text.strip().upper()
            
            if len(shortname) >= 3 and len(shortname) <= 4 and shortname.isalpha():
                if shortname not in existing_shortnames:
                    return shortname
                else:
                    print(f"  Generated '{shortname}' is duplicate, retrying...")
            else:
                print(f"  Generated '{shortname}' is invalid format, retrying...")
        except Exception as e:
            print(f"  Error generating shortname (attempt {attempt + 1}/{max_retries}): {e}")
            if attempt < max_retries - 1:
                continue
    
    raise Exception(f"Failed to generate valid shortname for '{colour_name}' after {max_retries} attempts")

def process_excel_file(source_file):
    print(f"\n{'='*60}")
    print(f"Processing: {source_file}")
    print(f"{'='*60}\n")
    
    model = setup_gemini()
    print("✓ Gemini AI initialized")
    
    wb = load_workbook(source_file)
    ws = wb.active
    print(f"✓ Loaded workbook with {ws.max_row - 1} data rows")
    
    headers = [cell.value for cell in ws[1]]
    
    try:
        colour_name_col_idx = headers.index('name')
    except ValueError:
        raise ValueError("'name' column not found in Excel file")
    
    try:
        shortname_col_idx = headers.index('short_name')
    except ValueError:
        ws.insert_cols(1)
        ws['A1'] = 'short_name'
        shortname_col_idx = 0
        colour_name_col_idx += 1
        print("✓ Created new 'short_name' column")
    
    existing_shortnames = get_existing_shortnames(ws)
    print(f"✓ Found {len(existing_shortnames)} existing shortnames")
    
    print(f"\nGenerating shortnames...\n")
    
    updated_count = 0
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), start=2):
        colour_name = row[colour_name_col_idx].value
        
        if not colour_name or str(colour_name).strip() == "":
            print(f"Row {row_idx}: Skipping - no colour name")
            continue
        
        current_shortname = row[shortname_col_idx].value
        if current_shortname and str(current_shortname).strip():
            print(f"Row {row_idx}: '{colour_name}' already has shortname '{current_shortname}' - skipping")
            continue
        
        print(f"Row {row_idx}: Generating shortname for '{colour_name}'...", end=" ")
        
        try:
            new_shortname = generate_shortname(model, colour_name, existing_shortnames)
            ws.cell(row=row_idx, column=shortname_col_idx + 1, value=new_shortname)
            existing_shortnames.add(new_shortname)
            updated_count += 1
            print(f"✓ '{new_shortname}'")
        except Exception as e:
            print(f"✗ Error: {e}")
            ws.cell(row=row_idx, column=shortname_col_idx + 1, value="ERROR")
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    source_filename = Path(source_file).stem
    output_file = f"output/{source_filename}_processed_{timestamp}.xlsx"
    
    wb.save(output_file)
    print(f"\n✓ Saved output file: {output_file}")
    print(f"✓ Updated {updated_count} shortnames")
    
    processed_file = f"processed/{Path(source_file).name}"
    shutil.move(source_file, processed_file)
    print(f"✓ Moved source file to: {processed_file}")
    
    print(f"\n{'='*60}")
    print("Processing complete!")
    print(f"{'='*60}\n")
    
    return output_file

def main():
    source_folder = Path("source")
    
    if not source_folder.exists():
        print("Error: 'source' folder not found")
        sys.exit(1)
    
    excel_files = list(source_folder.glob("*.xlsx"))
    
    if not excel_files:
        print("No Excel files found in 'source' folder")
        sys.exit(1)
    
    for excel_file in excel_files:
        try:
            process_excel_file(str(excel_file))
        except Exception as e:
            print(f"\n✗ Error processing {excel_file}: {e}")
            import traceback
            traceback.print_exc()

if __name__ == "__main__":
    main()
