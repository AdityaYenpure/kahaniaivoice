import pandas as pd
import os
from pathlib import Path

def update_excel_only():
    """
    Update only the Excel file to reflect the new hyphenated filenames.
    This script doesn't rename files, it only updates the Excel references.
    """
    
    excel_file = "New Microsoft Excel Worksheet.xlsx"
    audio_dir = Path("audio")
    
    if not os.path.exists(excel_file):
        print(f"Error: Excel file '{excel_file}' not found!")
        return
    
    if not audio_dir.exists():
        print(f"Error: Audio directory '{audio_dir}' not found!")
        return
    
    try:
        # Read the Excel file
        print("Reading Excel file...")
        df = pd.read_excel(excel_file)
        
        print(f"Excel file loaded: {len(df)} rows, columns: {list(df.columns)}")
        
        # Get current audio files to create mapping
        current_files = list(audio_dir.glob("*.wav"))
        print(f"Found {len(current_files)} audio files in directory")
        
        # Use manual mapping since the automatic mapping didn't work properly
        print("Using manual mapping for better accuracy...")
        
        # Create manual mapping based on the exact patterns I see in your Excel file
        manual_mapping = {
            # Foundations series
            "Laal Mahal - foundations & early history-trimmed (2).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(2).wav",
            "Laal Mahal - foundations & early history-trimmed (3).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(3).wav",
            "Laal Mahal - foundations & early history-trimmed (4).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(4).wav",
            "Laal Mahal - foundations & early history-trimmed (5).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(5).wav",
            "Laal Mahal - foundations & early history-trimmed (6).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(6).wav",
            "Laal Mahal - foundations & early history-trimmed (7).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(7).wav",
            "Laal Mahal - foundations & early history-trimmed (8).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(8).wav",
            "Laal Mahal - foundations & early history-trimmed (9).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(9).wav",
            "Laal Mahal - foundations & early history-trimmed (10).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(10).wav",
            "Laal Mahal - foundations & early history-trimmed (11).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(11).wav",
            "Laal Mahal - foundations & early history-trimmed (12).wav": "Laal-Mahal---foundations-&-early-history-trimmed-(12).wav",
            
            # Reconstruction series
            "Laal Mahal - Reconstruction & Museum Conversion -trimmed (1).wav": "Laal-Mahal---Reconstruction-&-Museum-Conversion--trimmed-(1).wav",
            "Laal Mahal - Reconstruction & Museum Conversion -trimmed (2).wav": "Laal-Mahal---Reconstruction-&-Museum-Conversion--trimmed-(2).wav",
            "Laal Mahal - Reconstruction & Museum Conversion -trimmed (3).wav": "Laal-Mahal---Reconstruction-&-Museum-Conversion--trimmed-(3).wav",
            "Laal Mahal - Reconstruction & Museum Conversion -trimmed (4).wav": "Laal-Mahal---Reconstruction-&-Museum-Conversion--trimmed-(4).wav",
            "Laal Mahal - Reconstruction & Museum Conversion -trimmed (5).wav": "Laal-Mahal---Reconstruction-&-Museum-Conversion--trimmed-(5).wav",
            "Laal Mahal - Reconstruction & Museum Conversion -trimmed (6).wav": "Laal-Mahal---Reconstruction-&-Museum-Conversion--trimmed-(6).wav",
            "Laal Mahal - Reconstruction & Museum Conversion -trimmed (7).wav": "Laal-Mahal---Reconstruction-&-Museum-Conversion--trimmed-(7).wav",
            
            # Architecture part 1 series (note the different pattern: "Laal Mahal-" instead of "Laal Mahal -")
            "Laal Mahal- architecture part 1-trimmed (1).wav": "Laal-Mahal--architecture-part-1-trimmed-(1).wav",
            "Laal Mahal- architecture part 1-trimmed (2).wav": "Laal-Mahal--architecture-part-1-trimmed-(2).wav",
            "Laal Mahal- architecture part 1-trimmed (3).wav": "Laal-Mahal--architecture-part-1-trimmed-(3).wav",
            "Laal Mahal- architecture part 1-trimmed (4).wav": "Laal-Mahal--architecture-part-1-trimmed-(4).wav",
            "Laal Mahal- architecture part 1-trimmed (5).wav": "Laal-Mahal--architecture-part-1-trimmed-(5).wav",
            "Laal Mahal- architecture part 1-trimmed (6).wav": "Laal-Mahal--architecture-part-1-trimmed-(6).wav",
            
            # Architecture part 2 series
            "Laal Mahal - architecture part 2-trimmed (1).wav": "Laal-Mahal---architecture-part-2-trimmed-(1).wav",
            "Laal Mahal - architecture part 2-trimmed (2).wav": "Laal-Mahal---architecture-part-2-trimmed-(2).wav",
            "Laal Mahal - architecture part 2-trimmed (3).wav": "Laal-Mahal---architecture-part-2-trimmed-(3).wav",
            
            # Heroic encounter series
            "Laal Mahal - heroic encounter -trimmed (1).wav": "Laal-Mahal---heroic-encounter--trimmed-(1).wav",
            "Laal Mahal - heroic encounter -trimmed (2).wav": "Laal-Mahal---heroic-encounter--trimmed-(2).wav",
            "Laal Mahal - heroic encounter -trimmed (3).wav": "Laal-Mahal---heroic-encounter--trimmed-(3).wav",
            "Laal Mahal - heroic encounter -trimmed (4).wav": "Laal-Mahal---heroic-encounter--trimmed-(4).wav",
            "Laal Mahal - heroic encounter -trimmed (5).wav": "Laal-Mahal---heroic-encounter--trimmed-(5).wav",
            "Laal Mahal - heroic encounter -trimmed (6).wav": "Laal-Mahal---heroic-encounter--trimmed-(6).wav",
            
            # Cultural traditions series
            "Laal Mahal - cultural traditions -trimmed (1).wav": "Laal-Mahal---cultural-traditions--trimmed-(1).wav",
            "Laal Mahal - cultural traditions -trimmed (2).wav": "Laal-Mahal---cultural-traditions--trimmed-(2).wav",
            "Laal Mahal - cultural traditions -trimmed (3).wav": "Laal-Mahal---cultural-traditions--trimmed-(3).wav",
            "Laal Mahal - cultural traditions -trimmed (4).wav": "Laal-Mahal---cultural-traditions--trimmed-(4).wav",
            "Laal Mahal - cultural traditions -trimmed (5).wav": "Laal-Mahal---cultural-traditions--trimmed-(5).wav",
            "Laal Mahal - cultural traditions -trimmed (6).wav": "Laal-Mahal---cultural-traditions--trimmed-(6).wav",
            "Laal Mahal - cultural traditions -trimmed (7).wav": "Laal-Mahal---cultural-traditions--trimmed-(7).wav",
            
            # Exhibits series
            "Laal Mahal - exhibits, displays, garden-trimmed (1).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(1).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (2).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(2).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (3).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(3).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (4).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(4).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (5).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(5).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (6).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(6).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (7).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(7).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (8).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(8).wav",
            "Laal Mahal - exhibits, displays, garden-trimmed (9).wav": "Laal-Mahal---exhibits,-displays,-garden-trimmed-(9).wav",
            
            # Spirit and significance series
            "Laal Mahal - spirit and significance -trimmed (1).wav": "Laal-Mahal---spirit-and-significance--trimmed-(1).wav",
            "Laal Mahal - spirit and significance -trimmed (3).wav": "Laal-Mahal---spirit-and-significance--trimmed-(3).wav",
            "Laal Mahal - spirit and significance -trimmed (4).wav": "Laal-Mahal---spirit-and-significance--trimmed-(4).wav",
            "Laal Mahal - spirit and significance -trimmed (5).wav": "Laal-Mahal---spirit-and-significance--trimmed-(5).wav",
            
            # Regional identity series
            "Laal Mahal role in Maharashtra regional Identity -trimmed (1).wav": "Laal-Mahal-role-in-Maharashtra-regional-Identity--trimmed-(1).wav",
            "Laal Mahal role in Maharashtra regional Identity -trimmed (2).wav": "Laal-Mahal-role-in-Maharashtra-regional-Identity--trimmed-(2).wav",
            "Laal Mahal role in Maharashtra regional Identity -trimmed (3).wav": "Laal-Mahal-role-in-Maharashtra-regional-Identity--trimmed-(3).wav",
            "Laal Mahal role in Maharashtra regional Identity -trimmed (4).wav": "Laal-Mahal-role-in-Maharashtra-regional-Identity--trimmed-(4).wav",
            
            # Controversies series (note the different pattern: "Laal Mahal-" instead of "Laal Mahal -")
            "Laal Mahal-Controversies -trimmed (1).wav": "Laal-Mahal-Controversies--trimmed-(1).wav",
            "Laal Mahal-Controversies -trimmed (2).wav": "Laal-Mahal-Controversies--trimmed-(2).wav",
            "Laal Mahal-Controversies -trimmed (3).wav": "Laal-Mahal-Controversies--trimmed-(3).wav",
            
            # Visitor information series
            "Laal Mahal - visitor information -trimmed (1).wav": "Laal-Mahal---visitor-information--trimmed-(1).wav",
            "Laal Mahal - visitor information -trimmed (2).wav": "Laal-Mahal---visitor-information--trimmed-(2).wav",
            "Laal Mahal - visitor information -trimmed (3).wav": "Laal-Mahal---visitor-information--trimmed-(3).wav",
            "Laal Mahal - visitor information -trimmed (4).wav": "Laal-Mahal---visitor-information--trimmed-(4).wav",
            "Laal Mahal - visitor information -trimmed (5).wav": "Laal-Mahal---visitor-information--trimmed-(5).wav",
            "Laal Mahal - visitor information -trimmed (6).wav": "Laal-Mahal---visitor-information--trimmed-(6).wav",
            "Laal Mahal - visitor information -trimmed (7).wav": "Laal-Mahal---visitor-information--trimmed-(7).wav",
        }
        
        rename_mapping = manual_mapping
        
        print(f"\nFound {len(rename_mapping)} filename mappings to update")
        
        # Update the Excel file
        print("\nUpdating Excel file...")
        updated_count = 0
        
        # Update the Audio column
        if 'Audio' in df.columns:
            for old_name, new_name in rename_mapping.items():
                # Create the full path patterns
                old_path = f"audio\\{old_name}"
                new_path = f"audio\\{new_name}"
                
                # Update entries that contain the old path
                mask = df['Audio'].astype(str).str.contains(old_path, na=False, regex=False)
                if mask.any():
                    df.loc[mask, 'Audio'] = df.loc[mask, 'Audio'].astype(str).str.replace(old_path, new_path, regex=False)
                    updated_count += mask.sum()
                    print(f"Updated {mask.sum()} entries: '{old_path}' -> '{new_path}'")
        
        print(f"\nTotal entries updated: {updated_count}")
        
        # Save the updated Excel file
        df.to_excel(excel_file, index=False)
        print(f"✓ Excel file '{excel_file}' updated successfully!")
        
    except Exception as e:
        print(f"Error updating Excel file: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    print("Excel Update Script")
    print("=" * 40)
    print("This script will update the Excel file to use the new hyphenated filenames.")
    print("The audio files themselves are already renamed.")
    print()
    
    response = input("Continue with updating the Excel file? (y/N): ")
    if response.lower() in ['y', 'yes']:
        update_excel_only()
    else:
        print("Operation cancelled.")
