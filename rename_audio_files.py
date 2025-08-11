import os
import pandas as pd
from pathlib import Path
import shutil

def rename_audio_files():
    """
    Rename all audio files in the audio directory by replacing spaces with hyphens.
    Also update the Excel sheet to reflect the new filenames.
    """
    
    # Define paths
    audio_dir = Path("audio")
    excel_file = "New Microsoft Excel Worksheet.xlsx"
    
    # Check if audio directory exists
    if not audio_dir.exists():
        print(f"Error: Audio directory '{audio_dir}' not found!")
        return
    
    # Check if Excel file exists
    if not os.path.exists(excel_file):
        print(f"Error: Excel file '{excel_file}' not found!")
        return
    
    # Get all audio files
    audio_files = list(audio_dir.glob("*.wav"))
    
    if not audio_files:
        print("No audio files found in the audio directory.")
        return
    
    print(f"Found {len(audio_files)} audio files to rename.")
    
    # Dictionary to store old_name -> new_name mapping
    rename_mapping = {}
    
    # First pass: create new names and check for conflicts
    for audio_file in audio_files:
        old_name = audio_file.name
        # Replace spaces with hyphens
        new_name = old_name.replace(" ", "-")
        
        # If the name changed, store the mapping
        if old_name != new_name:
            rename_mapping[old_name] = new_name
            print(f"Will rename: '{old_name}' -> '{new_name}'")
    
    if not rename_mapping:
        print("No files need renaming.")
        return
    
    # Second pass: perform the actual renaming
    print("\nStarting file renaming process...")
    for old_name, new_name in rename_mapping.items():
        old_path = audio_dir / old_name
        new_path = audio_dir / new_name
        
        try:
            # Check if target file already exists
            if new_path.exists():
                print(f"Warning: Target file '{new_name}' already exists. Skipping '{old_name}'")
                continue
            
            # Rename the file
            old_path.rename(new_path)
            print(f"✓ Renamed: '{old_name}' -> '{new_name}'")
            
        except Exception as e:
            print(f"Error renaming '{old_name}': {e}")
    
    # Update Excel sheet
    print("\nUpdating Excel sheet...")
    try:
        # Read the Excel file
        df = pd.read_excel(excel_file)
        
        # Check if there are any columns that might contain filenames
        filename_columns = []
        for col in df.columns:
            if df[col].dtype == 'object':  # String columns
                # Check if any values contain the old filenames
                for old_name in rename_mapping.keys():
                    if df[col].astype(str).str.contains(old_name, na=False).any():
                        filename_columns.append(col)
                        break
        
        if filename_columns:
            print(f"Found potential filename columns: {filename_columns}")
            
            # Update each filename column
            for col in filename_columns:
                updated_count = 0
                for old_name, new_name in rename_mapping.items():
                    # Replace old filenames with new ones in the full path
                    # Handle both cases: just filename and full path with audio\ prefix
                    old_pattern = old_name
                    new_pattern = new_name
                    
                    # Also handle the case where the path includes audio\ prefix
                    old_path_pattern = f"audio\\{old_name}"
                    new_path_pattern = f"audio\\{new_name}"
                    
                    # Update entries that contain just the filename
                    mask1 = df[col].astype(str).str.contains(old_pattern, na=False, regex=False)
                    if mask1.any():
                        df.loc[mask1, col] = df.loc[mask1, col].astype(str).str.replace(old_pattern, new_pattern, regex=False)
                        updated_count += mask1.sum()
                    
                    # Update entries that contain the full path
                    mask2 = df[col].astype(str).str.contains(old_path_pattern, na=False, regex=False)
                    if mask2.any():
                        df.loc[mask2, col] = df.loc[mask2, col].astype(str).str.replace(old_path_pattern, new_path_pattern, regex=False)
                        updated_count += mask2.sum()
                
                if updated_count > 0:
                    print(f"Updated {updated_count} entries in column '{col}'")
        else:
            print("No filename columns found in the Excel sheet.")
        
        # Save the updated Excel file
        df.to_excel(excel_file, index=False)
        print(f"✓ Excel file '{excel_file}' updated successfully!")
        
    except Exception as e:
        print(f"Error updating Excel file: {e}")
    
    print("\nFile renaming process completed!")
    print(f"Total files renamed: {len(rename_mapping)}")

if __name__ == "__main__":
    print("Audio File Renaming Script")
    print("=" * 40)
    
    # Ask for confirmation
    response = input("This will rename all audio files by replacing spaces with hyphens. Continue? (y/N): ")
    
    if response.lower() in ['y', 'yes']:
        rename_audio_files()
    else:
        print("Operation cancelled.")
