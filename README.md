# Audio File Renaming Script

This script renames all audio files in the `audio/` directory by replacing spaces with hyphens and updates the Excel sheet accordingly.

## What it does:

1. **Renames audio files**: Replaces all spaces with hyphens in filenames
   - Example: `"Laal Mahal - architecture part 2-trimmed (1).wav"` becomes `"Laal-Mahal---architecture-part-2-trimmed-(1).wav"`

2. **Updates Excel sheet**: Automatically finds and updates any references to the old filenames in your Excel file

## Files included:

- `rename_audio_files.py` - Main Python script
- `requirements.txt` - Required Python packages
- `run_rename.bat` - Windows batch file (double-click to run)
- `run_rename.ps1` - PowerShell script
- `README.md` - This file

## How to use:

### Option 1: Double-click the batch file (Windows)
1. Simply double-click `run_rename.bat`
2. The script will install dependencies and run automatically

### Option 2: Run from command line
1. Open Command Prompt or PowerShell in this directory
2. Install dependencies: `pip install -r requirements.txt`
3. Run the script: `python rename_audio_files.py`

### Option 3: PowerShell
1. Right-click `run_rename.ps1` and select "Run with PowerShell"

## Safety features:

- **Preview mode**: Shows you what files will be renamed before making changes
- **Conflict detection**: Checks for filename conflicts before renaming
- **Confirmation prompt**: Asks for your approval before proceeding
- **Error handling**: Gracefully handles any issues during the process

## Requirements:

- Python 3.7 or higher
- Internet connection (for installing packages)

## Example output:

```
Audio File Renaming Script
========================================
This will rename all audio files by replacing spaces with hyphens. Continue? (y/N): y
Found 75 audio files to rename.
Will rename: 'Laal Mahal - architecture part 2-trimmed (1).wav' -> 'Laal-Mahal---architecture-part-2-trimmed-(1).wav'
Will rename: 'Laal Mahal - cultural traditions -trimmed (1).wav' -> 'Laal-Mahal---cultural-traditions--trimmed-(1).wav'
...

Starting file renaming process...
✓ Renamed: 'Laal Mahal - architecture part 2-trimmed (1).wav' -> 'Laal-Mahal---architecture-part-2-trimmed-(1).wav'
✓ Renamed: 'Laal Mahal - cultural traditions -trimmed (1).wav' -> 'Laal-Mahal---cultural-traditions--trimmed-(1).wav'
...

Updating Excel sheet...
Found potential filename columns: ['File Name', 'Audio File']
Updated 15 entries in column 'File Name'
Updated 8 entries in column 'Audio File'
✓ Excel file 'New Microsoft Excel Worksheet.xlsx' updated successfully!

File renaming process completed!
Total files renamed: 75
```

## Notes:

- The script will preserve the original file extension (.wav)
- It automatically detects which columns in your Excel file contain filenames
- All changes are made in-place (no backup is created automatically)
- If you want to test first, you can copy your files to a test directory

## Troubleshooting:

If you encounter any issues:
1. Make sure Python is installed and in your PATH
2. Check that you have write permissions in the directory
3. Ensure the Excel file is not open in another program
4. Try running the script from an administrator command prompt
