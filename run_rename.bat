@echo off
echo Installing required packages...
pip install -r requirements.txt

echo.
echo Running audio file renaming script...
python rename_audio_files.py

echo.
echo Press any key to exit...
pause >nul
