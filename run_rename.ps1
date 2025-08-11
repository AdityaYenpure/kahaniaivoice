Write-Host "Installing required packages..." -ForegroundColor Green
pip install -r requirements.txt

Write-Host "`nRunning audio file renaming script..." -ForegroundColor Green
python rename_audio_files.py

Write-Host "`nPress any key to exit..." -ForegroundColor Yellow
$null = $Host.UI.RawUI.ReadKey("NoEcho,IncludeKeyDown")
