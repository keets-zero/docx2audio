# build.ps1 - bygg docx2audio.exe utan att lamna byggfiler efter sig.
# Kor fran projektmappen:  powershell -ExecutionPolicy Bypass -File .\build.ps1
# Resultat: docx2audio.exe direkt har i mappen. Inget dist/, build/ eller .spec.

$work = Join-Path $env:TEMP "docx2audio-build"

python -m PyInstaller --onefile --noconsole --name docx2audio `
    --icon docx2audio.ico `
    --add-data "docx2audio.ico;." `
    --collect-all edge_tts `
    --collect-data certifi `
    --distpath . `
    --workpath $work `
    gui.py

Remove-Item docx2audio.spec -Force -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force $work -ErrorAction SilentlyContinue

if (Test-Path .\docx2audio.exe) {
    Write-Host "`nKLART: docx2audio.exe ligger i projektmappen." -ForegroundColor Green
} else {
    Write-Host "`nBygget misslyckades - se felmeddelandena ovan." -ForegroundColor Yellow
}
