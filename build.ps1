uv run pyinstaller --onefile --name "成绩录入" --add-data "templates;templates" --console app.py
if ($LASTEXITCODE -ne 0) { Write-Error "Build failed"; exit 1 }
$out = "dist/成绩录入-windows"
New-Item -Force -ItemType Directory "$out/data" | Out-Null
Copy-Item "dist/成绩录入.exe" "$out/"
Write-Host "Done: $out/" -ForegroundColor Green
