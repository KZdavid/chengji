#!/bin/bash
set -e
uv run pyinstaller --onefile --name "成绩录入" --add-data "templates:templates" --console app.py
mkdir -p "dist/成绩录入-mac/data"
cp "dist/成绩录入" "dist/成绩录入-mac/"
echo "Done: dist/成绩录入-mac/"
