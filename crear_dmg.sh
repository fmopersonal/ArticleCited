#!/bin/bash
# Genera ArticleCited.dmg. Ejecutar en un Mac:  bash crear_dmg.sh
set -e
cd "$(dirname "$0")"

python3 -m venv .venv-build
source .venv-build/bin/activate
python -m pip install --upgrade pip
python -m pip install requests pandas openpyxl tqdm langdetect python-docx pyinstaller
python -m PyInstaller --noconfirm --clean --onefile --console --name ArticleCited-bin \
    --collect-all langdetect --collect-all docx ArticleCited.py

# Aplicación que abre el programa en Terminal (tiene menús de texto)
rm -rf dmg ArticleCited.dmg
APP="dmg/ArticleCited.app/Contents"
mkdir -p "$APP/MacOS" "$APP/Resources"
cp dist/ArticleCited-bin "$APP/Resources/"

cat > "$APP/MacOS/ArticleCited" <<'LANZADOR'
#!/bin/bash
open -a Terminal "$(dirname "$0")/../Resources/ArticleCited-bin"
LANZADOR
chmod +x "$APP/MacOS/ArticleCited" "$APP/Resources/ArticleCited-bin"

cat > "$APP/Info.plist" <<'PLIST'
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>CFBundleName</key><string>ArticleCited</string>
  <key>CFBundleIdentifier</key><string>edu.ub.articlecited</string>
  <key>CFBundleExecutable</key><string>ArticleCited</string>
  <key>CFBundlePackageType</key><string>APPL</string>
  <key>CFBundleShortVersionString</key><string>3.3</string>
</dict></plist>
PLIST

codesign --force --deep --sign - dmg/ArticleCited.app
ln -s /Applications dmg/Applications
hdiutil create -volname ArticleCited -srcfolder dmg -ov -format UDZO ArticleCited.dmg
echo "Creado: ArticleCited.dmg"
