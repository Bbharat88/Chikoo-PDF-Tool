#!/bin/bash
# Chikoo PDF Tool v2.7.0 - macOS builder (Apple Silicon and Intel). Produces dist/Chikoo PDF Tool.app
set -e
cd "$(dirname "$0")"
echo "============================================"
echo "         Chikoo PDF Tool v2.7.0 Builder (macOS)"
echo "============================================"

PY=""
for c in python3.12 python3.11 /Library/Frameworks/Python.framework/Versions/3.12/bin/python3 /Library/Frameworks/Python.framework/Versions/3.11/bin/python3 python3; do
  if command -v "$c" >/dev/null 2>&1; then
    v=$("$c" -c 'import sys;print("%d.%d"%sys.version_info[:2])')
    if [ "$v" = "3.12" ] || [ "$v" = "3.11" ]; then PY="$c"; break; fi
  fi
done
if [ -z "$PY" ]; then
  echo "Python 3.11 or 3.12 (64-bit) is required. Install it from python.org or with: brew install python@3.12"
  exit 1
fi
echo "Using $($PY --version)  on  $(uname -m)"

[ -d .venv ] || "$PY" -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

python -m PyInstaller --noconfirm --clean --windowed --name "Chikoo PDF Tool" \
  --osx-bundle-identifier "com.mml3.chikoopdftool" \
  --collect-all rapidocr_onnxruntime --collect-all onnxruntime --collect-all pdf2docx --collect-all docx --collect-all pptx \
  --icon "assets/chikoo_icon.icns" --add-data "assets:assets" chikoo_pdf_tool.py

PLIST="dist/Chikoo PDF Tool.app/Contents/Info.plist"
/usr/libexec/PlistBuddy -c "Add :CFBundleDocumentTypes array" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :CFBundleDocumentTypes:0 dict" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :CFBundleDocumentTypes:0:CFBundleTypeName string PDF Document" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :CFBundleDocumentTypes:0:CFBundleTypeRole string Viewer" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :CFBundleDocumentTypes:0:LSItemContentTypes array" "$PLIST" 2>/dev/null || true
/usr/libexec/PlistBuddy -c "Add :CFBundleDocumentTypes:0:LSItemContentTypes:0 string com.adobe.pdf" "$PLIST" 2>/dev/null || true
codesign --force --deep --sign - "dist/Chikoo PDF Tool.app" 2>/dev/null || true

echo
echo "BUILD COMPLETE: dist/Chikoo PDF Tool.app"
