#!/bin/bash
set -eu
cd "$(dirname "$0")/.."
python="${PYTHON:-python3}"
version=$("$python" -c 'import app;print(app.__version__)')
name=上海康肯营业管理系统
out="$PWD/releases/clients/$version"
mkdir -p "$out"
"$python" -m PyInstaller -y --windowed --onedir --target-arch arm64 --icon branding/app.icns --osx-bundle-identifier cn.kanken.sales --name "$name" --add-data "ui:ui" --add-data "assets:assets" --hidden-import webview.platforms.cocoa native_client.py
bundle="dist/$name.app"
plist="$bundle/Contents/Info.plist"
for key in CFBundleShortVersionString CFBundleVersion;do plutil -replace "$key" -string "$version" "$plist";done
codesign --force --deep --sign - "$bundle"
codesign --verify --deep --strict "$bundle"
ditto "$bundle" "$out/$name.app"
ditto -c -k --keepParent "$bundle" "$out/$name-macOS-arm64-$version.zip"
"$python" -c 'import tarfile,sys,updater,pathlib; b=pathlib.Path(sys.argv[1]); updater.validate_program_only(b); p=tarfile.open(sys.argv[2],"w:gz",dereference=False);p.add(b,arcname=b.name);p.close()' "$bundle" "$out/Kanken-arm64.tar.gz"
