#!/bin/bash
set -e
cd "$(dirname "$0")"
APP="$HOME/Library/Application Support/PPTX Sayacı/PPTX Sayacı Mac"
mkdir -p "$(dirname "$APP")"
if ! xcode-select -p >/dev/null 2>&1; then
  osascript -e 'display dialog "Mac sürümünü derlemek için Xcode Command Line Tools gerekli. Terminalde xcode-select --install komutunu çalıştırıp kurulumu tamamla; sonra bu dosyayı yeniden aç." buttons {"Tamam"} default button "Tamam"'
  exit 1
fi
SOURCE=PPTX_Sayaci_Mac.swift
if [ ! -x "$APP" ] || ! cmp -s "$SOURCE" "$APP.source"; then
  BUILD="$(mktemp -d "$(dirname "$APP")/build.XXXXXX")"
  trap 'rm -rf "$BUILD"' EXIT
  cp "$SOURCE" "$BUILD/source.swift"
  if ! swiftc -O -framework AppKit -framework WebKit -framework Security "$BUILD/source.swift" -o "$BUILD/app"; then
    osascript -e 'display dialog "Uygulama derlenemedi. Kurulum kılavuzundaki adımları kontrol et." buttons {"Tamam"} default button "Tamam"'
    exit 1
  fi
  mv -f "$BUILD/app" "$APP"
  mv -f "$BUILD/source.swift" "$APP.source"
  rmdir "$BUILD"
  trap - EXIT
fi
UI_DIR="$(dirname "$APP")/Arayuz"
mkdir -p "$UI_DIR"
UI_TEMP="$(mktemp "$UI_DIR/.arayuz.XXXXXX")"
trap 'rm -f "$UI_TEMP"' EXIT
cp PPTX_Sayaci_UI.html "$UI_TEMP"
mv -f "$UI_TEMP" "$UI_DIR/PPTX_Sayaci_UI.html"
trap - EXIT
nohup "$APP" </dev/null >/dev/null 2>&1 &
