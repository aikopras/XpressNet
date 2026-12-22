#!/bin/sh
# XpressNet Qt examples: build all examples for macOS (December 2026)
# Start in Terminal: ./build-macos.sh (or: sh build-macos.sh). See Examples-macOS.md.
# Builds the library and the six examples (Release, for Apple silicon and Intel), and makes for every example a zip
# file with the program and the Qt frameworks in ../../compiled/macOS-Qt. The directories build and deploy are first
# removed.
# Requires Xcode and Qt 6 for macOS (with Qt Serial Port and CMake).

set -e

# ---- Settings: adapt these two lines to the installed Qt version ---------------------------------------------------
# MACOS_MIN is the oldest macOS version that this Qt version supports: Qt 6.12: 14.4
QTDIR="$HOME/Qt/6.12.1/macos"
MACOS_MIN="14.4"
# --------------------------------------------------------------------------------------------------------------------

CMAKE="$HOME/Qt/Tools/CMake/CMake.app/Contents/bin/cmake"
ZIPDIR="../../compiled/macOS-Qt"

cd "$(dirname "$0")"

# The library source must be found relative to this directory (the complete repository must be unzipped)
if [ ! -f ../../../Library/src/Qt/XpressNetQt/CMakeLists.txt ]; then
  echo "ERROR: ../../../Library/src/Qt/XpressNetQt not found."
  echo "Unzip the complete repository and start this file in its directory Examples/src/Qt."
  exit 1
fi
if [ ! -x "$QTDIR/bin/macdeployqt" ]; then
  echo "ERROR: $QTDIR/bin/macdeployqt not found."
  echo "Install Qt for macOS, or change QTDIR at the top of this file."
  exit 1
fi
if [ ! -x "$CMAKE" ]; then
  echo "ERROR: $CMAKE not found."
  echo "Add CMake (Build Tools) with ~/Qt/MaintenanceTool.app."
  exit 1
fi
if ! xcrun --find clang > /dev/null 2>&1; then
  echo "ERROR: the compiler of Xcode is not found. Install Xcode and start it once."
  exit 1
fi

# Build the library and all examples
rm -rf build deploy
"$CMAKE" -S . -B build -DCMAKE_BUILD_TYPE=Release -DCMAKE_PREFIX_PATH="$QTDIR" \
         -DCMAKE_OSX_DEPLOYMENT_TARGET="$MACOS_MIN" "-DCMAKE_OSX_ARCHITECTURES=arm64;x86_64"
"$CMAKE" --build build --parallel 8

# For every example: copy the program to deploy and add the Qt frameworks. After that it must be signed again (ad
# hoc). Attributes that macOS or iCloud added to the files are first removed, since codesign refuses these.
# ditto makes the zip file, and keeps the symbolic links of the Qt frameworks
mkdir -p deploy "$ZIPDIR"
for example in "XpressNet Basic Test" "XpressNet Test" "Z21 Basic Test" "XpressNet Multiple Instances" \
               "RS-Bus Monitor" "RS-Bus Decoder Scanner"; do
  echo "==== $example"
  cp -R "build/$example/$example.app" deploy/
  "$QTDIR/bin/macdeployqt" "deploy/$example.app"
  xattr -cr "deploy/$example.app"
  codesign --force --deep --sign - "deploy/$example.app"
  codesign --verify --deep --strict "deploy/$example.app"
  rm -f "$ZIPDIR/$example.zip"
  ditto -c -k --keepParent "deploy/$example.app" "$ZIPDIR/$example.zip"
done

echo
echo "Ready. The zip files are in Examples/compiled/macOS-Qt, the programs in deploy."
