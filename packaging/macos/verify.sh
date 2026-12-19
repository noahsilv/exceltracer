#!/bin/bash
# Inspect the delivery artifact without installing it or exercising real trust.
set -euo pipefail
cd "$(dirname "$0")/../.."
version=$(node -p 'require("./package.json").version')
product="Formula-Trace-$version-macos-universal-unsigned.pkg"
release=false
browser=false
stress=false
for flag in "$@"; do
  case "$flag" in
    --release) release=true; product="Formula-Trace-$version.pkg" ;;
    --browser) browser=true ;;
    --stress) stress=true ;;
    *) echo 'Usage: npm run test:pkg -- [--release] [--browser] [--stress]' >&2; exit 2 ;;
  esac
done
pkg="$PWD/dist/$product"
scratch=$(mktemp -d "${TMPDIR:-/tmp}/formula-trace-check.XXXXXX")
trap 'rm -rf "$scratch"' EXIT
(cd dist && shasum --check "$product.sha256")
if $release; then
  pkgutil --check-signature "$pkg" > "$scratch/signature"
  grep -Fq 'Developer ID Installer:' "$scratch/signature"
  xcrun stapler validate "$pkg"
  spctl --assess --type install --verbose=4 "$pkg"
else
  archive="$PWD/dist/Formula-Trace-$version-mac-share.zip"
  /usr/bin/unzip -tqq "$archive"
  printf '%s\n' 'Start Here.txt' "$product" "$product.sha256" > "$scratch/expected"
  /usr/bin/unzip -Z1 "$archive" | cmp "$scratch/expected" -
  sed "s/@VERSION@/$version/g" packaging/macos/StartHere.txt > "$scratch/guide"
  /usr/bin/unzip -p "$archive" 'Start Here.txt' | cmp "$scratch/guide" -
  /usr/bin/unzip -p "$archive" "$product" | cmp "$pkg" -
  /usr/bin/unzip -p "$archive" "$product.sha256" | cmp "$pkg.sha256" -
  echo "Verified the sharing ZIP, setup guide and package checksum."
fi
grep -Fq "Formula Trace $version<" public/index.html
grep -Fq "Formula Trace $version<" public/help.html
echo "Verified the pane version."
installer -dominfo -pkg "$pkg" > "$scratch/domains"
cat "$scratch/domains"
[[ "$(tr -d '[:space:]' < "$scratch/domains")" == CurrentUserHomeDirectory ]]
installer -showChoicesXML -pkg "$pkg" -target CurrentUserHomeDirectory > "$scratch/choices.plist"
plutil -lint "$scratch/choices.plist"
pkgutil --expand-full "$pkg" "$scratch/expanded"
distribution="$scratch/expanded/Distribution"
component="$scratch/expanded/FormulaTrace.pkg"
payload="$component/Payload"
app="$payload/Formula Trace.app"
contents="$app/Contents"
[[ -d "$app" && ! -L "$app" ]]
[[ "$(ls -A "$payload")" == 'Formula Trace.app' ]]
[[ "$(find "$scratch/expanded" -name PackageInfo | wc -l | tr -d ' ')" == 1 ]]
[[ ! -e "$component/Scripts" ]]
cmp packaging/macos/Finish.txt "$scratch/expanded/Resources/Finish.txt"
if $release; then
  cmp packaging/macos/Welcome.signed.txt "$scratch/expanded/Resources/Welcome.txt"
  spctl --assess --type execute --verbose=4 "$app"
  for item in "$app" "$contents/Helpers/node"; do
    codesign -dv --verbose=4 "$item" 2> "$scratch/details"
    grep -Fq 'Authority=Developer ID Application:' "$scratch/details"
    grep -Fq 'flags=0x10000(runtime)' "$scratch/details"
    grep -q '^Timestamp=' "$scratch/details"
    team=$(sed -n 's/^TeamIdentifier=//p' "$scratch/details")
    [[ "$team" =~ ^[A-Z0-9]{10}$ ]]
    grep -F 'Developer ID Installer:' "$scratch/signature" | grep -Fq "($team)"
  done
else
  cmp packaging/macos/Welcome.txt "$scratch/expanded/Resources/Welcome.txt"
fi
grep -q 'install-location="/Applications"' "$component/PackageInfo"
grep -q 'enable_currentUserHome="true"' "$distribution"
grep -q 'enable_localSystem="false"' "$distribution"
grep -q 'enable_anywhere="false"' "$distribution"
grep -q 'min="14.0"' "$distribution"
[[ "$(plutil -extract CFBundleVersion raw "$contents/Info.plist")" == "$version" ]]
[[ "$(plutil -extract CFBundleIdentifier raw "$contents/Info.plist")" == io.github.noahsilv.formulatrace ]]
[[ "$(plutil -extract LSUIElement raw "$contents/Info.plist")" == true ]]
swiftc -O -D FORMULA_TRACE_APP scripts/trace-overlay.swift packaging/macos/LocalCellPreview.swift \
  tests/GridWorkload.swift -o "$scratch/GridWorkload"
"$scratch/GridWorkload"
swiftc -D FORMULA_TRACE_APP -D PANEL_TEST scripts/trace-overlay.swift \
  packaging/macos/{LocalHelper,Launcher,LocalCellPreview,FloatingExplorer,TraceToolbar,MenuBarIcon}.swift \
  tests/MenuBarIconCheck.swift -o "$scratch/PanelCheck"
TRACE_TEST_ICON="$contents/Resources/FormulaTrace.icns" "$scratch/PanelCheck"
codesign --verify --deep --strict --verbose=2 "$app"
codesign --verify --strict "$contents/Helpers/node"
[[ ! -e "$contents/Helpers/TraceOverlay" ]]
for binary in MacOS/FormulaTrace Helpers/node; do
  for arch in arm64 x86_64; do lipo "$contents/$binary" -verify_arch "$arch"; done
done
# A source test alone cannot prove the distributed binary has the native
# glass implementation. Check both slices of releases built using SDK 26+.
sdk=$(xcrun --sdk macosx --show-sdk-version)
if (( ${sdk%%.*} >= 26 )); then
  for arch in arm64 x86_64; do
    xcrun nm -u -arch "$arch" "$contents/MacOS/FormulaTrace" > "$scratch/$arch-imports"
    grep -Fq '_OBJC_CLASS_$_NSGlassEffectView' "$scratch/$arch-imports"
    grep -Fq '_OBJC_CLASS_$_NSToolbar' "$scratch/$arch-imports"
    grep -Fq '_OBJC_CLASS_$_NSPopUpButton' "$scratch/$arch-imports"
  done
  echo "Verified AppKit Liquid Glass, toolbar and picker imports on Apple silicon and Intel."
fi
if $stress; then
  "$contents/Helpers/node" --max-old-space-size=192 --expose-gc tests/packaged-mac.mjs "$app" --stress
else
  "$contents/Helpers/node" tests/packaged-mac.mjs "$app"
fi
if $browser; then
  echo "Testing the extracted add-in in headless WebKit after a quiet restart."
  "$contents/Helpers/node" tests/browser/trace.mjs --packaged "$contents/Resources"
fi
echo "Checked $product (current account only, no install scripts)."
