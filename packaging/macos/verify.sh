#!/bin/bash
# Inspect the delivery artifact without installing it or exercising real trust.
set -euo pipefail
cd "$(dirname "$0")/../.."
version=$(node -p 'require("./package.json").version')
product="Formula-Trace-$version-macos-universal-unsigned.pkg"
pkg="$PWD/dist/$product"
scratch=$(mktemp -d "${TMPDIR:-/tmp}/formula-trace-check.XXXXXX")
trap 'rm -rf "$scratch"' EXIT
(cd dist && shasum --check "$product.sha256")
archive="$PWD/dist/Formula-Trace-$version-mac-share.zip"
/usr/bin/unzip -tqq "$archive"
printf '%s\n' 'Start Here.txt' "$product" "$product.sha256" > "$scratch/expected"
/usr/bin/unzip -Z1 "$archive" | cmp "$scratch/expected" -
sed "s/@VERSION@/$version/g" packaging/macos/StartHere.txt > "$scratch/guide"
/usr/bin/unzip -p "$archive" 'Start Here.txt' | cmp "$scratch/guide" -
/usr/bin/unzip -p "$archive" "$product" | cmp "$pkg" -
/usr/bin/unzip -p "$archive" "$product.sha256" | cmp "$pkg.sha256" -
grep -Fq "Formula Trace $version<" public/index.html
grep -Fq "Formula Trace $version<" public/help.html
echo "Verified the sharing ZIP, setup guide, checksum and pane version."
installer -dominfo -pkg "$pkg" > "$scratch/domains"
cat "$scratch/domains"
grep -q 'CurrentUserHomeDirectory' "$scratch/domains"
if grep -Eq 'LocalSystem|AnyVolume' "$scratch/domains"; then exit 1; fi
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
grep -q 'install-location="/Applications"' "$component/PackageInfo"
grep -q 'enable_currentUserHome="true"' "$distribution"
grep -q 'enable_localSystem="false"' "$distribution"
grep -q 'enable_anywhere="false"' "$distribution"
grep -q 'min="14.0"' "$distribution"
[[ "$(plutil -extract CFBundleVersion raw "$contents/Info.plist")" == "$version" ]]
[[ "$(plutil -extract CFBundleIdentifier raw "$contents/Info.plist")" == io.github.noahsilv.formulatrace ]]
[[ "$(plutil -extract LSUIElement raw "$contents/Info.plist")" == true ]]
swiftc -D PANEL_TEST packaging/macos/{LocalHelper,Launcher,FloatingExplorer,TraceToolbar}.swift -o "$scratch/PanelCheck"
"$scratch/PanelCheck"
codesign --verify --deep --strict --verbose=2 "$app"
codesign --verify --strict "$contents/Helpers/node"
for binary in MacOS/FormulaTrace Helpers/TraceOverlay Helpers/node; do
  for arch in arm64 x86_64; do lipo "$contents/$binary" -verify_arch "$arch"; done
done
"$contents/Helpers/node" tests/packaged-mac.mjs "$app"
if [[ ${1:-} == --browser ]]; then
  echo "Testing the extracted add-in in headless WebKit after a quiet restart."
  "$contents/Helpers/node" tests/browser/trace.mjs --packaged "$contents/Resources"
fi
echo "Checked $product (per-user, no install scripts, unsigned)."
