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
codesign --verify --deep --strict --verbose=2 "$app"
codesign --verify --strict "$contents/Helpers/node"
for binary in MacOS/FormulaTrace Helpers/TraceOverlay Helpers/node; do
  for arch in arm64 x86_64; do lipo "$contents/$binary" -verify_arch "$arch"; done
done
"$contents/Helpers/node" tests/packaged-mac.mjs "$app"
echo "Checked $product (per-user, no install scripts, unsigned)."
