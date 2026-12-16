#!/bin/bash
# Sign a specific, already tested local build. No Keychain changes or uploads.
set -euo pipefail
cd "$(dirname "$0")/../.."
version=$(node -p 'require("./package.json").version')
[[ "$version" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]]
team=${1:?Specify the ten-character Apple team ID}
expected=${2:?Specify the SHA-256 of the tested local package}
[[ "$team" =~ ^[A-Z0-9]{10}$ && "$expected" =~ ^[a-f0-9]{64}$ ]]
preview="dist/Formula-Trace-$version-macos-universal-unsigned.pkg"
product="Formula-Trace-$version.pkg"
[[ -f "$preview" && ! -L "$preview" ]]
[[ "$(shasum -a 256 "$preview" | cut -d ' ' -f 1)" == "$expected" ]]
[[ ! -e "dist/$product" ]] || { echo 'Existing signed package left in place.' >&2; exit 1; }
work=$(mktemp -d "${TMPDIR:-/tmp}/formula-trace-sign.XXXXXX")
trap 'rm -rf "$work"' EXIT
sourceDir=packaging/macos
security find-identity -v -p basic > "$work/identities"
identity() {
  awk -F'"' -v type="Developer ID $1: " -v suffix="($team)" '
    index($2,type)==1 && substr($2,length($2)-length(suffix)+1)==suffix {print $2; count++}
    END {if(count!=1) exit 1}
  ' "$work/identities"
}
application=$(identity Application)
installerIdentity=$(identity Installer)
pkgutil --expand-full "$preview" "$work/expanded"
root="$work/expanded/FormulaTrace.pkg/Payload"
app="$root/Formula Trace.app"
node="$app/Contents/Helpers/node"
[[ "$(ls -A "$root")" == 'Formula Trace.app' && ! -L "$app" ]]
[[ "$(plutil -extract CFBundleVersion raw "$app/Contents/Info.plist")" == "$version" ]]
[[ "$(plutil -extract CFBundleIdentifier raw "$app/Contents/Info.plist")" == io.github.noahsilv.formulatrace ]]
codesign --verify --deep --strict "$app"
codesign --verify --strict -R='anchor apple generic and certificate leaf[subject.OU] = "HX7739G8FX" and identifier "node"' "$node"
plutil -lint "$sourceDir/Runtime.entitlements"
# Sign inside out. Only the private Node runtime needs JIT, never the launcher.
codesign --force --timestamp --options runtime --sign "$application" \
  --entitlements "$sourceDir/Runtime.entitlements" "$node"
codesign --force --timestamp --options runtime --sign "$application" "$app"
codesign --verify --deep --strict "$app"
for item in "$node" "$app"; do
  codesign -dv --verbose=4 "$item" 2> "$work/signature"
  grep -Fxq "TeamIdentifier=$team" "$work/signature"
  grep -Fq 'flags=0x10000(runtime)' "$work/signature"
  grep -q '^Timestamp=' "$work/signature"
done
"$node" tests/packaged-mac.mjs "$app"
mkdir "$work/Installer"
sed "s/@VERSION@/$version/g" "$sourceDir/Distribution.xml" > "$work/Distribution.xml"
cp -X "$sourceDir/Welcome.signed.txt" "$work/Installer/Welcome.txt"
cp -X "$sourceDir/Finish.txt" "$work/Installer/"
# /Applications is relative to the sole enabled domain, CurrentUserHomeDirectory.
pkgbuild --root "$root" --install-location /Applications \
  --identifier io.github.noahsilv.formulatrace.app --version "$version" \
  --component-plist "$sourceDir/Components.plist" "$work/FormulaTrace.pkg"
productbuild --distribution "$work/Distribution.xml" --package-path "$work" \
  --resources "$work/Installer" --sign "$installerIdentity" --timestamp "$work/$product"
pkgutil --check-signature "$work/$product" > "$work/installer-signature"
grep -Fq "$installerIdentity" "$work/installer-signature"
[[ "$(installer -dominfo -pkg "$work/$product" | tr -d '[:space:]')" == CurrentUserHomeDirectory ]]
mv -n "$work/$product" dist/
echo "Signed dist/$product for the current user. Submit to Apple and staple before sharing."
