#!/bin/bash
# Build a current-user-only preview. Only the app goes in the payload.
set -euo pipefail
cd "$(dirname "$0")/../.."
[[ "$(uname -s)" == Darwin ]] || { echo 'This build needs the macOS SDK.' >&2; exit 1; }
version=$(node -p 'require("./package.json").version')
[[ $version =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]]
product="Formula-Trace-$version-macos-universal-unsigned.pkg"
work=$(mktemp -d "${TMPDIR:-/tmp}/formula-trace-build.XXXXXX")
trap 'rm -rf "$work"' EXIT
app="$work/root/Formula Trace.app"
contents="$app/Contents"
resources="$contents/Resources"
sourceDir=packaging/macos
mkdir -p "$contents"/{MacOS,Helpers} "$resources"/{examples,licenses,public/build,portable,scripts} \
  "$work"/{Installer,FormulaTrace.iconset} dist

# Extract the official universal runtime. Never run Node's installer, npm or
# its install scripts on the recipient's machine. Keep the vendor signature.
runtime=24.24.0
digest=da6b2823d4f2684b95e1073151cb21f7efa3ecacf03f0f0a7b179fc7f69cc0de
cache="$HOME/Library/Caches/Formula Trace/Build"
mkdir -p "$cache"
pkg="$cache/node-v$runtime.pkg"
sha256() { shasum -a 256 "$1" | cut -d ' ' -f 1; }
if [[ ! -f "$pkg" ]]; then
  curl -fsSL --proto '=https' --proto-redir '=https' --retry 2 --max-time 240 \
    "https://nodejs.org/dist/v$runtime/node-v$runtime.pkg" -o "$work/node.pkg"
  [[ "$(sha256 "$work/node.pkg")" == "$digest" ]] || { echo 'Invalid runtime download.' >&2; exit 1; }
  mv -n "$work/node.pkg" "$pkg"
fi
[[ "$(sha256 "$pkg")" == "$digest" ]] || { echo 'Wrong Node installer checksum.' >&2; exit 1; }
pkgutil --check-signature "$pkg" > "$work/node-signature.txt"
grep -F 'Developer ID Installer: Node.js Foundation (HX7739G8FX)' "$work/node-signature.txt"
pkgutil --expand-full "$pkg" "$work/runtime"
cp -X "$work/runtime/node-v$runtime.pkg/Payload/usr/local/bin/node" "$contents/Helpers/node"
cp -X "$work/runtime/Resources/license.rtf" "$resources/licenses/Node.rtf"
codesign --verify --strict "$contents/Helpers/node"
for arch in arm64 x86_64; do lipo "$contents/Helpers/node" -verify_arch "$arch"; done
[[ "$("$contents/Helpers/node" --version)" == "v$runtime" ]]

# Package only this project's fixed public files and the exact synthetic sample.
sample=examples/Debt-Model-Mac.xlsx
[[ "$(sha256 "$sample")" == 2103d80f5a441bf7b96b063edfcdf60de59754bd56e7f38f192feda950172983 ]] ||
  { echo 'Sample changed. Verify the synthetic workbook before packaging.' >&2; exit 1; }
for file in manifest.xml "$sample" portable/{certificate.cjs,forge-LICENSE.txt} \
  scripts/{mac-direct,mac-catalog,mac-identity,mac-overlay,mac-panel,pane-server}.mjs \
  public/{index.html,window.html,window.css,mac-window.css,help.html,pane.css,shortcuts.json,icon-16.png,icon-32.png,icon-80.png} \
  public/build/{excel,expression,map,navigation,pane,rows,tint,dialog,floating,mac-panel}.js; do
  [[ -f "$file" && ! -L "$file" ]]
  cp -X "$file" "$resources/$file"
  chmod 644 "$resources/$file"
done
sed "s/@VERSION@/$version/g" "$sourceDir/Info.plist" > "$contents/Info.plist"
plutil -lint "$contents/Info.plist" "$sourceDir/Components.plist"
swift "$sourceDir/AppIcon.swift" "$work/FormulaTrace.iconset"
iconutil --convert icns "$work/FormulaTrace.iconset" --output "$resources/FormulaTrace.icns"

compile_universal() {
  local output="$1" arch
  shift
  for arch in arm64 x86_64; do
    swiftc -O -target "$arch-apple-macosx14.0" "$@" -o "$work/$arch"
  done
  lipo -create "$work/arm64" "$work/x86_64" -output "$output"
  for arch in arm64 x86_64; do lipo "$output" -verify_arch "$arch"; done
}
compile_universal "$contents/Helpers/TraceOverlay" scripts/trace-overlay.swift
compile_universal "$contents/MacOS/FormulaTrace" "$sourceDir"/{Launcher,LocalHelper,FloatingExplorer,TraceToolbar}.swift
# Ad hoc signatures protect bundle integrity, not publisher identity.
codesign --force --sign - --timestamp=none "$contents/Helpers/TraceOverlay"
codesign --force --sign - --timestamp=none "$app"
codesign --verify --deep --strict "$app"

sed "s/@VERSION@/$version/g" "$sourceDir/Distribution.xml" > "$work/Distribution.xml"
cp -X "$sourceDir"/{Welcome,Finish}.txt "$work/Installer/"
pkgbuild --root "$work/root" --install-location /Applications \
  --identifier io.github.noahsilv.formulatrace.app --version "$version" \
  --component-plist "$sourceDir/Components.plist" "$work/FormulaTrace.pkg"
productbuild --distribution "$work/Distribution.xml" --package-path "$work" \
  --resources "$work/Installer" "$work/$product"
(cd "$work" && shasum -a 256 "$product" > "$product.sha256")
archive="Formula-Trace-$version-mac-share.zip"
sed "s/@VERSION@/$version/g" "$sourceDir/StartHere.txt" > "$work/Start Here.txt"
(cd "$work" && /usr/bin/zip -q -0 -X "$archive" "Start Here.txt" "$product" "$product.sha256")
mv "$work/$product" "$work/$product.sha256" "$work/$archive" dist/
echo "Built dist/$product and dist/$archive"
echo "Unsigned preview. Run npm run test:pkg and complete the live checks before sharing."
