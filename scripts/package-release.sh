#!/usr/bin/env bash
# Build the Go release archives. Run by .github/workflows/release.yml on a tag,
# and locally to inspect the assets before tagging.
set -euo pipefail
cd "$(dirname "$0")/.."
ROOT="$(pwd)"

OUT="dist/release-assets"
STAGE="dist/release-stage"
rm -rf "$OUT" "$STAGE"
mkdir -p "$OUT" "$STAGE/windows" "$STAGE/darwin-arm64" "$STAGE/darwin-x64" "$STAGE/linux-x64"

build_target() {
  local goos="$1"
  local goarch="$2"
  local dir="$3"
  local ext="$4"
  echo "Building ${goos}/${goarch}"
  CGO_ENABLED=0 GOOS="$goos" GOARCH="$goarch" go build -trimpath -ldflags="-s -w" \
    -o "$dir/msoutlook-mcp${ext}" ./cmd/msoutlook-mcp
  CGO_ENABLED=0 GOOS="$goos" GOARCH="$goarch" go build -trimpath -ldflags="-s -w" \
    -o "$dir/msoutlook${ext}" ./cmd/msoutlook
}

build_target windows amd64 "$STAGE/windows" ".exe"
build_target darwin arm64 "$STAGE/darwin-arm64" ""
build_target darwin amd64 "$STAGE/darwin-x64" ""
build_target linux amd64 "$STAGE/linux-x64" ""

for dir in "$STAGE"/*; do
  cp README.md LICENSE NOTICE "$dir/"
done

echo "Packaging"
(cd "$STAGE/windows" && zip -q -r "$ROOT/$OUT/msoutlook-mcp-x86_64-pc-windows-msvc.zip" .)
tar -czf "$ROOT/$OUT/msoutlook-mcp-aarch64-apple-darwin.tar.gz" -C "$STAGE/darwin-arm64" .
tar -czf "$ROOT/$OUT/msoutlook-mcp-x86_64-apple-darwin.tar.gz" -C "$STAGE/darwin-x64" .
tar -czf "$ROOT/$OUT/msoutlook-mcp-x86_64-unknown-linux-gnu.tar.gz" -C "$STAGE/linux-x64" .

echo "Checksums"
(
  cd "$OUT"
  if command -v sha256sum >/dev/null 2>&1; then
    sha256sum ./*.zip ./*.tar.gz | sed "s#  \./#  #" > SHA256SUMS
  else
    shasum -a 256 ./*.zip ./*.tar.gz | sed "s#  \./#  #" > SHA256SUMS
  fi
)

ls -lh "$OUT"
