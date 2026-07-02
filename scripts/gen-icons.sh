#!/usr/bin/env bash
# Rasterizes the project's brand SVG(s) into the PNG icon sizes required by
# manifest.json: assets/icon-16.png, icon-32.png, icon-64.png, icon-80.png,
# icon-128.png, assets/color.png (128, same artwork as icon-128), and
# assets/outline.png (128, monochrome variant from logo-mono.svg if present).
#
# Detects whichever SVG rasterizer is available on the machine, in order of
# preference: rsvg-convert, ImageMagick (`magick`), then the @resvg/resvg-js
# CLI via npx (no local install required).
#
# Usage: scripts/gen-icons.sh   (or: npm run icons)
set -euo pipefail

SRC=assets/logo.svg
MONO_SRC=assets/logo-mono.svg

render() { # $1=size $2=src $3=out
  local size="$1" src="$2" out="$3"
  if command -v rsvg-convert >/dev/null 2>&1; then
    rsvg-convert -w "$size" -h "$size" "$src" -o "$out"
  elif command -v magick >/dev/null 2>&1; then
    magick -background none "$src" -resize "${size}x${size}" "$out"
  else
    npx --yes @resvg/resvg-js-cli --fit-width "$size" "$src" "$out"
  fi
}

for s in 16 32 64 80 128; do
  render "$s" "$SRC" "assets/icon-$s.png"
done
render 128 "$SRC" "assets/color.png"

if [[ -f "$MONO_SRC" ]]; then
  render 128 "$MONO_SRC" "assets/outline.png"
else
  echo "warning: $MONO_SRC not found — assets/outline.png left unchanged" >&2
fi

echo "icons generated"
