#!/bin/bash
# Render a .pptx to PNG pages with working Japanese text (LibreOffice, then pdftoppm).
# Usage: render.sh in.pptx out_prefix [width_px=1440]
# Writes <out_prefix>-N.png. LibreOffice skips hidden slides: run unhide_slides.py first when you need to see them.
# The PDF stays in a temporary folder and is deleted; KEEP_PDF=1 copies it beside the input (it embeds a subset of the fonts).
#
# Fonts: the deck names Yu Gothic UI and LibreOffice does not have it, so the preview would use another font and the line breaks
# would not match PowerPoint. PowerPoint for Mac carries the font in its app bundle. This script links the four files into a
# temporary folder (no copy) and adds that folder to fontconfig for this one run. When the bundle is missing, the deck is rendered
# from a temporary copy that names Noto Sans CJK JP instead (normalize_font_lang.py --font), and the script says that the line
# breaks are then only approximate. Never write the preview font into the deck itself.
set -e
IN="$1"; PREFIX="$2"; W="${3:-1440}"
if [ ! -f "$IN" ] || [ -z "$PREFIX" ]; then
  echo "usage: render.sh in.pptx out_prefix [width_px]" >&2; exit 2
fi
# A fresh shell may not have Homebrew on PATH, and soffice then fails with "command not found".
export PATH="/opt/homebrew/bin:/usr/local/bin:$PATH"
command -v soffice >/dev/null || { echo "soffice not found (brew install --cask libreoffice)" >&2; exit 1; }
command -v pdftoppm >/dev/null || { echo "pdftoppm not found (brew install poppler)" >&2; exit 1; }
HERE="$(cd "$(dirname "$0")" && pwd)"
DIR="$(cd "$(dirname "$IN")" && pwd)"
BASE="$(basename "${IN%.pptx}")"
TMP="${TMPDIR:-/tmp}"; TMP="${TMP%/}"
WORK="$TMP/render-work"
rm -rf "$WORK"; mkdir -p "$WORK"
SRC="$IN"
# On this Mac, LibreOffice silently drops Japanese text unless fontconfig points at Homebrew's config.
FONTCONF=/opt/homebrew/etc/fonts/fonts.conf
BUNDLE="${YUGOTHIC_BUNDLE:-/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts}"  # the variable is for testing the fallback
if [ -f "$FONTCONF" ]; then
  export FONTCONFIG_FILE="$FONTCONF"
  export FONTCONFIG_PATH=/opt/homebrew/etc/fonts
fi
if [ -f "$BUNDLE/YuGothM.ttc" ] && [ -f "$FONTCONF" ]; then
  LINKS="$TMP/yugothic-ui-links"; mkdir -p "$LINKS"
  for f in YuGothM YuGothB YuGothR YuGothL; do ln -sf "$BUNDLE/$f.ttc" "$LINKS/$f.ttc"; done
  cat > "$TMP/lo-fonts.conf" <<CONF
<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "fonts.dtd">
<fontconfig>
  <include ignore_missing="yes">$FONTCONF</include>
  <dir>$LINKS</dir>
</fontconfig>
CONF
  export FONTCONFIG_FILE="$TMP/lo-fonts.conf"
else
  python3 "$HERE/normalize_font_lang.py" "$IN" "$WORK/$BASE.pptx" --font "Noto Sans CJK JP" >/dev/null
  SRC="$WORK/$BASE.pptx"
  echo "note: Yu Gothic UI is not available here; rendered with Noto Sans CJK JP instead. Line breaks are approximate." >&2
fi
PROFILE="$TMP/lo-font-profile"
env -u SAL_USE_VCLPLUGIN soffice "-env:UserInstallation=file://$PROFILE" --headless \
  --convert-to pdf --outdir "$WORK" "$SRC" >/dev/null 2>&1 || true
[ -f "$WORK/$BASE.pdf" ] || { echo "conversion failed: $WORK/$BASE.pdf was not created" >&2; rm -rf "$WORK"; exit 1; }
rm -f "${PREFIX}"-*.png
pdftoppm -scale-to "$W" -png "$WORK/$BASE.pdf" "$PREFIX"
[ -z "$KEEP_PDF" ] || cp "$WORK/$BASE.pdf" "$DIR/$BASE.pdf"
rm -rf "$WORK"
ls "${PREFIX}"-*.png
