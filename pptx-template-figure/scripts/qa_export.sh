#!/bin/zsh
# QA a figure deck, then export a cropped preview PNG with Keynote.
# Usage: qa_export.sh <deck.pptx> <work_dir> [left top right bottom]
#   crop box is in pixels of the 960x540 slide image (default 45 60 500 310).
# Needs: python3 with python-pptx + Pillow, Keynote, the office-plugin-mac pptx scripts.
set -e
DECK="$1"; DIR="$2"; CROP=(${@:3:4})
[[ ${#CROP[@]} -ne 4 ]] && CROP=(45 60 500 310)
S="${PPTX_SCRIPTS:-$HOME/.trae-cn/plugins/trae-remote-official/office-plugin-mac/0.1.0/skills/pptx/scripts}"

python3 "$S/fix_pptx.py" "$DECK"
python3 "$S/validate_layout.py" "$DECK"

rm -rf "$DIR/out"
osascript - "$DECK" "$DIR/out" <<EOF
tell application "Keynote"
  set d to open POSIX file "$DECK"
  delay 4
  export d to POSIX file "$DIR/out" as slide images with properties {image format:PNG, skipped slides:false}
  close d saving no
end tell
EOF

python3 - "$DIR" "${CROP[@]}" <<'EOF'
import sys, glob
from PIL import Image
d, l, t, r, b = sys.argv[1], *map(int, sys.argv[2:6])
im = Image.open(sorted(glob.glob(d + "/out/*.png"))[0])
im = im.crop((l, t, r, b))
im.resize((1820, round(1820 * im.height / im.width)), Image.LANCZOS).save(d + "/prev.png")
print("preview", d + "/prev.png")
EOF
