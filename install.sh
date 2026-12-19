#!/usr/bin/env bash
set -euo pipefail

REPO_BASE_URL="https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-by-Dyu/main"
MANIFEST_URL="${REPO_BASE_URL}/manifest.json"

EDITION=""
GROUP=""
IDS=""
ALL_FLAG=0
OUT_DIR=""
CHECK_ONLY=0

while [[ $# -gt 0 ]]; do
  case "$1" in
    --edition)    EDITION="${2:-}"; shift 2 ;;
    --group)      GROUP="${2:-}"; shift 2 ;;
    --ids)        IDS="${2:-}"; shift 2 ;;
    --all)        ALL_FLAG=1; shift ;;
    --out)        OUT_DIR="${2:-}"; shift 2 ;;
    --check-only) CHECK_ONLY=1; shift ;;
    *)
      echo "Unknown option: $1" >&2
      exit 1
      ;;
  esac
done

echo ""
echo "  ================================================================"
echo "    Vocabulary Tracker for Everyone by Dyu (English Edition)"
echo "    30 Cozy Companions x 4 Editions (120 Templates)"
echo "  ================================================================"
echo ""

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

if [[ "$CHECK_ONLY" -eq 1 ]]; then
  echo "  [CheckOnly] Bash syntax & CLI options OK."
  if [[ -f "${SCRIPT_DIR}/manifest.json" ]]; then
    echo "  [CheckOnly] Found local manifest.json at ${SCRIPT_DIR}/manifest.json."
  fi
  exit 0
fi

if [[ -z "$REPO_BASE_URL" ]]; then
  echo "ERROR: REPO_BASE_URL is empty." >&2
  exit 1
fi

TMP_MANIFEST="$(mktemp)"
trap 'rm -f "$TMP_MANIFEST"' EXIT
echo "  Fetching template catalog (manifest.json)..."
curl -fsSL "$MANIFEST_URL" -o "$TMP_MANIFEST"

if [[ -z "$EDITION" ]]; then
  if [[ "$ALL_FLAG" -eq 1 ]]; then
    EDITION="all"
  else
    echo "  STEP 1 - Choose your edition:"
    echo "    [1] Excel Universal Offline (.xlsx)   - Compatible with Excel Mac/Windows [Recommended on macOS]"
    echo "    [2] Excel Pro Macro (.xlsm)           - Windows Excel macro animations"
    echo "    [3] Google Sheets Desktop (.xlsx)     - Ready to import into Google Drive"
    echo "    [4] Google Sheets Mobile (.xlsx)      - Single-column portrait layout"
    echo "    [5] All 4 Editions (120 files)"
    read -r -p "  Enter choice [1-5] (default 1): " pick
    case "${pick:-1}" in
      1) EDITION="excel_universal_offline" ;;
      2) EDITION="pro_macro" ;;
      3) EDITION="google_sheets_edition" ;;
      4) EDITION="mobile_portrait_sheets" ;;
      5) EDITION="all" ;;
      *) echo "Invalid choice: $pick" >&2; exit 1 ;;
    esac
  fi
fi

if [[ -z "$IDS" && -z "$GROUP" ]]; then
  if [[ "$ALL_FLAG" -eq 1 ]]; then
    GROUP="all"
  else
    echo ""
    echo "  STEP 2 - Choose companions:"
    echo "    [all] All 30 Themes"
    echo "    [x] Christmas Special (26-30) | [w] Wildlife (21-25)"
    echo "    [c] Cats (01-05) | [d] Dogs (06-10) | [p] Capybaras (11-13) | [b] Bears (14-17) | [f] Friends (18-20)"
    echo "    Or comma-separated numbers (e.g. 1,6,11,26,30)"
    read -r -p "  Enter selection (default all): " pick_t
    case "${pick_t:-all}" in
      all|ALL) GROUP="all" ;;
      c|C|cats) GROUP="cats" ;;
      d|D|dogs) GROUP="dogs" ;;
      p|P|capybaras) GROUP="capybaras" ;;
      b|B|bears) GROUP="bears" ;;
      f|F|friends) GROUP="friends" ;;
      w|W|wild) GROUP="wild" ;;
      x|X|xmas|XMAS|noel|NOEL|christmas|CHRISTMAS) GROUP="christmas" ;;
      *) IDS="$pick_t" ;;
    esac
  fi
fi

if [[ -z "$OUT_DIR" ]]; then
  DEFAULT_DIR="${HOME}/Desktop/Vocabulary-Tracker-by-Dyu"
  if [[ "$ALL_FLAG" -eq 1 ]]; then
    OUT_DIR="$DEFAULT_DIR"
  else
    read -r -p "  STEP 3 - Save folder (Enter for ${DEFAULT_DIR}): " in_dir
    OUT_DIR="${in_dir:-$DEFAULT_DIR}"
  fi
fi

mkdir -p "$OUT_DIR"

if ! command -v python3 >/dev/null 2>&1; then
  echo "ERROR: python3 is required to parse manifest.json." >&2
  exit 1
fi

QUEUE_LINES="$(python3 - "$TMP_MANIFEST" "$EDITION" "$GROUP" "$IDS" << 'PYEOF'
import json, sys
manifest_path, edition, group, ids_str = sys.argv[1:5]
with open(manifest_path, "r", encoding="utf-8") as f:
    data = json.load(f)

editions = (
    ["pro_macro", "excel_universal_offline", "google_sheets_edition", "mobile_portrait_sheets"]
    if edition == "all" else [edition]
)
want_ids = None
if ids_str.strip():
    want_ids = {int(x.strip()) for x in ids_str.split(",") if x.strip().isdigit()}

for tpl in data["templates"]:
    if want_ids is not None and tpl["num"] not in want_ids:
        continue
    if group and group != "all" and tpl["group"] != group:
        continue
    for ed in editions:
        rel = tpl["editions"].get(ed)
        if rel:
            print(f"{ed}|{rel}")
PYEOF
)"

if [[ -z "$QUEUE_LINES" ]]; then
  echo "No matching templates selected." >&2
  exit 1
fi

TOTAL="$(printf '%s\n' "$QUEUE_LINES" | wc -l | tr -d ' ')"
IDX=0
while IFS='|' read -r ed rel; do
  IDX=$((IDX + 1))
  fname="$(basename "$rel")"
  mkdir -p "${OUT_DIR}/${ed}"
  dest="${OUT_DIR}/${ed}/${fname}"
  url="${REPO_BASE_URL}/${rel}"
  curl -fsSL --retry 2 "$url" -o "$dest"
  printf "  [%02d/%02d] OK: %s/%s\n" "$IDX" "$TOTAL" "$ed" "$fname"
done <<< "$QUEUE_LINES"

echo ""
echo "  Done! Saved ${TOTAL} file(s) to ${OUT_DIR}"
