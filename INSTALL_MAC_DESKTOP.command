#!/bin/zsh
# Run on a Mac AFTER the application has been ported/built as a real .app.
set -e
ROOT="$(cd "$(dirname "$0")" && pwd)"
if [[ "$(uname -s)" != "Darwin" ]]; then
  echo "This installer runs on macOS only."
  exit 1
fi
APP=""
for candidate in \
    "$ROOT/dist_mac/ToolSEO_Mac.app" \
    "$ROOT/dist_mac/Tool SEO.app" \
    "$ROOT/dist/ToolSEO_Mac.app" \
    "$ROOT/dist/Tool SEO.app"; do
  if [[ -d "$candidate" && -d "$candidate/Contents" ]]; then
    APP="$candidate"
    break
  fi
done
if [[ -z "$APP" ]]; then
  echo "No macOS .app bundle found. Build the macOS version first."
  echo "This ZIP contains the Windows source; creating the Desktop icon does not port the app to Mac."
  exit 2
fi
USER_APPS="$HOME/Applications"
DESKTOP="$HOME/Desktop"
[[ -d "$DESKTOP" ]] || { echo "Desktop folder not found: $DESKTOP"; exit 3; }
mkdir -p "$USER_APPS"
INSTALLED="$USER_APPS/Tool SEO.app"
if [[ -e "$INSTALLED" ]]; then
  echo "An existing installed app is present: $INSTALLED"
  echo "Not overwriting it automatically; remove/reinstall it manually if updating."
else
  /usr/bin/ditto "$APP" "$INSTALLED"
fi
LINK="$DESKTOP/Tool SEO.app"
if [[ -L "$LINK" ]]; then
  /bin/rm "$LINK"
elif [[ -e "$LINK" ]]; then
  echo "A Desktop item already exists: $LINK (not overwriting)."
  exit 4
fi
/bin/ln -s "$INSTALLED" "$LINK"
echo "Desktop shortcut created: $LINK"
echo "Double-click Tool SEO.app on Desktop to open it."
