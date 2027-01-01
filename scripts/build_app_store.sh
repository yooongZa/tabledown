#!/usr/bin/env bash
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
APP_NAME="Tabledown"
DIST="${TABLEDOWN_DIST:-$ROOT/dist}"
PKG="$DIST/$APP_NAME-mas.pkg"
ENTITLEMENTS="$ROOT/entitlements/mac-app-store.plist"
INHERIT_ENTITLEMENTS="$ROOT/entitlements/mac-app-store-inherit.plist"
STAGE_DIR="$(mktemp -d)"

trap 'rm -rf "$STAGE_DIR"' EXIT

cd "$ROOT"
PYTHON="${TABLEDOWN_PYTHON:-$ROOT/.venv-macos/bin/python}"
if [[ -z "${TABLEDOWN_PYTHON:-}" && ! -x "$PYTHON" ]]; then PYTHON="$ROOT/.venv/bin/python"; fi
mkdir -p "$DIST"

find_identity() {
  local pattern="$1"
  security find-identity -v | awk -F '"' -v pattern="$pattern" '$2 ~ pattern { print $2; exit }'
}

profile_app_id() {
  local profile="$1"
  local decoded
  decoded="$(mktemp)"
  security cms -D -i "$profile" > "$decoded" 2>/dev/null || {
    rm -f "$decoded"
    return 1
  }
  # PlistBuddy uses ':' path separators, so the key's own dots (e.g.
  # com.apple.application-identifier) are kept literal. `plutil -extract` treats
  # dots as path separators and fails to find the key.
  local app_id
  app_id="$(/usr/libexec/PlistBuddy -c 'Print :Entitlements:com.apple.application-identifier' "$decoded" 2>/dev/null \
    || /usr/libexec/PlistBuddy -c 'Print :Entitlements:application-identifier' "$decoded" 2>/dev/null)"
  rm -f "$decoded"
  [[ -n "$app_id" ]] && printf '%s\n' "$app_id"
}

find_provision_profile() {
  local bundle_id="$1"
  local profile
  for profile in "$HOME/Library/Developer/Xcode/UserData/Provisioning Profiles"/*.{provisionprofile,mobileprovision}; do
    [[ -f "$profile" ]] || continue
    local app_id
    app_id="$(profile_app_id "$profile" 2>/dev/null || true)"
    if [[ "$app_id" == *".$bundle_id" ]]; then
      printf '%s\n' "$profile"
      return 0
    fi
  done
  return 1
}

APP_SIGN_IDENTITY="${APP_SIGN_IDENTITY:-$(find_identity '^Apple Distribution:')}"
INSTALLER_SIGN_IDENTITY="${INSTALLER_SIGN_IDENTITY:-$(find_identity '^(3rd Party Mac Developer Installer|Mac Installer Distribution):')}"

if [[ -z "$APP_SIGN_IDENTITY" ]]; then
  echo "Missing Apple Distribution signing identity for Mac App Store app signing." >&2
  exit 1
fi

if [[ -z "$INSTALLER_SIGN_IDENTITY" ]]; then
  echo "Missing Mac Installer Distribution signing identity for Mac App Store .pkg signing." >&2
  echo "Create/download a Mac Installer Distribution certificate, then rerun this script." >&2
  exit 1
fi

APP_STAGE="$STAGE_DIR/$APP_NAME.app"
"$PYTHON" scripts/macos_bundle.py build "$APP_STAGE"

BUNDLE_ID="$(/usr/libexec/PlistBuddy -c 'Print :CFBundleIdentifier' "$APP_STAGE/Contents/Info.plist")"
PROFILE="${MAS_PROVISION_PROFILE:-$(find_provision_profile "$BUNDLE_ID" || true)}"

if [[ -z "$PROFILE" ]]; then
  echo "Missing Mac App Store provisioning profile for bundle id: $BUNDLE_ID" >&2
  echo "Create a Mac App Store Connect provisioning profile and set MAS_PROVISION_PROFILE if needed." >&2
  exit 1
fi

cp "$PROFILE" "$APP_STAGE/Contents/embedded.provisionprofile"
xattr -cr "$APP_STAGE"
chmod -R u+rwX,go+rX "$APP_STAGE"
"$PYTHON" scripts/macos_bundle.py sign --identity "$APP_SIGN_IDENTITY" \
  --inherit "$INHERIT_ENTITLEMENTS" --entitlements "$ENTITLEMENTS" "$APP_STAGE"

productbuild \
  --component "$APP_STAGE" /Applications \
  --sign "$INSTALLER_SIGN_IDENTITY" \
  "$STAGE_DIR/$APP_NAME-mas.pkg"

pkgutil --check-signature "$STAGE_DIR/$APP_NAME-mas.pkg"
mv -f "$STAGE_DIR/$APP_NAME-mas.pkg" "$PKG"

if [[ -n "${APP_STORE_USERNAME:-}" && -n "${APP_STORE_PASSWORD:-}" ]]; then
  if [[ "${APP_STORE_UPLOAD:-0}" == "1" ]]; then
    xcrun altool \
      --upload-package "$PKG" \
      -u "$APP_STORE_USERNAME" \
      -p "$APP_STORE_PASSWORD" \
      --output-format json
  else
    xcrun altool \
      --validate-app "$PKG" \
      -u "$APP_STORE_USERNAME" \
      -p "$APP_STORE_PASSWORD" \
      --output-format json
  fi
fi

du -sh "$PKG"
