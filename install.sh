#!/bin/sh
set -eu

REPO="${XLSGIT_REPO:-snvshal/xlsgit}"
INSTALL_DIR="${XLSGIT_INSTALL_DIR:-$HOME/.local/bin}"
VERSION="${XLSGIT_VERSION:-}"

OS="$(uname -s)"
ARCH="$(uname -m)"

case "$OS" in
  Linux)
    case "$ARCH" in
      x86_64|amd64) TARGET="x86_64-unknown-linux-gnu" ;;
      *) echo "error: unsupported Linux architecture: $ARCH" >&2; exit 1 ;;
    esac
    ;;
  Darwin)
    case "$ARCH" in
      arm64|aarch64) TARGET="aarch64-apple-darwin" ;;
      x86_64)        TARGET="x86_64-apple-darwin" ;;
      *) echo "error: unsupported macOS architecture: $ARCH" >&2; exit 1 ;;
    esac
    ;;
  *)
    echo "error: unsupported OS: $OS (on Windows, use install.ps1)" >&2
    exit 1
    ;;
esac

if [ -z "$VERSION" ]; then
  VERSION="$(curl -fsSL "https://api.github.com/repos/$REPO/releases/latest" \
    | sed -n 's/.*"tag_name":[[:space:]]*"\([^"]*\)".*/\1/p' | head -n 1)"
  if [ -z "$VERSION" ]; then
    echo "error: could not determine latest release for $REPO" >&2
    exit 1
  fi
fi

ARCHIVE="xlsgit-${TARGET}.tar.gz"
BASE_URL="https://github.com/$REPO/releases/download/$VERSION"
TMP_DIR="$(mktemp -d)"
trap 'rm -rf "$TMP_DIR"' EXIT

echo "Downloading xlsgit $VERSION ($TARGET)..."
curl -fsSL "$BASE_URL/$ARCHIVE" -o "$TMP_DIR/$ARCHIVE"
curl -fsSL "$BASE_URL/SHA256SUMS.txt" -o "$TMP_DIR/SHA256SUMS.txt"

EXPECTED="$(grep "  $ARCHIVE\$" "$TMP_DIR/SHA256SUMS.txt" | awk '{print $1}' | head -n 1)"
if [ -z "$EXPECTED" ]; then
  echo "error: no checksum entry found for $ARCHIVE in SHA256SUMS.txt" >&2
  exit 1
fi

if command -v sha256sum >/dev/null 2>&1; then
  ACTUAL="$(sha256sum "$TMP_DIR/$ARCHIVE" | awk '{print $1}')"
elif command -v shasum >/dev/null 2>&1; then
  ACTUAL="$(shasum -a 256 "$TMP_DIR/$ARCHIVE" | awk '{print $1}')"
else
  echo "error: sha256sum or shasum is required to verify download checksum" >&2
  exit 1
fi

if [ "$ACTUAL" != "$EXPECTED" ]; then
  echo "error: checksum mismatch for $ARCHIVE (expected $EXPECTED, got $ACTUAL)" >&2
  exit 1
fi

tar -xzf "$TMP_DIR/$ARCHIVE" -C "$TMP_DIR"
mkdir -p "$INSTALL_DIR"
install -m 755 "$TMP_DIR/xlsgit" "$INSTALL_DIR/xlsgit"

echo "Installed xlsgit to $INSTALL_DIR/xlsgit"
case ":$PATH:" in
  *":$INSTALL_DIR:"*) ;;
  *) echo "Add $INSTALL_DIR to your PATH (e.g., export PATH=\"$INSTALL_DIR:\$PATH\")" ;;
esac
"$INSTALL_DIR/xlsgit" --version
