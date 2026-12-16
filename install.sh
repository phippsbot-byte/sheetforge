#!/usr/bin/env sh
set -eu

REPO="phippsbot-byte/sheetforge"
INSTALL_DIR="${SHEETFORGE_INSTALL_DIR:-$HOME/.local/bin}"

OS="$(uname -s)"
ARCH="$(uname -m)"

case "${OS}:${ARCH}" in
  Darwin:arm64|Darwin:aarch64)
    TARGET="aarch64-apple-darwin"
    ;;
  Linux:x86_64|Linux:amd64)
    TARGET="x86_64-unknown-linux-gnu"
    ;;
  *)
    echo "Unsupported platform: ${OS}/${ARCH}" >&2
    echo "Install from source with: cargo install --git https://github.com/${REPO}" >&2
    exit 1
    ;;
esac

VERSION="${SHEETFORGE_VERSION:-latest}"
if [ "$VERSION" = "latest" ]; then
  VERSION="$(curl -fsSL "https://api.github.com/repos/${REPO}/releases/latest" | sed -n 's/.*"tag_name": *"\([^"]*\)".*/\1/p' | head -n 1)"
  if [ -z "$VERSION" ]; then
    echo "Failed to resolve latest release tag from GitHub" >&2
    exit 1
  fi
fi

URL="https://github.com/${REPO}/releases/download/${VERSION}/sheetforge-${VERSION}-${TARGET}.tar.gz"

TMP_DIR="$(mktemp -d)"
trap 'rm -rf "$TMP_DIR"' EXIT

echo "Downloading sheetforge (${TARGET}) from ${URL}..."
curl -fsSL "$URL" -o "${TMP_DIR}/sheetforge.tar.gz"
tar -xzf "${TMP_DIR}/sheetforge.tar.gz" -C "${TMP_DIR}"

mkdir -p "$INSTALL_DIR"
mv "${TMP_DIR}/sheetforge" "${INSTALL_DIR}/sheetforge"
chmod +x "${INSTALL_DIR}/sheetforge"

echo "Installed sheetforge -> ${INSTALL_DIR}/sheetforge"
"${INSTALL_DIR}/sheetforge" --version
case ":${PATH}:" in
  *":${INSTALL_DIR}:"*) ;;
  *)
    echo "Add to PATH: export PATH=\"${INSTALL_DIR}:\$PATH\""
    ;;
esac
