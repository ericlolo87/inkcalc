#!/usr/bin/env bash
set -uo pipefail
REPO=ericlolo87/inkcalc
TAG=$(curl -fsSL https://api.github.com/repos/$REPO/releases/latest | grep -m1 '"tag_name"' | cut -d'"' -f4)
VER=${TAG#v}
mkdir -p dist-dl
if command -v dpkg >/dev/null && command -v apt >/dev/null; then
  curl -fsL -o dist-dl/inkcalc.deb "https://github.com/$REPO/releases/download/$TAG/InkCalc_${VER}_amd64.deb"
  sudo apt install -y ./dist-dl/inkcalc.deb
else
  mkdir -p ~/.local/bin
  curl -fsL -o ~/.local/bin/inkcalc "https://github.com/$REPO/releases/download/$TAG/InkCalc_${VER}_amd64.AppImage"
  chmod +x ~/.local/bin/inkcalc
fi
echo "InkCalc $VER 安裝完成"
