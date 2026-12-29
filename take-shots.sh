#!/usr/bin/env bash
set -uo pipefail
command -v xdotool >/dev/null || { echo "sudo apt install xdotool"; exit 1; }
mkdir -p packaging
W=$(xdotool search --name "InkCalc" | head -1)
xdotool windowactivate "$W"; sleep 1
xdotool windowsize "$W" 1600 900; sleep 1
import -window "$W" packaging/shot-1.png
echo "shot-1 完成；手動切到圖表/條件格式畫面再跑 import 補 shot-2/3"
