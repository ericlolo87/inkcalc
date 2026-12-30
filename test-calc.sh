#!/usr/bin/env bash
cd "$(dirname "$0")"
npm test || { echo 自動測試沒過; exit 1; }
pkill -f 'target/release/inkcalc' 2>/dev/null; sleep 1
[ -x src-tauri/target/release/inkcalc ] || npm run build
nohup ./src-tauri/target/release/inkcalc >/tmp/inkcalc.log 2>&1 &
echo "已開啟 InkCalc，照 TESTPLAN.md 人工驗收"
