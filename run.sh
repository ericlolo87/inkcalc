#!/usr/bin/env bash
cd "$(dirname "$0")"
[ -x src-tauri/target/release/inkcalc ] || npm run build
exec ./src-tauri/target/release/inkcalc
