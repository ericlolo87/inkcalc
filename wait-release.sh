#!/usr/bin/env bash
set -uo pipefail
REPO=ericlolo87/inkcalc
TAG=${1:-$(gh api repos/$REPO/releases/latest -q .tag_name)}
for i in $(seq 1 60); do
  N=$(gh release view "$TAG" -R "$REPO" --json assets -q '.assets|length' 2>/dev/null || echo 0)
  echo "[$i] assets=$N"
  [ "$N" -ge 3 ] && { echo BUILD OK; gh release view "$TAG" -R "$REPO" --json assets -q '.assets[].name'; exit 0; }
  sleep 10
done
exit 1
