#!/usr/bin/env bash
set -uo pipefail
cd "$(dirname "$0")"
V=${1:-1.0.0}
npm test || { echo 測試沒過; exit 1; }
python3 - "$V" <<'PY'
import io,json,re,sys
v=sys.argv[1]
for f in ['package.json','src-tauri/tauri.conf.json']:
    d=json.load(io.open(f,encoding='utf-8'));d['version']=v;json.dump(d,io.open(f,'w',encoding='utf-8'),ensure_ascii=False,indent=2)
s=io.open('src-tauri/Cargo.toml',encoding='utf-8').read()
s=re.sub(r'^version\s*=\s*"[^"]]+"','version="'+v+'"',s,count=1,flags=re.M)
io.open('src-tauri/Cargo.toml','w',encoding='utf-8').write(s)
print('bump',v)
PY
git add -A; git commit -q -m "release: v$V"
git tag -f "v$V"; git push -q origin main; git push -f origin "v$V"
./wait-release.sh "v$V"
