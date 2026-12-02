#!/bin/sh
# 使い方: BASE_URL=https://example.github.io/excel-ai ./build.sh
set -e
: "${BASE_URL:?BASE_URL を指定してください}"
OUT=${OUT:-docs}
rm -rf "$OUT" && mkdir -p "$OUT"
npx esbuild src/taskpane.js --bundle --minify --format=iife --target=es2019 --outfile="$OUT/taskpane.js"
cp static/* "$OUT/"
sed "s#__BASE_URL__#${BASE_URL%/}#g" manifest.template.xml > "$OUT/manifest.xml"
echo "built $OUT/ for $BASE_URL"
