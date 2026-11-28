#!/bin/sh
# index.html（画面の本体）から、GitHub Pages 用（docs/）と Apps Script 用（gas/Index.html）のファイルを書き出す
cd "$(dirname "$0")"
mkdir -p docs gas
HEAD='<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><style>:root{color-scheme:light;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}body{margin:0;font-size:14px}img{max-width:100%}[hidden]{display:none!important}</style></head><body>'
{ printf '%s\n' "$HEAD"; cat index.html; printf '\n</body></html>\n'; } > docs/index.html
touch docs/.nojekyll
# Apps Script の HtmlService は head を自前で付けるので、style だけ前に足す
{ printf '%s\n' '<style>:root{color-scheme:light}body{margin:0;font-size:14px}img{max-width:100%}[hidden]{display:none!important}</style>'; cat index.html; } > gas/Index.html
echo "docs/index.html と gas/Index.html を更新しました"
