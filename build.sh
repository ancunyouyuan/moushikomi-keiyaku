#!/bin/sh
# index.html（claude.ai アーティファクト用の本文）を、GitHub Pages 用の完全な HTML として docs/ に書き出す
cd "$(dirname "$0")"
mkdir -p docs
{
  printf '<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">'
  printf '<style>:root{color-scheme:light;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}body{margin:0;font-size:14px}img{max-width:100%%}[hidden]{display:none!important}</style></head><body>\n'
  cat index.html
  printf '\n</body></html>\n'
} > docs/index.html
touch docs/.nojekyll
echo "docs/index.html を更新しました"
