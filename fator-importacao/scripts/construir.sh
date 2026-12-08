#!/bin/sh
# Gera dist/FatorImportacao.exe e o dist/version.txt que o app consulta para se atualizar sozinho (update.go):
# versão na 1ª linha, SHA-256 do .exe na 2ª. Suba a versão em update.go (const versao) antes de publicar.
set -e
cd "$(dirname "$0")/.."
GOOS=windows GOARCH=amd64 go build -trimpath -ldflags="-s -w -H=windowsgui" -o dist/FatorImportacao.exe .
v=$(sed -n 's/^const versao = "\(.*\)"$/\1/p' update.go)
sum=$( (sha256sum dist/FatorImportacao.exe 2>/dev/null || shasum -a 256 dist/FatorImportacao.exe) | cut -d' ' -f1)
printf '%s\n%s\n' "$v" "$sum" > dist/version.txt
cat dist/version.txt
