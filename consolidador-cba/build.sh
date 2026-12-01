#!/bin/sh
# Gera dist/ConsolidadorCBA.exe (Windows 10/11, 64 bits). Precisa de Go e do go-winres:
#   go install github.com/tc-hib/go-winres@v0.3.3
set -e
cd "$(dirname "$0")"
go-winres make --in winres/winres.json --arch amd64
GOOS=windows GOARCH=amd64 go build -trimpath -ldflags "-H=windowsgui -s -w" -o dist/ConsolidadorCBA.exe .
# O que o app consulta para se atualizar sozinho (update.go): a versão e o SHA-256 do .exe publicado.
v=$(sed -n 's/^const version = "\(.*\)"$/\1/p' server.go)
sum=$( (sha256sum dist/ConsolidadorCBA.exe 2>/dev/null || shasum -a 256 dist/ConsolidadorCBA.exe) | cut -d' ' -f1)
printf '%s\n%s\n' "$v" "$sum" > dist/version.txt
