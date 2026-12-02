#!/usr/bin/env bash
# Genera el paquete para subir a ejecutivambiental.com por el Administrador
# de archivos de cPanel:
#
#   clientes/  → SEAPD.html  (https://ejecutivambiental.com/clientes)
#   asesores/  → PAIC.html   (https://ejecutivambiental.com/asesores)
#
# Cada carpeta lleva su index.html, recaptcha.js y .htaccess, para que sea
# independiente. Uso:  bash scripts/empaquetar-hostgator.sh [carpeta-salida]
set -euo pipefail

RAIZ="$(cd "$(dirname "$0")/.." && pwd)"
SALIDA="${1:-$RAIZ/dist}"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT

armar() {   # $1 carpeta destino, $2 html de origen, $3... scripts extra
  local destino="$1" html="$2"; shift 2
  mkdir -p "$TMP/$destino"
  cp "$RAIZ/$html"               "$TMP/$destino/index.html"
  cp "$RAIZ/recaptcha.js"        "$TMP/$destino/recaptcha.js"
  cp "$RAIZ/hostgator/.htaccess" "$TMP/$destino/.htaccess"
  for extra in "$@"; do cp "$RAIZ/$extra" "$TMP/$destino/$extra"; done
}

armar clientes SEAPD.html
armar asesores PAIC.html paic-avisos.js

mkdir -p "$SALIDA"
# Ruta absoluta: el zip se crea desde dentro de $TMP.
SALIDA="$(cd "$SALIDA" && pwd)"
ZIP="$SALIDA/sea-portales-hostgator.zip"
rm -f "$ZIP"
(cd "$TMP" && zip -qr "$ZIP" clientes asesores)

echo "Paquete listo: $ZIP"
unzip -l "$ZIP"
