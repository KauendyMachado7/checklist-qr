#!/bin/sh
# Inicia como root só para acertar a permissão da pasta de dados (discos de
# hospedagem costumam ser montados como root) e em seguida abandona o root.
set -e
mkdir -p "$(dirname "$DB_PATH")" "$OUTPUT_DIR"
chown -R app:app "$(dirname "$DB_PATH")" "$OUTPUT_DIR"
exec setpriv --reuid=10001 --regid=10001 --clear-groups "$@"
