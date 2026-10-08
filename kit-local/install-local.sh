#!/usr/bin/env bash
# Installe ou met à jour MCP Office dans WSL (Docker), à partir du dossier de l'archive de déploiement.
# Usage : install-local.sh <dossier source mcp-office> [fichier où écrire la clé d'API]
#   - la configuration existante (.env, donc la clé) et les volumes Docker sont conservés ;
#   - à la première installation, une clé aléatoire est générée et le serveur écoute sur 127.0.0.1:8000.
set -eu
SRC=${1:?dossier source requis}
CLE_OUT=${2:-}
D=${MCP_OFFICE_HOME:-$HOME/mcp-office-local}/mcp-office
export PATH=$PATH:/snap/bin

for i in $(seq 1 40); do docker info >/dev/null 2>&1 && break; sleep 3; done
if ! docker info >/dev/null 2>&1; then
  echo "ERREUR : Docker ne répond pas dans cette distribution WSL."
  echo "  Installer Docker Desktop (intégration WSL activée) ou Docker Engine dans la distribution, puis relancer."
  exit 3
fi
if ! docker compose version >/dev/null 2>&1; then echo "ERREUR : docker compose absent."; exit 3; fi

premiere=0; [ -f "$D/.env" ] || premiere=1
if [ "$premiere" = 1 ] && ss -ltn 2>/dev/null | grep -q ':8000 '; then
  echo "ERREUR : le port 8000 est déjà utilisé :"; ss -ltnp | grep ':8000 ' || true; exit 2
fi

mkdir -p "$D"
[ -f "$D/.env" ] && cp "$D/.env" /tmp/mcp-office.env
# copie du code et des modèles (le .env de la source n'est jamais copié)
( cd "$SRC" && tar --exclude=.env --exclude=__pycache__ --exclude=.git -cf - . ) | ( cd "$D" && tar -xf - )
if [ -f /tmp/mcp-office.env ]; then
  cp /tmp/mcp-office.env "$D/.env"; rm -f /tmp/mcp-office.env
else
  KEY=$(head -c 32 /dev/urandom | od -An -tx1 | tr -d ' \n')
  cp "$D/.env.example" "$D/.env"
  sed -i "s|^MCP_API_KEY=.*|MCP_API_KEY=$KEY|; s|^PUBLIC_BASE_URL=.*|PUBLIC_BASE_URL=http://localhost:8000|; s|^SP_|#SP_|" "$D/.env"
fi
chmod 600 "$D/.env"

cd "$D"
echo "construction et démarrage du conteneur (quelques minutes la première fois)…"
docker compose up -d --build 2>&1 | tail -2
s=""
for i in $(seq 1 60); do s=$(docker inspect -f '{{.State.Health.Status}}' mcp-office 2>/dev/null || true); [ "$s" = healthy ] && break; sleep 2; done
echo "état : ${s:-?}"
docker compose logs --since 5m 2>/dev/null | grep -E "PowerPoint|Word|⚠" | tail -3 || true
echo "dossier : $D"
if [ -n "$CLE_OUT" ]; then grep '^MCP_API_KEY=' .env | cut -d= -f2 | tr -d '\r\n' > "$CLE_OUT"; fi
[ "$s" = healthy ]
