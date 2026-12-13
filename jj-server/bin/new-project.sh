#!/usr/bin/env bash
# ใช้: new-project.sh <ชื่อ> <image> <port-ภายใน-container> <hostname>
# เช่น: new-project.sh dcs ghcr.io/jj/dcs:latest 8080 dcs.example.com
set -euo pipefail
NAME="${1:?ชื่อโปรเจกต์}"; IMAGE="${2:?image}"; PORT="${3:?port}"; HOST="${4:?hostname}"
[[ "$NAME" =~ ^[a-z0-9][a-z0-9-]{0,30}$ ]] || { echo "ชื่อใช้ a-z 0-9 - เท่านั้น"; exit 1; }
ROOT="$(cd "$(dirname "$0")/.." && pwd)"
DIR="$ROOT/projects/$NAME"
[ ! -e "$DIR" ] || { echo "มีโปรเจกต์ $NAME แล้ว"; exit 1; }
mkdir -p "$DIR/data"
cp "$ROOT/templates/project/compose.yml" "$DIR/compose.yml"
printf 'PROJECT=%s\nIMAGE=%s\nPORT=%s\nMEM_LIMIT=256m\nCPUS=0.5\n' "$NAME" "$IMAGE" "$PORT" > "$DIR/.env"
printf 'http://%s {\n\treverse_proxy %s-app:%s\n}\n' "$HOST" "$NAME" "$PORT" > "$ROOT/stack/proxy/sites/$NAME.caddy"
(cd "$DIR" && docker compose up -d)
docker exec caddy caddy reload --config /etc/caddy/Caddyfile
echo "พร้อม: http://$HOST  (โฟลเดอร์ $DIR, ปรับ MEM_LIMIT/CPUS ใน .env)"
