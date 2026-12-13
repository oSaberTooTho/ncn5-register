#!/usr/bin/env bash
# รันครั้งเดียวใน Ubuntu Server VM (บน Synology VMM) ด้วย: sudo bash setup-vm.sh <ชื่อ-user-jj>
set -euo pipefail
JJ_USER="${1:?usage: setup-vm.sh <username>}"
[ "$(id -u)" -eq 0 ] || { echo "ต้องรันด้วย sudo"; exit 1; }
id "$JJ_USER" >/dev/null 2>&1 || { echo "ไม่พบ user $JJ_USER (สร้างตอนติดตั้ง Ubuntu)"; exit 1; }
HERE="$(cd "$(dirname "$0")/.." && pwd)"

# 1) Docker (repo ทางการ)
if ! command -v docker >/dev/null; then
  apt-get update && apt-get install -y ca-certificates curl ufw
  install -m 0755 -d /etc/apt/keyrings
  curl -fsSL https://download.docker.com/linux/ubuntu/gpg -o /etc/apt/keyrings/docker.asc
  . /etc/os-release
  echo "deb [arch=$(dpkg --print-architecture) signed-by=/etc/apt/keyrings/docker.asc] https://download.docker.com/linux/ubuntu $VERSION_CODENAME stable" > /etc/apt/sources.list.d/docker.list
  apt-get update && apt-get install -y docker-ce docker-ce-cli containerd.io docker-compose-plugin
fi
install -m 0644 "$HERE/vm/daemon.json" /etc/docker/daemon.json
systemctl enable --now docker && systemctl restart docker
usermod -aG docker "$JJ_USER"   # root ของ VM เท่านั้น ไม่ใช่ของ NAS

# 2) SSH: key เท่านั้น ห้าม root
cat > /etc/ssh/sshd_config.d/99-jj.conf <<EOT
PasswordAuthentication no
PermitRootLogin no
KbdInteractiveAuthentication no
EOT
systemctl reload ssh || systemctl reload sshd

# 3) Firewall: SSH + HTTP จาก LAN เท่านั้น (ถ้าใช้ Cloudflare Tunnel ไม่ต้องเปิด port เพิ่ม)
ufw default deny incoming && ufw default allow outgoing
ufw allow 22/tcp && ufw allow 80/tcp
ufw allow from 172.16.0.0/12 to any port 22 proto tcp   # cloudflared (container) -> sshd
ufw --force enable

# 4) โครงโฟลเดอร์
install -d -o "$JJ_USER" -g "$JJ_USER" /srv/jj /srv/jj/projects
cp -r "$HERE/stack" "$HERE/templates" "$HERE/bin" /srv/jj/
chown -R "$JJ_USER:$JJ_USER" /srv/jj
chmod +x /srv/jj/bin/*.sh
docker network inspect proxy >/dev/null 2>&1 || docker network create proxy
echo "เสร็จ: ล็อกเอาท์/ล็อกอินใหม่ แล้วรัน: cd /srv/jj/stack && docker compose up -d"
