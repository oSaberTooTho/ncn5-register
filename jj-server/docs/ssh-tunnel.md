# SSH ผ่าน Cloudflare Tunnel (ไม่ใช้ Tailscale ไม่เปิด port)

ด่านที่ต้องผ่าน 3 ชั้น: (1) ล็อกอินอีเมลที่ Cloudflare Access (2) SSH key ของ jj (3) ไม่มี root login

## ฝั่ง Cloudflare (ทำครั้งเดียว ใน Zero Trust dashboard)
ชื่อเมนูอาจต่างเล็กน้อยตามเวอร์ชันของ dashboard
1. Networks > Tunnels > Create tunnel (แบบ Cloudflared) ตั้งชื่อ jj-nas แล้วคัดลอก token
2. ในเครื่อง VM: ใส่ `TUNNEL_TOKEN=...` ใน `/srv/jj/stack/.env` แล้วรัน
   `cd /srv/jj/stack && docker compose --profile tunnel up -d`
3. ที่ tunnel นี้ เพิ่ม Public hostname:
   - `ssh.<โดเมนของ jj>` ชนิด `SSH` ปลายทาง `host.docker.internal:22`
   - (เว็บ) `dcs.<โดเมน>` ชนิด `HTTP` ปลายทาง `caddy:80` ต่อโปรเจกต์
4. Access > Applications > Add (Self-hosted) สำหรับ `ssh.<โดเมน>`
   Policy: Allow เฉพาะอีเมลของ jj (One-time PIN ทางอีเมล) ตั้ง session ไม่เกิน 24 ชม.

## ฝั่งเครื่อง jj
ติดตั้ง `cloudflared` แล้วเพิ่มใน `~/.ssh/config`:
```
Host jj-nas
    HostName ssh.example.com
    User jj
    IdentityFile ~/.ssh/id_ed25519
    ProxyCommand cloudflared access ssh --hostname %h
```
แล้ว `ssh jj-nas` ครั้งแรกจะเปิดเบราว์เซอร์ให้ล็อกอินอีเมล

## ข้อควรระวัง
- ถ้า VM ล่ม tunnel ล่มด้วย ให้เก็บทางเข้าสำรองผ่าน console ของ VMM ใน DSM
- ห้ามปิดการตรวจ Access ของ hostname ssh. ถ้าไม่มี policy ใครก็ถึงหน้า sshd ได้ (ยังต้องมี key แต่ไม่ควรเปิดให้สแกน)
- เมื่อใช้ได้แล้ว จะจำกัด port 22 ให้รับเฉพาะ LAN และ 172.16.0.0/12 ก็ได้: `ufw delete allow 22/tcp`
- เป็นเอกสารเขียนจากความรู้ทั่วไป ยังไม่ได้ลองกับบัญชี Cloudflare จริง
