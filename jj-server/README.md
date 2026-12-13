# jj-server — Docker ส่วนตัวบน Synology DS920+ (แยกเป็น VM)

หลักการ: jj ได้ VM Ubuntu หนึ่งตัวบน NAS เป็น admin ใน VM ได้เต็มที่ แต่แตะ DSM และไฟล์อื่นบน NAS ไม่ได้
ทรัพยากรถูกจำกัดโดยขนาด VM (CPU / RAM / ดิสก์)

## 1) สร้าง VM ใน DSM
- ติดตั้ง Virtual Machine Manager จาก Package Center
- สร้าง VM: Ubuntu Server 24.04 LTS, 2 vCPU, RAM 2 GB (ถ้า NAS ขยายเป็น 8 GB ให้ 4 GB), ดิสก์ 60-100 GB
- Network: เครือข่ายเดียวกับ NAS (bridge) ตั้ง IP คงที่ที่ router
- ตอนติดตั้ง Ubuntu สร้าง user ชื่อ jj, เปิด OpenSSH, ใส่ public key ของ jj (สร้างด้วย `ssh-keygen -t ed25519` บนเครื่อง jj)
- ตั้ง snapshot รายสัปดาห์ของ VM ใน VMM และ Hyper Backup ไป USB หรือคลาวด์

## 2) ตั้งค่า VM
```bash
scp -r jj-server jj@<ip-vm>:~/
ssh jj@<ip-vm>
sudo bash ~/jj-server/vm/setup-vm.sh jj
```
สคริปต์: ลง Docker, ตั้ง log limit และ subnet /24, SSH key เท่านั้น, ปิด root login, firewall, สร้าง /srv/jj

## 3) เปิดทางเข้ากลาง
```bash
cd /srv/jj/stack && docker compose up -d
```
เปิดจากข้างนอกโดยไม่เปิด port: สร้าง Cloudflare Tunnel (Zero Trust), ใส่ token ใน `stack/.env`
แล้วรัน `docker compose --profile tunnel up -d` ชี้ hostname ของแต่ละโปรเจกต์ไปที่ `http://caddy:80`

## 3.1) SSH จากข้างนอกผ่าน Cloudflare Tunnel
ดู `docs/ssh-tunnel.md` (ไม่เปิด port, ต้องผ่านล็อกอินอีเมลของ Cloudflare Access ก่อน แล้วค่อยใช้ SSH key)

## 4) เพิ่มโปรเจกต์ (ทีละโปรเจกต์)
```bash
/srv/jj/bin/new-project.sh dcs ghcr.io/jj/dcs:latest 8080 dcs.example.com
```
ได้โฟลเดอร์ `/srv/jj/projects/dcs/` (compose + .env + data/) จำกัด 256 MB / 0.5 CPU ต่อโปรเจกต์
ปรับใน `.env` แล้ว `docker compose up -d`

## ข้อควรรู้
- ไม่มีโปรเจกต์ใด publish port ออก host ทุกอย่างผ่าน Caddy
- ถ้าโปรเจกต์ต้องมี DB ให้เพิ่ม service postgres ใน compose ของโปรเจกต์นั้นเอง
- ยังไม่ได้ทดสอบรันจริงกับ Docker (ตรวจแค่ syntax)
