# ทางเข้า jj-server จากเครื่อง Windows

ค่าจริง (IP, โดเมน) ไม่ใส่ในไฟล์นี้ ให้แทนที่ตัวที่ครอบด้วย <...> เอง
ห้ามคัดลอก private key ข้ามเครื่อง ห้ามพิมพ์ passphrase หรือรหัส OTP ในแชต

## 0) เช็คว่าในบ้านเข้าได้ก่อน
```powershell
ssh jj-lan
```
เห็น `jj@jj-server:~$` ก็พร้อม (ถ้ายังไม่มี Host นี้ ดูข้อ 2)

## 1) ติดตั้ง cloudflared (ครั้งเดียว)
```powershell
winget install --id Cloudflare.cloudflared
```
ปิดแล้วเปิด PowerShell ใหม่ แล้วเช็ค `cloudflared --version`

## 2) เพิ่มใน C:\Users\<ชื่อผู้ใช้>\.ssh\config
```
Host jj-lan
    HostName <IP-ของ-VM-ในบ้าน>
    User jj
    IdentityFile ~/.ssh/id_ed25519

Host jj-nas
    HostName <ssh.โดเมนของคุณ>
    User jj
    IdentityFile ~/.ssh/id_ed25519
    ProxyCommand cloudflared.exe access ssh --hostname %h
```
ถ้า `cloudflared.exe` ไม่อยู่ใน PATH ให้ใส่ path เต็มแทน

## 3) ให้ Windows จำ passphrase (เปิด PowerShell แบบ Administrator ครั้งเดียว)
```powershell
Get-Service ssh-agent | Set-Service -StartupType Automatic
Start-Service ssh-agent
ssh-add $env:USERPROFILE\.ssh\id_ed25519
```

## 4) ล็อกอิน Cloudflare Access ล่วงหน้า (ทุก ~24 ชม.)
```powershell
cloudflared access login https://<ssh.โดเมนของคุณ>
```
เบราว์เซอร์เปิดขึ้น ใส่อีเมลที่อนุญาต แล้วกรอก OTP จากอีเมล

## 5) เข้าใช้งานนอกบ้าน
```powershell
ssh jj-nas
```
ครั้งแรกเทียบ fingerprint ของ host กับค่าที่จดไว้ตอนเข้า jj-lan ก่อนพิมพ์ yes

## ถ้าติด
- `Permission denied (publickey)`: key ไม่อยู่ใน ~/.ssh/authorized_keys ของ VM
- ค้างหลังเปิดเบราว์เซอร์: ทำข้อ 4 ซ้ำ หรือเช็คว่าอีเมลอยู่ใน policy ของ Access
- `cloudflared` ไม่รู้จักคำสั่ง: เปิด PowerShell ใหม่หรือใส่ path เต็ม
