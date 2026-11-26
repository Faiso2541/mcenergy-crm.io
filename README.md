# McEnergy CRM

ระบบ CRM ทีมขาย McEnergy (Project · Service · Repair) — เว็บแอปแบบ static ลงชื่อเข้าใช้ด้วยบัญชี Microsoft ของบริษัท เก็บข้อมูลใน SharePoint List และส่งแจ้งเตือนผ่าน Outlook / Teams (Microsoft Graph)

## โครงสร้างไฟล์

```
index.html                 ตัวแอป (หน้าแรกของเว็บ)
setup.html                 หน้าตั้งค่าครั้งแรกสำหรับผู้ดูแล (สร้าง SharePoint List)
config.js                  ค่าที่ต้องแก้: tenantId, clientId, SharePoint site
platform-azure.js          ตัวเชื่อม Microsoft sign-in + Graph + SharePoint
msal-browser.min.js        Microsoft Authentication Library (MSAL.js 3.30, MIT)
staticwebapp.config.json   ค่าสำหรับ Azure Static Web Apps
src/                       ซอร์สโค้ดของ index.html (แก้ที่นี่ แล้วรัน ./build.sh)
docs/ติดตั้ง-Azure.md       คู่มือติดตั้งฉบับเต็ม (Entra ID, SharePoint, ย้ายข้อมูล)
.github/workflows/         Deploy อัตโนมัติไป Azure Static Web Apps เมื่อ push ขึ้น main
```

## Deploy

### แบบ A — Azure Static Web Apps (แนะนำ)
1. Azure Portal → Create **Static Web App** (Free) → Deployment source: **Other**
2. คัดลอก **deployment token** (Manage deployment token)
3. GitHub repo → Settings → Secrets and variables → Actions → New secret
   ชื่อ `AZURE_STATIC_WEB_APPS_API_TOKEN` ใส่ token
4. Push ขึ้น branch `main` → GitHub Actions deploy ให้อัตโนมัติ

### แบบ B — GitHub Pages
Settings → Pages → Source: **Deploy from a branch** → `main` / `(root)`
URL จะเป็น `https://<org>.github.io/<repo>/` (ใช้ URL นี้เป็น Redirect URI ใน Entra ID)
> ถ้า repo เป็น Public ทุกคนเห็นซอร์สโค้ดได้ — ข้อมูลลูกค้าไม่อยู่ใน repo (อยู่ใน SharePoint) และ `tenantId` / `clientId` ไม่ใช่ความลับ

## หลัง deploy
1. แก้ `config.js` (tenantId, clientId, siteHost, sitePath, appUrl) แล้ว push
2. ลงทะเบียน Redirect URI แบบ **SPA** ใน Entra ID: `<URL>/` และ `<URL>/setup.html`
3. ผู้ดูแลเปิด `<URL>/setup.html` → **สร้างรายการข้อมูล**
4. เปิด `<URL>/` → สร้างผู้ดูแลคนแรก หรือ **นำเข้าไฟล์สำรอง (JSON)** จากแอปเดิม

รายละเอียดทุกขั้นตอนอยู่ใน [docs/ติดตั้ง-Azure.md](docs/ติดตั้ง-Azure.md)

## แก้ไขโค้ด
แก้ไฟล์ใน `src/` → รัน `./build.sh` → commit ทั้ง `src/` และ `index.html`
ห้าม commit ไฟล์สำรองข้อมูล (`*backup*.json`) — มีข้อมูลลูกค้า
