/* McEnergy CRM — ตั้งค่าสำหรับ Azure (แก้ไฟล์นี้ไฟล์เดียว ไม่ต้อง build ใหม่) */
window.MCE_CONFIG = {
  tenantId: '00000000-0000-0000-0000-000000000000',   // Directory (tenant) ID จาก Microsoft Entra
  clientId: '00000000-0000-0000-0000-000000000000',   // Application (client) ID ของ App registration
  siteHost: 'mcenergyevo.sharepoint.com',              // โดเมน SharePoint ของบริษัท
  sitePath: '/sites/McE-CRM',                          // SharePoint site ที่เก็บข้อมูล CRM
  listName: 'McECRM_Data',                             // ชื่อรายการ (List) ที่ setup.html สร้างให้
  appUrl: '',                                          // ลิงก์แอปที่ใส่ในอีเมล/Teams (ว่าง = ใช้ URL ปัจจุบัน)
  pollSeconds: 10                                      // ดึงข้อมูลใหม่ของเพื่อนร่วมทีมทุกกี่วินาที
};
