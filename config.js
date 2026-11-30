/*
 * ===================== ค่าตั้งค่า (CONFIG) =====================
 * ค่าในไฟล์นี้ "ไม่ใช่ความลับ" — อยู่บน GitHub แบบสาธารณะได้
 * ความปลอดภัยจริง: กุญแจถอดรหัสอยู่ในไฟล์บน OneDrive/SharePoint ของบริษัท
 * ที่แชร์ให้เฉพาะคนที่มีชื่อ (= รายชื่อผู้มีสิทธิ์ใช้งาน)
 * ================================================================
 */
window.STAMP_GH_CONFIG = {
  // Entra ID > App registrations > UNB PDF Stamp > Overview
  clientId: "a329b182-2b6f-4c7d-9bfb-696d48da34d1",
  tenantId: "410b700e-bb2a-46d2-b4c0-449aec007d0e", // tenant unboffice.onmicrosoft.com (ค่าเดียวกับที่ใช้ใน itportal)

  // ต้องตรงกับ Redirect URI (ประเภท Single-page application) ใน Entra ทุกตัวอักษร
  // เช่น "https://surawat1411199729978.github.io/pdf-stamp/"   (เว้นว่าง = ใช้ URL ของหน้านี้)
  redirectUri: "https://surawat1411199729978.github.io/pdf-stamp/",

  // สิทธิ์ Microsoft Graph ที่ขอ (แบบ Delegated) — Files.Read.All ใช้อ่านไฟล์กุญแจที่ถูกแชร์มา
  scopes: ["User.Read", "Files.Read.All"],

  // ตำแหน่งไฟล์กุญแจ (stamp-key.txt) บน OneDrive/SharePoint — ใส่อย่างใดอย่างหนึ่ง
  keyFile: {
    driveId: "REPLACE_WITH_DRIVE_ID",
    itemId: "REPLACE_WITH_ITEM_ID",
    shareUrl: "https://unboffice-my.sharepoint.com/:t:/g/personal/surawat_unboffice_onmicrosoft_com/IQCQxDSJ-p0_RYe2gKFy4BL9AQjeP-3ZxKH8b2GqQchljO4?e=LX6BYx",   // ลิงก์แชร์แบบ "Specific people" (ใช้ค่านี้ก่อน driveId/itemId)
    // สำรองสำหรับเจ้าของไฟล์ (Surawat): path ใน OneDrive ของตัวเอง (Documents = root)
    ownerPath: "stamp-key.txt"
  },

  // สิทธิ์เพิ่มสำหรับ "ส่งแบบและ BOM ผลิต" (ขอแยกจากตอนล็อกอิน — ต้องให้ Admin กด consent ก่อน)
  releaseScopes: ["Files.ReadWrite.All", "Mail.Send", "Chat.Create", "ChatMessage.Send"],

  graphBase: "https://graph.microsoft.com/v1.0"
};
