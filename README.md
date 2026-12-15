# M365 Lite — Minimal UI + Local Browser Bridge (CLI & MCP)

ชุดเครื่องมือสำหรับใช้งาน **Microsoft Teams Web (1:1 & Group Chat)** และ **Outlook Web (Mail & Calendar)** แบบเบา สะอาดตา และเชื่อมต่อกับ AI Agent ได้โดย **ไม่ต้องรอ IT Admin อนุมัติ Entra ID App**

```text
m365-lite/
├── extension/   # Part 1: Chrome / PWA Minimal UI Overlay (Teams + Outlook)
└── bridge/      # Part 2: Local Browser Bridge — CLI + MCP Server (Playwright Persistent Chrome)
```

---

## Part 1: ติดตั้ง Minimal UI Extension (Teams + Outlook)

1. เปิด Chrome → ไปที่ `chrome://extensions`
2. เปิด **Developer mode** (มุมขวาบน) → กด **Load unpacked** → เลือกโฟลเดอร์ `extension/` ใน repo นี้
3. เปิดใช้งานได้เลยทั้ง:
   - Teams Web: https://teams.cloud.microsoft/
   - Outlook Mail: https://outlook.cloud.microsoft/mail/
   - Outlook Calendar: https://outlook.cloud.microsoft/calendar/view/week
4. **แนะนำ (ทำเป็นแอปแยกบน macOS Dock):** เปิดแต่ละหน้าใน Chrome → เมนู **Cast, save, and share** → **Install page as app...** ตัว Extension จะทำงานในหน้าต่าง PWA ด้วยทันที

### คีย์ลัดในหน้าเว็บ

| คีย์ลัด | การทำงาน |
| :--- | :--- |
| `Option + Shift + M` | สลับโหมด **Lite / Full UI** |
| `Option + Shift + S` | ซ่อน/แสดง **Sidebar (Chat List / Folder Pane)** |
| `Option + Shift + T` | ซ่อน/แสดง **Top Bar** |
| `Option + Shift + R` | ซ่อน/แสดง **Outlook Ribbon** |
| `Option + Shift + B` | เปิด/ปิด **Privacy Blur** |
| `Option + Shift + K` | โฟกัสช่องค้นหา (**Search**) |

---

## Part 2: Local Browser Bridge (CLI + MCP Server)

ใช้ Google Chrome ที่มีในเครื่องผ่าน Persistent Profile แยก (`~/.config/m365-lite/chrome-profile`) ไม่ต้องโหลด Chromium เพิ่ม และไม่รบกวน Chrome หลักของคุณ

### ขั้นตอนเริ่มต้น (ทำครั้งเดียว)

```bash
cd bridge
pnpm install
node ./bin/m365-lite.mjs login
```

- Chrome จะเปิดขึ้นมา 2 แท็บ (**Teams** และ **Outlook**)
- Sign in (รวม MFA ขององค์กร) ให้เรียบร้อยทั้ง 2 แท็บ แล้วปิดหน้าต่าง Chrome เพื่อบันทึก session
- เช็กสถานะ session:
  ```bash
  node ./bin/m365-lite.mjs status
  ```

### ตัวอย่างการใช้งานผ่าน CLI

```bash
# Teams Chat (1:1 & Group)
node ./bin/m365-lite.mjs teams chats --limit 15
node ./bin/m365-lite.mjs teams read --chat "ชื่อห้องแชท" --limit 20
node ./bin/m365-lite.mjs teams send --chat "ชื่อห้องแชท" --message "ทดสอบ draft"        # Draft-first (ยังไม่ส่ง)
node ./bin/m365-lite.mjs teams send --chat "ชื่อห้องแชท" --message "ส่งจริง" --send      # ส่งจริง

# Outlook Mail
node ./bin/m365-lite.mjs mail list --unread --limit 15
node ./bin/m365-lite.mjs mail search --query "invoice"
node ./bin/m365-lite.mjs mail read --index 0
node ./bin/m365-lite.mjs mail compose --to "someone@example.com" --subject "Hello" --body "Draft body"        # บันทึก Draft
node ./bin/m365-lite.mjs mail compose --to "someone@example.com" --subject "Hello" --body "Send body" --send  # ส่งจริง

# Outlook Calendar
node ./bin/m365-lite.mjs calendar list --view week
node ./bin/m365-lite.mjs calendar create \
  --title "Sync" \
  --start "2026-12-05T10:00:00+07:00" \
  --end "2026-12-05T10:30:00+07:00" \
  --attendees "teammate@example.com"
# เพิ่ม --save เพื่อกดบันทึก/ส่งคำเชิญจริง
```

*(ใส่ `--headed` ต่อท้ายคำสั่งใดก็ได้ ถ้าอยากเปิดหน้าต่าง Chrome ดูการทำงานสดๆ)*

### ตั้งค่าเป็น MCP Server สำหรับ AI Agent (Claude / Cursor / Codex / Antigravity)

เพิ่ม config นี้ลงใน MCP client ของคุณ (เปลี่ยน `/path/to/m365-lite` เป็น path จริงบนเครื่อง):

```json
{
  "mcpServers": {
    "m365-lite": {
      "command": "node",
      "args": ["/path/to/m365-lite/bridge/src/mcp.mjs"]
    }
  }
}
```

> **Tip สำหรับ macOS GUI apps (เช่น Antigravity / Claude Desktop):** หากพบ error หา `node` ไม่เจอ ให้ระบุ absolute path ของ `node` (เช็กด้วย `which node`) แทน `"node"` ในช่อง `"command"`

### MCP Tools ที่พร้อมใช้งาน

| Tool | คำอธิบาย |
| :--- | :--- |
| `m365_status` | เช็กสถานะ login ของ Teams และ Outlook |
| `teams_list_chats` | ดึงรายชื่อแชท 1:1 และ Group Chat (กรองด้วย `query` ได้) |
| `teams_read_chat` | อ่านข้อความล่าสุดในห้องแชท |
| `teams_send_message` | ร่างข้อความในแชท (`confirmSend=false` เป็นค่าเริ่มต้น / `true` เพื่อส่ง) |
| `mail_list_emails` | ดูรายการอีเมล (`inbox`, `drafts`, `sent`, `unreadOnly`) |
| `mail_search_emails` | ค้นหาอีเมล |
| `mail_read_email` | เปิดอ่านเนื้อหาอีเมลทั้ง thread |
| `mail_draft_or_send` | สร้าง Draft ใน Outlook (`confirmSend=false` เป็นค่าเริ่มต้น / `true` เพื่อส่ง) |
| `calendar_list_events` | ดึงรายการนัดหมายในปฏิทิน (`day`, `workweek`, `week`, `month`) |
| `calendar_create_event` | เตรียมนัดหมาย (`confirmSave=false` เป็นค่าเริ่มต้น / `true` เพื่อบันทึก/ส่ง invite) |
| `m365_debug_dom` | ตรวจจับ DOM landmarks สำหรับแก้ selector ถ้า Microsoft อัปเดตหน้าเว็บ |

> **หมายเหตุ:** ระหว่างที่ MCP Server กำลังรันค้างไว้ในพื้นหลัง (ถือ lock ของ Chrome profile อยู่) หากต้องการรันคำสั่ง CLI เพิ่ม ให้หยุด MCP Server ชั่วคราวก่อน หรือสั่งงานผ่าน MCP โดยตรงได้เลยครับ
