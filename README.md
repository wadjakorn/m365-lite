# M365 Lite — Minimal UI + Proactive Agent + Local MCP Bridge

ชุดเครื่องมือสำหรับใช้งาน **Microsoft Teams Web (1:1 & Group Chat)** และ **Outlook Web (Mail & Calendar)** แบบเบา สะอาดตา พร้อม **Proactive Chat & Notification Agent** ใน Chrome Extension (รองรับทุก OS) และ **Local MCP Bridge** โดย **ไม่ต้องรอ IT Admin อนุมัติ Entra ID App**

```text
m365-lite/
├── extension/   # Part 1: Chrome Extension (Minimal UI + Proactive Triage Side Panel + Pluggable LLM)
└── bridge/      # Part 2: Local Browser Bridge — CLI + MCP Server (Playwright Persistent Chrome)
```

---

## Part 1: Chrome Extension (Minimal UI + Proactive Triage Agent)

ทำงานบน **macOS, Windows และ Linux** ที่ใช้ Chrome / Edge / Brave / Arc (RAM เพิ่มเติมต่ำ ใช้ login ของ Chrome ปกติ ไม่ต้องเปิด browser ซ้ำ)

### วิธีติดตั้ง

1. เปิด Chrome → ไปที่ `chrome://extensions`
2. เปิด **Developer mode** (มุมขวาบน) → กด **Load unpacked** → เลือกโฟลเดอร์ `extension/` ใน repo นี้
3. เปิดใช้งานได้เลยทั้ง:
   - Teams Web: https://teams.cloud.microsoft/
   - Outlook Mail: https://outlook.cloud.microsoft/mail/
   - Outlook Calendar: https://outlook.cloud.microsoft/calendar/view/week
4. **แนะนำ (ทำเป็นแอปแยกบน Dock / Taskbar):** เปิดแต่ละหน้าใน Chrome → เมนู **Cast, save, and share** → **Install page as app...** ตัว Extension จะทำงานในหน้าต่าง PWA ด้วยทันที

### ฟีเจอร์ Proactive Chat & Notification Agent (v2.0)

- **Passive Real-Time Observer:** คอยดักข้อความ/เมลใหม่จาก Teams Chat Rail และ Outlook Mail List โดย **ไม่แย่งคลิกหน้าจอ** พร้อมตั้ง `autoDiscardable: false` ป้องกัน Chrome Memory Saver ปิดแท็บพื้นหลัง
- **4-Tier Priority Triage (`P0 Urgent` / `P1 Actionable` / `P2 FYI` / `Noise`):**
  - คัดกรองเบื้องต้นด้วย Rule Engine (VIP List, `@mention`, Urgent Keywords, Muted Rooms, Quiet Hours) — **ใช้งานได้ทันทีแม้ไม่ได้ใส่ API Key (โหมด Rules Only ออฟไลน์ 100%)**
  - เก็บ state และประวัติ deduplication ใน **IndexedDB** (อยู่ข้ามการปิดเปิด Chrome และไม่ส่งซ้ำ)
- **Flexible Pluggable LLM (ตั้งค่าเองได้ใน ⚙ Settings ของ Side Panel):**
  - รองรับ **Rules Only (Offline)**, **Google Gemini API**, **OpenAI API**, **Anthropic Claude API**, **OpenRouter**, **Ollama (Local)** และ **Custom OpenAI-Compatible / Local Relay**
  - API Key เก็บเฉพาะใน `chrome.storage.local` บนเครื่องเท่านั้น (ไม่ sync ขึ้น cloud)
- **Chrome Side Panel — Proactive Triage Inbox:**
  - เปิดจากปุ่ม **✦ Proactive Triage Inbox** ใน Popup หรือปุ่มใน Floating Pill หรือคีย์ลัด `Option + Shift + I`
  - แสดงรายการคัดกรองพร้อมสรุปใจความ, ร่างคำตอบ (**Draft-first — ไม่ auto-send**), ปุ่ม **Insert Draft**, **✦ AI Draft**, **Open**, **Snooze 1h**, **Done**, **Mute**
- **Native OS Notifications:** เด้งแจ้งเตือนระดับ OS สำหรับเรื่องด่วน (`P0`) พร้อมปุ่ม `Open` และ `Snooze 1h` + Badge ตัวเลขบนไอคอน Extension

### คีย์ลัดในหน้าเว็บ

| คีย์ลัด | การทำงาน |
| :--- | :--- |
| `Option + Shift + I` | เปิด **Proactive Triage Inbox (Side Panel)** |
| `Option + Shift + M` | สลับโหมด **Lite / Full UI** |
| `Option + Shift + S` | ซ่อน/แสดง **Sidebar (Chat List / Folder Pane)** |
| `Option + Shift + T` | ซ่อน/แสดง **Top Bar** |
| `Option + Shift + R` | ซ่อน/แสดง **Outlook Ribbon** |
| `Option + Shift + B` | เปิด/ปิด **Privacy Blur** |
| `Option + Shift + K` | โฟกัสช่องค้นหา (**Search**) |

---

## Part 2: Local Browser Bridge (CLI + MCP Server)

สำหรับให้ AI Agent บนเครื่อง (Antigravity, Claude Code, Codex, Cursor) เข้ามาช่วยจัดการ Teams Chat, Outlook Mail และ Outlook Calendar ผ่าน **MCP Server** หรือ **CLI**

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

### ตั้งค่าเป็น MCP Server สำหรับ AI Agent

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
