# M365 Lite — Minimal UI + Proactive Agent + Local Relay & MCP Bridge

> 🌐 **Language:** [English](README.md) · **ภาษาไทย** | [![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE) [![CI](https://github.com/wadjakorn/m365-lite/actions/workflows/ci.yml/badge.svg)](https://github.com/wadjakorn/m365-lite/actions/workflows/ci.yml)

ชุดเครื่องมือสำหรับใช้งาน **Microsoft Teams Web (1:1 & Group Chat)** และ **Outlook Web (Mail & Calendar)** แบบเบา สะอาดตา พร้อม **Proactive Chat & Notification Agent** ใน Chrome Extension (รองรับทุก OS) และ **Local Relay + MCP Bridge** โดย **ไม่ต้องรอ IT Admin อนุมัติ Entra ID App**

```text
m365-lite/
├── extension/   # Part 1: Chrome Extension (Minimal UI + Proactive Triage + Side Panel Chat + Relay Control)
├── bridge/      # Part 2: Local Relay (AI CLI LLM + WS Extension Bridge + OS Service / Native Host) + CLI + MCP
├── installers/  # 1-Click Installers สำหรับ Non-Tech User (macOS .command; สคริปต์ Linux/Windows ยังไม่ได้ทดสอบ)
└── docs/        # ตัวอย่างภาพหน้าจอ UI (Mock Data)
```

---

## UI Preview (v2.6)

> ตัวอย่างหน้าจอจริงของ Chrome Extension (ใช้ข้อมูลจำลอง / Mock Data) รองรับทั้ง **Dark Mode** และ **Light Mode**

<table>
  <tr>
    <td align="center" width="33%">
      <img src="docs/screenshots/inbox-dark.png" alt="Proactive Inbox (Dark Mode)" width="250" /><br />
      <strong>Proactive Inbox (Dark)</strong><br />
      <sub>P0/P1 Triage, 1-line Draft Preview &amp; Search</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/inbox-light.png" alt="Proactive Inbox (Light Mode)" width="250" /><br />
      <strong>Proactive Inbox (Light)</strong><br />
      <sub>Warm Editorial Paper Theme</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/chat-dark.png" alt="Side Panel AI Chat" width="250" /><br />
      <strong>AI Chat &amp; Draft-First</strong><br />
      <sub>Markdown, Context Pill &amp; Insert Draft</sub>
    </td>
  </tr>
  <tr>
    <td align="center" width="33%">
      <img src="docs/screenshots/digest-dark.png" alt="Daily Digest & Calendar" width="250" /><br />
      <strong>Daily Digest &amp; Briefing</strong><br />
      <sub>Clickable KPIs, AI Summary &amp; Calendar</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/settings-dark.png" alt="Relay & LLM Settings" width="250" /><br />
      <strong>Relay &amp; LLM Settings</strong><br />
      <sub>1-Click Relay Control &amp; Brand Picker</sub>
    </td>
    <td align="center" width="33%">
      <img src="docs/screenshots/popup-dark.png" alt="Extension Popup" width="250" /><br />
      <strong>Quick Popup Controls</strong><br />
      <sub>Workspace Layout, Privacy Blur &amp; Shortcuts</sub>
    </td>
  </tr>
</table>

---

## Part 1: Chrome Extension (Minimal UI + Proactive Triage Agent)

รองรับ **macOS** ที่ใช้ Chrome / Edge / Brave / Arc (ยังไม่รองรับ Linux และ Windows) (RAM เพิ่มเติมต่ำ ใช้ login ของ Chrome ปกติ ไม่ต้องเปิด browser ซ้ำ)

### วิธีติดตั้ง / อัปเดต

1. เปิด Chrome → ไปที่ `chrome://extensions`
2. เปิด **Developer mode** (มุมขวาบน) → กด **Load unpacked** → เลือกโฟลเดอร์ `extension/` ใน repo นี้ (หากติดตั้งไว้แล้วกดปุ่ม **↻ Reload** ที่การ์ด M365 Lite)
3. เปิดใช้งานได้เลยทั้ง:
   - Teams Web: https://teams.cloud.microsoft/
   - Outlook Mail: https://outlook.cloud.microsoft/mail/
   - Outlook Calendar: https://outlook.cloud.microsoft/calendar/view/week
4. **แนะนำ (ทำเป็นแอปแยกบน Dock / Taskbar):** เปิดแต่ละหน้าใน Chrome → เมนู **Cast, save, and share** → **Install page as app...** ตัว Extension จะทำงานในหน้าต่าง PWA ด้วยทันที

### ฟีเจอร์ Proactive Chat & Notification Agent (v2.6)

- **Passive Real-Time Observer:** คอยดักข้อความ/เมลใหม่จาก Teams Chat Rail และ Outlook Mail List โดย **ไม่แย่งคลิกหน้าจอ** พร้อมตั้ง `autoDiscardable: false` ป้องกัน Chrome Memory Saver ปิดแท็บพื้นหลัง
- **4-Tier Priority Triage (`P0 Urgent` / `P1 Actionable` / `P2 FYI` / `Noise`):**
  - คัดกรองเบื้องต้นด้วย Rule Engine (VIP List, `@mention`, Urgent Keywords, Muted Rooms, Quiet Hours) — **ใช้งานได้ทันทีแม้ไม่ได้ใส่ API Key (โหมด Rules Only ออฟไลน์ 100%)**
  - เก็บ state และประวัติ deduplication ใน **IndexedDB** (อยู่ข้ามการปิดเปิด Chrome และไม่ส่งซ้ำ)
- **Flexible Pluggable LLM (ตั้งค่าเองได้ใน ⚙ Settings ของ Side Panel):**
  - **Local Relay — AI CLI Subscription:** ใช้ subscription ที่มีอยู่แล้วบนเครื่อง (`claude`, `codex`, `agy`) โดยไม่ต้องจ่าย API key แยก
  - **Direct Providers:** Rules Only (Offline), Google Gemini API, OpenAI API, Anthropic Claude API, OpenRouter, Ollama (Local), Custom OpenAI-Compatible Endpoint
  - API Key เก็บเฉพาะใน `chrome.storage.local` บนเครื่องเท่านั้น (ไม่ sync ขึ้น cloud)
- **Unreplied Follow-up Tracker (Teams + Outlook):**
  - จับรายการ `P0`/`P1` ที่ยังไม่ได้ตอบเกินเวลาที่กำหนด (ค่าเริ่มต้น `2` ชม.) แสดงในแท็บ **Follow-ups** พร้อมแจ้งเตือนแบบสุภาพครั้งเดียว
  - **Read-but-Unreplied Teams Tracker:** ตรวจจับแชท Teams วันนี้ที่เปิดอ่านแล้วแต่ยังไม่ได้ตอบ (1:1 DM, คำถาม/คำขอในกลุ่ม, VIP/`@mention`, หรือ Draft ที่พิมพ์ค้างไว้) พร้อมกรองข้อความปิดท้ายอย่าง `ok` / `ขอบคุณครับ` ออกให้
  - **Auto-Clear on Reply:** เมื่อตอบกลับใน Teams Web แล้ว (`You:` / `คุณ:`) ระบบจะปิดการ์ดเป็น **Done** ให้อัตโนมัติ
- **Meeting-Aware Quiet Mode:** อ่านตารางนัดหมายจากแท็บ Outlook Calendar แบบ passive อัตโนมัติ พักแจ้งเตือนระหว่างประชุม (แสดง chip `In Meeting` ยกเว้น VIP P0) และรวมสรุปเป็น **Post-Meeting Catch-up** หลังจบประชุม
- **Side Panel Interactive Chat (`✦ Chat`) v2 & Quick Refine:**
  - **Per-Item Threads & Focus Card:** แยกห้องคุยอิสระต่อรายการ (`item:<id>`), `General Inbox` และ Custom Topic Threads พร้อม Focus Card ด้านบน (เปลี่ยนเมล/แชทที่โฟกัสได้ทันที, กด **Open**, หรือกด **📄 Read Full** ดึงเนื้อหาเมลเต็ม/ข้อความแชทล่าสุดจากแท็บ Chrome)
  - **Quote-Reply, Notes (Agent Memory) & Markdown:** กด **↩ Reply** อ้างอิงข้อความเฉพาะจุด, กด **📌 Note** บันทึกโน้ตลงการ์ดหรือจากแชท (Agent จำโน้ตไปใช้ตอนวิเคราะห์/ร่างคำตอบอัตโนมัติ) พร้อมแสดงผล Markdown ที่ปลอดภัย และปุ่มปรับร่างคำตอบ 1 คลิก (`Shorter`, `Polite`, `Quick Ack`) วางลงกล่องพิมพ์ได้ทันที (ไม่ auto-send)
- **Subscription Brand & Model Picker:** เลือก Brand (`Claude`, `Codex`, `Antigravity`, `Auto`) และ Model Preset (`Haiku`, `Sonnet`, `Opus`, `gpt-5.4-mini`, `Gemini 4 Hydrogen / Carbon / Neon` ฯลฯ) จาก Dropdown ใน Settings ได้เลย
- **Daily Digest (Morning / EOD Briefing):** แท็บ **Digest** ใน Side Panel แสดง KPI สรุป, รายการสำคัญ, ตารางประชุมวันนี้ พร้อมปุ่ม **✦ AI Summary** และตั้งเวลาแจ้งเตือน Morning (`09:00`) / EOD (`17:30`) ได้
- **Chrome Side Panel — Proactive Triage Inbox:**
  - เปิดจากปุ่ม **✦ Proactive Triage Inbox** ใน Popup หรือปุ่มใน Floating Pill หรือคีย์ลัด `Option + Shift + I`
  - Draft-first safety: ปุ่ม **Insert Draft** จะวางข้อความในช่องพิมพ์เท่านั้น (**ไม่ auto-send**)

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

## Part 2: Local Relay & Browser Bridge (Zero-Playwright MCP + AI CLI LLM)

### โหมด Local Relay (แนะนำ — 1-Click Setup สำหรับ Non-Tech User)

**วิธีง่ายที่สุด (ไม่ต้องจำคำสั่ง Terminal):**
- **macOS:** ดับเบิลคลิกไฟล์ `installers/Install M365 Lite Relay.command`

> **รองรับเฉพาะ macOS:** ส่วนของ Linux ใน `installers/install.sh` และสคริปต์ Windows (`installers/*.bat`) มีอยู่ใน repo แต่ยังไม่ได้ทดสอบและยังไม่รองรับ ใครช่วยทดสอบแล้วส่ง PR มาได้เลย

Relay รันเป็น background service ผ่าน LaunchAgent (crash แล้วรันใหม่เอง) ไม่มีหน้าต่าง terminal ค้าง หน้าต่างตัวติดตั้งปิดได้เลยเมื่อขึ้น *Done* อัปเดต repo แล้วให้รันตัวติดตั้งซ้ำ ถอนการติดตั้ง: ดับเบิลคลิก `installers/Uninstall M365 Lite Relay.command` (หรือ `./installers/install.sh --uninstall`)

ตัวติดตั้งจะลงทะเบียน Chrome Native Helper + ตั้ง Auto-Start ตอนเปิดเครื่อง + สตาร์ท Relay ให้ทันที จากนั้นสามารถกด **▶ Start / ■ Stop / ↻ Restart / Auto-start / Logs** ได้จากใน Side Panel → ⚙ Settings โดยตรง

**หรือสั่งผ่าน CLI เอง:**
```bash
cd bridge
pnpm install
node ./bin/m365-lite.mjs service install   # ลง Native Helper + เปิด Auto-Start + สตาร์ท Relay
node ./bin/m365-lite.mjs service status    # เช็กสถานะ
node ./bin/m365-lite.mjs service restart   # รีสตาร์ท
node ./bin/m365-lite.mjs service stop      # หยุดการทำงาน
node ./bin/m365-lite.mjs relay             # หรือรันแบบ foreground ใน terminal
```

Local Relay ทำหน้าที่ 2 อย่างพร้อมกัน (ผูกเฉพาะ `127.0.0.1` เพื่อความปลอดภัย):
1. **OpenAI-Compatible CLI LLM (`POST http://127.0.0.1:3865/v1/chat/completions`):** เรียก CLI ที่ติดตั้งไว้บนเครื่อง (`claude`, `codex`, `agy` หรือ `auto`) ให้ Chrome Extension ใช้สรุปข้อความ / ร่างคำตอบ / AI Executive Summary โดยใช้ subscription เดิม
2. **WebSocket Extension Relay (`ws://127.0.0.1:3865/ws`):** เมื่อเปิด `Connect Extension WebSocket to Local Relay` ใน Settings ของ Side Panel ตัว MCP Server และ CLI จะส่งคำสั่งตรงไปที่แท็บ Teams/Outlook ที่เปิดอยู่ใน Chrome ของคุณทันที (ลด RAM และไม่ติด SingletonLock) — และจะ **fallback ไป Playwright อัตโนมัติ** หาก Relay หรือแท็บไม่ได้เปิดอยู่

### โหมด Playwright Standalone (สำรอง / ไม่ต้องเปิด Chrome ทิ้งไว้)

```bash
cd bridge
pnpm install
node ./bin/m365-lite.mjs login
```

- Chrome จะเปิดขึ้นมา 2 แท็บ (**Teams** และ **Outlook**) → Sign in (รวม MFA ขององค์กร) แล้วปิดหน้าต่างเพื่อบันทึก session
- เช็กสถานะ session:
  ```bash
  node ./bin/m365-lite.mjs status
  ```

### ตัวอย่างการใช้งานผ่าน CLI

```bash
# เริ่ม Local Relay (CLI LLM + Extension WebSocket Bridge)
node ./bin/m365-lite.mjs relay

# Teams Chat (1:1 & Group)
node ./bin/m365-lite.mjs teams chats --limit 15
node ./bin/m365-lite.mjs teams read --chat "ชื่อห้องแชท" --limit 20
node ./bin/m365-lite.mjs teams send --chat "ชื่อห้องแชท" --message "ทดสอบ draft"        # Draft-first (ยังไม่ส่ง)
node ./bin/m365-lite.mjs teams send --chat "ชื่อห้องแชท" --message "ส่งจริง" --send      # ส่งจริง

# Outlook Mail (อ่าน / จัดกลุ่ม / จัดการ / โฟลเดอร์ / ตอบกลับ)
node ./bin/m365-lite.mjs mail list --unread --limit 15
node ./bin/m365-lite.mjs mail search --query "invoice"
node ./bin/m365-lite.mjs mail read --index 0
node ./bin/m365-lite.mjs mail folders
node ./bin/m365-lite.mjs mail create-folder --name "Invoices"
node ./bin/m365-lite.mjs mail group --by category --limit 30                   # จัดกลุ่มตาม sender / domain / subject / category / read_status
node ./bin/m365-lite.mjs mail manage --action archive --query "newsletter@" --dry-run
node ./bin/m365-lite.mjs mail manage --action move --folder "Invoices" --query "Invoice"
node ./bin/m365-lite.mjs mail reply --index 0 --body "รับทราบครับ"             # Draft-first (เพิ่ม --send เพื่อส่งจริง)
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
| `m365_status` | เช็กสถานะ login ของ Teams และ Outlook (รองรับทั้ง Extension Relay และ Playwright) |
| `teams_list_chats` | ดึงรายชื่อแชท 1:1 และ Group Chat (กรองด้วย `query` ได้) |
| `teams_read_chat` | อ่านข้อความล่าสุดในห้องแชท |
| `teams_send_message` | ร่างข้อความในแชท (`confirmSend=false` เป็นค่าเริ่มต้น / `true` เพื่อส่ง) |
| `mail_list_emails` | ดูรายการอีเมล (`inbox`, `drafts`, `sent`, `archive`, `deleted`, `junk` หรือชื่อ custom folder + `unreadOnly`) |
| `mail_search_emails` | ค้นหาอีเมล |
| `mail_read_email` | เปิดอ่านเนื้อหาอีเมลทั้ง thread |
| `mail_draft_or_send` | สร้าง Draft อีเมลใหม่ใน Outlook (`confirmSend=false` เป็นค่าเริ่มต้น / `true` เพื่อส่ง) |
| `mail_reply_or_forward` | ตอบกลับ / ตอบทุกคน / ส่งต่ออีเมล (`reply`, `reply_all`, `forward`) แบบ Draft-first (`confirmSend=false`) |
| `mail_list_folders` | แสดงรายชื่อโฟลเดอร์อีเมลทั้งหมดใน Outlook (ทั้ง system และ custom folders) |
| `mail_create_folder` | สร้างโฟลเดอร์ใหม่ใน Outlook สำหรับจัดหมวดหมู่อีเมล |
| `mail_group_emails` | กรองและจัดกลุ่มอีเมลตาม `domain`, `sender`, `category` (alerts / newsletters / approvals / invoices / meetings / direct), `thread`, หรือ `date` |
| `mail_manage_emails` | จัดการอีเมลแบบเดี่ยวหรือชุด (`mark_read`, `mark_unread`, `archive`, `delete`, `flag`, `unflag`, `pin`, `unpin`, `move`, `categorize`) รองรับ `dryRun: true` |
| `calendar_list_events` | ดึงรายการนัดหมายในปฏิทิน (`day`, `workweek`, `week`, `month`) |
| `calendar_create_event` | เตรียมนัดหมาย (`confirmSave=false` เป็นค่าเริ่มต้น / `true` เพื่อบันทึก/ส่ง invite) |
| `m365_debug_dom` | ตรวจจับ DOM landmarks สำหรับแก้ selector ถ้า Microsoft อัปเดตหน้าเว็บ |

---

## ความปลอดภัยและความเป็นส่วนตัว (Privacy & Security Model)

- **Local-First 100%:** ไม่มีการส่งข้อมูลไปยังเซิร์ฟเวอร์กลางของโปรเจกต์ — state ทั้งหมดอยู่ใน IndexedDB / `chrome.storage.local` บนเครื่องของคุณ
- **Loopback Only (`127.0.0.1`):** Local Relay และ WebSocket Bridge ผูกเฉพาะ `127.0.0.1` เท่านั้น ไม่เปิดรับการเชื่อมต่อจากเครือข่ายภายนอก
- **Relay ต้องใช้ Token:** ทุก endpoint ยกเว้น `/health` ต้องแนบ bearer token จาก `~/.config/m365-lite/relay-token` (สร้างอัตโนมัติ สิทธิ์ `0600`) Extension ดึง token ผ่าน Native Helper ถ้าไม่ได้ติดตั้ง helper ให้วาง token ใน Settings → Relay token
- **Draft-First Safety:** คำสั่งส่งข้อความ/ตอบเมล/สร้างนัดหมายทั้งหมดตั้งค่าเริ่มต้นเป็นโหมดร่าง (`confirmSend=false` / `confirmSave=false`) และคำสั่งจัดการเมลรองรับ `dryRun: true`
- อ่านรายละเอียดเพิ่มเติมและวิธีแจ้งช่องโหว่ได้ที่ [SECURITY.md](SECURITY.md)

## การมีส่วนร่วม (Contributing)

ยินดีต้อนรับ PR, Bug Report และการแจ้ง selector เปลี่ยนแปลงเมื่อ Microsoft อัปเดตหน้าเว็บ — อ่านแนวทางได้ที่ [CONTRIBUTING.md](CONTRIBUTING.md) และ [Code of Conduct](CODE_OF_CONDUCT.md)

## Disclaimer & License

- โปรเจกต์นี้เป็นเครื่องมือโอเพนซอร์สอิสระ (unofficial) **ไม่มีส่วนเกี่ยวข้อง ไม่ได้รับการรับรอง หรือสนับสนุนโดย Microsoft Corporation** — Microsoft Teams, Outlook และ Microsoft 365 เป็นเครื่องหมายการค้าของ Microsoft Corporation
- ผู้ใช้งานควรตรวจสอบนโยบาย IT / ความปลอดภัยขององค์กรก่อนใช้งาน browser automation หรือ LLM ภายนอกกับข้อมูลงาน
- **ใช้งานตามความเสี่ยงของผู้ใช้เอง:** ซอฟต์แวร์ให้มาตามสภาพ (as-is) และทำงานผ่านหน้าเว็บ Teams/Outlook ซึ่ง Microsoft เปลี่ยนได้ทุกเมื่อ ตรวจ Draft ทุกครั้งก่อนกดส่ง
- เผยแพร่ภายใต้สัญญาอนุญาต **[MIT License](LICENSE)**
