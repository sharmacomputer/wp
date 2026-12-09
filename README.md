# WhatsApp Auto-Printer (`wp`)

A smart, 100% local Windows automation tool that monitors your selected WhatsApp groups and prints PDFs and images (photos/screenshots) directly to your printers — with **smart crop, front/back duplex, page selection, copies, landscape/portrait, and per-group Color or Black & White settings**.

> **100% Private & Local:** Your documents, WhatsApp session, and print logs never leave your PC. Nothing personal is uploaded to any third-party server.

---

## Visual Setup & Working Flow (एक नज़र में पूरा प्रोसेस)

```mermaid
flowchart TD
    A["1. Open CMD on Windows PC"] --> B["2. Run 1-Line Install Command"]
    B --> C["3. Enter Install Password (Hidden ******)"]
    C --> D["4. Auto-Install Git, Node.js, Python & Pillow"]
    D --> E{"5. Desktop Shortcut?"}
    E -- "N (No Shortcut)" --> F["Use 'waprint' in Normal CMD anytime"]
    E -- "Y (Yes)" --> F

    F --> G["6. Type 'waprint' -> Enter Hub Password -> Press 1"]
    G --> H{"7. Link Official Meta WhatsApp Web"}
    H -- "Option 1" --> I["Scan QR Code on Phone"]
    H -- "Option 2" --> J["Enter 10-Digit Number -> Enter 8-Digit Code"]

    I --> K["8. WhatsApp Connected! (100% Local)"]
    J --> K

    K --> L["9. Setup Groups & Printers in Hub"]
    L --> M["Press 2: Add Group Name"]
    M --> N["Press 6: Set Group Printer + Color or B&W"]
    N --> O["Press 0: Exit (Auto-Runs Hidden in Background)"]

    O --> P["10. Send PDF/Photo in WhatsApp Group"]
    P --> Q["Type: print / crop / front back / landscape / 50 copy"]
    Q --> R["Instant Print Output! (Auto-Starts on Every PC Boot)"]
```

### Password Guide (कौन-सा पासवर्ड कहाँ लगता है?)
1. **Install Password (Hidden):** Only asked once when running the 1-line CMD installer (`i.ps1`) on a new PC.
2. **Hub / QR Password:** Set during installation (`config.json`). Asked only when opening `waprint` (Hub/Settings) or linking a fresh QR/Phone code — **never asked during automatic PC boot**.

---

## English + Hinglish Guide (आसान भाषा में पूरी जानकारी)

### 1. 1-Command Install (किसी भी नए Windows PC पर)
Open **CMD (Command Prompt)** and run:
```bat
powershell "irm raw.githubusercontent.com/sharmacomputer/wp/main/i.ps1|iex"
```
**What happens automatically / यह कमांड क्या करती है:**
1. Asks for the **Install Password** *(hidden `******` while typing)*.
2. Automatically installs **Git, Node.js, Python + Pillow** if missing on that PC.
3. Downloads the project to `%USERPROFILE%\wp` and runs `npm install`.
4. Asks if you want a **Desktop shortcut (`Y/N`, default `N`)** — if `N`, zero shortcuts are created on Desktop and everything runs cleanly from CMD!
5. Sets up global **`waprint`** command in CMD + **Windows Startup Auto-Start** (runs silently in background on every PC boot).

---

### 2. CMD Commands (बिना शॉर्टकट के CMD से कैसे चलाएँ)
Open CMD anywhere on your PC and type:
* **`waprint`** — Open the **All-in-One Hub** (Menu, Settings, QR/Phone Link, Printers)
* **`waprint bg`** — Start silently in background (no window)
* **`waprint log`** — View recent print activity (`service.log`)
* **`waprint stop`** — Stop the background service

> **Tip:** Even if you close the terminal window using **`[X]`** after linking WhatsApp, it automatically hands off to the background so printing keeps running!

---

### 3. WhatsApp Linking (2 तरीके)
Inside the Hub (`waprint` -> Option `1`):
1. **QR Code:** Scan with *WhatsApp > Linked Devices > Link a device*.
2. **Link with Phone Number:** Enter your 10-digit WhatsApp number -> get an 8-digit code -> enter it on your phone under *Linked Devices > Link a device > Link with phone number instead*.

---

### 4. Smart WhatsApp Print Commands (ग्रुप में लिखकर प्रिंट कंट्रोल करें)
Send a PDF or photo with a **Caption**, **Reply** to an older file, or simply send a command **right below** the last file in the group:

| Command / कमांड | What it does / क्या करेगा |
| :--- | :--- |
| `print` / `ok` | Print 1 copy (all pages) |
| `front` | Print **Page 1** only |
| `back` | Print **Page 2** only (works even on an already-printed 2-page PDF!) |
| `front back` / `duplex` | Print **both sides** on 1 sheet |
| `page 2` / `1 page` / `page 1-3` | Print only specific page(s) |
| `10 copy` / `50 copy` | Print exact number of copies (up to 500) |
| `landscape` / `portrait` | Rotate & fit PDF onto A4 Landscape or Portrait |
| `crop` / `clean` / `scan` | Auto-crop dark borders/backgrounds from screenshots or bill photos & fit on A4 |
| `bw` / `color` | Override Color or Black & White for that print |
| `hp` / `brother` / `canon` | Override printer brand for that print |

**Combine commands freely / मिलाकर भी लिख सकते हैं:**
* `crop bw` — Auto-crop photo and print in Black & White
* `front back 5 copy` — 5 copies double-sided
* `landscape 1 page` — Rotate page 1 to Landscape and print

---

### 5. All-in-One Hub Features (`waprint`)
* **Group-Wise Printer & Color/B&W (Option 6):** Use one Color printer for two different groups — e.g., Group A in **Black & White** and Group B in **Color** automatically!
* **Auto Color Detection:** Automatically detects which printers support `[COLOR]` vs `[B&W ONLY]`.
* **Rename Group (Option 12):** Rename a group while automatically preserving its Printer and Color/B&W settings.
* **Command Mode vs Auto-Print All (Option 14):**
  * `WAIT FOR COMMAND` (Default): Waits until you send `print` / `front` / `back` / `crop` / `copy`.
  * `AUTO-PRINT ALL`: Prints every PDF/image in target groups automatically without needing a caption.
* **Auto-Update & Self-Healing:** Checks for `whatsapp-web.js` and `puppeteer` updates every 24h, clears leftover temp files on startup, prunes print logs older than 30 days automatically, and pops up a Windows alert if WhatsApp ever logs out.

---

## Security & Privacy (क्या यह सुरक्षित है? — पूरा सच)

### 1. QR Code / Phone Code लिंक कहाँ होता है? (Official Meta WhatsApp Web)
* **Direct Meta WhatsApp Web:** जब आप QR कोड स्कैन करते हैं या 8-अंकों का फ़ोन कोड डालते हैं, तो यह **सीधे Meta के ऑफिशियल WhatsApp Web (`https://web.whatsapp.com`)** से जुड़ता है — बिल्कुल वैसे ही जैसे आप अपने कंप्यूटर के Chrome ब्राउज़र में `web.whatsapp.com` खोलकर लॉगिन करते हैं।
* **How it works internally:** यह टूल आपके ही कंप्यूटर के अंदर एक लोकल बैकग्राउंड ब्राउज़र (Puppeteer/Chromium) में असली `web.whatsapp.com` खोलता है। बीच में कोई तीसरा या बाहरी सर्वर मौजूद नहीं होता।
* **Full Control on Your Phone:** आप कभी भी अपने फ़ोन के **WhatsApp > Linked Devices** में जाकर इस कनेक्शन को देख सकते हैं और जब चाहें 1 क्लिक में **Log out** कर सकते हैं।

### 2. डेटा सुरक्षा (Zero Third-Party Data Sharing)
* **100% Local Processing:** आपकी चैट, PDF, फ़ोटो और पासवर्ड पूरी तरह आपके अपने PC में रहते हैं — किसी भी क्लाउड या बाहरी सर्वर पर कोई डेटा नहीं भेजा जाता।
* **Only Target Groups:** यह केवल आपके चुने हुए ग्रुप्स के प्रिंट कमांड पढ़ता है; आपकी पर्सनल चैट, OTP या बाकी ग्रुप्स से इसका कोई लेना-देना नहीं होता।
* **Nothing Personal on GitHub:** `.gitignore` blocks `config.json`, `.wwebjs_auth/`, `.wwebjs_cache/`, `printed_log.json`, `service.log`, `temp_prints/`, and `node_modules/`.
* **Password Protected:** Hub settings and initial linking require your Setup Password, and the installer password is stored only as a one-way SHA-256 hash.
