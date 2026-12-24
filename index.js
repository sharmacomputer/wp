const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const dns = require('dns');
const readline = require('readline');
const { execFile } = require('child_process');
const { Client, LocalAuth } = require('whatsapp-web.js');
const qrcode = require('qrcode-terminal');
const ptp = require('pdf-to-printer');
const { PDFDocument, degrees } = require('pdf-lib');

const IS_BACKGROUND = process.argv.includes('--background');
const SKIP_PASS = process.argv.includes('--skip-pass');
const LOG_PATH = path.join(__dirname, 'service.log');

function writeLog(level, msg) {
    const ts = new Date().toISOString();
    const line = `[${ts}] [${level}] ${msg}`;
    if (level === 'ERROR') console.error(msg);
    else if (level === 'WARN') console.warn(msg);
    else console.log(msg);
    try {
        if (fs.existsSync(LOG_PATH) && fs.statSync(LOG_PATH).size > 512 * 1024) {
            fs.writeFileSync(LOG_PATH, '', 'utf-8');
        }
        fs.appendFileSync(LOG_PATH, line + '\n', 'utf-8');
    } catch (e) {}
}

// 1. Load Configuration
const CONFIG_PATH = path.join(__dirname, 'config.json');
let config = {
    targetGroupNames: ['My Print Group'],
    printerName: '',
    colorMode: 'color',
    printMode: 'auto',
    waitForCommand: true,
    setupPassword: '',
    groupSettings: {},
    allowedExtensions: ['.pdf', '.jpg', '.jpeg', '.png', '.xlsx', '.xls', '.csv'],
    autoCleanTempSeconds: 20,
    tempDir: './temp_prints',
    logFile: './printed_log.json'
};

if (fs.existsSync(CONFIG_PATH)) {
    try {
        config = { ...config, ...JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf-8')) };
    } catch (err) {
        writeLog('WARN', `[WARN] Error loading config.json, using defaults: ${err.message}`);
    }
}

const tempDirPath = path.resolve(__dirname, config.tempDir);
if (!fs.existsSync(tempDirPath)) {
    fs.mkdirSync(tempDirPath, { recursive: true });
}

function getFreshConfig() {
    if (fs.existsSync(CONFIG_PATH)) {
        try {
            return { ...config, ...JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf-8')) };
        } catch (err) {
            return config;
        }
    }
    return config;
}

function getGroupPrintRule(currentConfig, chatTitle) {
    const settings = currentConfig.groupSettings || {};
    const matchedKey = Object.keys(settings).find(
        k => k.toLowerCase().trim() === (chatTitle || '').toLowerCase().trim()
    );
    const groupRule = matchedKey ? settings[matchedKey] : null;
    return {
        printerName: (groupRule && groupRule.printerName) ? groupRule.printerName : (currentConfig.printerName || ''),
        colorMode: (groupRule && groupRule.colorMode) ? groupRule.colorMode : (currentConfig.colorMode || 'color')
    };
}

// 2. Duplicate Tracker (printed_log.json)
const logFilePath = path.resolve(__dirname, config.logFile);

function loadPrintLog() {
    if (!fs.existsSync(logFilePath)) {
        return { hashes: {}, messageIds: {} };
    }
    try {
        return JSON.parse(fs.readFileSync(logFilePath, 'utf-8'));
    } catch (e) {
        writeLog('WARN', `[WARN] Error reading print log, creating fresh log: ${e.message}`);
        return { hashes: {}, messageIds: {} };
    }
}

function savePrintLog(logData) {
    try {
        const cutoff = Date.now() - 30 * 86400000;
        if (logData.hashes) {
            for (const [h, info] of Object.entries(logData.hashes)) {
                const t = info && info.printedAt ? Date.parse(info.printedAt) : 0;
                if (t && t < cutoff) delete logData.hashes[h];
            }
        }
        if (logData.messageIds) {
            const keys = Object.keys(logData.messageIds);
            if (keys.length > 2000) {
                for (const k of keys.slice(0, keys.length - 1500)) {
                    delete logData.messageIds[k];
                }
            }
        }
        fs.writeFileSync(logFilePath, JSON.stringify(logData, null, 2), 'utf-8');
    } catch (e) {
        writeLog('ERROR', `[ERROR] Failed to save print log: ${e.message}`);
    }
}

function notifyWindows(title, message) {
    try {
        const safeT = (title || 'WhatsApp Auto Printer').replace(/'/g, "''");
        const safeM = (message || '').replace(/'/g, "''");
        const ps = `$ws = New-Object -ComObject WScript.Shell; $ws.Popup('${safeM}', 12, '${safeT}', 48) | Out-Null`;
        execFile('powershell.exe', ['-NoProfile', '-Command', ps], () => {});
    } catch (e) {}
}

function getPrinterHealth(printerName) {
    return new Promise((resolve) => {
        if (!printerName) return resolve({ online: true });
        const safe = printerName.replace(/'/g, "''");
        const ps = `$p = Get-CimInstance Win32_Printer -Filter "Name='${safe}'" -ErrorAction SilentlyContinue; if ($p) { if ($p.WorkOffline -or $p.PrinterStatus -eq 7) { 'OFFLINE' } else { 'ONLINE' } } else { 'MISSING' }`;
        execFile('powershell.exe', ['-NoProfile', '-Command', ps], { timeout: 5000 }, (err, stdout) => {
            if (err) return resolve({ online: true });
            const res = (stdout || '').trim();
            resolve({ online: res === 'ONLINE', state: res });
        });
    });
}

function calculateHash(buffer) {
    return crypto.createHash('sha256').update(buffer).digest('hex');
}

// 3. Convert Image (JPG/PNG) to A4 PDF for silent printing
async function convertImageToPdf(imageBuffer, mimeType, outputPdfPath) {
    const pdfDoc = await PDFDocument.create();
    let embeddedImage;

    if (mimeType.includes('jpeg') || mimeType.includes('jpg') || (imageBuffer[0] === 0xFF && imageBuffer[1] === 0xD8)) {
        embeddedImage = await pdfDoc.embedJpg(imageBuffer);
    } else if (mimeType.includes('png') || (imageBuffer[0] === 0x89 && imageBuffer[1] === 0x50)) {
        embeddedImage = await pdfDoc.embedPng(imageBuffer);
    } else {
        throw new Error(`Unsupported image format: ${mimeType}`);
    }

    const { width: imgWidth, height: imgHeight } = embeddedImage;
    const isLandscape = imgWidth > imgHeight;
    const pageWidth = isLandscape ? 841.89 : 595.28;
    const pageHeight = isLandscape ? 595.28 : 841.89;
    const page = pdfDoc.addPage([pageWidth, pageHeight]);

    const margin = 20;
    const scale = Math.min((pageWidth - margin * 2) / imgWidth, (pageHeight - margin * 2) / imgHeight);
    const renderWidth = imgWidth * scale;
    const renderHeight = imgHeight * scale;

    page.drawImage(embeddedImage, {
        x: (pageWidth - renderWidth) / 2,
        y: (pageHeight - renderHeight) / 2,
        width: renderWidth,
        height: renderHeight
    });

    const pdfBytes = await pdfDoc.save();
    fs.writeFileSync(outputPdfPath, pdfBytes);
}

// 3b. Native Windows Printer + Color/B&W Picker Popup (when printMode === "ask")
function askPrinterPopup(printerNames, defaultPrinter, defaultColorMode, docLabel) {
    return new Promise((resolve) => {
        const safePrinters = printerNames.map(p => `'${p.replace(/'/g, "''")}'`).join(',');
        const safeDefault = (defaultPrinter || '').replace(/'/g, "''");
        const safeLabel = (docLabel || 'WhatsApp Document').replace(/'/g, "''").slice(0, 60);
        const isBw = defaultColorMode === 'bw' ? '$true' : '$false';

        const psScript = `
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$form = New-Object System.Windows.Forms.Form
$form.Text = 'Select Printer & Color Mode'
$form.Size = New-Object System.Drawing.Size(450, 355)
$form.StartPosition = 'CenterScreen'
$form.TopMost = $true
$form.FormBorderStyle = 'FixedDialog'
$form.MaximizeBox = $false
$form.MinimizeBox = $false

$lbl = New-Object System.Windows.Forms.Label
$lbl.Text = 'New file: ${safeLabel}'
$lbl.Location = New-Object System.Drawing.Point(15, 12)
$lbl.Size = New-Object System.Drawing.Size(405, 25)
$lbl.Font = New-Object System.Drawing.Font('Segoe UI', 9.5, [System.Drawing.FontStyle]::Bold)
$form.Controls.Add($lbl)

$list = New-Object System.Windows.Forms.ListBox
$list.Location = New-Object System.Drawing.Point(15, 42)
$list.Size = New-Object System.Drawing.Size(405, 180)
$list.Font = New-Object System.Drawing.Font('Segoe UI', 10)
@(${safePrinters}) | ForEach-Object { [void]$list.Items.Add($_) }
$idx = $list.Items.IndexOf('${safeDefault}')
if ($idx -ge 0) { $list.SelectedIndex = $idx } elseif ($list.Items.Count -gt 0) { $list.SelectedIndex = 0 }
$list.Add_DoubleClick({ $form.DialogResult = [System.Windows.Forms.DialogResult]::OK; $form.Close() })
$form.Controls.Add($list)

$chkBw = New-Object System.Windows.Forms.CheckBox
$chkBw.Text = 'Print in Black & White (Monochrome)'
$chkBw.Location = New-Object System.Drawing.Point(15, 232)
$chkBw.Size = New-Object System.Drawing.Size(320, 24)
$chkBw.Font = New-Object System.Drawing.Font('Segoe UI', 9.5)
$chkBw.Checked = ${isBw}
$form.Controls.Add($chkBw)

$btnPrint = New-Object System.Windows.Forms.Button
$btnPrint.Text = 'Print Now'
$btnPrint.Location = New-Object System.Drawing.Point(220, 268)
$btnPrint.Size = New-Object System.Drawing.Size(100, 32)
$btnPrint.DialogResult = [System.Windows.Forms.DialogResult]::OK
$form.AcceptButton = $btnPrint
$form.Controls.Add($btnPrint)

$btnSkip = New-Object System.Windows.Forms.Button
$btnSkip.Text = 'Skip'
$btnSkip.Location = New-Object System.Drawing.Point(330, 268)
$btnSkip.Size = New-Object System.Drawing.Size(90, 32)
$btnSkip.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
$form.CancelButton = $btnSkip
$form.Controls.Add($btnSkip)

$res = $form.ShowDialog()
if ($res -eq [System.Windows.Forms.DialogResult]::OK -and $list.SelectedItem) {
    $mode = if ($chkBw.Checked) { 'bw' } else { 'color' }
    Write-Output ($list.SelectedItem.ToString() + '|' + $mode)
}
`;
        const tmpPs1 = path.join(tempDirPath, `pick_${Date.now()}.ps1`);
        fs.writeFileSync(tmpPs1, psScript, 'utf-8');
        execFile('powershell.exe', ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', tmpPs1], (err, stdout) => {
            try { fs.unlinkSync(tmpPs1); } catch (e) {}
            const out = (stdout || '').trim();
            if (!out) return resolve(null);
            const parts = out.split('|');
            resolve({ printer: parts[0], colorMode: parts[1] || 'color' });
        });
    });
}

// 3c. Parse WhatsApp Caption / Reply Print Commands
function parsePrintCommand(rawText) {
    const text = (rawText || '').toLowerCase().trim();
    if (!text) return { hasCommand: false };

    const cmd = {
        hasCommand: false,
        copies: null,
        pages: null,
        side: null,
        orientation: null,
        crop: false,
        colorMode: null,
        printerKeyword: null
    };

    // Copies: "50 copy", "5 copies", "copy 10", "10x"
    const copyMatch = text.match(/(\d+)\s*(?:copy|copies|x)\b/) || text.match(/\b(?:copy|copies)\s*[:=-]?\s*(\d+)/);
    if (copyMatch) {
        const n = Math.min(Math.max(parseInt(copyMatch[1], 10), 1), 500);
        cmd.copies = n;
        cmd.hasCommand = true;
    }

    // Front & Back / Duplex vs Front (Page 1) vs Back (Page 2)
    const hasFront = /\bfront\b/.test(text);
    const hasBack = /\bback\b/.test(text);
    if ((hasFront && hasBack) || /\b(?:both\s*side|2\s*side|duplex)\b/.test(text)) {
        cmd.side = 'duplex';
        cmd.hasCommand = true;
    } else if (hasFront) {
        cmd.pages = '1';
        cmd.hasCommand = true;
    } else if (hasBack) {
        cmd.pages = '2';
        cmd.hasCommand = true;
    }

    // Explicit Pages: "page 2", "pages 1-3", "p 1", OR "1 page", "2 page"
    const pageMatch = text.match(/\b(?:pages?|pg|p)\s*[:=-]?\s*(\d+(?:\s*[-,]\s*\d+)*)/)
        || text.match(/\b(\d+(?:\s*[-,]\s*\d+)*)\s*(?:pages?|pg)\b/);
    if (pageMatch) {
        cmd.pages = pageMatch[1].replace(/\s+/g, '');
        cmd.hasCommand = true;
    }

    // Orientation: "portrait" or "landscape" (including common typos like lanscape/landsacpe/landcap/potrait)
    if (/\b(?:land[a-z]{0,7}|lansc?a?pe?|lnd|horizontal|aada)\b/.test(text)) {
        cmd.orientation = 'landscape';
        cmd.hasCommand = true;
    } else if (/\b(?:po[rt]*rait|port|vertical|khada)\b/.test(text)) {
        cmd.orientation = 'portrait';
        cmd.hasCommand = true;
    }

    // Color / B&W override
    if (/\b(?:bw|b&w|black|mono|monochrome)\b/.test(text)) {
        cmd.colorMode = 'bw';
        cmd.hasCommand = true;
    } else if (/\b(?:color|colour)\b/.test(text)) {
        cmd.colorMode = 'color';
        cmd.hasCommand = true;
    }

    // Printer keyword override
    const pMatch = text.match(/\b(brother|hp|canon)\b/);
    if (pMatch) {
        cmd.printerKeyword = pMatch[1];
        cmd.hasCommand = true;
    }

    // Smart Auto-Crop for photos/screenshots: "crop", "clean", "scan"
    if (/\b(?:crop|clean|scan|cut)\b/.test(text)) {
        cmd.crop = true;
        cmd.hasCommand = true;
    }

    // Fit entire sheet/document onto 1 page: "fit", "autofit"
    if (/\b(?:fit|autofit)\b/.test(text)) {
        cmd.fit = true;
        cmd.hasCommand = true;
    }

    // Generic print trigger
    if (/\b(?:print|ok|yes|nikal|nikalo)\b/.test(text)) {
        cmd.hasCommand = true;
    }

    return cmd;
}

async function applyPdfOrientation(pdfFilePath, targetOrientation) {
    if (!targetOrientation) return;
    try {
        const bytes = fs.readFileSync(pdfFilePath);
        const srcDoc = await PDFDocument.load(bytes);
        const outDoc = await PDFDocument.create();
        const srcPages = srcDoc.getPages();
        const embeddedPages = await outDoc.embedPdf(srcDoc, srcPages.map((_, i) => i));

        const A4_W = 595.28;
        const A4_H = 841.89;
        const margin = 15;

        for (let i = 0; i < srcPages.length; i++) {
            const srcPage = srcPages[i];
            const emb = embeddedPages[i];
            const { width, height } = srcPage.getSize();
            const angle = (srcPage.getRotation().angle || 0) % 360;
            const effW = (angle === 90 || angle === 270) ? height : width;
            const effH = (angle === 90 || angle === 270) ? width : height;

            const newPage = outDoc.addPage([A4_W, A4_H]);
            const needRotate = (targetOrientation === 'landscape' && effW < effH) ||
                               (targetOrientation === 'portrait' && effW > effH);

            if (needRotate) {
                const scale = Math.min((A4_H - margin * 2) / emb.width, (A4_W - margin * 2) / emb.height);
                const drawW = emb.width * scale;
                const drawH = emb.height * scale;
                newPage.drawPage(emb, {
                    x: (A4_W + drawH) / 2,
                    y: (A4_H - drawW) / 2,
                    width: drawW,
                    height: drawH,
                    rotate: degrees(90)
                });
            } else {
                const scale = Math.min((A4_W - margin * 2) / emb.width, (A4_H - margin * 2) / emb.height);
                const drawW = emb.width * scale;
                const drawH = emb.height * scale;
                newPage.drawPage(emb, {
                    x: (A4_W - drawW) / 2,
                    y: (A4_H - drawH) / 2,
                    width: drawW,
                    height: drawH
                });
            }
        }
        fs.writeFileSync(pdfFilePath, await outDoc.save());
    } catch (e) {
        writeLog('WARN', `[WARN] Could not rotate PDF orientation: ${e.message}`);
    }
}

// 4. Send to Printer (supports group-wise printer, Color/B&W, copies, pages, duplex, and auto/ask modes)
async function silentPrint(pdfFilePath, chatTitle, docLabel, cmdOpts = {}) {
    const currentConfig = getFreshConfig();
    const rule = getGroupPrintRule(currentConfig, chatTitle);
    const printOptions = {
        monochrome: (cmdOpts.colorMode || rule.colorMode) === 'bw'
    };
    if (cmdOpts.copies && cmdOpts.copies > 1) printOptions.copies = cmdOpts.copies;
    if (cmdOpts.pages) printOptions.pages = cmdOpts.pages;
    if (cmdOpts.side) printOptions.side = cmdOpts.side;
    if (cmdOpts.orientation) {
        await applyPdfOrientation(pdfFilePath, cmdOpts.orientation);
        printOptions.scale = 'fit';
    } else if (cmdOpts.fit) {
        printOptions.scale = 'fit';
    }

    try {
        const availablePrinters = await ptp.getPrinters();
        const availableList = availablePrinters.map(p => p.name || p.deviceId).filter(Boolean);
        let desired = (rule.printerName || '').trim();
        if (cmdOpts.printerKeyword) {
            const kwMatch = availableList.find(name => name.toLowerCase().includes(cmdOpts.printerKeyword));
            if (kwMatch) desired = kwMatch;
        }
        const matched = desired ? availableList.find(name => name.toLowerCase() === desired.toLowerCase()) : null;

        if (currentConfig.printMode === 'ask' && availableList.length > 0) {
            writeLog('INFO', `[ASK MODE] Waiting for printer selection for: ${docLabel}...`);
            const chosen = await askPrinterPopup(availableList, matched || availableList[0], cmdOpts.colorMode || rule.colorMode, docLabel);
            if (!chosen) {
                writeLog('INFO', '[SKIP] Print skipped by user.');
                return false;
            }
            printOptions.printer = chosen.printer;
            printOptions.monochrome = chosen.colorMode === 'bw';
        } else if (matched) {
            let chosenPrinter = matched;
            const health = await getPrinterHealth(chosenPrinter);
            if (!health.online) {
                if (chosenPrinter.toLowerCase().includes('hp smart tank') && chosenPrinter.toLowerCase().includes('wi-fi')) {
                    const usbFallback = availableList.find(n => n.toLowerCase().includes('hp smart tank') && n.toLowerCase().includes('usb'));
                    if (usbFallback && (await getPrinterHealth(usbFallback)).online) {
                        writeLog('WARN', `[FALLBACK] "${chosenPrinter}" is offline -> Switching automatically to "${usbFallback}".`);
                        chosenPrinter = usbFallback;
                    }
                } else if (chosenPrinter.toLowerCase().includes('hp smart tank') && chosenPrinter.toLowerCase().includes('usb')) {
                    const wifiFallback = availableList.find(n => n.toLowerCase().includes('hp smart tank') && n.toLowerCase().includes('wi-fi'));
                    if (wifiFallback && (await getPrinterHealth(wifiFallback)).online) {
                        writeLog('WARN', `[FALLBACK] "${chosenPrinter}" is offline -> Switching automatically to "${wifiFallback}".`);
                        chosenPrinter = wifiFallback;
                    }
                }
            }
            printOptions.printer = chosenPrinter;
        } else if (desired) {
            writeLog('INFO', `[INFO] Printer "${desired}" not found on this PC. Using Windows Default printer.`);
        }
    } catch (err) {
        // Fallback to Windows default printer
    }

    const modeLabel = printOptions.monochrome ? 'Black & White' : 'Color';
    const extra = [
        printOptions.copies ? `Copies=${printOptions.copies}` : 'Copies=1',
        printOptions.pages ? `Pages=${printOptions.pages}` : 'Pages=All',
        printOptions.side ? `Side=${printOptions.side}` : '',
        cmdOpts.orientation ? `Orient=${cmdOpts.orientation}` : ''
    ].filter(Boolean).join(', ');
    writeLog('INFO', `[PRINTING] Sending to: ${printOptions.printer || 'Windows Default Printer'} (${modeLabel}, ${extra})...`);
    await ptp.print(pdfFilePath, printOptions);
    writeLog('INFO', '[OK] Print job submitted to Print Spooler successfully!');
    return true;
}

const PID_PATH = path.join(__dirname, 'service.pid');

function isPidAlive(pid) {
    try {
        process.kill(pid, 0);
        return true;
    } catch (e) {
        return false;
    }
}

async function acquireSingleInstanceLock() {
    if (fs.existsSync(PID_PATH)) {
        const oldPid = parseInt(fs.readFileSync(PID_PATH, 'utf-8').trim(), 10);
        if (oldPid && oldPid !== process.pid && isPidAlive(oldPid)) {
            if (IS_BACKGROUND) {
                writeLog('INFO', `[INFO] Auto-Printer is already running (PID ${oldPid}). Skipping duplicate launch.`);
                process.exit(0);
            } else {
                writeLog('INFO', `[INFO] Stopping existing background instance (PID ${oldPid})...`);
                try { process.kill(oldPid); } catch (e) {}
                await new Promise(r => setTimeout(r, 1500));
            }
        }
    }
    try { fs.writeFileSync(PID_PATH, String(process.pid), 'utf-8'); } catch (e) {}
    // Kill any leftover orphaned Puppeteer Chrome processes from a prior crash
    await new Promise((res) => {
        execFile('powershell.exe', ['-NoProfile', '-Command', "Get-Process -Name chrome -ErrorAction SilentlyContinue | Where-Object { $_.Path -like '*puppeteer*' } | Stop-Process -Force -ErrorAction SilentlyContinue"], { timeout: 5000 }, () => res());
    });
}

async function waitForInternet(maxSeconds = 30) {
    for (let i = 0; i < maxSeconds; i += 2) {
        const ok = await new Promise((res) => {
            dns.lookup('web.whatsapp.com', (err) => res(!err));
        });
        if (ok) return true;
        if (i === 0) writeLog('INFO', '[NET] Waiting for internet connection...');
        await new Promise(r => setTimeout(r, 2000));
    }
    return false;
}

// Clean stale Chromium lock files and leftover temp files older than 1 hour
function removeStaleLocks() {
    const lockFiles = [
        path.join(__dirname, '.wwebjs_auth', 'session', 'SingletonLock'),
        path.join(__dirname, '.wwebjs_auth', 'session', 'SingletonCookie'),
        path.join(__dirname, '.wwebjs_auth', 'session', 'SingletonSocket')
    ];
    for (const f of lockFiles) {
        try {
            if (fs.existsSync(f)) fs.unlinkSync(f);
        } catch (e) {}
    }
    try {
        const cutoff = Date.now() - 3600 * 1000;
        for (const name of fs.readdirSync(tempDirPath)) {
            const fp = path.join(tempDirPath, name);
            try {
                if (fs.statSync(fp).mtimeMs < cutoff) fs.unlinkSync(fp);
            } catch (e) {}
        }
    } catch (e) {}
}

function getPrinterColorSupport(printerName) {
    return new Promise((resolve) => {
        if (!printerName) return resolve(true);
        const safe = printerName.replace(/'/g, "''");
        const cmd = `$p = Get-CimInstance Win32_Printer -Filter "Name='${safe}'" -ErrorAction SilentlyContinue; if ($p -and $p.CapabilityDescriptions) { ($p.CapabilityDescriptions -contains 'Color') } else { $true }`;
        execFile('powershell.exe', ['-NoProfile', '-Command', cmd], { timeout: 5000 }, (err, stdout) => {
            if (err) return resolve(true);
            resolve((stdout || '').trim().toLowerCase() === 'true');
        });
    });
}

const LINKED_MARKER = path.join(__dirname, '.wwebjs_auth', '.linked_ok');

async function promptSetupPasswordAndLinkMethod() {
    const authExists = fs.existsSync(LINKED_MARKER);
    if (authExists) return { linkMode: 'qr', phoneNumber: null };

    if (IS_BACKGROUND) {
        writeLog('WARN', '[WARN] WhatsApp not linked yet. Open WhatsApp Auto Printer from Desktop to enter password and link.');
        process.exit(0);
    }

    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    const ask = (q) => new Promise((res) => rl.question(q, res));

    const expected = String(config.setupPassword || '').trim();
    if (!SKIP_PASS && expected) {
        console.log('====================================================');
        console.log('  SECURITY CHECK BEFORE WHATSAPP LINKING');
        console.log('====================================================');
        let ok = false;
        for (let attempt = 1; attempt <= 3; attempt++) {
            const entered = (await ask(`Enter Setup Password (Attempt ${attempt}/3): `)).trim();
            if (entered === expected) {
                console.log('[OK] Password verified!\n');
                ok = true;
                break;
            }
            console.log('[ERROR] Incorrect password.');
        }
        if (!ok) {
            rl.close();
            console.log('[LOCKED] Too many wrong attempts. Exiting.');
            process.exit(1);
        }
    }

    console.log('====================================================');
    console.log('  CHOOSE WHATSAPP LINK METHOD');
    console.log('====================================================');
    console.log('  1. QR Code (Scan with WhatsApp camera)');
    console.log('  2. Link with Phone Number (Get 8-digit pairing code)');
    const choice = (await ask('Choose (1 or 2, default 1): ')).trim();
    let phoneNumber = null;
    if (choice === '2') {
        const raw = (await ask('Enter WhatsApp Number (10-digit or with 91, e.g. 9876543210): ')).replace(/\D/g, '');
        if (raw.length === 10) {
            phoneNumber = '91' + raw;
        } else if (raw.length >= 11) {
            phoneNumber = raw;
        } else {
            console.log('[WARN] Invalid phone number, falling back to QR Code.');
        }
    }
    rl.close();
    console.log('');
    return { linkMode: phoneNumber ? 'phone' : 'qr', phoneNumber };
}

let client = null;

async function main() {
    const linkOpts = await promptSetupPasswordAndLinkMethod();
    await acquireSingleInstanceLock();
    if (!fs.existsSync(LINKED_MARKER)) {
        try { fs.rmSync(path.join(__dirname, '.wwebjs_auth'), { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
        try { fs.rmSync(path.join(__dirname, '.wwebjs_cache'), { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
    }
    removeStaleLocks();
    await waitForInternet(30);

    const defaultSupportsColor = await getPrinterColorSupport(config.printerName);
    const colorLabel = !defaultSupportsColor ? 'B&W Only' : (config.colorMode === 'bw' ? 'B&W Mode' : 'Color');

    writeLog('INFO', '====================================================');
    writeLog('INFO', '  WHATSAPP AUTO-PRINTER STARTING...');
    writeLog('INFO', `  Mode           : ${IS_BACKGROUND ? 'BACKGROUND (Hidden)' : 'INTERACTIVE'}`);
    writeLog('INFO', `  Target Groups  : ${config.targetGroupNames.join(', ')}`);
    writeLog('INFO', `  Default Printer: ${config.printerName || 'Windows Default'} (${colorLabel})`);
    writeLog('INFO', `  Print Mode     : ${(config.printMode === 'ask') ? 'ASK (Select at print time)' : 'AUTO (Silent print)'}`);
    writeLog('INFO', '====================================================');

    const clientOptions = {
        authStrategy: new LocalAuth({
            dataPath: path.join(__dirname, '.wwebjs_auth')
        }),
        webVersionCache: { type: 'local' },
        authTimeoutMs: 60000,
        puppeteer: {
            headless: 'new',
            args: [
                '--no-sandbox',
                '--disable-setuid-sandbox',
                '--disable-dev-shm-usage',
                '--disable-extensions',
                '--no-first-run'
            ]
        }
    };
    if (linkOpts.linkMode === 'phone' && linkOpts.phoneNumber) {
        writeLog('INFO', `[PAIR] Requesting pairing code for +${linkOpts.phoneNumber}...`);
        clientOptions.pairWithPhoneNumber = {
            phoneNumber: linkOpts.phoneNumber,
            showNotification: true,
            intervalMs: 180000
        };
    }

    client = new Client(clientOptions);

    client.on('code', (code) => {
        const formatted = code.length === 8 ? `${code.slice(0, 4)}-${code.slice(4)}` : code;
        writeLog('INFO', `[PAIRING CODE] Code generated: ${formatted}`);
        console.log('\n====================================================');
        console.log('  OFFICIAL META WHATSAPP WEB: https://web.whatsapp.com');
        console.log('  WHATSAPP PHONE LINKING CODE (100% Local & Direct):');
        console.log(`  >>>   ${formatted}   <<<`);
        console.log('  Open WhatsApp on phone > Linked Devices > Link a device');
        console.log('  > Tap "Link with phone number instead" and enter this code.');
        console.log('====================================================\n');
    });

    client.on('qr', (qr) => {
        writeLog('INFO', '[QR] QR code generated, waiting for mobile scan...');
        console.log('\n[SAFE] Official Meta WhatsApp Web: https://web.whatsapp.com (100% Local & Direct)');
        console.log('[QR] Scan this QR code from WhatsApp > Linked Devices > Link a device:');
        qrcode.generate(qr, { small: true });
    });

    let readyTimer = null;

    client.on('loading_screen', (percent, message) => {
        if (percent === 0 || percent === 50 || percent === 100) {
            writeLog('INFO', `[LOAD] WhatsApp loading: ${percent}% (${message || ''})`);
        }
    });

    client.on('authenticated', () => {
        try { fs.writeFileSync(LINKED_MARKER, new Date().toISOString(), 'utf-8'); } catch (e) {}
        writeLog('INFO', '[OK] WhatsApp authenticated! Session saved.');
        if (readyTimer) clearTimeout(readyTimer);
        readyTimer = setTimeout(async () => {
            writeLog('WARN', '[WARN] Ready event timed out after auth. Closing browser and restarting...');
            try { if (client) await client.destroy(); } catch (e) {}
            try { if (fs.existsSync(PID_PATH)) fs.unlinkSync(PID_PATH); } catch (e) {}
            process.exit(42);
        }, 45000);
    });

    client.on('ready', () => {
        if (readyTimer) { clearTimeout(readyTimer); readyTimer = null; }
        writeLog('INFO', '[READY] WhatsApp connected! Monitoring target groups in background...');
    });

    client.on('auth_failure', async (msg) => {
        writeLog('ERROR', `[ERROR] Authentication failed: ${msg}`);
        notifyWindows('WhatsApp Auto Printer', 'WhatsApp disconnected! Open WhatsApp Auto Printer from Desktop to relink.');
        try { if (client) await client.destroy(); } catch (e) {}
        try { fs.rmSync(path.join(__dirname, '.wwebjs_auth'), { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
        try { fs.rmSync(path.join(__dirname, '.wwebjs_cache'), { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
        setTimeout(() => process.exit(42), 1000);
    });

    client.on('disconnected', async (reason) => {
        writeLog('WARN', `[WARN] WhatsApp disconnected (Reason: ${reason})`);
        if (String(reason).toUpperCase() === 'LOGOUT') {
            notifyWindows('WhatsApp Auto Printer', 'WhatsApp logged out! Open WhatsApp Auto Printer from Desktop to scan QR again.');
            try { if (client) await client.destroy(); } catch (e) {}
            try { fs.rmSync(path.join(__dirname, '.wwebjs_auth'), { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
        }
        try { if (fs.existsSync(PID_PATH)) fs.unlinkSync(PID_PATH); } catch (e) {}
        setTimeout(() => process.exit(42), 1500);
    });

    const lastMediaByChat = {};
    const botSentMessageIds = new Set();
    let printQueueChain = Promise.resolve();
    let queueDepth = 0;

    function enqueuePrintJob(jobLabel, taskFn) {
        queueDepth++;
        if (queueDepth > 1) {
            writeLog('INFO', `[QUEUE] Queued (${queueDepth - 1} job(s) ahead): ${jobLabel}`);
        }
        const run = async () => {
            try {
                await taskFn();
            } finally {
                queueDepth = Math.max(0, queueDepth - 1);
            }
        };
        printQueueChain = printQueueChain.then(run, run);
        return printQueueChain;
    }

    client.on('message_create', async (msg) => {
        try {
            const rawBody = (msg.body || '').trim();
            if (botSentMessageIds.has(msg.id.id) || rawBody.startsWith('🤖') || rawBody.startsWith('✅')) {
                return;
            }
            const currentConfig = getFreshConfig();
            const chat = await msg.getChat();
            const chatTitle = (chat.name || '').trim();

            const isTargetGroup = chat.isGroup && (currentConfig.targetGroupNames || []).some((target) => {
                const t = target.toLowerCase().trim();
                const c = chatTitle.toLowerCase().trim();
                return t.length > 0 && (c === t || (t.length >= 3 && c.includes(t)));
            });

            if (!isTargetGroup) return;

            writeLog('INFO', `[MSG] Group [${chatTitle}] new message (HasMedia: ${msg.hasMedia ? 'Yes' : 'No'}, Reply: ${msg.hasQuotedMsg ? 'Yes' : 'No'})`);

            if (msg.hasMedia) {
                lastMediaByChat[chatTitle] = msg;
            }

            const cmd = parsePrintCommand(msg.body);
            let mediaMsg = msg.hasMedia ? msg : null;
            let isReplyReprint = false;

            // If user replied to an earlier media message OR sent a follow-up command message right below the last PDF/photo
            if (!mediaMsg && cmd.hasCommand) {
                if (msg.hasQuotedMsg) {
                    const quoted = await msg.getQuotedMessage();
                    if (quoted && quoted.hasMedia) {
                        mediaMsg = quoted;
                        isReplyReprint = true;
                        writeLog('INFO', `[REPLY] Found quoted media message for command: "${msg.body}"`);
                    }
                } else if (lastMediaByChat[chatTitle]) {
                    mediaMsg = lastMediaByChat[chatTitle];
                    isReplyReprint = true;
                    writeLog('INFO', `[FOLLOW-UP] Using latest media in [${chatTitle}] for command: "${msg.body}"`);
                }
            }

            if (!mediaMsg) return;

            // In Wait-For-Command mode, do NOT print plain media unless a command is present in caption/reply
            if (currentConfig.waitForCommand && !cmd.hasCommand) {
                writeLog('INFO', '[WAIT] Media received without command. Waiting for reply command (print / front / back / copy)...');
                try {
                    const media = await mediaMsg.downloadMedia();
                    const mime = ((media && media.mimetype) || '').toLowerCase();
                    const origName = ((media && media.filename) || '').toLowerCase();
                    let ext = '';
                    if (mime.includes('pdf') || origName.endsWith('.pdf')) ext = '.pdf';
                    else if (mime.includes('jpeg') || mime.includes('jpg') || origName.endsWith('.jpg') || origName.endsWith('.jpeg')) ext = '.jpg';
                    else if (mime.includes('png') || origName.endsWith('.png')) ext = '.png';
                    else if (mime.includes('spreadsheetml') || origName.endsWith('.xlsx')) ext = '.xlsx';
                    else if (mime.includes('ms-excel') || origName.endsWith('.xls')) ext = '.xls';
                    else if (mime.includes('csv') || origName.endsWith('.csv')) ext = '.csv';

                    if (ext && currentConfig.allowedExtensions.includes(ext)) {
                        let promptText = '🤖 File mil gayi! Kitni copy aur kaise print karna hai?\nReply karein: print | 2 copy | crop | landscape | color | bw';
                        if (ext === '.pdf' && media && media.data) {
                            try {
                                const doc = await PDFDocument.load(Buffer.from(media.data, 'base64'));
                                const count = doc.getPageCount();
                                promptText = `🤖 PDF mil gayi (${count} page${count > 1 ? 's' : ''})! Kitne page ya copy print karne hain?\nReply karein: print | 2 copy | page 1-${count} | front | back | landscape | color | bw`;
                            } catch (e) {
                                promptText = '🤖 PDF mil gayi! Kitne page ya copy print karne hain?\nReply karein: print | 2 copy | page 1-2 | front | back | landscape | color | bw';
                            }
                        } else if (ext === '.xlsx' || ext === '.xls' || ext === '.csv') {
                            promptText = '🤖 Excel file mil gayi! Kitni copy aur kaise print karna hai?\nReply karein: print | 2 copy | landscape | portrait | color | bw';
                        }
                        const sent = await msg.reply(promptText);
                        if (sent && sent.id && sent.id.id) botSentMessageIds.add(sent.id.id);
                    }
                } catch (replyErr) {
                    writeLog('WARN', `[WARN] Could not send group prompt reply: ${replyErr.message}`);
                }
                return;
            }

            await enqueuePrintJob(`${chatTitle} (${msg.id.id})`, async () => {
                const jobConfig = getFreshConfig();
                writeLog('INFO', `[MEDIA] Downloading attachment from [${chatTitle}] (MsgID: ${msg.id.id})...`);
                const media = await mediaMsg.downloadMedia();
                if (!media || !media.data) {
                    writeLog('WARN', '[WARN] Could not download media data, skipping.');
                    return;
                }

                const buffer = Buffer.from(media.data, 'base64');
                const fileHash = calculateHash(buffer);
                const printLog = loadPrintLog();

                // Prevent duplicate of the exact same messageId; allow reprinting same file if explicit command/reply is used
                if (printLog.messageIds[msg.id.id] || (!cmd.hasCommand && printLog.hashes[fileHash])) {
                    writeLog('INFO', `[SKIP] Already printed earlier (MsgID: ${msg.id.id}).`);
                    return;
                }

                const mime = (media.mimetype || '').toLowerCase();
                const origName = (media.filename || '').toLowerCase();
                let extension = '';
                if (mime.includes('pdf') || origName.endsWith('.pdf')) extension = '.pdf';
                else if (mime.includes('jpeg') || mime.includes('jpg') || origName.endsWith('.jpg') || origName.endsWith('.jpeg')) extension = '.jpg';
                else if (mime.includes('png') || origName.endsWith('.png')) extension = '.png';
                else if (mime.includes('spreadsheetml') || origName.endsWith('.xlsx')) extension = '.xlsx';
                else if (mime.includes('ms-excel') || origName.endsWith('.xls')) extension = '.xls';
                else if (mime.includes('csv') || origName.endsWith('.csv')) extension = '.csv';

                if (!jobConfig.allowedExtensions.includes(extension)) {
                    writeLog('INFO', `[INFO] Unsupported file type (${mime}), allowed: ${jobConfig.allowedExtensions.join(', ')}`);
                    return;
                }

                const timestamp = `${Date.now()}_${Math.random().toString(36).slice(2, 6)}`;
                const rawFileName = `doc_${timestamp}${extension}`;
                const finalPdfName = `doc_${timestamp}_ready.pdf`;
                const finalPdfPath = path.join(tempDirPath, finalPdfName);
                const displayName = media.filename || rawFileName;

                let printed = false;
                if (extension === '.pdf') {
                    fs.writeFileSync(finalPdfPath, buffer);
                    writeLog('INFO', `[PDF] Received: ${displayName}`);
                    printed = await silentPrint(finalPdfPath, chatTitle, `${chatTitle} - ${displayName}`, cmd);
                } else if (extension === '.xlsx' || extension === '.xls' || extension === '.csv') {
                    const rawExcelPath = path.join(tempDirPath, rawFileName);
                    try {
                        fs.writeFileSync(rawExcelPath, buffer);
                        const rule = getGroupPrintRule(jobConfig, chatTitle);
                        let targetPrinter = (rule.printerName || '').trim();
                        if (cmd.printerKeyword) {
                            try {
                                const avail = await ptp.getPrinters();
                                const kw = avail.map(p => p.name || p.deviceId).filter(Boolean).find(n => n.toLowerCase().includes(cmd.printerKeyword));
                                if (kw) targetPrinter = kw;
                            } catch (e) {}
                        }
                        const isBw = (cmd.colorMode || rule.colorMode) === 'bw';
                        writeLog('INFO', `[EXCEL] Received (${extension}): ${displayName} -> Direct Excel Print on ${targetPrinter || 'Default'} (${isBw ? 'B&W' : 'Color'}, Orient=${cmd.orientation || 'auto'})...`);
                        await new Promise((res, rej) => {
                            execFile('powershell', [
                                '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File',
                                path.join(__dirname, 'excel_to_pdf.ps1'),
                                '-InputPath', rawExcelPath,
                                '-DirectPrint',
                                '-PrinterName', targetPrinter,
                                '-Copies', String(cmd.copies || 1),
                                '-Pages', cmd.pages || '',
                                '-Monochrome', isBw ? 'true' : 'false',
                                '-Orientation', cmd.orientation || 'auto',
                                '-FitTall', cmd.fit ? '1' : 'auto'
                            ], { timeout: 60000 }, (err, stdout, stderr) => {
                                if (err) return rej(new Error(stderr || err.message));
                                writeLog('INFO', `[EXCEL] ${(stdout || '').trim()}`);
                                res();
                            });
                        });
                        printed = true;
                        writeLog('INFO', '[OK] Excel printed directly via Microsoft Excel!');
                    } finally {
                        try { if (fs.existsSync(rawExcelPath)) fs.unlinkSync(rawExcelPath); } catch (e) {}
                    }
                } else {
                    let imgBuffer = buffer;
                    let imgMime = mime;
                    if (cmd.crop) {
                        const rawImgPath = path.join(tempDirPath, `raw_${timestamp}${extension}`);
                        const croppedImgPath = path.join(tempDirPath, `crop_${timestamp}.jpg`);
                        try {
                            fs.writeFileSync(rawImgPath, buffer);
                            await new Promise((res, rej) => {
                                execFile('python', [path.join(__dirname, 'smart_crop.py'), rawImgPath, croppedImgPath], { timeout: 20000 }, (err, stdout) => {
                                    if (err) return rej(err);
                                    writeLog('INFO', `[CROP] ${(stdout || '').trim()}`);
                                    res();
                                });
                            });
                            if (fs.existsSync(croppedImgPath)) {
                                imgBuffer = fs.readFileSync(croppedImgPath);
                                imgMime = 'image/jpeg';
                            }
                        } catch (cropErr) {
                            writeLog('WARN', `[WARN] Smart crop failed, using original image: ${cropErr.message}`);
                        } finally {
                            try { if (fs.existsSync(rawImgPath)) fs.unlinkSync(rawImgPath); } catch (e) {}
                            try { if (fs.existsSync(croppedImgPath)) fs.unlinkSync(croppedImgPath); } catch (e) {}
                        }
                    }
                    writeLog('INFO', `[IMG] Received (${extension}): ${displayName} -> Converting to A4 PDF...`);
                    await convertImageToPdf(imgBuffer, imgMime, finalPdfPath);
                    printed = await silentPrint(finalPdfPath, chatTitle, `${chatTitle} - ${displayName}`, cmd);
                }

                if (printed) {
                    printLog.hashes[fileHash] = {
                        printedAt: new Date().toISOString(),
                        chatName: chatTitle,
                        originalName: displayName,
                        messageId: msg.id.id,
                        command: isReplyReprint ? msg.body : (msg.body || 'auto')
                    };
                    printLog.messageIds[msg.id.id] = true;
                    savePrintLog(printLog);
                    try {
                        const confirmText = `✅ Print bhej diya gaya! (Copies: ${cmd.copies || 1}, Pages: ${cmd.pages || 'All'})`;
                        const sent = await msg.reply(confirmText);
                        if (sent && sent.id && sent.id.id) botSentMessageIds.add(sent.id.id);
                    } catch (confirmErr) {}
                }

                setTimeout(() => {
                    try {
                        if (fs.existsSync(finalPdfPath)) {
                            fs.unlinkSync(finalPdfPath);
                            writeLog('INFO', `[CLEAN] Removed temp file: ${finalPdfName}`);
                        }
                    } catch (cleanupErr) {
                        writeLog('WARN', `[WARN] Temp cleanup delayed: ${cleanupErr.message}`);
                    }
                }, (jobConfig.autoCleanTempSeconds || 20) * 1000);
            });
        } catch (err) {
            writeLog('ERROR', `[ERROR] Message processing error: ${err.message}`);
            if (err.message && err.message.toLowerCase().includes('print')) {
                notifyWindows('WhatsApp Auto Printer - Print Error', `Could not print: ${err.message}`);
            }
        }
    });

    client.initialize().catch(async (err) => {
        writeLog('ERROR', `[ERROR] Startup error: ${err.message}`);
        if (err.message.includes('Timeout') || err.message.includes('Waiting failed') || err.message.includes('Navigation') || err.message.includes('Protocol')) {
            writeLog('INFO', '[HEAL] Clearing stale cache and restarting (keeping saved session)...');
            try { fs.rmSync(path.join(__dirname, '.wwebjs_cache'), { recursive: true, force: true }); } catch (e) {}
            try { if (fs.existsSync(PID_PATH)) fs.unlinkSync(PID_PATH); } catch (e) {}
            process.exit(43);
        }
    });
}

let isClosing = false;
async function gracefulExit() {
    if (isClosing) return;
    isClosing = true;
    writeLog('INFO', '[STOP] Shutting down safely...');
    try {
        if (client) await client.destroy();
    } catch (e) {}
    try {
        if (fs.existsSync(PID_PATH)) fs.unlinkSync(PID_PATH);
    } catch (e) {}
    process.exit(0);
}
process.on('SIGINT', gracefulExit);
process.on('SIGTERM', gracefulExit);
process.on('SIGHUP', async () => {
    if (isClosing) return;
    isClosing = true;
    try { if (client) await client.destroy(); } catch (e) {}
    try { if (fs.existsSync(PID_PATH)) fs.unlinkSync(PID_PATH); } catch (e) {}
    if (!IS_BACKGROUND && fs.existsSync(LINKED_MARKER)) {
        try {
            const { spawn } = require('child_process');
            const child = spawn('wscript.exe', [path.join(__dirname, 'start-background.vbs')], {
                detached: true,
                stdio: 'ignore',
                cwd: __dirname
            });
            child.unref();
        } catch (e) {}
    }
    process.exit(0);
});

main().catch((err) => {
    writeLog('ERROR', `[FATAL] ${err.message}`);
    process.exit(1);
});
