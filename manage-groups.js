const fs = require('fs');
const path = require('path');
const readline = require('readline');
const { execSync, execFile, spawnSync } = require('child_process');

const CONFIG_PATH = path.join(__dirname, 'config.json');
const LOG_PATH = path.join(__dirname, 'service.log');
const STARTUP_VBS_SRC = path.join(__dirname, 'start-background.vbs');
const STARTUP_VBS_DEST = path.join(
    process.env.APPDATA || '',
    'Microsoft', 'Windows', 'Start Menu', 'Programs', 'Startup', 'WhatsAppAutoPrinter.vbs'
);

function loadConfig() {
    try {
        const cfg = JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf-8'));
        if (!cfg.groupSettings) cfg.groupSettings = {};
        if (!cfg.colorMode) cfg.colorMode = 'color';
        if (!cfg.printMode) cfg.printMode = 'auto';
        return cfg;
    } catch (e) {
        console.error('[ERROR] Failed to load config.json:', e.message);
        process.exit(1);
    }
}

function saveConfig(cfg) {
    try {
        fs.writeFileSync(CONFIG_PATH, JSON.stringify(cfg, null, 2), 'utf-8');
        console.log('[OK] Settings saved successfully!\n');
    } catch (e) {
        console.error('[ERROR] Failed to save config.json:', e.message);
    }
}

function isAutoStartEnabled() {
    return fs.existsSync(STARTUP_VBS_DEST);
}

function isServiceRunning() {
    const pidPath = path.join(__dirname, 'service.pid');
    if (!fs.existsSync(pidPath)) return false;
    try {
        const pid = parseInt(fs.readFileSync(pidPath, 'utf-8').trim(), 10);
        if (!pid) return false;
        process.kill(pid, 0);
        return true;
    } catch (e) {
        return false;
    }
}

function stopBackgroundService() {
    const pidPath = path.join(__dirname, 'service.pid');
    if (fs.existsSync(pidPath)) {
        try {
            const pid = parseInt(fs.readFileSync(pidPath, 'utf-8').trim(), 10);
            if (pid) execSync(`taskkill /PID ${pid} /T /F`, { stdio: 'ignore' });
        } catch (e) {}
        try { fs.unlinkSync(pidPath); } catch (e) {}
    }
    try {
        execSync('powershell -NoProfile -Command "Get-Process -Name chrome -ErrorAction SilentlyContinue | Where-Object { $_.Path -like \'*puppeteer*\' } | Stop-Process -Force -ErrorAction SilentlyContinue"', { stdio: 'ignore' });
    } catch (e) {}
}

function isWhatsAppLinked() {
    return fs.existsSync(path.join(__dirname, '.wwebjs_auth', '.linked_ok'));
}

function getPrintersWithCapabilities() {
    return new Promise((resolve) => {
        const cmd = "Get-CimInstance Win32_Printer | Select-Object Name, @{Name='SupportsColor';Expression={ if ($_.CapabilityDescriptions) { $_.CapabilityDescriptions -contains 'Color' } else { $true } }} | ConvertTo-Json -Compress";
        execFile('powershell.exe', ['-NoProfile', '-Command', cmd], { timeout: 4000 }, (err, stdout) => {
            if (!err && stdout && stdout.trim()) {
                try {
                    let parsed = JSON.parse(stdout.trim());
                    if (!Array.isArray(parsed)) parsed = [parsed];
                    return resolve(parsed.map(p => ({
                        name: p.Name,
                        supportsColor: Boolean(p.SupportsColor)
                    })));
                } catch (e) {}
            }
            // Fallback to Registry when Print Spooler / WMI hangs
            const regCmd = "(Get-ItemProperty 'HKCU:\\Software\\Microsoft\\Windows NT\\CurrentVersion\\Devices').PSObject.Properties | Where-Object { $_.Name -notlike 'PS*' } | Select-Object @{Name='Name';Expression={$_.Name}}, @{Name='SupportsColor';Expression={$true}} | ConvertTo-Json -Compress";
            execFile('powershell.exe', ['-NoProfile', '-Command', regCmd], { timeout: 3000 }, (regErr, regOut) => {
                if (regErr || !regOut || !regOut.trim()) return resolve([]);
                try {
                    let parsed = JSON.parse(regOut.trim());
                    if (!Array.isArray(parsed)) parsed = [parsed];
                    resolve(parsed.map(p => ({
                        name: p.Name,
                        supportsColor: Boolean(p.SupportsColor)
                    })));
                } catch (e) {
                    resolve([]);
                }
            });
        });
    });
}

const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout
});
let isChildRunning = false;
rl.on('close', () => {
    if (!isChildRunning) process.exit(0);
});
process.on('SIGINT', () => {
    if (!isChildRunning) process.exit(0);
});

function askQuestion(prompt) {
    return new Promise((resolve) => rl.question(prompt, resolve));
}

async function verifyPassword() {
    const cfg = loadConfig();
    const expected = String(cfg.setupPassword || '').trim();
    if (!expected) return true;

    console.log('==================================================');
    console.log('       WHATSAPP AUTO-PRINTER HUB (LOCKED)');
    console.log('==================================================');
    for (let attempt = 1; attempt <= 3; attempt++) {
        const entered = (await askQuestion(`Enter Password (Attempt ${attempt}/3): `)).trim();
        if (entered === expected) {
            console.log('[OK] Access granted.\n');
            return true;
        }
        console.log('[ERROR] Incorrect password.');
    }
    console.log('[LOCKED] Too many wrong attempts. Exiting.');
    rl.close();
    process.exit(1);
}

let cachedPrinters = [];

async function showMenu() {
    const cfg = loadConfig();
    if (cachedPrinters.length === 0) {
        cachedPrinters = await getPrintersWithCapabilities();
    }
    const defPrinterInfo = cachedPrinters.find(p => p.name.toLowerCase() === (cfg.printerName || '').toLowerCase());
    const defCapText = defPrinterInfo && !defPrinterInfo.supportsColor
        ? 'B&W Only'
        : (cfg.colorMode === 'bw' ? 'B&W Mode' : 'Color');

    console.log('==================================================');
    console.log('   WHATSAPP AUTO-PRINTER - ALL-IN-ONE HUB');
    console.log('==================================================');
    console.log('WhatsApp Status : ' + (isWhatsAppLinked() ? 'LINKED (Session Saved)' : 'NOT LINKED (Scan QR using Option 1)'));
    console.log('Default Printer : ' + (cfg.printerName || 'System Default') + ` (${defCapText})`);
    console.log('Print Mode      : ' + (cfg.printMode === 'ask' ? 'ASK (Popup at print time)' : 'AUTO (Silent auto-print)'));
    console.log('Command Mode    : ' + (cfg.waitForCommand ? 'WAIT FOR COMMAND (print/front/back/copy)' : 'AUTO-PRINT ALL (No caption needed)'));
    console.log('Auto-Start Boot : ' + (isAutoStartEnabled() ? 'ENABLED (Runs hidden on PC boot)' : 'DISABLED'));
    console.log('--------------------------------------------------');
    console.log('Monitored Groups:');
    if (!cfg.targetGroupNames || cfg.targetGroupNames.length === 0) {
        console.log('   (No group set - please add at least 1 group)');
    } else {
        cfg.targetGroupNames.forEach((name, idx) => {
            const ruleKey = Object.keys(cfg.groupSettings || {}).find(k => k.toLowerCase() === name.toLowerCase());
            const rule = ruleKey ? cfg.groupSettings[ruleKey] : null;
            const info = rule
                ? ` -> [${rule.printerName || cfg.printerName} | ${rule.colorMode === 'bw' ? 'B&W' : 'Color'}]`
                : ' -> [Default]';
            console.log(`   ${idx + 1}. [${name}]${info}`);
        });
    }
    console.log('--------------------------------------------------');
    console.log('1. Start Auto-Printer / Scan QR Code');
    console.log('2. Add WhatsApp Group');
    console.log('3. Remove WhatsApp Group');
    console.log('4. Change Default Printer (shows [COLOR] / [B&W ONLY])');
    console.log('5. Switch Default Color Mode (Color <-> Black & White)');
    console.log('6. Set Group-Wise Printer & Color/B&W (Per Group)');
    console.log('7. Switch Print Mode (AUTO <-> ASK at Print Time)');
    console.log('8. Enable / Disable Background Auto-Start on PC Boot');
    console.log('9. View Service Log (Recent activity)');
    console.log('10. Change Password');
    console.log('11. Update WhatsApp & Chrome/Puppeteer Now');
    console.log('12. Rename WhatsApp Group (keeps Printer & Color settings)');
    console.log('13. Logout / Reset WhatsApp (Scan Fresh QR Code)');
    console.log('14. Switch Command Mode (Wait for Command <-> Auto-Print All)');
    console.log('15. Run Silently in Background Now (No Window)');
    console.log('16. Refresh / Restart WhatsApp (Keep Login)');
    console.log('0. Exit');
    console.log('--------------------------------------------------');
    rl.question('Choose an option (0-16): ', handleChoice);
}

async function handleChoice(choice) {
    const cfg = loadConfig();
    const opt = choice.trim();

    if (opt === '1') {
        console.log('\n[START] Launching WhatsApp Auto-Printer (Press Ctrl+C to stop)...\n');
        isChildRunning = true;
        rl.pause();
        while (true) {
            const res = spawnSync('node', ['index.js', '--skip-pass'], { cwd: __dirname, stdio: 'inherit' });
            if (res.status === 42 || res.status === 43) {
                console.log('\n[RESTART] Reloading for fresh QR code...\n');
                continue;
            }
            break;
        }
        isChildRunning = false;
        rl.resume();
        console.log('');
        showMenu();
    } else if (opt === '2') {
        const name = (await askQuestion('\nEnter exact WhatsApp Group name (0 to cancel): ')).trim();
        if (!name || name === '0') {
            console.log('[CANCEL] Cancelled.\n');
        } else if (name.length < 2) {
            console.log('[WARN] Group name must be at least 2 characters.\n');
        } else if (cfg.targetGroupNames.some(g => g.toLowerCase() === name.toLowerCase())) {
            console.log(`[INFO] Group "${name}" is already in the list.\n`);
        } else {
            cfg.targetGroupNames.push(name);
            saveConfig(cfg);
        }
        showMenu();
    } else if (opt === '3') {
        if (!cfg.targetGroupNames || cfg.targetGroupNames.length === 0) {
            console.log('\n[WARN] No groups available to remove.\n');
            return showMenu();
        }
        const numStr = await askQuestion('\nEnter group number to remove (e.g. 1): ');
        const idx = parseInt(numStr.trim(), 10) - 1;
        if (isNaN(idx) || idx < 0 || idx >= cfg.targetGroupNames.length) {
            console.log('[WARN] Invalid number.\n');
        } else {
            const removed = cfg.targetGroupNames.splice(idx, 1)[0];
            if (cfg.groupSettings && cfg.groupSettings[removed]) {
                delete cfg.groupSettings[removed];
            }
            console.log(`[OK] Removed group "${removed}".`);
            saveConfig(cfg);
        }
        showMenu();
    } else if (opt === '4') {
        cachedPrinters = await getPrintersWithCapabilities();
        if (cachedPrinters.length === 0) {
            console.log('\n[WARN] No printers found on this PC.\n');
            return showMenu();
        }
        console.log('\nAvailable Printers on this PC:');
        cachedPrinters.forEach((p, i) => {
            const tag = p.supportsColor ? '[COLOR]' : '[B&W ONLY]';
            const mark = (p.name.toLowerCase() === (cfg.printerName || '').toLowerCase()) ? ' <-- CURRENT' : '';
            console.log(`   ${i + 1}. ${p.name} ${tag}${mark}`);
        });
        const numStr = await askQuestion('\nEnter printer number (or 0 to cancel): ');
        const num = parseInt(numStr.trim(), 10);
        if (num !== 0) {
            const idx = num - 1;
            if (isNaN(idx) || idx < 0 || idx >= cachedPrinters.length) {
                console.log('[WARN] Invalid printer number.\n');
            } else {
                const chosen = cachedPrinters[idx];
                cfg.printerName = chosen.name;
                if (!chosen.supportsColor) cfg.colorMode = 'bw';
                saveConfig(cfg);
            }
        }
        showMenu();
    } else if (opt === '5') {
        const defInfo = cachedPrinters.find(p => p.name.toLowerCase() === (cfg.printerName || '').toLowerCase());
        if (defInfo && !defInfo.supportsColor) {
            console.log(`\n[INFO] "${cfg.printerName}" is a Black & White Only printer (Color not supported).\n`);
        } else {
            cfg.colorMode = (cfg.colorMode === 'bw') ? 'color' : 'bw';
            console.log(`\n[OK] Default Color Mode changed to: ${cfg.colorMode === 'bw' ? 'Black & White' : 'Color'}`);
            saveConfig(cfg);
        }
        showMenu();
    } else if (opt === '6') {
        if (!cfg.targetGroupNames || cfg.targetGroupNames.length === 0) {
            console.log('\n[WARN] Add at least 1 group first.\n');
            return showMenu();
        }
        console.log('\nSelect Group to configure:');
        cfg.targetGroupNames.forEach((g, i) => console.log(`   ${i + 1}. ${g}`));
        const gNum = parseInt((await askQuestion('Enter group number (0 to cancel): ')).trim(), 10);
        if (!gNum || gNum < 1 || gNum > cfg.targetGroupNames.length) {
            console.log('');
            return showMenu();
        }
        const groupName = cfg.targetGroupNames[gNum - 1];
        cachedPrinters = await getPrintersWithCapabilities();
        console.log(`\nSelect Printer for [${groupName}]:`);
        console.log('   0. Reset to Default Printer & Color');
        cachedPrinters.forEach((p, i) => {
            const tag = p.supportsColor ? '[COLOR]' : '[B&W ONLY]';
            console.log(`   ${i + 1}. ${p.name} ${tag}`);
        });
        const pNum = parseInt((await askQuestion('Enter printer number: ')).trim(), 10);
        if (pNum === 0) {
            delete cfg.groupSettings[groupName];
            console.log(`[OK] [${groupName}] reset to Default.`);
            saveConfig(cfg);
        } else if (!isNaN(pNum) && pNum >= 1 && pNum <= cachedPrinters.length) {
            const chosen = cachedPrinters[pNum - 1];
            let mode = 'bw';
            if (chosen.supportsColor) {
                console.log(`\nSelect Color Mode for [${groupName}]:`);
                console.log('   1. Color');
                console.log('   2. Black & White (B&W)');
                const cOpt = (await askQuestion('Choose (1 or 2): ')).trim();
                mode = (cOpt === '2') ? 'bw' : 'color';
            } else {
                console.log(`[INFO] "${chosen.name}" is B&W Only -> automatically set to Black & White.`);
            }
            cfg.groupSettings[groupName] = { printerName: chosen.name, colorMode: mode };
            console.log(`[OK] [${groupName}] -> ${chosen.name} (${mode === 'bw' ? 'Black & White' : 'Color'})`);
            saveConfig(cfg);
        } else {
            console.log('[WARN] Invalid choice.\n');
        }
        showMenu();
    } else if (opt === '7') {
        cfg.printMode = (cfg.printMode === 'ask') ? 'auto' : 'ask';
        console.log(`\n[OK] Print Mode changed to: ${cfg.printMode.toUpperCase()}`);
        saveConfig(cfg);
        showMenu();
    } else if (opt === '8') {
        try {
            if (isAutoStartEnabled()) {
                fs.unlinkSync(STARTUP_VBS_DEST);
                console.log('\n[OK] Background Auto-Start DISABLED.\n');
            } else {
                fs.copyFileSync(STARTUP_VBS_SRC, STARTUP_VBS_DEST);
                console.log('\n[OK] Background Auto-Start ENABLED! Service will run hidden automatically on every PC boot.\n');
            }
        } catch (e) {
            console.error('[ERROR] Could not update Startup folder:', e.message, '\n');
        }
        showMenu();
    } else if (opt === '9') {
        console.log('\n--- Recent Service Log (Last 20 lines) ---');
        if (fs.existsSync(LOG_PATH)) {
            const lines = fs.readFileSync(LOG_PATH, 'utf-8').trim().split(/\r?\n/);
            console.log(lines.slice(-20).join('\n'));
        } else {
            console.log('(No log entries yet)');
        }
        console.log('------------------------------------------\n');
        showMenu();
    } else if (opt === '10') {
        const newPass = (await askQuestion('\nEnter new Setup Password (leave blank to cancel): ')).trim();
        if (newPass) {
            cfg.setupPassword = newPass;
            saveConfig(cfg);
        } else {
            console.log('[INFO] Password unchanged.\n');
        }
        showMenu();
    } else if (opt === '11') {
        console.log('\n[UPDATE] Updating whatsapp-web.js and puppeteer...');
        try {
            execSync('npm update whatsapp-web.js puppeteer --no-audit --no-fund', { cwd: __dirname, stdio: 'inherit' });
            fs.writeFileSync(path.join(__dirname, '.last_update_check'), String(Date.now()));
            console.log('[OK] Update complete!\n');
        } catch (e) {
            console.error('[ERROR] Update failed:', e.message, '\n');
        }
        showMenu();
    } else if (opt === '12') {
        if (!cfg.targetGroupNames || cfg.targetGroupNames.length === 0) {
            console.log('\n[WARN] No groups available to rename.\n');
            return showMenu();
        }
        console.log('\nSelect Group to Rename:');
        cfg.targetGroupNames.forEach((g, i) => console.log(`   ${i + 1}. ${g}`));
        const idx = parseInt((await askQuestion('Enter group number (0 to cancel): ')).trim(), 10) - 1;
        if (isNaN(idx) || idx < 0 || idx >= cfg.targetGroupNames.length) {
            console.log('');
            return showMenu();
        }
        const oldName = cfg.targetGroupNames[idx];
        const newName = (await askQuestion(`Enter new exact name for [${oldName}]: `)).trim();
        if (!newName) {
            console.log('[WARN] New name cannot be empty.\n');
        } else if (cfg.targetGroupNames.some((g, i) => i !== idx && g.toLowerCase() === newName.toLowerCase())) {
            console.log(`[INFO] Group "${newName}" already exists.\n`);
        } else {
            cfg.targetGroupNames[idx] = newName;
            const oldRuleKey = Object.keys(cfg.groupSettings || {}).find(k => k.toLowerCase() === oldName.toLowerCase());
            if (oldRuleKey) {
                cfg.groupSettings[newName] = cfg.groupSettings[oldRuleKey];
                if (oldRuleKey !== newName) delete cfg.groupSettings[oldRuleKey];
            }
            console.log(`[OK] Renamed "${oldName}" -> "${newName}" (settings preserved).`);
            saveConfig(cfg);
        }
        showMenu();
    } else if (opt === '13') {
        console.log('\n[RESET] Stopping background service and clearing WhatsApp session...');
        stopBackgroundService();
        const authDir = path.join(__dirname, '.wwebjs_auth');
        const cacheDir = path.join(__dirname, '.wwebjs_cache');
        try { fs.rmSync(authDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
        try { fs.rmSync(cacheDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
        if (fs.existsSync(path.join(authDir, '.linked_ok')) || fs.existsSync(authDir)) {
            console.log('[WARN] Some session files were locked by Windows. Wait 2 seconds and try Option 13 again.\n');
        } else {
            console.log('[OK] WhatsApp logged out & session cleared! Press 1 to scan a fresh QR code.\n');
        }
        showMenu();
    } else if (opt === '14') {
        cfg.waitForCommand = !cfg.waitForCommand;
        console.log(`\n[OK] Command Mode changed to: ${cfg.waitForCommand ? 'WAIT FOR COMMAND' : 'AUTO-PRINT ALL'}`);
        saveConfig(cfg);
        showMenu();
    } else if (opt === '15') {
        if (!isWhatsAppLinked()) {
            console.log('\n[WARN] WhatsApp not linked yet. Please use Option 1 first.\n');
        } else {
            try {
                execSync(`wscript.exe "${STARTUP_VBS_SRC}"`, { cwd: __dirname });
                console.log('\n[OK] Background service started silently! You can now press 0 or close this window.\n');
            } catch (e) {
                console.error('[ERROR] Failed to start background service:', e.message, '\n');
            }
        }
        showMenu();
    } else if (opt === '16') {
        if (!isWhatsAppLinked()) {
            console.log('\n[WARN] WhatsApp not linked yet. Please use Option 1 first.\n');
        } else {
            console.log('\n[REFRESH] Stopping service, clearing cache (keeping login), and restarting...');
            stopBackgroundService();
            try { fs.rmSync(path.join(__dirname, '.wwebjs_cache'), { recursive: true, force: true, maxRetries: 5, retryDelay: 300 }); } catch (e) {}
            try {
                execSync(`wscript.exe "${STARTUP_VBS_SRC}"`, { cwd: __dirname });
                console.log('[OK] WhatsApp refreshed & restarted silently in background! (Login preserved)\n');
            } catch (e) {
                console.error('[ERROR] Failed to restart background service:', e.message, '\n');
            }
        }
        showMenu();
    } else if (opt === '0') {
        if (isWhatsAppLinked() && !isServiceRunning()) {
            try {
                execSync(`wscript.exe "${STARTUP_VBS_SRC}"`, { cwd: __dirname });
                console.log('\n[AUTO] Background service started silently! Printing will continue in background.');
            } catch (e) {}
        }
        console.log('Exiting...');
        rl.close();
        process.exit(0);
    } else {
        console.log('\n[WARN] Please choose a valid option (0-16).\n');
        showMenu();
    }
}

(async () => {
    await verifyPassword();
    await showMenu();
})();
