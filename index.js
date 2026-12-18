const puppeteer = require('puppeteer');
const Tesseract = require('tesseract.js');
const nodemailer = require('nodemailer');
const fs = require('fs');
const path = require('path');
const os = require('os');
const ExcelJS = require('exceljs');
const { google } = require('googleapis');

// --- CONFIGURATION ---
const config = {
    gpsUser: process.env.GPS_USER || '',
    gpsPass: process.env.GPS_PASSWORD || '',
    emailFrom: process.env.EMAIL_FROM || '',
    emailPass: process.env.EMAIL_PASSWORD || '',
    emailTo: process.env.EMAIL_TO || '',
    downloadTimeout: 120000, // 2 minutes
    googleSheetId: '1-D9J36mYKE7vldyowMPl-xXLlVU8orBpUYS5d1OjSrE',
    googleSheetTabName: 'YAWNING_BEHAVIOR_DASHBOARD' // เปลี่ยนชื่อให้ตรงกับชื่อแท็บ (Sheet) ของคุณที่ด้านล่างสุดของเว็บ
};

const PORTAL_URL = 'https://site.gpslccm.com/';
const LOGIN_URL = 'https://dvrai.net/808gps/login.html';
const PORTAL_DEBUG_PATH = path.resolve(__dirname, 'portal_debug.png');
const LOGIN_DEBUG_PATH = path.resolve(__dirname, 'login_debug.png');

const LOGIN_SPAN_SELECTORS = [
    '#btnLoginSubmit > span.text-xs.sm\\:text-\\[14px\\].xl\\:text-\\[16px\\].font-black.tracking-wider.whitespace-nowrap',
    'xpath/' + '//*[@id="btnLoginSubmit"]/span[2]',
    'xpath/' + '/html/body/header/div/div/div[2]/div/div/div[3]/div[2]/a/span[2]'
];

const LOGIN_FALLBACK_SELECTORS = [
    '#btnLoginSubmit',
    '#portalLoginDestination',
    'xpath/' + '//*[@id="btnLoginSubmit"]'
];

const downloadPath = path.resolve(__dirname, 'downloads');
const defaultDownloadPath = path.join(os.homedir(), 'Downloads');

if (!fs.existsSync(downloadPath)) {
    fs.mkdirSync(downloadPath);
}

// ฟังก์ชันรอไฟล์โหลด
async function waitForFileToDownload(timeout) {
    return new Promise((resolve, reject) => {
        let timer;
        const checkInterval = 2000;
        let timePassed = 0;

        console.log(`   Waiting for file in:`);
        console.log(`      1. ${downloadPath}`);
        console.log(`      2. ${defaultDownloadPath}`);

        const checker = setInterval(() => {
            const dirsToCheck = [downloadPath];
            if (fs.existsSync(defaultDownloadPath)) dirsToCheck.push(defaultDownloadPath);

            let foundFile = null;
            let foundDir = null;

            for (const dir of dirsToCheck) {
                try {
                    const files = fs.readdirSync(dir);
                    if (files.length > 0) {
                        const validFiles = files.filter(f => !f.startsWith('.') && !f.endsWith('.crdownload') && !f.endsWith('.tmp'));
                        if (validFiles.length > 0) {
                            const latest = validFiles
                                .map(f => ({ name: f, path: path.join(dir, f), time: fs.statSync(path.join(dir, f)).mtime.getTime() }))
                                .sort((a, b) => b.time - a.time)[0];

                            if (latest && (Date.now() - latest.time < timeout + 60000)) {
                                foundFile = latest; foundDir = dir; break;
                            }
                        }
                    }
                } catch (e) { }
            }

            if (foundFile) {
                const filePath = foundFile.path;
                const size1 = fs.statSync(filePath).size;

                if (size1 > 0) {
                    console.log(`      Found potential file: ${foundFile.name} in ${foundDir}`);
                    setTimeout(() => {
                        if (fs.existsSync(filePath)) {
                            const size2 = fs.statSync(filePath).size;
                            if (size1 === size2) {
                                clearInterval(checker); clearTimeout(timer);
                                console.log(`      File confirmed: ${filePath}`);
                                resolve(filePath);
                            } else {
                                console.log(`      File still downloading (${size1} -> ${size2})...`);
                            }
                        }
                    }, 5000);
                    return;
                }
            }

            timePassed += checkInterval;
            if (timePassed >= timeout) {
                clearInterval(checker); clearTimeout(timer);
                reject(new Error(`Download timeout (${timeout}ms). No new files found.`));
            }
        }, checkInterval);
    });
}

// ฟังก์ชันจัดรูปแบบ Sheet
function formatSheet(worksheet) {
    worksheet.columns.forEach(column => {
        let maxLength = 0;
        if (column && column.eachCell) {
            column.eachCell({ includeEmpty: true }, function(cell) {
                const columnLength = cell.text ? cell.text.length : 10;
                if (columnLength > maxLength) maxLength = columnLength;
                cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
            });
            column.width = maxLength < 10 ? 10 : maxLength + 2;
        }
    });

    const headerRow = worksheet.getRow(1);
    headerRow.eachCell((cell) => {
        cell.font = { bold: true };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD3D3D3' } };
        cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    });
}

// ตัวช่วยแปลงวันที่ (แก้ปัญหา Excel Serial Date 46180.878)
function formatExcelDate(value) {
    let d;
    if (value instanceof Date) {
        d = value;
    } else if (typeof value === 'number' && value > 40000 && value < 60000) {
        d = new Date((value - (25567 + 2)) * 86400 * 1000);
        d = new Date(d.getTime() + (d.getTimezoneOffset() * 60000));
    } else {
        return null;
    }

    const year = d.getFullYear();
    const month = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    const hours = String(d.getHours()).padStart(2, '0');
    const minutes = String(d.getMinutes()).padStart(2, '0');
    const seconds = String(d.getSeconds()).padStart(2, '0');

    return `${year}-${month}-${day} ${hours}:${minutes}:${seconds}`;
}

// ฟังก์ชันทำ Pivot และแยกข้อมูล Raw Data
async function processExcelFile(filePath) {
    try {
        console.log(`   Processing Excel file (with exceljs): ${filePath}`);
        const workbook = new ExcelJS.Workbook();
        const ext = path.extname(filePath).toLowerCase();

        try {
            if (ext === '.csv') await workbook.csv.readFile(filePath);
            else await workbook.xlsx.readFile(filePath);
        } catch (e) {
            console.error('   Read failed, trying as CSV fallback...');
            await workbook.csv.readFile(filePath);
        }

        const worksheet = workbook.worksheets[0];
        if (!worksheet) {
            console.warn('   No worksheet found.');
            return { filePath, pivotData: {}, rawData: [] };
        }

        const firstRow = worksheet.getRow(1);
        const headers = [];
        firstRow.eachCell((cell, colNumber) => {
            headers[colNumber] = cell.value ? cell.value.toString().trim() : '';
        });

        let licensePlateIndex = -1;
        let reportTypeIndex = -1;

        headers.forEach((header, index) => {
            if (header) {
                if (header.includes('ทะเบียน') || header.includes('License') || header.includes('ชื่อรถ')) licensePlateIndex = index;
                if (header.includes('ชนิด') || header.includes('Type') || header.includes('Alarm') || header.includes('Event')) reportTypeIndex = index;
            }
        });

        if (licensePlateIndex === -1) licensePlateIndex = 1;
        if (reportTypeIndex === -1) reportTypeIndex = 2;

        const rawDataToUpload = [];
        const colCount = worksheet.columnCount;

        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return;

            const typeCell = row.getCell(reportTypeIndex);
            const reportType = typeCell.text ? typeCell.text.trim() : '';

            if (reportType.includes('แจ้งเตือนการหาวนอน') || reportType.includes('Yawning')) {
                const rowData = [];
                for (let c = 1; c <= colCount; c++) {
                    const cell = row.getCell(c);
                    let textVal = '';
                    const formattedDate = formatExcelDate(cell.value);
                    if (formattedDate) {
                        textVal = formattedDate;
                    } else {
                        textVal = cell.text ? cell.text.trim() : '';
                    }
                    rowData.push(textVal);
                }
                rawDataToUpload.push(rowData);
            }
        });

        formatSheet(worksheet);

        const pivotData = {};
        const allTypes = new Set();

        worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return;

            const plateCell = row.getCell(licensePlateIndex);
            const typeCell = row.getCell(reportTypeIndex);

            const plate = plateCell.value ? plateCell.value.toString() : null;
            const type = typeCell.value ? typeCell.value.toString() : null;

            if (plate && type) {
                if (!pivotData[plate]) pivotData[plate] = {};
                if (!pivotData[plate][type]) pivotData[plate][type] = 0;

                pivotData[plate][type]++;
                allTypes.add(type);
            }
        });

        const pivotSheetName = "Summary_Pivot";
        const oldSheet = workbook.getWorksheet(pivotSheetName);
        if (oldSheet) workbook.removeWorksheet(oldSheet.id);

        const pivotSheet = workbook.addWorksheet(pivotSheetName);

        const typeArray = Array.from(allTypes).sort();
        const pivotHeaders = ['ทะเบียนรถ', ...typeArray, 'รวมทั้งหมด'];
        pivotSheet.addRow(pivotHeaders);

        for (const plate in pivotData) {
            const rowData = [plate];
            let total = 0;
            for (const type of typeArray) {
                const count = pivotData[plate][type] || 0;
                rowData.push(count);
                total += count;
            }
            rowData.push(total);
            pivotSheet.addRow(rowData);
        }

        formatSheet(pivotSheet);

        let outputFilePath = filePath;
        if (path.extname(filePath) !== '.xlsx') {
            outputFilePath = filePath.substring(0, filePath.lastIndexOf('.')) + '.xlsx';
        }

        await workbook.xlsx.writeFile(outputFilePath);
        console.log(`   Excel file processed and saved to: ${outputFilePath}`);
        console.log(`   Filtered ${rawDataToUpload.length} rows of 'แจ้งเตือนการหาวนอน' for Google Sheets.`);

        return { filePath: outputFilePath, pivotData: pivotData, rawData: rawDataToUpload };

    } catch (error) {
        console.error('   Error processing Excel file:', error.message);
        return { filePath: filePath, pivotData: {}, rawData: [] };
    }
}

// ฟังก์ชันสร้าง PDF (DMS Dashboard)
async function generatePDFSummary(page, pivotData, dateStr) {
    console.log('   Generating PDF Summary Report...');

    let yawningStats = [];
    let sleepingStats = [];
    let totalYawning = 0;
    let totalSleeping = 0;

    for (const [license, types] of Object.entries(pivotData)) {
        const yawn = types['แจ้งเตือนการหาวนอน'] || types['Yawning'] || 0;
        const sleep = types['แจ้งเตือนการหลับตา'] || types['Closing eyes'] || 0;

        if (yawn > 0) { yawningStats.push({ license, count: yawn }); totalYawning += yawn; }
        if (sleep > 0) { sleepingStats.push({ license, count: sleep }); totalSleeping += sleep; }
    }

    yawningStats.sort((a, b) => b.count - a.count);
    sleepingStats.sort((a, b) => b.count - a.count);

    const top10Yawning = yawningStats.slice(0, 10);
    const top10Sleeping = sleepingStats.slice(0, 10);

    const maxYawnCount = top10Yawning.length > 0 ? top10Yawning[0].count : 1;
    const maxSleepCount = top10Sleeping.length > 0 ? top10Sleeping[0].count : 1;

    const html = `
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+Thai:wght@300;400;600;700&display=swap" rel="stylesheet">
        <style>
        @page { size: A4; margin: 0; }
        body { font-family: 'Noto Sans Thai', sans-serif; margin: 0; padding: 0; background: #fff; color: #333; }
        .page { width: 210mm; height: 296mm; position: relative; page-break-after: always; overflow: hidden; }
        .content { padding: 40px; }
        .header-banner { background: #1E40AF; color: white; padding: 15px 40px; font-size: 24px; font-weight: bold; margin-bottom: 30px; }
        h1 { font-size: 32px; color: #1E40AF; margin-bottom: 10px; }
        .grid-2x2 { display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-top: 50px; }
        .card { background: #F8FAFC; border-radius: 12px; padding: 30px; text-align: center; border: 1px solid #E2E8F0; }
        .card-title { font-size: 18px; font-weight: bold; margin-bottom: 10px; }
        .card-value { font-size: 48px; font-weight: bold; margin: 10px 0; }
        .card-sub { font-size: 14px; color: #64748B; }
        .c-blue { color: #1E40AF; }
        .c-orange { color: #F59E0B; }
        .c-red { color: #DC2626; }
        .chart-container { margin: 40px 0; }
        .bar-row { display: flex; align-items: center; margin-bottom: 15px; }
        .bar-label { width: 200px; text-align: right; padding-right: 15px; font-weight: 600; font-size: 14px; }
        .bar-track { flex-grow: 1; background: #F1F5F9; height: 30px; border-radius: 4px; overflow: hidden; }
        .bar-fill { height: 100%; display: flex; align-items: center; justify-content: flex-end; padding-right: 10px; color: white; font-size: 12px; font-weight: bold; }
        table { width: 100%; border-collapse: collapse; margin-top: 20px; }
        th { background: #1E40AF; color: white; padding: 12px; text-align: left; font-size: 14px; }
        td { padding: 10px; border-bottom: 1px solid #E2E8F0; font-size: 14px; }
        tr:nth-child(even) { background: #F8FAFC; }
        </style>
    </head>
    <body>

        <!-- Page 1: Summary -->
        <div class="page">
            <div style="text-align: center; padding-top: 60px;">
                <h1 style="font-size: 40px;">รายงานสรุปพฤติกรรมการขับขี่ (DMS)</h1>
                <div style="font-size: 24px; color: #64748B;">Driver Monitoring System Report</div>
                <div style="margin-top: 20px; font-size: 18px;">วันที่สิ้นสุด: ${dateStr} (รอบเวลา 18:00 - 06:00 น.)</div>
            </div>

            <div class="content">
                <div class="header-banner" style="margin-top: 40px; text-align: center;">บทสรุปยอดรวม (Executive Summary)</div>
                <div class="grid-2x2">
                    <div class="card">
                        <div class="card-title c-orange">แจ้งเตือนการหาวนอน (Yawning)</div>
                        <div class="card-value c-orange">${totalYawning}</div>
                        <div class="card-sub">จำนวนครั้งทั้งหมด</div>
                    </div>
                    <div class="card">
                        <div class="card-title c-red">แจ้งเตือนการหลับตา (Closing Eyes)</div>
                        <div class="card-value c-red">${totalSleeping}</div>
                        <div class="card-sub">จำนวนครั้งทั้งหมด</div>
                    </div>
                </div>
            </div>
        </div>

        <!-- Page 2: Yawning Details -->
        <div class="page">
            <div class="header-banner">1. สถิติแจ้งเตือนการหาวนอน (Top 10)</div>
            <div class="content">
                <div class="chart-container">
                ${top10Yawning.slice(0, 5).map(item => `
                    <div class="bar-row">
                    <div class="bar-label">${item.license}</div>
                    <div class="bar-track">
                        <div class="bar-fill" style="width: ${(item.count / maxYawnCount) * 100}%; background: #F59E0B;">${item.count} ครั้ง</div>
                    </div>
                    </div>
                `).join('')}
                ${top10Yawning.length === 0 ? '<div style="text-align:center; padding: 20px; color:#888;">ไม่มีข้อมูลในรอบเวลานี้</div>' : ''}
                </div>

                <table>
                    <thead>
                        <tr><th style="width:50px;">No.</th><th>ทะเบียนรถ</th><th>จำนวนครั้งที่แจ้งเตือน (ครั้ง)</th></tr>
                    </thead>
                    <tbody>
                        ${top10Yawning.map((item, idx) => `
                        <tr>
                            <td>${idx + 1}</td>
                            <td>${item.license}</td>
                            <td style="font-weight: bold; color: #F59E0B;">${item.count}</td>
                        </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
        </div>

        <!-- Page 3: Sleeping Details -->
        <div class="page">
            <div class="header-banner">2. สถิติแจ้งเตือนการหลับตา (Top 10)</div>
            <div class="content">
                <div class="chart-container">
                ${top10Sleeping.slice(0, 5).map(item => `
                    <div class="bar-row">
                    <div class="bar-label">${item.license}</div>
                    <div class="bar-track">
                        <div class="bar-fill" style="width: ${(item.count / maxSleepCount) * 100}%; background: #DC2626;">${item.count} ครั้ง</div>
                    </div>
                    </div>
                `).join('')}
                ${top10Sleeping.length === 0 ? '<div style="text-align:center; padding: 20px; color:#888;">ไม่มีข้อมูลในรอบเวลานี้</div>' : ''}
                </div>

                <table>
                    <thead>
                        <tr><th style="width:50px;">No.</th><th>ทะเบียนรถ</th><th>จำนวนครั้งที่แจ้งเตือน (ครั้ง)</th></tr>
                    </thead>
                    <tbody>
                        ${top10Sleeping.map((item, idx) => `
                        <tr>
                            <td>${idx + 1}</td>
                            <td>${item.license}</td>
                            <td style="font-weight: bold; color: #DC2626;">${item.count}</td>
                        </tr>
                        `).join('')}
                    </tbody>
                </table>
            </div>
        </div>

    </body>
    </html>
    `;

    await page.setContent(html, { waitUntil: 'networkidle0' });
    const pdfPath = path.join(downloadPath, `DMS_Report_Summary_Night_${dateStr}.pdf`);
    await page.pdf({ path: pdfPath, format: 'A4', printBackground: true });
    console.log(`   ✅ PDF Generated successfully: ${pdfPath}`);
    return pdfPath;
}

// ฟังก์ชันอัปโหลดข้อมูลไปยัง Google Sheets
async function appendToGoogleSheet(dataToAppend) {
    console.log(`   Uploading ${dataToAppend.length} rows to Google Sheets...`);
    try {
        const credentialsStr = process.env.GOOGLE_CREDENTIALS;
        if (!credentialsStr) {
            console.warn('   ⚠️ Skipping Google Sheets upload: GOOGLE_CREDENTIALS not found in secrets.');
            return;
        }

        const credentials = JSON.parse(credentialsStr);
        const auth = new google.auth.GoogleAuth({
            credentials,
            scopes: ['https://www.googleapis.com/auth/spreadsheets']
        });

        const sheets = google.sheets({ version: 'v4', auth });
        const range = `${config.googleSheetTabName}!A:Z`;

        await sheets.spreadsheets.values.append({
            spreadsheetId: config.googleSheetId,
            range: range,
            valueInputOption: 'USER_ENTERED',
            insertDataOption: 'INSERT_ROWS',
            requestBody: {
                values: dataToAppend
            }
        });
        console.log(`   ✅ Successfully appended to Google Sheets.`);
    } catch (error) {
        console.error('   ❌ Failed to upload to Google Sheets:', error.message);
    }
}

// ฟังก์ชันส่งอีเมล
async function sendEmail(subject, message, attachmentPaths = []) {
    if (!config.emailFrom || !config.emailPass) {
        console.log('Skipping email: No credentials provided.');
        return;
    }

    const transporter = nodemailer.createTransport({
        service: 'gmail',
        auth: { user: config.emailFrom, pass: config.emailPass }
    });

    const attachments = attachmentPaths.filter(p => p && fs.existsSync(p)).map(p => ({
        filename: path.basename(p),
        path: p
    }));

    const mailOptions = {
        from: `"Thai Tracking DMS Reporter" <${config.emailFrom}>`,
        to: config.emailTo,
        subject: subject,
        text: message,
        attachments: attachments
    };

    try {
        await transporter.sendMail(mailOptions);
        console.log('Email sent successfully.');
    } catch (err) {
        console.error('Failed to send email:', err);
    }
}

async function clickByXPath(page, xpath, description = 'Element', timeout = 10000) {
    try {
        const selector = xpath.startsWith('xpath/') ? xpath : `xpath/${xpath}`;
        await page.waitForSelector(selector, { timeout: timeout, visible: true });
        const elements = await page.$$(selector);
        if (elements.length > 0) {
            await elements[0].click();
            console.log(`   Clicked: ${description}`);
        } else {
            throw new Error(`Element not found: ${description}`);
        }
    } catch (e) {
        throw new Error(`Failed to click ${description} (${xpath}): ${e.message}`);
    }
}

// รองรับทั้ง Puppeteer เวอร์ชันเก่า (removeListener) และเวอร์ชันใหม่ (off)
function safeOff(emitter, event, handler) {
    if (!emitter) return;
    try {
        if (typeof emitter.off === 'function') {
            emitter.off(event, handler);
        } else if (typeof emitter.removeListener === 'function') {
            emitter.removeListener(event, handler);
        }
    } catch (e) {}
}

// ตัวช่วยกันค้าง (เช่น Frame ที่โหลดไม่จบ)
function withTimeout(promise, ms, label = 'operation') {
    let timer;
    const safePromise = Promise.resolve(promise);
    safePromise.catch(() => {});
    const timeoutPromise = new Promise((_, reject) => {
        timer = setTimeout(() => reject(new Error(`Timeout after ${ms}ms (${label})`)), ms);
    });
    return Promise.race([safePromise, timeoutPromise]).finally(() => clearTimeout(timer));
}

// ตั้งค่าหน้าเว็บและ Download Behavior
async function configurePage(targetPage, downloadDir) {
    await targetPage.setViewport({ width: 1920, height: 1080 });
    await targetPage.setExtraHTTPHeaders({
        'Accept-Language': 'th-TH,th;q=0.9,en;q=0.8'
    });
    targetPage.setDefaultTimeout(60000);

    try {
        const client = await targetPage.target().createCDPSession();
        await client.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloadDir });
        await client.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: downloadDir, eventsEnabled: true });
    } catch (e) { }
}

// ดัก Console Error, Page Error และ Network (รวม API ที่เกี่ยวกับ ticket/login)
function attachPortalMonitor(targetPage) {
    const entries = [];
    const pushEntry = (line) => {
        if (entries.length < 40) entries.push(line);
    };

    const onConsole = (msg) => {
        const type = msg.type();
        if (type === 'error' || type === 'warning') {
            pushEntry(`CONSOLE_${type.toUpperCase()}: ${msg.text().replace(/\s+/g, ' ').slice(0, 180)}`);
        }
    };
    const onPageError = (err) => {
        pushEntry(`PAGE_ERROR: ${err.message.replace(/\s+/g, ' ').slice(0, 180)}`);
    };
    const onRequestFailed = (req) => {
        const failure = req.failure();
        pushEntry(`REQ_FAILED: ${failure ? failure.errorText : 'unknown'} ${req.url().slice(0, 150)}`);
    };
    const onResponse = (res) => {
        const status = res.status();
        const url = res.url();
        const rt = res.request().resourceType();
        const isInteresting =
            url.includes('ticket') ||
            url.includes('entry') ||
            url.includes('portal') ||
            url.includes('verify') ||
            url.includes('auth') ||
            url.includes('login') ||
            url.includes('dvrai') ||
            url.includes('808gps');

        if (status >= 400) {
            pushEntry(`HTTP_${status}: ${rt} ${url.slice(0, 160)}`);
        } else if (status >= 300 && status < 400 && (url.includes('gpslccm.com') || url.includes('dvrai.net'))) {
            const loc = res.headers()['location'] || '';
            pushEntry(`HTTP_${status}: ${url.slice(0, 140)}${loc ? ' -> ' + loc.slice(0, 140) : ''}`);
        } else if (isInteresting && (rt === 'document' || rt === 'xhr' || rt === 'fetch')) {
            pushEntry(`HTTP_${status}: ${rt} ${url.slice(0, 160)}`);
        }
    };

    targetPage.on('console', onConsole);
    targetPage.on('pageerror', onPageError);
    targetPage.on('requestfailed', onRequestFailed);
    targetPage.on('response', onResponse);

    return {
        dump: (tag = 'NET/CONSOLE') => {
            if (entries.length === 0) {
                console.log(`   [${tag}] No matching events recorded.`);
                return;
            }
            console.log(`   [${tag}] Recorded ${entries.length} events:`);
            for (const line of entries) {
                console.log(`      ${line}`);
            }
            entries.length = 0;
        },
        detach: () => {
            safeOff(targetPage, 'console', onConsole);
            safeOff(targetPage, 'pageerror', onPageError);
            safeOff(targetPage, 'requestfailed', onRequestFailed);
            safeOff(targetPage, 'response', onResponse);
        }
    };
}

// ค้นหา element แรกที่มองเห็นจริงจากรายการ selector
async function findVisibleBySelectors(targetPage, selectors, timeoutMs = 8000) {
    const deadline = Date.now() + timeoutMs;
    while (Date.now() < deadline) {
        for (const selector of selectors) {
            try {
                const elements = await targetPage.$$(selector);
                for (const el of elements) {
                    const isVisible = await el.evaluate(node => {
                        const rect = node.getBoundingClientRect();
                        const st = window.getComputedStyle(node);
                        return (
                            rect.width > 0 &&
                            rect.height > 0 &&
                            st.display !== 'none' &&
                            st.visibility !== 'hidden' &&
                            parseFloat(st.opacity || '1') > 0
                        );
                    }).catch(() => false);
                    if (isVisible) {
                        for (const other of elements) {
                            if (other !== el) await other.dispose().catch(() => {});
                        }
                        return { element: el, selector };
                    }
                    await el.dispose().catch(() => {});
                }
            } catch (e) {}
        }
        await new Promise(r => setTimeout(r, 400));
    }
    return null;
}

// ค้นหาแท็บที่เปิดหน้า Login อยู่แล้วจากทุกแท็บ (ไล่จากแท็บล่าสุดก่อน)
async function findLoginPage(browser) {
    const pages = await browser.pages();
    for (let i = pages.length - 1; i >= 0; i--) {
        const p = pages[i];
        try {
            const url = p.url() || '';
            if (url.includes('dvrai.net') || url.includes('808gps/login.html')) {
                return p;
            }
        } catch (e) {}
    }
    return null;
}

// รอและตรวจว่าหลังคลิกแล้วเปลี่ยนหน้าในแท็บเดิมหรือเปิดแท็บใหม่
async function waitForLoginTransition(activePage, browser, beforeTargets, urlBeforeClick, timeoutMs = 15000, controller = null) {
    const deadline = Date.now() + timeoutMs;
    let detectedNewPage = null;

    const onTargetCreated = async (target) => {
        try {
            if (target.type() === 'page' && !beforeTargets.has(target)) {
                const newPage = await target.page();
                if (newPage) detectedNewPage = newPage;
            }
        } catch (e) {}
    };

    browser.on('targetcreated', onTargetCreated);
    try {
        while (Date.now() < deadline && !(controller && controller.stopped)) {
            const loginTab = await findLoginPage(browser);
            if (loginTab) {
                return { status: 'found_login_url', page: loginTab };
            }

            if (!detectedNewPage) {
                const newTarget = browser.targets().find(
                    t => t.type() === 'page' && !beforeTargets.has(t)
                );
                if (newTarget) {
                    detectedNewPage = await newTarget.page().catch(() => null);
                }
            }
            if (detectedNewPage) {
                const newUrl = detectedNewPage.url() || '';
                if (newUrl && newUrl !== 'about:blank' && newUrl !== urlBeforeClick) {
                    return { status: 'new_tab_navigated', page: detectedNewPage };
                }
            }

            const currentUrl = activePage.url() || '';
            if (currentUrl && currentUrl !== urlBeforeClick) {
                return { status: 'same_tab_navigated', page: activePage };
            }

            const hasCaptcha = await activePage.$('#lwm').catch(() => null);
            if (hasCaptcha) {
                return { status: 'captcha_found', page: activePage };
            }

            await new Promise(r => setTimeout(r, 400));
        }

        if (detectedNewPage) {
            return { status: 'new_tab_timeout', page: detectedNewPage };
        }
        return { status: 'stuck', page: activePage };
    } finally {
        safeOff(browser, 'targetcreated', onTargetCreated);
    }
}

// ตรวจสอบสภาพปุ่ม #btnLoginSubmit / span[2] / #portalLoginDestination (ตัด class ยาวออกเพื่อให้เห็น attribute ครบ)
async function getPortalLoginState(activePage) {
    return withTimeout(activePage.evaluate(() => {
        const clean = (s) => (s || '').replace(/\s+/g, ' ').trim();
        const compactHtml = (el) => el
            ? (el.outerHTML || '').replace(/\s+/g, ' ').replace(/\sclass="[^"]*"/g, '').slice(0, 360)
            : '';
        const isVis = (el) => {
            if (!el) return false;
            const st = window.getComputedStyle(el);
            const r = el.getBoundingClientRect();
            return st.display !== 'none' && st.visibility !== 'hidden' && r.width > 0 && r.height > 0;
        };

        const dest = document.querySelector('#portalLoginDestination');
        const btn = document.querySelector('#btnLoginSubmit');
        const span2 = document.querySelector('#btnLoginSubmit > span:nth-of-type(2)');

        const destInfo = dest ? {
            exists: true,
            visible: isVis(dest),
            display: window.getComputedStyle(dest).display,
            hiddenAttr: dest.hasAttribute('hidden'),
            dataPortalDest: dest.getAttribute('data-portal-destination') || '',
            text: clean(dest.textContent).slice(0, 80),
            compactHtml: compactHtml(dest)
        } : { exists: false, visible: false, display: '', hiddenAttr: false, dataPortalDest: '', text: '', compactHtml: '' };

        const btnStyle = btn ? window.getComputedStyle(btn) : null;
        const btnInfo = btn ? {
            exists: true,
            visible: isVis(btn),
            href: btn.getAttribute('href') || '',
            resolvedHref: btn.href || '',
            hasHref: btn.hasAttribute('href'),
            onclick: btn.getAttribute('onclick') || '',
            dataPortalLogin: btn.getAttribute('data-portal-login') || '',
            opacity: btnStyle ? btnStyle.opacity : '',
            pointerEvents: btnStyle ? btnStyle.pointerEvents : '',
            cursor: btnStyle ? btnStyle.cursor : '',
            ariaDisabled: btn.getAttribute('aria-disabled') || '',
            tabIndex: btn.getAttribute('tabindex') || '',
            compactHtml: compactHtml(btn)
        } : { exists: false, visible: false, href: '', resolvedHref: '', hasHref: false, onclick: '', dataPortalLogin: '', opacity: '', pointerEvents: '', cursor: '', ariaDisabled: '', tabIndex: '', compactHtml: '' };

        const span2Info = span2 ? {
            exists: true,
            visible: isVis(span2),
            text: clean(span2.textContent).slice(0, 60)
        } : { exists: false, visible: false, text: '' };

        const dvraiLinks = Array.from(document.querySelectorAll('a[href*="dvrai"], a[href*="808gps"]'))
            .map(a => a.href || '')
            .filter(href => href.startsWith('http'))
            .slice(0, 5);

        const btnReady =
            btnInfo.exists &&
            btnInfo.visible &&
            btnInfo.ariaDisabled !== 'true' &&
            btnInfo.pointerEvents !== 'none' &&
            parseFloat(btnInfo.opacity || '0') > 0.7;
        const ready = btnReady || destInfo.visible || (btnInfo.hasHref && btnInfo.href.startsWith('http'));

        return { ready, btnReady, destInfo, btnInfo, span2Info, dvraiLinks };
    }), 4000, 'getPortalLoginState');
}

// พิมพ์ข้อมูลสภาพหน้า Portal ลง Log (ไม่ใช้ JSON braces เพื่อกัน GitHub Actions mask)
async function logPortalDiagnostics(activePage) {
    const frames = activePage.frames();
    console.log(`   [DEBUG] Current URL: ${activePage.url()} | Frames: ${frames.length}`);
    for (let i = 0; i < frames.length; i++) {
        console.log(`   [DEBUG] Frame[${i}] URL: ${frames[i].url() || 'blank'}`);
    }

    try {
        const st = await getPortalLoginState(activePage);
        console.log(`   [DEBUG] #portalLoginDestination exists=${st.destInfo.exists} visible=${st.destInfo.visible} display=${st.destInfo.display} hidden=${st.destInfo.hiddenAttr} data-portal-destination="${st.destInfo.dataPortalDest}" text="${st.destInfo.text}"`);
        if (st.destInfo.exists) {
            console.log(`   [DEBUG]   destHTML(no-class): ${st.destInfo.compactHtml}`);
        }
        console.log(`   [DEBUG] #btnLoginSubmit exists=${st.btnInfo.exists} visible=${st.btnInfo.visible} btnReady=${st.btnReady} hasHref=${st.btnInfo.hasHref} href="${st.btnInfo.href}" opacity=${st.btnInfo.opacity} pointerEvents=${st.btnInfo.pointerEvents} cursor=${st.btnInfo.cursor} ariaDisabled="${st.btnInfo.ariaDisabled}" tabindex="${st.btnInfo.tabIndex}" data-portal-login="${st.btnInfo.dataPortalLogin}"`);
        console.log(`   [DEBUG] #btnLoginSubmit span[2] exists=${st.span2Info.exists} visible=${st.span2Info.visible} text="${st.span2Info.text}"`);
        if (st.btnInfo.exists) {
            console.log(`   [DEBUG]   btnOnclick="${st.btnInfo.onclick}"`);
            console.log(`   [DEBUG]   btnHTML(no-class): ${st.btnInfo.compactHtml}`);
        }
        console.log(`   [DEBUG] dvrai/808gps links count=${st.dvraiLinks.length}: ${st.dvraiLinks.join(' || ')}`);
        return st;
    } catch (e) {
        console.log(`   [DEBUG] Main frame inspect error: ${e.message}`);
        return null;
    }
}

// นำทางพร้อมแกะรอย HTTP Redirect chain และดูเนื้อหาหน้าปลายทางจริง
async function gotoWithRedirectLog(targetPage, url, referer) {
    console.log(`   -> Navigating to: ${url}${referer ? ` (referer: ${referer})` : ''}`);
    const opts = { waitUntil: 'domcontentloaded', timeout: 60000 };
    if (referer) opts.referer = referer;

    const response = await targetPage.goto(url, opts);
    if (response) {
        const chain = response.request().redirectChain();
        if (chain.length > 0) {
            const chainStr = chain.map(r => {
                const resp = r.response();
                return `${resp ? resp.status() : '?'} ${r.url()}`;
            }).join(' -> ');
            console.log(`   [REDIRECT CHAIN] ${chainStr} -> ${response.status()} ${response.url()}`);
        } else {
            console.log(`   [HTTP] status=${response.status()} url=${response.url()} location=${response.headers()['location'] || 'none'}`);
        }
    } else {
        console.log(`   [HTTP] No document response returned. Current url=${targetPage.url()}`);
    }

    await new Promise(r => setTimeout(r, 2000));
    const after = await withTimeout(targetPage.evaluate(() => ({
        title: document.title || '',
        hasLwm: !!document.querySelector('#lwm'),
        hasLoginAccount: !!document.querySelector('#loginAccount'),
        hasPortalBtn: !!document.querySelector('#btnLoginSubmit')
    })), 5000, 'inspect after goto').catch(e => ({
        title: 'inspect_error:' + e.message,
        hasLwm: false,
        hasLoginAccount: false,
        hasPortalBtn: false
    }));

    console.log(`   [AFTER GOTO] url=${targetPage.url()} title="${after.title}" hasLwm=${after.hasLwm} hasLoginAccount=${after.hasLoginAccount} hasPortalBtn=${after.hasPortalBtn}`);
    return { page: targetPage, after };
}

// คลิกปุ่ม Login พร้อมรองรับทั้งเปลี่ยนหน้าในแท็บเดิมและเปิดแท็บใหม่
async function clickAndWaitLogin(activePage, browser, downloadDir, elementHandle, label, waitMs) {
    const urlBeforeClick = activePage.url();
    const beforeTargets = new Set(browser.targets());

    const coverInfo = await elementHandle.evaluate(node => {
        node.scrollIntoView({ behavior: 'instant', block: 'center', inline: 'center' });
        const rect = node.getBoundingClientRect();
        const cx = rect.left + rect.width / 2;
        const cy = rect.top + rect.height / 2;
        const topEl = document.elementFromPoint(cx, cy);
        const isCovered = !!(topEl && topEl !== node && !node.contains(topEl));
        const cls = (topEl && typeof topEl.className === 'string') ? topEl.className.split(' ').slice(0, 3).join('.') : '';
        return {
            isCovered,
            coveredBy: isCovered ? `${topEl.tagName}${cls ? '.' + cls : ''}` : ''
        };
    }).catch(() => ({ isCovered: false, coveredBy: '' }));

    const controller = { stopped: false };
    const navPromise = activePage
        .waitForNavigation({ waitUntil: 'domcontentloaded', timeout: waitMs })
        .then(() => ({ status: 'same_tab_nav_done', page: activePage }))
        .catch(() => ({ status: 'same_tab_nav_timeout', page: activePage }));
    const pollPromise = waitForLoginTransition(activePage, browser, beforeTargets, urlBeforeClick, waitMs, controller);

    try {
        if (coverInfo.isCovered) {
            console.log(`   ⚠️ ${label} covered by <${coverInfo.coveredBy}> — using DOM click.`);
            await elementHandle.evaluate(node => node.click());
        } else {
            await elementHandle.click();
        }
        console.log(`   Clicked: ${label}`);
    } catch (e) {
        if ((activePage.url() || '') === urlBeforeClick) {
            console.log(`   Mouse click failed (${e.message}) — trying DOM click on ${label}...`);
            await elementHandle.evaluate(node => node.click()).catch(() => {});
        }
    }

    let transition = await Promise.race([navPromise, pollPromise]);
    controller.stopped = true;
    console.log(`   Transition after ${label}: ${transition.status} -> ${transition.page.url()}`);

    if (transition.status === 'same_tab_navigated') {
        transition = await navPromise;
        console.log(`   Navigation settled: ${transition.status} -> ${activePage.url()}`);
    }

    let resultPage = await findLoginPage(browser) || transition.page;
    if (resultPage !== activePage) {
        await configurePage(resultPage, downloadDir);
        const curUrl = resultPage.url() || '';
        if (!curUrl || curUrl === 'about:blank') {
            await resultPage.waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 20000 }).catch(() => {});
        }
    }

    // เผื่อกรณีเป็นการ Redirect 2 ทอด รอสั้น ๆ แล้วเช็กหน้าปลายทางอีกรอบ
    if (!resultPage.url().includes('dvrai.net') && !resultPage.url().includes('808gps/login.html')) {
        const hasLwmNow = await resultPage.$('#lwm').catch(() => null);
        if (!hasLwmNow && transition.status !== 'stuck' && transition.status !== 'same_tab_nav_timeout') {
            await new Promise(r => setTimeout(r, 3000));
            resultPage = await findLoginPage(browser) || resultPage;
        }
    }

    return resultPage;
}

// เริ่มที่ LOGIN_URL เพื่อให้ dvrai.net ส่ง ?entry_ticket=... มาปลดล็อกปุ่มบน site.gpslccm.com
async function openLoginPageFromPortal(activePage, browser, downloadDir) {
    const monitor = attachPortalMonitor(activePage);
    try {
        // 1. เข้า dvrai.net/808gps/login.html ก่อน เพื่อรับ Redirect ?entry_ticket=... ไปที่ site.gpslccm.com
        console.log(`1. Opening LOGIN_URL first (to obtain entry_ticket if redirected): ${LOGIN_URL}`);
        const { after } = await gotoWithRedirectLog(activePage, LOGIN_URL);

        const reachedDirect =
            (activePage.url().includes('dvrai.net') || activePage.url().includes('808gps/login.html')) &&
            after.hasLwm;
        if (reachedDirect || after.hasLwm) {
            console.log('   ✅ Reached login page directly with #lwm!');
            return activePage;
        }

        // 2. ถ้าถูก Redirect มาที่ site.gpslccm.com/?entry_ticket=... ให้รอและปิด popup (#sitePopupModal)
        console.log('2. Waiting 4 seconds before checking/closing popup (#sitePopupModal)...');
        await new Promise(r => setTimeout(r, 4000));

        const closeSelectors = [
            '#sitePopupModal div.popup-card-panel > button',
            'div.popup-card-panel > button',
            'xpath/' + '//*[@id="sitePopupModal"]/div[2]/button'
        ];

        const closeFound = await findVisibleBySelectors(activePage, closeSelectors, 5000);
        if (closeFound) {
            try {
                try {
                    await closeFound.element.click();
                } catch (e) {
                    await closeFound.element.evaluate(node => node.click());
                }
                console.log(`   Clicked popup close button (${closeFound.selector})`);
            } finally {
                await closeFound.element.dispose().catch(() => {});
            }

            const closed = await activePage.waitForFunction(() => {
                const modal = document.querySelector('#sitePopupModal');
                if (!modal) return true;
                const st = window.getComputedStyle(modal);
                const r = modal.getBoundingClientRect();
                return st.display === 'none' || st.visibility === 'hidden' || parseFloat(st.opacity || '1') === 0 || r.width === 0 || r.height === 0;
            }, { timeout: 3000 }).then(() => true).catch(() => false);
            console.log(closed ? '   ✅ #sitePopupModal closed.' : '   ⚠️ #sitePopupModal may still be visible.');
        } else {
            console.log('   Popup close button not found (continuing to step 3).');
        }

        // 3. รอจน #btnLoginSubmit ปลดล็อก (สูงสุด 20 วินาที) แล้วกด #btnLoginSubmit > span[2]
        console.log('3. Waiting for #btnLoginSubmit to unlock (after entry_ticket)...');
        await new Promise(r => setTimeout(r, 2000));

        let portalState = null;
        const readyDeadline = Date.now() + 20000;
        while (Date.now() < readyDeadline) {
            try {
                portalState = await getPortalLoginState(activePage);
                if (portalState.ready) {
                    console.log('   ✅ Login button/destination unlocked!');
                    break;
                }
            } catch (e) {}
            await new Promise(r => setTimeout(r, 1000));
        }

        const diagState = await logPortalDiagnostics(activePage);
        if (diagState) portalState = diagState;
        monitor.dump('NET/CONSOLE BEFORE CLICK');
        await activePage.screenshot({ path: PORTAL_DEBUG_PATH, fullPage: true }).catch(() => {});

        const isReady = !!(portalState && portalState.ready);
        const waitMs = isReady ? 20000 : 6000;

        // ครั้งที่ 1: คลิกตรงที่ span[2] ตาม selector ที่ให้มา
        const spanFound = await findVisibleBySelectors(activePage, LOGIN_SPAN_SELECTORS, 5000);
        if (spanFound) {
            try {
                const resultPage = await clickAndWaitLogin(
                    activePage,
                    browser,
                    downloadDir,
                    spanFound.element,
                    `LOGIN span[2] (${spanFound.selector})`,
                    waitMs
                );
                const hasLwmNow = await resultPage.$('#lwm').catch(() => null);
                if (resultPage.url().includes('dvrai.net') || resultPage.url().includes('808gps/login.html') || hasLwmNow) {
                    return resultPage;
                }
            } finally {
                await spanFound.element.dispose().catch(() => {});
            }
        } else {
            console.warn('   ⚠️ None of the span[2] selectors matched a visible element.');
        }

        // ครั้งที่ 2: ถ้ายังไม่เปลี่ยนหน้า ลองคลิก #btnLoginSubmit หรือ #portalLoginDestination
        const fallbackFound = await findVisibleBySelectors(activePage, LOGIN_FALLBACK_SELECTORS, 3000);
        if (fallbackFound) {
            try {
                const resultPage = await clickAndWaitLogin(
                    activePage,
                    browser,
                    downloadDir,
                    fallbackFound.element,
                    `Fallback (${fallbackFound.selector})`,
                    waitMs
                );
                const hasLwmNow = await resultPage.$('#lwm').catch(() => null);
                if (resultPage.url().includes('dvrai.net') || resultPage.url().includes('808gps/login.html') || hasLwmNow) {
                    return resultPage;
                }
            } finally {
                await fallbackFound.element.dispose().catch(() => {});
            }
        }

        // ครั้งที่ 3: ถ้าปุ่มมี href ที่สมบูรณ์อยู่แล้ว ลองเปิด href นั้นตรง ๆ
        const btnResolvedHref = portalState && portalState.btnInfo ? portalState.btnInfo.resolvedHref : '';
        const isValidBtnHref =
            btnResolvedHref &&
            btnResolvedHref.startsWith('http') &&
            btnResolvedHref.replace(/\/$/, '') !== PORTAL_URL.replace(/\/$/, '');

        if (isValidBtnHref) {
            console.log(`   Trying resolved href from #btnLoginSubmit: ${btnResolvedHref}`);
            await gotoWithRedirectLog(activePage, btnResolvedHref, PORTAL_URL);
        }

        monitor.dump('NET/CONSOLE AFTER CLICK');
        await activePage.screenshot({ path: LOGIN_DEBUG_PATH, fullPage: true }).catch(() => {});
        return activePage;
    } finally {
        monitor.detach();
    }
}

(async () => {
    console.log(`--- Started GPS Report Automation (Night Shift) [${new Date().toLocaleString()}] ---`);

    if (!config.gpsUser || !config.gpsPass) {
        console.warn("WARNING: GPS_USER or GPS_PASSWORD is missing.");
    }

    const browser = await puppeteer.launch({
        headless: "new",
        ignoreHTTPSErrors: true,
        args: [
            '--no-sandbox',
            '--disable-setuid-sandbox',
            '--window-size=1920,1080',
            '--disable-popup-blocking',
            '--allow-running-insecure-content',
            '--ignore-certificate-errors',
            '--unsafely-treat-insecure-origin-as-secure=http://cctvwli.com:3001',
            '--disable-web-security',
            '--disable-features=IsolateOrigins,site-per-process,SafeBrowsing,DownloadBubble,DownloadBubbleV2',
            '--disable-site-isolation-trials',
            '--disable-client-side-phishing-detection',
            '--safebrowsing-disable-auto-update',
            '--safebrowsing-disable-download-protection',
            '--safebrowsing-disable-extension-blacklist',
            '--no-first-run',
            '--no-default-browser-check',
            '--lang=th-TH'
        ]
    });

    let page = await browser.newPage();
    await configurePage(page, downloadPath);

    try {
        const context = browser.defaultBrowserContext();
        await context.overridePermissions('http://cctvwli.com:3001', ['automatic-downloads']);
    } catch(e) { console.log('   Warning: Permission override failed:', e.message); }

    try {
        let isLoggedIn = false;
        let hasReachedLogin = false;
        let loginPageUrl = '';
        let portalFailCount = 0;
        const maxPortalAttempts = 3;
        const maxRetries = 20;

        for (let attempt = 1; attempt <= maxRetries; attempt++) {
            try {
                console.log(`\n>>> Login Attempt ${attempt}/${maxRetries} <<<`);

                if (!hasReachedLogin) {
                    const existingLoginTab = await findLoginPage(browser);
                    if (existingLoginTab) {
                        page = existingLoginTab;
                        await configurePage(page, downloadPath);
                    } else {
                        page = await openLoginPageFromPortal(page, browser, downloadPath);
                    }
                    loginPageUrl = page.url();
                    console.log(`   Current Login URL: ${loginPageUrl}`);
                } else {
                    await page.goto(loginPageUrl || LOGIN_URL, { waitUntil: 'networkidle2', timeout: 60000 });
                }

                try {
                    await page.waitForSelector('#lwm', { timeout: hasReachedLogin ? 15000 : 25000 });
                    hasReachedLogin = true;
                } catch (waitErr) {
                    hasReachedLogin = false;
                    portalFailCount++;
                    throw new Error(`#lwm not found at ${page.url()} (${waitErr.message})`);
                }

                await new Promise(r => setTimeout(r, 2000));

                const captchaElement = await page.$('#lwm');
                if (!captchaElement) throw new Error('Captcha not found');
                const captchaImage = await captchaElement.screenshot();

                const worker = await Tesseract.createWorker('eng');
                await worker.setParameters({ tessedit_char_whitelist: '0123456789' });
                const { data: { text } } = await worker.recognize(captchaImage);
                await worker.terminate();

                const captchaCode = text.trim().replace(/\s/g, '');
                console.log(`   READ CAPTCHA: "${captchaCode}"`);

                if (!captchaCode || captchaCode.length < 4) { continue; }

                await page.type('#loginAccount', config.gpsUser);
                await page.type('#loginPassword', config.gpsPass);
                await page.type('#phraseLogin', captchaCode);

                console.log('   Clicking Login...');
                await Promise.all([
                    page.click('#loginSubmit'),
                    page.waitForNavigation({ waitUntil: 'networkidle0', timeout: 5000 }).catch(() => {})
                ]);

                const stillHasLoginForm = await page.$('#loginAccount').catch(() => null);
                if (!page.url().includes('login.html') && !stillHasLoginForm) {
                    console.log('   SUCCESS: Login Successful!');
                    isLoggedIn = true;
                    await new Promise(r => setTimeout(r, 10000));
                    break;
                }
            } catch (err) {
                console.log(`   Retry reason: ${err.message}`);
                if (!hasReachedLogin && portalFailCount >= maxPortalAttempts) {
                    throw new Error(`Failed to reach login page after ${maxPortalAttempts} portal attempts. Last error: ${err.message}`);
                }
            }
        }

        if (!isLoggedIn) throw new Error(`Failed to login.`);

        // --- STEP 5: Report Center ---
        console.log('5. Accessing Report Center...');
        let reportPage = null;
        const initialPages = await browser.pages();
        const initialPageCount = initialPages.length;
        const startTime = Date.now();

        while (Date.now() - startTime < 60000) {
            const currentPages = await browser.pages();
            if (currentPages.length > initialPageCount) {
                reportPage = currentPages[currentPages.length - 1];
                break;
            }
            try {
                await page.evaluate(() => {
                    if (typeof showReportCenter === 'function') { showReportCenter(); return true; }
                    else {
                        const btn = document.querySelector('div[onclick*="showReportCenter"]') || document.querySelector('#main-topPanel > div.header-nav > div:nth-child(7)');
                        if (btn) { btn.click(); return true; }
                    }
                    return false;
                });
            } catch (e) {}
            await new Promise(r => setTimeout(r, 5000));
        }

        if (!reportPage) {
            const finalPages = await browser.pages();
            if (finalPages.length > initialPageCount) reportPage = finalPages[finalPages.length - 1];
            else throw new Error("Failed to open Report Center.");
        }

        try { await reportPage.waitForNavigation({ waitUntil: 'domcontentloaded', timeout: 30000 }); } catch(e) {}
        try { await reportPage.waitForSelector('xpath//*[@id="root"]', { timeout: 10000 }); } catch (e) {}
        await reportPage.setViewport({ width: 1920, height: 1080 });

        try {
            const clientReport = await reportPage.target().createCDPSession();
            await clientReport.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: downloadPath });
            await clientReport.send('Browser.setDownloadBehavior', { behavior: 'allow', downloadPath: downloadPath, eventsEnabled: true });
        } catch (e) {}

        // --- STEP 6: Report Filters ---
        console.log('6. Configuring Report Filters...');
        let dmsClicked = false;

        const dmsSelectors = [
            '//*[local-name()="svg" and @data-testid="FaceIcon"]/..',
            '//*[@id="root"]/div/div[2]/div[1]/div/button[2]',
            '//button[contains(., "รายงาน DMS")]'
        ];

        for (const selector of dmsSelectors) {
            if (dmsClicked) break;
            try {
                const xpSelector = `xpath/${selector}`;
                await reportPage.waitForSelector(xpSelector, { visible: true, timeout: 5000 });
                const elements = await reportPage.$$(xpSelector);
                if (elements.length > 0) {
                    await elements[0].click();
                    console.log(`   Clicked DMS via XPath: ${selector}`);
                    dmsClicked = true;
                }
            } catch (e) {}
        }

        if (!dmsClicked) {
            try {
                dmsClicked = await reportPage.evaluate(() => {
                    const buttons = Array.from(document.querySelectorAll('button'));
                    const dmsBtn = buttons.find(b => b.textContent.includes('รายงาน DMS'));
                    if (dmsBtn) { dmsBtn.click(); return true; }
                    return false;
                });
                if (dmsClicked) console.log('   Clicked DMS via JS Text Search');
            } catch (e) {}
        }

        if (!dmsClicked) throw new Error('Could not select DMS Report button.');

        await new Promise(r => setTimeout(r, 2000));
        await clickByXPath(reportPage, '//div[contains(@class, "css-xn5mga")]//tr[2]//td[2]//div/div', 'Alert Type Dropdown');
        await new Promise(r => setTimeout(r, 1000));

        const selectOption = async (optionText) => {
            const selector = `xpath///div[contains(text(), '${optionText}')]`;
            const elements = await reportPage.$$(selector);
            if (elements.length > 0) await elements[0].click();
        };

        await selectOption('แจ้งเตือนการหาวนอน');
        await new Promise(r => setTimeout(r, 500));
        await selectOption('แจ้งเตือนการหลับตา');
        await reportPage.keyboard.press('Escape');

        // Night Shift Logic (18:00 Yesterday - 06:00 Today) + Timezone Asia/Bangkok
        const thaiDateObj = new Date(new Date().toLocaleString("en-US", { timeZone: "Asia/Bangkok" }));
        const yyyy = thaiDateObj.getFullYear();
        const mm = String(thaiDateObj.getMonth() + 1).padStart(2, '0');
        const dd = String(thaiDateObj.getDate()).padStart(2, '0');
        const todayStr = `${yyyy}-${mm}-${dd}`;

        const yesterdayObj = new Date(thaiDateObj);
        yesterdayObj.setDate(yesterdayObj.getDate() - 1);
        const y_yyyy = yesterdayObj.getFullYear();
        const y_mm = String(yesterdayObj.getMonth() + 1).padStart(2, '0');
        const y_dd = String(yesterdayObj.getDate()).padStart(2, '0');
        const yesterdayStr = `${y_yyyy}-${y_mm}-${y_dd}`;

        const startDateTime = `${yesterdayStr} 18:00:00`;
        const endDateTime = `${todayStr} 06:00:00`;

        console.log(`   Setting Time: ${startDateTime} to ${endDateTime}`);

        await clickByXPath(reportPage, '//div[contains(@class, "css-xn5mga")]//tr[3]//td[2]//input', 'Start Date');
        await reportPage.keyboard.down('Control'); await reportPage.keyboard.press('A'); await reportPage.keyboard.up('Control');
        await reportPage.keyboard.press('Backspace'); await reportPage.keyboard.type(startDateTime); await reportPage.keyboard.press('Enter');

        await clickByXPath(reportPage, '//div[contains(@class, "css-xn5mga")]//tr[3]//td[4]//input', 'End Date');
        await reportPage.keyboard.down('Control'); await reportPage.keyboard.press('A'); await reportPage.keyboard.up('Control');
        await reportPage.keyboard.press('Backspace'); await reportPage.keyboard.type(endDateTime); await reportPage.keyboard.press('Enter');

        await new Promise(r => setTimeout(r, 500));
        await reportPage.keyboard.press('Tab');
        await new Promise(r => setTimeout(r, 300));
        await reportPage.keyboard.press('Enter');

        console.log('   Waiting 120s for report generation...');
        await new Promise(r => setTimeout(r, 120000));

        console.log('   Clicking EXCEL (via Keyboard Tab+Enter)...');
        await reportPage.keyboard.press('Tab');
        await new Promise(r => setTimeout(r, 500));
        await reportPage.keyboard.press('Enter');

        console.log('   Waiting 60s for Save Dialog...');
        await new Promise(r => setTimeout(r, 60000));

        console.log('   Clicking SAVE (Floppy Disk)...');
        const saveXPath = `//*[@id="root"]/div/div[1]/div[2]/div[2]/div/div/div/ul/li/div/div/div/div/button/svg | //*[@data-testid="SaveOutlinedIcon"]`;
        await clickByXPath(reportPage, saveXPath, 'Save Icon', 60000).catch(() => console.log('Try JS Save'));

        console.log('7. Waiting for file download...');
        let downloadedFile = await waitForFileToDownload(config.downloadTimeout);

        const ext = path.extname(downloadedFile);
        if (!ext || (ext !== '.xls' && ext !== '.xlsx')) {
            const dir = path.dirname(downloadedFile);
            const newName = `GPS_Report_Night_${todayStr}.xlsx`;
            const newFilePath = path.join(dir, newName);
            if (fs.existsSync(newFilePath)) try { fs.unlinkSync(newFilePath); } catch(e) {}
            try { fs.renameSync(downloadedFile, newFilePath); downloadedFile = newFilePath; } catch (e) {}
        }

        const processResult = await processExcelFile(downloadedFile);
        downloadedFile = processResult.filePath;
        const pivotData = processResult.pivotData;
        const rawDataToUpload = processResult.rawData;

        if (rawDataToUpload && rawDataToUpload.length > 0) {
            await appendToGoogleSheet(rawDataToUpload);
        } else {
            console.log('   ⚠️ No raw data found to upload to Google Sheets.');
        }

        const pdfFilePath = await generatePDFSummary(page, pivotData, todayStr);

        // --- STEP 8: Email ---
        console.log(`8. Sending Email...`);
        await sendEmail(
            `THAI TRACKING DMS REPORT: ${todayStr} (Night Shift)`,
            `ถึง ผู้เกี่ยวข้อง\n\nเรื่อง รายงาน THAI TRACKING DMS REPORT รอบ 18:00 ถึง 06:00 น. และ สรุปกราฟ PDF Top 10\n\nPassword 9999\n\nLink Dashboard and Monitoring Checksheet\n\nhttps://script.google.com/macros/s/AKfycbzhTXXdegU_3Sx9gaRtcAJdWsIpudOWq-sUW5rxDGsqt2eX31MR3Ikk6-fhAlaV8Yd0uw/exec\n\nด้วยความนับถือ\nBOT REPORT`,
            [downloadedFile, pdfFilePath]
        );

        // --- STEP 9: Cleanup ---
        console.log('9. Cleaning up files...');
        if (fs.existsSync(downloadedFile)) fs.unlinkSync(downloadedFile);
        if (fs.existsSync(pdfFilePath)) fs.unlinkSync(pdfFilePath);
        console.log('   Cleanup done.');

    } catch (error) {
        console.error('!!! PROCESS FAILED !!!', error);
        const pages = await browser.pages();
        const activePage = pages[pages.length - 1];
        const errorScreenshotPath = path.resolve(__dirname, 'error_debug.png');
        await activePage.screenshot({ path: errorScreenshotPath, fullPage: true }).catch(() => {});
        const debugFiles = [errorScreenshotPath, PORTAL_DEBUG_PATH, LOGIN_DEBUG_PATH].filter(p => fs.existsSync(p));
        await sendEmail(`GPS Automation FAILED`, `Error details: ${error.message}`, debugFiles);
        process.exit(1);
    } finally {
        await browser.close();
    }
})();
