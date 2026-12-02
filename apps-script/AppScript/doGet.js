function START_HERE_AUTHORIZE() {
    return authorize();
}

function authorize() {
    Logger.log("=== เริ่มต้นการยืนยันสิทธิ์เข้าถึง (Authorize) ===");
    try {
        const ss = typeof getMainSpreadsheet === 'function' ? getMainSpreadsheet() : SpreadsheetApp.getActiveSpreadsheet();
        Logger.log("Spreadsheet: " + (ss ? ss.getName() : "OK"));
    } catch (e) {
        Logger.log("Spreadsheet notice: " + e.message);
    }
    try {
        const root = DriveApp.getRootFolder();
        Logger.log("Drive: " + (root ? root.getName() : "OK"));
    } catch (e) {
        Logger.log("Drive notice: " + e.message);
    }
    try {
        if (typeof Drive !== 'undefined' && Drive.Files) {
            Logger.log("Drive Advanced Service: OK");
        }
    } catch (e) {
        Logger.log("Drive Advanced Service notice: " + e.message);
    }
    Logger.log("Authorized user: " + Session.getActiveUser().getEmail());
    Logger.log("=== ตรวจสอบและให้สิทธิ์เข้าถึงสำเร็จเรียบร้อย ===");
    return "AUTHORIZED_SUCCESS";
}

function doGet(e) {
    const action = (e && e.parameter) ? e.parameter.action : null;

    if (action === 'fetchActivity') {
        const result = fetchDataForActivity();
        return ContentService
            .createTextOutput(JSON.stringify(result))
            .setMimeType(ContentService.MimeType.JSON);
    }

    if (action === 'connectDB') {
        const result = typeof CONNECT_DATABASE_NOW === 'function' ? CONNECT_DATABASE_NOW() : { status: false, msg: 'ฟังก์ชัน CONNECT_DATABASE_NOW ไม่พร้อมใช้งาน' };
        return ContentService
            .createTextOutput(JSON.stringify(result, null, 2))
            .setMimeType(ContentService.MimeType.JSON);
    }

    const page = HtmlService.createTemplateFromFile('Html/Index').evaluate()
        .addMetaTag('viewport', 'width=device-width, initial-scale=1')
        .setTitle((typeof TitleEng !== 'undefined' && TitleEng ? TitleEng : "E-Smart Office") + " | " + (typeof Title !== 'undefined' && Title ? Title : "ระบบสำนักงานอิเล็กทรอนิกส์"))
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

    try {
        if (typeof FaviconUrl !== 'undefined' && FaviconUrl && FaviconUrl.trim() !== '') {
            page.setFaviconUrl(FaviconUrl.trim());
        }
    } catch (favErr) {
        Logger.log("Favicon notice: " + favErr.message);
    }

    return page;
};

const MAIN_SPREADSHEET_ID = '1EeWlwhv6_NAVPvmc21Q8RabJ9LPneRtZMRlUYnVYvFk';

function getMainSpreadsheet() {
    try {
        const ss = SpreadsheetApp.getActiveSpreadsheet();
        if (ss) return ss;
    } catch (e) {
        Logger.log('getActiveSpreadsheet notice: ' + e.message);
    }
    try {
        if (typeof MAIN_SPREADSHEET_ID !== 'undefined' && MAIN_SPREADSHEET_ID) {
            return SpreadsheetApp.openById(MAIN_SPREADSHEET_ID);
        }
    } catch (e) {
        Logger.log('openById error: ' + e.message);
    }
    return null;
}

const _activeSS = getMainSpreadsheet();
const SettingSystem = _activeSS ? _activeSS.getSheetByName('Setting') : null;
const _settingVals = SettingSystem ? SettingSystem.getRange('B1:B7').getDisplayValues() : [];
const Title = _settingVals[0] ? _settingVals[0][0] : "ระบบสำนักงานอิเล็กทรอนิกส์";
const TitleEng = _settingVals[1] ? _settingVals[1][0] : "E-Smart Office";
const FaviconUrl = _settingVals[2] ? _settingVals[2][0] : "";
const AgencyName = _settingVals[3] ? _settingVals[3][0] : "";
const LogoSystem = _settingVals[4] ? _settingVals[4][0] : "";
const RedirectUri = _settingVals[6] ? _settingVals[6][0] : "";

const SettingSheet = _activeSS ? _activeSS.getSheetByName('SetSheet') : null;
const _sheetVals = SettingSheet ? SettingSheet.getRange('B1:B9').getDisplayValues() : [];
const SheetSetting = _sheetVals[0] ? _sheetVals[0][0] : "";
const SheetUsers = _sheetVals[1] ? _sheetVals[1][0] : "";
const SheetProfile = _sheetVals[2] ? _sheetVals[2][0] : "";
const SheetRequest = _sheetVals[3] ? _sheetVals[3][0] : "";
const SheetForm = _sheetVals[4] ? _sheetVals[4][0] : "";
const SheetLog = _sheetVals[5] ? _sheetVals[5][0] : "";
const SheetEvaluate = _sheetVals[6] ? _sheetVals[6][0] : "";
const SheetRoom = _sheetVals[7] ? _sheetVals[7][0] : "";
const SheetCar = _sheetVals[8] ? _sheetVals[8][0] : "";

const SettingFolder = _activeSS ? _activeSS.getSheetByName('SetFolder') : null;
const _folderVals = SettingFolder ? SettingFolder.getRange('B1:B5').getDisplayValues() : [];
const FolderUsersUrl = ((_folderVals[0] && _folderVals[0][0]) || '').split('/');
const FolderProfilesUrl = ((_folderVals[1] && _folderVals[1][0]) || '').split('/');
const FolderFormUrl = ((_folderVals[2] && _folderVals[2][0]) || '').split('/');
const FolderRoomUrl = ((_folderVals[3] && _folderVals[3][0]) || '').split('/');
const FolderCarUrl = ((_folderVals[4] && _folderVals[4][0]) || '').split('/');
const FolderUsers = FolderUsersUrl[5] || '';
const FolderProfiles = FolderProfilesUrl[5] || '';
const FolderForm = FolderFormUrl[5] || '';
const FolderRoom = FolderRoomUrl[5] || '';
const FolderCar = FolderCarUrl[5] || '';

let _activitySheetInstance = null;
let _cachedDefaultUserUUID = null;

function getActivitySheetInstance() {
    if (_activitySheetInstance) return _activitySheetInstance;
    try {
        if (typeof SheetLog !== 'undefined' && SheetLog) {
            const ss = SpreadsheetApp.openByUrl(SheetLog);
            if (ss) {
                let s = ss.getSheetByName("Activity");
                if (!s) {
                    s = ss.insertSheet("Activity");
                    s.appendRow(["UUID", "Timestamp", "Activity"]);
                }
                _activitySheetInstance = s;
                return s;
            }
        }
    } catch (e) {
        Logger.log('Open SheetLog Activity error: ' + e.message);
    }
    return null;
}

function resolveValidActivityUUID(rawUid) {
    const clean = String(rawUid || '').replace(/^'/, '').trim();
    try {
        if (typeof SheetUsers !== 'undefined' && SheetUsers) {
            const uSheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
            if (uSheet) {
                const uRows = uSheet.getDataRange().getDisplayValues();
                if (clean && clean !== 'ADMIN' && clean !== 'SYSTEM' && clean !== 'undefined' && clean !== 'null') {
                    for (let i = 1; i < uRows.length; i++) {
                        const rowUid = String(uRows[i][0] || '').replace(/^'/, '').trim();
                        const rowUname = String(uRows[i][1] || '').replace(/^'/, '').trim();
                        const rowEmail = String(uRows[i][11] || '').trim();
                        if (rowUid === clean || rowUname.toLowerCase() === clean.toLowerCase() || (rowEmail && rowEmail.toLowerCase() === clean.toLowerCase())) {
                            return rowUid;
                        }
                    }
                    return clean;
                }
                if (_cachedDefaultUserUUID) return _cachedDefaultUserUUID;
                for (let i = 1; i < uRows.length; i++) {
                    if (String(uRows[i][0] || '').trim() && String(uRows[i][13] || '') === '1') {
                        _cachedDefaultUserUUID = String(uRows[i][0]).trim();
                        return _cachedDefaultUserUUID;
                    }
                }
                if (uRows.length > 1 && String(uRows[1][0] || '').trim()) {
                    _cachedDefaultUserUUID = String(uRows[1][0]).trim();
                    return _cachedDefaultUserUUID;
                }
            }
        }
    } catch (e) { }
    return clean || 'ADMIN';
}

const Activity = {
    appendRow: (row) => {
        try {
            const sheet = getActivitySheetInstance();
            if (!sheet || !Array.isArray(row)) return;
            const uid = resolveValidActivityUUID(row[0]);
            const tsRaw = row[1];
            const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';
            let tsDate = (tsRaw instanceof Date && !isNaN(tsRaw.getTime())) ? tsRaw : new Date();
            const tsStr = Utilities.formatDate(tsDate, tz, 'dd/MM/yyyy, HH:mm:ss');
            const actionText = String(row[2] || '').trim();
            if (!actionText) return;
            return sheet.appendRow([uid, "'" + tsStr, actionText]);
        } catch (e) {
            Logger.log('Activity log error: ' + e.message);
        }
    }
};

function logClientActivity(UUID, actionText) {
    try {
        if (!actionText) return { status: false };
        Activity.appendRow([UUID, new Date(), String(actionText).trim()]);
        return { status: true };
    } catch (e) {
        return { status: false, msg: e.message };
    }
};
function getSetting() {
    const defaultLogo = "https://raw.githubusercontent.com/JacketJK/image/main/JK-Store_Logo.png";
    const defaultFavicon = "https://raw.githubusercontent.com/JacketJK/image/main/uploads/icon-192.png";
    let res = [];
    try {
        if (typeof _settingVals !== 'undefined' && Array.isArray(_settingVals)) {
            res = _settingVals.map(r => (r && r[0] !== undefined ? String(r[0]).trim() : ''));
        }
    } catch (e) { }
    while (res.length < 7) res.push('');
    if (!res[0]) res[0] = "ระบบสำนักงานอิเล็กทรอนิกส์";
    if (!res[1]) res[1] = "E-Smart Office";
    if (!res[2]) res[2] = defaultFavicon;
    if (!res[3]) res[3] = "สำนักงาน";
    if (!res[4]) res[4] = defaultLogo;
    return res;
};

function generateUUID() {
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) {
        var r = Math.random() * 16 | 0,
            v = c == 'x' ? r : (r & 0x3 | 0x8);
        return v.toString(16);
    });
};

function formatToDateThai(date) {
    if (!date) return '-';
    if (!(date instanceof Date) || isNaN(date.getTime())) {
        return String(date);
    }
    const thaiMonths = [
        'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.',
        'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'
    ];
    const thaiMonth = thaiMonths[date.getMonth()];
    let thaiYear = date.getFullYear();
    if (thaiYear < 2400) {
        thaiYear += 543;
    } else if (thaiYear > 2900) {
        thaiYear -= 543;
    }
    const hours = date.getHours();
    const minutes = date.getMinutes();
    const thaiDate = date.getDate() + ' ' + thaiMonth + ' ' + thaiYear + ' เวลา ' + hours + ':' + (minutes < 10 ? '0' : '') + minutes + ' น.';

    return thaiDate;
};

function formatThaiDateOnly(dateVal) {
    if (!dateVal) return '-';
    if (typeof dateVal === 'string') {
        let str = dateVal.trim();
        if (!str || str === '-') return '-';
        if (str.includes('3112')) str = str.replace(/3112/g, '2569');
        str = str.replace(/\s*เวลา\s*\d{1,2}:\d{2}(?::\d{2})?\s*น\.?/gi, '').replace(/\s+\d{1,2}:\d{2}(?::\d{2})?$/g, '').trim();
        const dmyMatch = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
        if (dmyMatch) {
            const day = parseInt(dmyMatch[1], 10);
            const month = parseInt(dmyMatch[2], 10);
            let year = parseInt(dmyMatch[3], 10);
            if (year < 2400) year += 543;
            else if (year > 2900) year -= 543;
            const thaiMonths = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
            const mStr = (month >= 1 && month <= 12) ? thaiMonths[month - 1] : month;
            return `${day} ${mStr} ${year}`;
        }
        const ymdMatch = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
        if (ymdMatch) {
            let year = parseInt(ymdMatch[1], 10);
            const month = parseInt(ymdMatch[2], 10);
            const day = parseInt(ymdMatch[3], 10);
            if (year < 2400) year += 543;
            else if (year > 2900) year -= 543;
            const thaiMonths = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
            const mStr = (month >= 1 && month <= 12) ? thaiMonths[month - 1] : month;
            return `${day} ${mStr} ${year}`;
        }
        return str;
    }
    if (dateVal instanceof Date && !isNaN(dateVal.getTime())) {
        const thaiMonths = [
            'ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.',
            'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'
        ];
        const day = dateVal.getDate();
        const thaiMonth = thaiMonths[dateVal.getMonth()];
        let year = dateVal.getFullYear();
        if (year < 2400) year += 543;
        else if (year > 2900) year -= 543;
        return `${day} ${thaiMonth} ${year}`;
    }
    return String(dateVal);
};

function sendCodePassword(obj, UUID) {
    const password = Math.floor(100000 + Math.random() * 90000);

    const subject = 'Verification Registor ' + Title;
    const body = `
        <!DOCTYPE html>
        <html lang="th">
        <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>OTP Verification</title>
        <style>
            body {
                font-family: Prompt, sans-serif;
                color: #333;
            }
            .container {
                max-width: 600px;
                margin: auto;
                padding: 20px;
                border: 1px solid #ddd;
                border-radius: 20px;
            }
            .header {
                color: #1B4332;
                text-align: center;
            }
            .otp {
                text-align: left;
                margin-left: 20px;
                margin-top: 5px;
                font-size: 18px;
                font-weight: bold;
                color: #2D6A4F;
            }
            .signature {
                margin-top: 20px;
                text-align: right;
                flex-direction: column;
                display: flex;
            }
            .user-container {
                margin-top: 20px;
                margin-bottom: 20px;
            }
            p {
                text-align: justify;
            }
        </style>
        </head>
        <body>
            <div class="container">
                <h2 class="header">ยืนยันการสมัครใช้งานระบบ</h2>
                <p>เรียน คุณ${obj.registor_data_3}</p>
                <p>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;คุณได้ลงทะเบียนใช้งานระบบ  สำเร็จแล้ว โดยสามารถเข้าใช้งานระบบได้ นำชื่อผู้ใช้งาน (หมายเลขบัตรประจำตัวประชาชน) และรหัสผ่าน ไปกรอกในระบบเพื่อเข้าใช้งาน</p>
                <div class="user-container">
                    <div class="otp">ชื่อผู้ใชงาน : <span>${obj.registor_data_1}</span></div>
                    <div class="otp">รหัสผ่าน : <span>${password}</span></div>
                    <div class="otp" style="font-size: 16px; margin-top: 10px;">ลิงก์ : <a href="${RedirectUri}?confirm=${UUID}" >ยืนยันการลงทะเบียน</a></div>
                </div>
                <p>ระบบจะสุ่มตั้งรหัสผ่านให้กับท่าน โดยสามารถเข้าไปเปลี่ยนรหัสผ่านได้ในระบบ หรือสามารถแจ้งกับแอดมินที่ดูแลระบบให้กับท่าน</p>  
                <div class="signature">
                    <span>${AgencyName}</span>
                    <span>${Title}</span>
                    <span>วันที่ ${formatToDateThai(new Date())}</p>
                </div>
            </div>
        </body>
        </html>
    `;

    MailApp.sendEmail({
        to: obj.registor_data_10,
        subject: subject,
        htmlBody: body,
    });

    return password;
};

function forgetsendOTP(email) {
    const otp = Math.floor(1000 + Math.random() * 9000);

    const subject = 'OTP Verification Reset Password';
    const body = `
        <!DOCTYPE html>
        <html lang="th">
        <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>OTP Verification Reset Password</title>
        <style>
            body {
                font-family: Prompt, sans-serif;
                color: #333;
            }
            .container {
                max-width: 600px;
                margin: auto;
                padding: 20px;
                border: 1px solid #ddd;
                border-radius: 5px;
            }
            .header {
                color: #0056b3;
                text-align: center;
            }
            .otp {
                text-align: center;
                margin: 20px;
                font-size: 24px;
                font-weight: bold;
                color: #0056b3;
            }
            .signature {
                margin-top: 20px;
                text-align: right;
                flex-direction: column;
                display: flex;
            }
        </style>
        </head>
        <body>
            <div class="container">
                <h2 class="header">ยืนยันรหัส OTP เพื่อตั้งรหัสผ่านใหม่</h2>
                <p>เรียน ผู้ใช้งานระบบ,</p>
                <p>ขอบคุณที่ใช้บริการของเรา รหัสผ่านครั้งเดียว (OTP) ของคุณสำหรับการรีเซ็ตรหัสผ่านคือ:</p>
                <div class="otp">${otp}</div>
                <p>กรุณาใช้ OTP นี้เพื่อดำเนินการยืนยันให้เสร็จสมบูรณ์ OTP นี้มีอายุการใช้งานจำกัดเท่านั้น</p>
                <p>หากคุณไม่ได้ร้องขอรหัสนี้ โปรดละเว้นอีเมลนี้</p>
                <div class="signature">
                    <span>${AgencyName}</span>
                    <span>${Title}</span>
                    <span>วันที่ ${formatToDateThai(new Date())}</p>
                </div>
            </div>
        </body>
        </html>
    `;

    MailApp.sendEmail({
        to: email,
        subject: subject,
        htmlBody: body,
    });

    return otp;
};

function formatDate(date) {
    const year = date.getFullYear().toString().slice(-2);
    const month = ('0' + (date.getMonth() + 1)).slice(-2);
    const day = ('0' + date.getDate()).slice(-2);
    const hours = ('0' + date.getHours()).slice(-2);
    const minutes = ('0' + date.getMinutes()).slice(-2);
    const seconds = ('0' + date.getSeconds()).slice(-2);
    return year + month + day + hours + minutes + seconds;
}

function generateRandomKey() {
    const characters = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
    const currentDate = new Date();
    const timestamp = formatDate(currentDate);
    let key = timestamp;
    for (let i = 0; i < 5; i++) {
        const randomIndex = Math.floor(Math.random() * characters.length);
        key += characters[randomIndex];
    }

    return key;
};

function fetchDataFromSheet(UUID, sheetName) {
    const sheet = SpreadsheetApp.openByUrl(SheetProfile).getSheetByName(sheetName);
    const data = sheet.getDataRange().getValues();

    const matchingRows = data.filter(row => row[1] === UUID && row[2]);

    if (matchingRows.length > 0) {
        const parsedData = matchingRows.map(row => {
            let parsed = {};
            try {
                parsed = typeof row[2] === 'string' && row[2].trim() ? JSON.parse(row[2]) : {};
            } catch (e) {
                parsed = {};
            }
            return {
                id: row[0],
                ...parsed
            };
        });
        return parsedData;
    } else {
        return null;
    }
};

function fetchDataRequestChangeTime() {
    const sheet = SpreadsheetApp.openByUrl(SheetRequest).getSheetByName("Change-Time-Check-In/Out");
    const sheetUsers = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const data = sheet.getDataRange().getDisplayValues();
    const userdata = sheetUsers.getDataRange().getValues();

    const matchingRows = data.filter(row => row[0] !== "Key");

    if (matchingRows.length > 0) {
        const parsedData = matchingRows.map(row => {
            const matchingUserRows = userdata.filter(userRow => userRow[0] === row[1]);

            const userRequestData = matchingUserRows.map(userRow => ({
                UUID: userRow[0],
                Username: userRow[1],
                Prefix: userRow[3],
                FirstName: userRow[4],
                Surname: userRow[5],
                FullName: userRow[3] + userRow[4] + " " + userRow[5],
                Unique: userRow[6],
                Bureau: userRow[7],
                WorkGroup: userRow[8],
                JobPosition: userRow[9],
                TelephoneNumber: userRow[10],
                EMail: userRow[11],
                Profile: userRow[12],
                UsageRights: userRow[13],
                TokenLine: userRow[14],
                PIN: userRow[15],
                Status: userRow[16],
                NickName: userRow[17],
                DateWorkStart: userRow[18],
                WorkShift: userRow[19],
            }));

            return {
                id: row[0],
                uuid: row[1],
                oldtime: row[6],
                datecreate: row[2],
                note: row[4],
                shift: row[5],
                status: row[7],
                timerequest: row[3],
                userrequest: userRequestData,
            };
        });

        return parsedData;
    } else {
        return null;
    }
};

function fetchDataForTimelineRequest() {
    const sheet = SpreadsheetApp.openByUrl(SheetRequest).getSheetByName("Timeline-ChangeTime");
    const sheetUsers = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const data = sheet.getDataRange().getDisplayValues();
    const userdata = sheetUsers.getDataRange().getValues();

    const userMap = new Map(userdata.map(row => [row[0], row]));

    const combinedData = data.map(row => {
        const userInfo = userMap.get(row[1]);
        if (userInfo) {
            return [...row, ...userInfo];
        }
        return row;
    });

    return combinedData;
};

function fetchDataUsers() {
    const sheet = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
    const data = sheet.getDataRange().getDisplayValues();

    if (data.length <= 1) return [];

    return data.slice(1).map(row => ({
        UUID: row[0],
        Username: row[1],
        Prefix: row[3],
        FirstName: row[4],
        Surname: row[5],
        FullName: (row[3] || '') + (row[4] || '') + " " + (row[5] || ''),
        Unique: row[6],
        Bureau: row[7],
        WorkGroup: row[8],
        JobPosition: row[9],
        TelephoneNumber: row[10],
        EMail: row[11],
        Profile: row[12],
        UsageRights: row[13],
        TokenLine: row[14],
        PIN: row[15],
        Status: row[16],
        EmploymentStatus: row[15] || '',
        NickName: row[17] || '',
        DateWorkStart: row[18] || '',
        WorkShift: row[19] || ''
    }));
};

function fetchDataForActivity(limitInput, offsetInput) {
    try {
        const sheet = getActivitySheetInstance();
        if (!sheet) return { items: [], totalCount: 0, offset: 0, limit: 100, hasMore: false, remainingCount: 0 };

        const sheetUsers = SpreadsheetApp.openByUrl(SheetUsers).getSheetByName("ID-Users");
        const userdata = sheetUsers ? sheetUsers.getDataRange().getDisplayValues() : [];

        const userMap = new Map();
        let defaultAdminRow = null;
        for (let i = 1; i < userdata.length; i++) {
            const uRow = userdata[i];
            const uid = String(uRow[0] || '').replace(/^'/, '').trim();
            const uname = String(uRow[1] || '').replace(/^'/, '').trim();
            const uemail = String(uRow[11] || '').trim().toLowerCase();
            if (uid) userMap.set(uid, uRow);
            if (uname) {
                userMap.set(uname, uRow);
                userMap.set(uname.toLowerCase(), uRow);
            }
            if (uemail) userMap.set(uemail, uRow);
            if (!defaultAdminRow && String(uRow[13] || '') === '1') {
                defaultAdminRow = uRow;
            }
        }
        if (!defaultAdminRow && userdata.length > 1) {
            defaultAdminRow = userdata[1];
        }

        const lastRow = sheet.getLastRow();
        const totalCount = Math.max(0, lastRow - 1);
        if (totalCount === 0) {
            return { items: [], totalCount: 0, offset: 0, limit: 100, hasMore: false, remainingCount: 0 };
        }

        const limit = Math.max(1, parseInt(limitInput, 10) || 100);
        const offset = Math.max(0, parseInt(offsetInput, 10) || 0);

        const endRow = lastRow - offset;
        if (endRow < 2) {
            return { items: [], totalCount: totalCount, offset: offset, limit: limit, hasMore: false, remainingCount: 0 };
        }
        const startRow = Math.max(2, endRow - limit + 1);
        const numRows = endRow - startRow + 1;

        const range = sheet.getRange(startRow, 1, numRows, 3);
        const dispData = range.getDisplayValues();
        const rawData = range.getValues();
        const tz = Session.getScriptTimeZone() || 'Asia/Bangkok';

        const combinedData = [];
        for (let i = dispData.length - 1; i >= 0; i--) {
            const row = dispData[i];
            const rawRow = rawData[i];
            const rawUid = String(row[0] || '').replace(/^'/, '').trim();
            const actionStr = String(row[2] || '').trim();
            if (!actionStr && !rawUid) continue;

            let tsStr = String(row[1] || '').replace(/^'/, '').trim();
            if (rawRow[1] instanceof Date && !isNaN(rawRow[1].getTime())) {
                let dObj = rawRow[1];
                let yr = dObj.getFullYear();
                if (yr > 2400) {
                    dObj = new Date(yr - 543, dObj.getMonth(), dObj.getDate(), dObj.getHours(), dObj.getMinutes(), dObj.getSeconds());
                }
                tsStr = Utilities.formatDate(dObj, tz, 'dd/MM/yyyy, HH:mm:ss');
            } else if (tsStr && !tsStr.includes(', ') && tsStr.includes(' ')) {
                const sp = tsStr.split(/\s+/);
                if (sp.length >= 2) {
                    tsStr = `${sp[0]}, ${sp[1]}`;
                }
            }

            let userInfo = userMap.get(rawUid) || userMap.get(rawUid.toLowerCase());
            if (!userInfo && (rawUid === 'ADMIN' || rawUid === 'SYSTEM' || !rawUid)) {
                userInfo = defaultAdminRow;
            }

            if (userInfo) {
                const dataUser = {
                    UUID: userInfo[0],
                    Username: userInfo[1],
                    Prefix: userInfo[3],
                    FirstName: userInfo[4],
                    Surname: userInfo[5],
                    FullName: `${userInfo[3] || ''}${userInfo[4] || ''} ${userInfo[5] || ''}`.trim() || userInfo[1],
                    Unique: userInfo[6],
                    Bureau: userInfo[7],
                    WorkGroup: userInfo[8],
                    JobPosition: userInfo[9],
                    TelephoneNumber: userInfo[10],
                    EMail: userInfo[11],
                    Profile: userInfo[12],
                    UsageRights: userInfo[13] || '1',
                    TokenLine: userInfo[14],
                    PIN: userInfo[15],
                    Status: userInfo[16],
                };
                combinedData.push([userInfo[0], tsStr, actionStr, dataUser]);
            } else {
                combinedData.push([rawUid, tsStr, actionStr, {
                    UUID: rawUid,
                    FullName: rawUid || 'ผู้ใช้งานระบบ',
                    JobPosition: 'พนักงาน',
                    Bureau: '-',
                    Profile: 'https://cdn.jsdelivr.net/gh/JacketJK/image/nonuser.png',
                    UsageRights: '5'
                }]);
            }
        }

        const hasMore = startRow > 2;
        const remainingCount = Math.max(0, startRow - 2);

        return {
            items: combinedData,
            totalCount: totalCount,
            offset: offset,
            limit: limit,
            hasMore: hasMore,
            remainingCount: remainingCount
        };
    } catch (e) {
        Logger.log('fetchDataForActivity error: ' + e.message);
        return { items: [], totalCount: 0, offset: 0, limit: 100, hasMore: false, remainingCount: 0 };
    }
};

function getDataCheckboxUser() {
    try {
        const url = typeof SheetUsers !== 'undefined' ? SheetUsers : '';
        if (!url) return [];
        const ss = SpreadsheetApp.openByUrl(url);
        const sheet = ss ? ss.getSheetByName("ID-Users") : null;
        if (!sheet) return [];
        const data = sheet.getDataRange().getDisplayValues();

        if (!data || data.length <= 1) return [];

        return data.slice(1)
            .filter(row => {
                if (!row || !row[0]) return false;
                const status = row[16] ? String(row[16]).trim().toLowerCase() : '';
                return status === "true" || status === "active" || status === "ใช้งาน" || status === "1" || status === "";
            })
            .map(row => ({
                UUID: row[0] || '',
                Username: row[1] || '',
                Prefix: row[3] || '',
                FirstName: row[4] || '',
                Surname: row[5] || '',
                FullName: ((row[3] || '') + (row[4] || '') + " " + (row[5] || '')).trim() || (row[1] || 'พนักงาน'),
                Unique: row[6] || '',
                Bureau: row[7] || 'สำนัก/ฝ่ายทั่วไป',
                WorkGroup: row[8] || 'กลุ่มงานทั่วไป',
                JobPosition: row[9] || '',
                TelephoneNumber: row[10] || '',
                EMail: row[11] || '',
                Profile: row[12] || '',
                UsageRights: row[13] || '',
                TokenLine: row[14] || '',
                PIN: row[15] || '',
                Status: row[16] || '',
            }));
    } catch (err) {
        Logger.log('Error in getDataCheckboxUser: ' + err.message);
        return [];
    }
};
